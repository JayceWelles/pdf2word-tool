"""Unified PDF-to-Word conversion pipeline supporting text, scanned (OCR), and hybrid PDFs."""

from __future__ import annotations

import copy
import errno
import io
import os
import shutil
import tempfile
import time
from typing import Callable, List, Optional, Tuple

import pymupdf
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from classifier import PageClassification, classify_pdf_pages
from docx_postprocessor import postprocess_docx
from ocr_converter import convert_ocr_pages_to_docx
from text_converter import convert_text_pages_to_docx

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
V_NS = "urn:schemas-microsoft-com:vml"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"


def _sect_geometry(sect_el) -> Optional[Tuple[int, int, int, int, int, int]]:
    """Return (page_w, page_h, mar_top, mar_bottom, mar_left, mar_right) in twips, or None."""
    if sect_el is None:
        return None
    pg_sz = sect_el.find(qn("w:pgSz"))
    if pg_sz is None:
        return None
    w_attr, h_attr = pg_sz.get(qn("w:w")), pg_sz.get(qn("w:h"))
    if not (w_attr and h_attr and w_attr.isdigit() and h_attr.isdigit()):
        return None
    pg_mar = sect_el.find(qn("w:pgMar"))

    def _attr_int(el, name: str, default: int = 1440) -> int:
        if el is None:
            return default
        v = el.get(qn(name))
        return int(v) if v and v.lstrip("-").isdigit() else default

    return (
        int(w_attr),
        int(h_attr),
        _attr_int(pg_mar, "w:top"),
        _attr_int(pg_mar, "w:bottom"),
        _attr_int(pg_mar, "w:left"),
        _attr_int(pg_mar, "w:right"),
    )


def _merge_missing_styles(master_doc: Document, src_doc: Document) -> None:
    """Copy style definitions from src_doc that do not already exist in master_doc."""
    try:
        master_styles_el = master_doc.styles.element
        src_styles_el = src_doc.styles.element
        existing_ids = {
            st.get(qn("w:styleId"))
            for st in master_styles_el.findall(qn("w:style"))
            if st.get(qn("w:styleId"))
        }
        for st in src_styles_el.findall(qn("w:style")):
            sid = st.get(qn("w:styleId"))
            if sid and sid not in existing_ids:
                master_styles_el.append(copy.deepcopy(st))
                existing_ids.add(sid)
    except Exception:
        pass


def _next_unique_doc_pr_id(master_doc: Document) -> int:
    """Compute a starting wp:docPr id strictly greater than every existing id in master_doc."""
    max_id = 0
    for doc_pr in master_doc.element.body.findall(f".//{{{WP_NS}}}docPr"):
        raw = doc_pr.get("id")
        if raw and raw.isdigit():
            max_id = max(max_id, int(raw))
    try:
        max_id = max(max_id, int(master_doc.part.next_id) - 1)
    except Exception:
        pass
    return max_id + 1


def _append_docx_with_media(master_doc: Document, src_path: str, add_page_break: bool = True) -> None:
    """Append body content of src_path into master_doc, preserving margins, styles, media, and unique docPr IDs."""
    src_doc = Document(src_path)
    master_body = master_doc.element.body
    master_sect = master_body.find(qn("w:sectPr"))

    # Merge any missing style definitions from src_doc into master_doc
    _merge_missing_styles(master_doc, src_doc)

    # Map source rId -> new master rId for embedded images and external hyperlinks
    rid_map: dict[str, str] = {}
    for rel_id, rel in src_doc.part.rels.items():
        if "image" in rel.reltype and not rel.is_external:
            img_blob = rel.target_part.blob
            new_rid, _image = master_doc.part.get_or_add_image(io.BytesIO(img_blob))
            rid_map[rel_id] = new_rid
        elif "hyperlink" in rel.reltype and rel.is_external:
            new_rid = master_doc.part.relate_to(rel._target, rel.reltype, is_external=True)
            rid_map[rel_id] = new_rid

    src_sect = src_doc.element.body.find(qn("w:sectPr"))
    m_geom = _sect_geometry(master_sect)
    s_geom = _sect_geometry(src_sect)
    diff_page_geom = (
        m_geom is not None
        and s_geom is not None
        and any(abs(a - b) > 100 for a, b in zip(m_geom, s_geom))
    )

    if add_page_break:
        if diff_page_geom and master_sect is not None and src_sect is not None:
            # Emit a proper section break preserving prior section's size & margins and switching to src_sect
            sect_p = OxmlElement("w:p")
            sect_pPr = OxmlElement("w:pPr")
            sect_pPr.append(copy.deepcopy(master_sect))
            sect_p.append(sect_pPr)
            master_sect.addprevious(sect_p)
            new_master_sect = copy.deepcopy(src_sect)
            master_body.replace(master_sect, new_master_sect)
            master_sect = new_master_sect
        else:
            br_p = OxmlElement("w:p")
            br_r = OxmlElement("w:r")
            br_el = OxmlElement("w:br")
            br_el.set(qn("w:type"), "page")
            br_r.append(br_el)
            br_p.append(br_r)
            if master_sect is not None:
                master_sect.addprevious(br_p)
            else:
                master_body.append(br_p)

    # Monotonic counter ensures multiple images inside a single cloned block never share wp:docPr id
    next_pr_id = _next_unique_doc_pr_id(master_doc)

    for child in list(src_doc.element.body):
        if child.tag == qn("w:sectPr"):
            continue
        cloned = copy.deepcopy(child)
        for blip in cloned.findall(f".//{{{A_NS}}}blip"):
            old_embed = blip.get(f"{{{R_NS}}}embed")
            if old_embed and old_embed in rid_map:
                blip.set(f"{{{R_NS}}}embed", rid_map[old_embed])
        for imgdata in cloned.findall(f".//{{{V_NS}}}imagedata"):
            old_id = imgdata.get(f"{{{R_NS}}}id")
            if old_id and old_id in rid_map:
                imgdata.set(f"{{{R_NS}}}id", rid_map[old_id])
        for hlink in cloned.findall(f".//{{{W_NS}}}hyperlink"):
            old_id = hlink.get(f"{{{R_NS}}}id")
            if old_id and old_id in rid_map:
                hlink.set(f"{{{R_NS}}}id", rid_map[old_id])
        for doc_pr in cloned.findall(f".//{{{WP_NS}}}docPr"):
            doc_pr.set("id", str(next_pr_id))
            next_pr_id += 1

        if master_sect is not None:
            master_sect.addprevious(cloned)
        else:
            master_body.append(cloned)


def _group_contiguous_runs(classifications: List[PageClassification]) -> List[Tuple[str, List[int]]]:
    runs: List[Tuple[str, List[int]]] = []
    for item in classifications:
        if not runs or runs[-1][0] != item.route:
            runs.append((item.route, [item.page_index]))
        else:
            runs[-1][1].append(item.page_index)
    return runs


def _atomic_write_docx(src_tmp_docx: str, output_docx: str) -> None:
    """Commit converted .docx to output_docx atomically via same-directory staging + os.replace."""
    out_abs = os.path.abspath(output_docx)
    out_dir = os.path.dirname(out_abs)
    out_base = os.path.basename(out_abs)
    os.makedirs(out_dir, exist_ok=True)
    staged_path = os.path.join(out_dir, f".{out_base}.pdf2word.{os.getpid()}.tmp")
    try:
        shutil.copy2(src_tmp_docx, staged_path)
        os.replace(staged_path, out_abs)
    except PermissionError as exc:
        try:
            if os.path.exists(staged_path):
                os.remove(staged_path)
        except OSError:
            pass
        raise RuntimeError(
            f"无法写入目标 Word 文档（可能已在 Microsoft Word 或 WPS 中打开，请先关闭该文件后重试）：{out_abs}"
        ) from exc
    except OSError as exc:
        try:
            if os.path.exists(staged_path):
                os.remove(staged_path)
        except OSError:
            pass
        if exc.errno == errno.ENOSPC:
            raise RuntimeError(f"目标磁盘空间不足，无法保存 Word 文档：{out_abs}") from exc
        if exc.errno in (errno.EACCES, errno.EPERM, errno.EBUSY):
            raise RuntimeError(
                f"目标文件被占用或无写入权限（请关闭已打开的 Word 文档或检查文件夹权限）：{out_abs}"
            ) from exc
        raise RuntimeError(f"保存 Word 文档失败：{out_abs}（{exc.strerror or exc}）") from exc


def convert_pdf_to_word(
    input_pdf: str,
    output_docx: str,
    mode: str = "auto",
    ocr_dpi: int = 300,
    preserve_images: bool = True,
    clean_cjk_spacing: bool = True,
    merge_broken_paragraphs: bool = True,
    tesseract_exe: Optional[str] = None,
    tessdata_dir: Optional[str] = None,
    work_dir: Optional[str] = None,
    emit_progress: Optional[Callable[[int, int, int, str], None]] = None,
) -> dict:
    """End-to-end conversion from PDF to high-fidelity Word (.docx)."""
    t0 = time.perf_counter()

    if not os.path.exists(input_pdf):
        raise FileNotFoundError(f"输入 PDF 不存在：{input_pdf}")

    os.makedirs(os.path.dirname(os.path.abspath(output_docx)), exist_ok=True)

    pdf = pymupdf.open(input_pdf)
    try:
        if pdf.is_encrypted and not pdf.authenticate(""):
            raise RuntimeError("该 PDF 已设置打开密码保护，请先解除密码后再转换。")
        total_pages = len(pdf)
        if total_pages == 0:
            raise RuntimeError("该 PDF 不包含任何页面。")

        if emit_progress:
            emit_progress(5, 0, total_pages, f"已打开文档（共 {total_pages} 页），正在逐页分析类型...")

        classifications = classify_pdf_pages(pdf, mode=mode)
    finally:
        pdf.close()

    text_pages = [c.page_index for c in classifications if c.route == "text"]
    ocr_pages = [c.page_index for c in classifications if c.route == "ocr"]

    if ocr_pages and not tesseract_exe:
        raise RuntimeError("检测到扫描页面需要 OCR，但未找到 Tesseract OCR 可执行程序。")

    engines_used: List[str] = []
    owns_tmp_dir = False
    if work_dir:
        os.makedirs(work_dir, exist_ok=True)
        tmp_dir = work_dir
    else:
        tmp_dir = tempfile.mkdtemp(prefix="pdf2word_work_")
        owns_tmp_dir = True

    try:
        tmp_out = os.path.join(tmp_dir, "result.docx")

        if len(ocr_pages) == 0:
            def text_prog(done: int, tot: int, stage: str) -> None:
                if emit_progress:
                    pct = 10 + int(72 * (done / max(1, tot)))
                    emit_progress(pct, done, total_pages, stage)

            eng = convert_text_pages_to_docx(
                pdf_path=input_pdf,
                docx_path=tmp_out,
                pages=text_pages,
                preserve_images=preserve_images,
                progress_cb=text_prog,
            )
            engines_used.append(eng)
        elif len(text_pages) == 0:
            def ocr_prog(done: int, tot: int, stage: str) -> None:
                if emit_progress:
                    pct = 10 + int(75 * (done / max(1, tot)))
                    emit_progress(pct, done, total_pages, stage)

            convert_ocr_pages_to_docx(
                pdf_path=input_pdf,
                docx_path=tmp_out,
                pages=ocr_pages,
                tesseract_exe=tesseract_exe or "tesseract",
                tessdata_dir=tessdata_dir,
                dpi=ocr_dpi,
                preserve_images=preserve_images,
                progress_cb=ocr_prog,
            )
            engines_used.append("tesseract-ocr")
        else:
            runs = _group_contiguous_runs(classifications)
            seg_paths: List[str] = []
            pages_done = 0

            for seg_idx, (route, seg_pages) in enumerate(runs):
                seg_docx = os.path.join(tmp_dir, f"seg_{seg_idx}.docx")
                if route == "text":
                    if emit_progress:
                        pct = 10 + int(72 * (pages_done / total_pages))
                        emit_progress(
                            pct,
                            pages_done + 1,
                            total_pages,
                            f"正在高保真转换文字页（第 {seg_pages[0]+1}-{seg_pages[-1]+1} 页）...",
                        )
                    eng = convert_text_pages_to_docx(
                        pdf_path=input_pdf,
                        docx_path=seg_docx,
                        pages=seg_pages,
                        preserve_images=preserve_images,
                    )
                    if eng not in engines_used:
                        engines_used.append(eng)
                    pages_done += len(seg_pages)
                else:
                    def seg_ocr_prog(done: int, _tot: int, stage: str, base: int = pages_done) -> None:
                        if emit_progress:
                            cur = base + done
                            pct = 10 + int(72 * (cur / total_pages))
                            emit_progress(pct, cur, total_pages, stage)

                    convert_ocr_pages_to_docx(
                        pdf_path=input_pdf,
                        docx_path=seg_docx,
                        pages=seg_pages,
                        tesseract_exe=tesseract_exe or "tesseract",
                        tessdata_dir=tessdata_dir,
                        dpi=ocr_dpi,
                        preserve_images=preserve_images,
                        progress_cb=seg_ocr_prog,
                    )
                    if "tesseract-ocr" not in engines_used:
                        engines_used.append("tesseract-ocr")
                    pages_done += len(seg_pages)

                seg_paths.append(seg_docx)

            if emit_progress:
                emit_progress(84, total_pages, total_pages, "正在合并文字页与扫描识别页...")

            master = Document(seg_paths[0])
            for extra_path in seg_paths[1:]:
                _append_docx_with_media(master, extra_path, add_page_break=True)
            master.save(tmp_out)

        if emit_progress:
            emit_progress(88, total_pages, total_pages, "正在进行中文排版清洗、字体映射与段落优化...")

        post_stats = postprocess_docx(
            tmp_out,
            clean_cjk_spacing=clean_cjk_spacing,
            merge_broken_paragraphs=merge_broken_paragraphs,
        )

        # True atomic same-directory staging + os.replace commit
        _atomic_write_docx(tmp_out, output_docx)
    finally:
        if owns_tmp_dir:
            shutil.rmtree(tmp_dir, ignore_errors=True)

    duration_ms = int((time.perf_counter() - t0) * 1000)
    return {
        "totalPages": total_pages,
        "textPages": len(text_pages),
        "ocrPages": len(ocr_pages),
        "tableCount": post_stats["tableCount"],
        "paragraphCount": post_stats["paragraphCount"],
        "imageCount": post_stats["imageCount"],
        "durationMs": duration_ms,
        "engineSummary": "+".join(engines_used),
    }
