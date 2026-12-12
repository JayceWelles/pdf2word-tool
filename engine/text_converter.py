"""High-fidelity text-based PDF to Word (.docx) converter built on pdf2docx + PyMuPDF + python-docx."""

from __future__ import annotations

import io
import logging
import os
import re
import sys
from contextlib import redirect_stdout
from typing import Callable, List, Optional

import pymupdf
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

from text_cleaner import (
    clean_cjk_spaces,
    clean_symbol_font_name,
    is_symbol_font,
    map_symbol_font_text,
    normalize_font_name,
    sanitize_text_chars,
)

# Silence noisy pdf2docx logs on stdout
logging.getLogger("pdf2docx").setLevel(logging.ERROR)


def _restore_ideographic_spaces_from_pdf(pdf_path: str, pages: List[int], docx_path: str) -> None:
    """Restore intentional CJK ideographic spaces (U+3000, e.g. 甲　方) that pdf2docx flattens to ASCII space."""
    patterns: dict[str, str] = {}
    pdf = pymupdf.open(pdf_path)
    try:
        for page_idx in pages:
            raw = pdf[page_idx].get_text("text") or ""
            if "\u3000" not in raw:
                continue
            for m in re.finditer(r"([\u4e00-\u9fff])(\u3000+)([\u4e00-\u9fff])", raw):
                orig = m.group(0)
                ascii_ver = m.group(1) + " " + m.group(3)
                patterns[ascii_ver] = orig
    finally:
        pdf.close()

    if not patterns:
        return

    doc = Document(docx_path)
    changed = False
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    for t in doc.element.body.findall(f".//{{{w_ns}}}t"):
        if not t.text or " " not in t.text:
            continue
        new_txt = t.text
        for ascii_ver, orig in patterns.items():
            if ascii_ver in new_txt:
                new_txt = new_txt.replace(ascii_ver, orig)
        if new_txt != t.text:
            t.text = new_txt
            changed = True
    if changed:
        doc.save(docx_path)


def _strip_images_from_docx(docx_path: str) -> None:
    doc = Document(docx_path)
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    for drawing in list(doc.element.body.findall(f".//{{{w_ns}}}drawing")):
        parent = drawing.getparent()
        if parent is not None:
            parent.remove(drawing)
    for pict in list(doc.element.body.findall(f".//{{{w_ns}}}pict")):
        parent = pict.getparent()
        if parent is not None:
            parent.remove(pict)
    doc.save(docx_path)


def _set_run_font(
    run,
    raw_font: Optional[str],
    size_pt: Optional[float] = None,
    bold: bool = False,
    italic: bool = False,
    color_int: Optional[int] = None,
) -> None:
    if is_symbol_font(raw_font):
        sym = clean_symbol_font_name(raw_font or "Symbol")
        ea_font, latin_font = sym, sym
    else:
        ea_font, latin_font = normalize_font_name(raw_font)

    run.font.name = latin_font
    run.bold = bold
    run.italic = italic
    if size_pt and size_pt > 4:
        run.font.size = Pt(round(size_pt * 2) / 2)
    if color_int is not None and color_int != 0:
        r = (color_int >> 16) & 0xFF
        g = (color_int >> 8) & 0xFF
        b = color_int & 0xFF
        run.font.color.rgb = RGBColor(r, g, b)
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), ea_font)
    rFonts.set(qn("w:ascii"), latin_font)
    rFonts.set(qn("w:hAnsi"), latin_font)
    rFonts.set(qn("w:cs"), latin_font)


def _pymupdf_fallback_convert(
    pdf_path: str,
    docx_path: str,
    pages: List[int],
    preserve_images: bool = True,
) -> None:
    """Robust fallback converter using pure PyMuPDF + python-docx if pdf2docx fails on an exotic PDF."""
    pdf = pymupdf.open(pdf_path)
    doc = Document()
    try:
        for p_idx_pos, page_idx in enumerate(pages):
            page = pdf[page_idx]
            if p_idx_pos == 0:
                sec = doc.sections[0]
            else:
                sec = doc.add_section()
            sec.page_width = Pt(page.rect.width)
            sec.page_height = Pt(page.rect.height)
            sec.top_margin = Inches(0.8)
            sec.bottom_margin = Inches(0.8)
            sec.left_margin = Inches(0.85)
            sec.right_margin = Inches(0.85)

            # Extract tables via PyMuPDF native table finder
            table_rects: List[pymupdf.Rect] = []
            items: List[tuple[float, str, object]] = []
            try:
                finder = page.find_tables()
                for tbl in finder.tables:
                    rect = pymupdf.Rect(tbl.bbox)
                    table_rects.append(rect)
                    items.append((rect.y0, "table", tbl.extract()))
            except Exception:
                pass

            # Extract text blocks outside tables
            text_dict = page.get_text("dict")
            for block in text_dict.get("blocks", []):
                btype = block.get("type", 0)
                bbox = pymupdf.Rect(block.get("bbox", [0, 0, 0, 0]))
                if btype == 0:
                    if any((bbox & tr).get_area() > max(1.0, bbox.get_area()) * 0.5 for tr in table_rects):
                        continue
                    items.append((bbox.y0, "text", block))
                elif btype == 1 and preserve_images:
                    img_bytes = block.get("image")
                    if img_bytes:
                        items.append((bbox.y0, "image", (img_bytes, bbox.width, bbox.height)))

            items.sort(key=lambda x: x[0])
            max_img_width = max(1.0, (page.rect.width / 72.0) - 1.7)
            prev_kind = ""

            for _, kind, payload in items:
                if kind == "text":
                    block = payload  # type: ignore[assignment]
                    p = doc.add_paragraph()
                    p.paragraph_format.space_after = Pt(4)
                    bbox = pymupdf.Rect(block["bbox"])
                    center_x = (bbox.x0 + bbox.x1) / 2.0
                    if abs(center_x - page.rect.width / 2.0) < page.rect.width * 0.08 and bbox.width < page.rect.width * 0.72:
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for line in block.get("lines", []):
                        for span in line.get("spans", []):
                            span_font = span.get("font")
                            raw_span_txt = span.get("text", "")
                            if is_symbol_font(span_font):
                                mapped, ok = map_symbol_font_text(raw_span_txt, span_font or "Symbol")
                                raw_t = sanitize_text_chars(mapped, preserve_pua=not ok)
                                use_font = "Segoe UI Symbol" if ok else span_font
                            else:
                                raw_t = sanitize_text_chars(raw_span_txt)
                                use_font = span_font
                            if not raw_t:
                                continue
                            run = p.add_run(raw_t)
                            flags = int(span.get("flags", 0))
                            _set_run_font(
                                run,
                                use_font,
                                size_pt=float(span.get("size", 10.5)),
                                bold=bool(flags & 16),
                                italic=bool(flags & 2),
                                color_int=int(span.get("color", 0)),
                            )
                elif kind == "table":
                    rows = payload  # type: ignore[assignment]
                    if not rows or not rows[0]:
                        continue
                    # Never place two <w:tbl> elements directly adjacent without a separator <w:p>
                    if prev_kind == "table":
                        sep_p = doc.add_paragraph()
                        sep_p.paragraph_format.space_before = Pt(0)
                        sep_p.paragraph_format.space_after = Pt(0)
                        sep_p.paragraph_format.line_spacing = Pt(6)
                    nrows = len(rows)
                    ncols = max(len(r) for r in rows)
                    tbl = doc.add_table(rows=nrows, cols=ncols)
                    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                    tbl.style = "Table Grid"
                    for r_i, row in enumerate(rows):
                        for c_i in range(ncols):
                            val = row[c_i] if c_i < len(row) and row[c_i] is not None else ""
                            cell = tbl.cell(r_i, c_i)
                            cell.text = ""
                            cp = cell.paragraphs[0]
                            run = cp.add_run(clean_cjk_spaces(str(val).replace("\n", "")))
                            _set_run_font(run, "微软雅黑", size_pt=10.0, bold=(r_i == 0))
                elif kind == "image":
                    img_bytes, w_pt, _h_pt = payload  # type: ignore[misc]
                    try:
                        p = doc.add_paragraph()
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        width_in = min(max_img_width, max(0.5, float(w_pt) / 72.0))
                        p.add_run().add_picture(io.BytesIO(img_bytes), width=Inches(width_in))
                    except Exception:
                        pass
                prev_kind = kind

        doc.save(docx_path)
    finally:
        pdf.close()


def convert_text_pages_to_docx(
    pdf_path: str,
    docx_path: str,
    pages: List[int],
    preserve_images: bool = True,
    progress_cb: Optional[Callable[[int, int, str], None]] = None,
) -> str:
    """Convert text-based PDF pages to a high-fidelity .docx file.

    Returns the engine name used ('pdf2docx' or 'pymupdf-fallback').
    """
    if progress_cb:
        progress_cb(0, len(pages), "正在解析文字排版、表格与插图...")

    try:
        from pdf2docx import Converter

        # Redirect any incidental stdout prints from pdf2docx to stderr so JSON stdout stays pure
        with redirect_stdout(sys.stderr):
            cv = Converter(pdf_path)
            try:
                cv.convert(
                    docx_path,
                    pages=pages,
                    multi_processing=False,
                    parse_lattice_table=True,
                    parse_stream_table=True,
                    delete_end_line_hyphen=True,
                    line_overlap_threshold=0.9,
                    line_break_width_ratio=0.5,
                    line_break_free_space_ratio=0.12,
                )
            finally:
                cv.close()

        if not os.path.exists(docx_path) or os.path.getsize(docx_path) < 100:
            raise RuntimeError("pdf2docx 未生成有效的 Word 文档")

        _restore_ideographic_spaces_from_pdf(pdf_path, pages, docx_path)

        if not preserve_images:
            _strip_images_from_docx(docx_path)

        if progress_cb:
            progress_cb(len(pages), len(pages), "文字页面排版解析完成")
        return "pdf2docx"
    except Exception as exc:
        sys.stderr.write(f"[pdf2word] pdf2docx fallback triggered: {exc}\n")
        _pymupdf_fallback_convert(pdf_path, docx_path, pages, preserve_images=preserve_images)
        if progress_cb:
            progress_cb(len(pages), len(pages), "已通过 PyMuPDF 备用引擎完成文字转换")
        return "pymupdf-fallback"
