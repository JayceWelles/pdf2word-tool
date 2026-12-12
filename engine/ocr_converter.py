"""High-accuracy scanned PDF OCR converter using Tesseract 5 (tessdata_best) + OpenCV layout analysis.

Features:
- 300+ DPI rendering via PyMuPDF
- Auto-orientation (OSD) + subtle tilt deskew correction via OpenCV
- Illumination leveling (preserves crisp anti-aliased strokes for Tesseract 5 LSTM)
- Non-text graphic, chart, logo, photo, and red official seal (公章) detection & embedding (with red-channel OCR cleanup)
- Bordered table detection (OpenCV morphological grid extraction + merged cell detection)
- Borderless & three-line table detection via XY-cut vertical gutter & horizontal rule analysis
- Multi-column (2/3-column) scan layout segmentation preserving natural column-first reading order
- Cell-by-cell Tesseract OCR into native editable Word tables (with separator paragraphs preventing table fusion)
- TSV-based prose reconstruction preserving headings, alignment, font sizes, indents, and paragraphs
"""

from __future__ import annotations

import csv
import io
import os
import re
import subprocess
import sys
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple

import cv2
import numpy as np
import pymupdf
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

from text_cleaner import (
    clean_cjk_spaces,
    ends_with_sentence_punct,
    join_tokens_cjk,
    join_wrapped_lines,
    looks_like_heading_or_list,
    looks_like_label_line,
)

# Standard Word point sizes for crisp snapping
_STD_PT_SIZES = [8.5, 9.0, 10.0, 10.5, 11.0, 12.0, 14.0, 15.0, 16.0, 18.0, 20.0, 22.0, 24.0, 26.0]


@dataclass
class OcrLine:
    left: int
    top: int
    right: int
    bottom: int
    height: int
    text: str
    avg_conf: float
    word_count: int
    block_num: int = 0
    par_num: int = 0


@dataclass
class DetectedTable:
    bbox: Tuple[int, int, int, int]  # (x0, y0, x1, y1)
    x_lines: List[int]
    y_lines: List[int]


@dataclass
class DetectedGraphic:
    bbox: Tuple[int, int, int, int]  # (x0, y0, x1, y1)
    kind: str  # 'seal' or 'graphic'
    overlaps_text: bool = False


def _snap_font_pt(raw_pt: float) -> float:
    clamped = max(8.5, min(26.0, raw_pt))
    return min(_STD_PT_SIZES, key=lambda s: abs(s - clamped))


def _set_ea_font(run, ea_font: str = "宋体", latin_font: str = "Times New Roman", size_pt: float = 10.5, bold: bool = False) -> None:
    run.font.name = latin_font
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), ea_font)
    rFonts.set(qn("w:ascii"), latin_font)
    rFonts.set(qn("w:hAnsi"), latin_font)
    rFonts.set(qn("w:cs"), latin_font)


def _add_table_separator_paragraph(doc: Document) -> None:
    """Insert a compact separator <w:p> so Word does not fuse two back-to-back <w:tbl> elements."""
    sep = doc.add_paragraph()
    sep.paragraph_format.space_before = Pt(0)
    sep.paragraph_format.space_after = Pt(0)
    sep.paragraph_format.line_spacing = Pt(6)


def _set_cell_borders(table, style: str = "grid") -> None:
    tblPr = table._tbl.tblPr
    borders = tblPr.find(qn("w:tblBorders"))
    if borders is not None:
        tblPr.remove(borders)
    borders = OxmlElement("w:tblBorders")
    if style == "three_line":
        spec = {
            "top": ("single", "12", "333333"),
            "bottom": ("single", "12", "333333"),
            "insideH": ("single", "4", "CCCCCC"),
            "left": ("none", "0", "auto"),
            "right": ("none", "0", "auto"),
            "insideV": ("none", "0", "auto"),
        }
    elif style == "subtle_grid":
        spec = {
            "top": ("single", "6", "999999"),
            "bottom": ("single", "6", "999999"),
            "left": ("single", "4", "CCCCCC"),
            "right": ("single", "4", "CCCCCC"),
            "insideH": ("single", "4", "CCCCCC"),
            "insideV": ("single", "4", "CCCCCC"),
        }
    else:
        spec = {
            side: ("single", "6", "666666")
            for side in ("top", "left", "bottom", "right", "insideH", "insideV")
        }
    for side, (val, sz, color) in spec.items():
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), val)
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tblPr.append(borders)


def _set_cell_bottom_border(cell, sz: str = "8", color: str = "333333") -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    bottom = tcBorders.find(qn("w:bottom"))
    if bottom is None:
        bottom = OxmlElement("w:bottom")
        tcBorders.append(bottom)
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), sz)
    bottom.set(qn("w:space"), "0")
    bottom.set(qn("w:color"), color)


def _set_cell_margins(cell, top_dxa: int = 80, bottom_dxa: int = 80, left_dxa: int = 120, right_dxa: int = 120) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = tcPr.find(qn("w:tcMar"))
    if tcMar is not None:
        tcPr.remove(tcMar)
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top_dxa), ("bottom", bottom_dxa), ("left", left_dxa), ("right", right_dxa)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_cell_shading(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn("w:shd"))
    if shd is not None:
        tcPr.remove(shd)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def _resolve_tesseract_cwd_and_tessdata(tessdata_dir: Optional[str]) -> Tuple[Optional[str], Optional[str]]:
    """Return (cwd, tessdata_arg) using a pure-ASCII relative path so ANSI tesseract.exe works under CJK install dirs."""
    if not tessdata_dir:
        return None, None
    abs_td = os.path.abspath(tessdata_dir)
    base_td = os.path.basename(abs_td)
    parent_td = os.path.dirname(abs_td)
    if base_td and base_td.isascii() and os.path.isdir(abs_td) and parent_td:
        return parent_td, base_td
    return None, tessdata_dir


def _run_tesseract(
    image_bgr: np.ndarray,
    tesseract_exe: str,
    tessdata_dir: Optional[str],
    lang: str = "chi_sim+eng",
    psm: int = 3,
    output_format: str = "tsv",
    extra_args: Optional[List[str]] = None,
) -> str:
    """Invoke Tesseract 5 cleanly via stdin PNG bytes (100% Unicode-path safe on Windows) and return UTF-8 stdout."""
    ok, buf = cv2.imencode(".png", image_bgr)
    if not ok:
        raise RuntimeError("无法编码 OCR 临时图像")
    png_bytes = buf.tobytes()

    run_cwd, td_arg = _resolve_tesseract_cwd_and_tessdata(tessdata_dir)
    cmd = [
        tesseract_exe,
        "stdin",
        "stdout",
        "-l",
        lang,
        "--oem",
        "1",
        "--psm",
        str(psm),
        "-c",
        "preserve_interword_spaces=1",
    ]
    if td_arg:
        cmd.extend(["--tessdata-dir", td_arg])
    if extra_args:
        cmd.extend(extra_args)
    if output_format == "tsv":
        cmd.append("tsv")

    env = os.environ.copy()
    if td_arg:
        env["TESSDATA_PREFIX"] = td_arg
    env.setdefault("OMP_THREAD_LIMIT", "4")

    creationflags = 0x08000000 if sys.platform == "win32" else 0
    try:
        proc = subprocess.run(
            cmd,
            input=png_bytes,
            capture_output=True,
            env=env,
            cwd=run_cwd,
            timeout=120,
            creationflags=creationflags,
        )
    except subprocess.TimeoutExpired as exc:
        raise RuntimeError(
            "扫描页 OCR 识别超时（超过 120 秒），建议在高级设置中适当降低 OCR DPI 后重试。"
        ) from exc
    stdout_text = proc.stdout.decode("utf-8", errors="replace") if proc.stdout else ""
    stderr_text = proc.stderr.decode("utf-8", errors="replace") if proc.stderr else ""
    if proc.returncode != 0 and not stdout_text.strip():
        raise RuntimeError(f"Tesseract OCR 执行失败：{stderr_text.strip()}")
    return stdout_text


def _detect_osd_rotation(
    image_bgr: np.ndarray,
    tesseract_exe: str,
    tessdata_dir: Optional[str],
) -> int:
    """Detect 90/180/270 degree page rotation using Tesseract OSD via stdin if osd.traineddata is available."""
    if tessdata_dir and not os.path.exists(os.path.join(tessdata_dir, "osd.traineddata")):
        return 0
    try:
        ok, buf = cv2.imencode(".png", image_bgr)
        if not ok:
            return 0
        run_cwd, td_arg = _resolve_tesseract_cwd_and_tessdata(tessdata_dir)
        cmd = [tesseract_exe, "stdin", "stdout", "--psm", "0"]
        if td_arg:
            cmd.extend(["--tessdata-dir", td_arg])
        env = os.environ.copy()
        if td_arg:
            env["TESSDATA_PREFIX"] = td_arg
        creationflags = 0x08000000 if sys.platform == "win32" else 0
        proc = subprocess.run(
            cmd,
            input=buf.tobytes(),
            capture_output=True,
            env=env,
            cwd=run_cwd,
            timeout=30,
            creationflags=creationflags,
        )
        out = (
            (proc.stdout.decode("utf-8", errors="replace") if proc.stdout else "")
            + "\n"
            + (proc.stderr.decode("utf-8", errors="replace") if proc.stderr else "")
        )
        rot_m = re.search(r"Rotate:\s*(\d+)", out)
        conf_m = re.search(r"Orientation confidence:\s*([0-9.]+)", out)
        if rot_m and conf_m:
            rot = int(rot_m.group(1))
            conf = float(conf_m.group(1))
            if rot in (90, 180, 270) and conf >= 4.0:
                return rot
    except Exception:
        return 0
    return 0


def _rotate_90_multiples(img: np.ndarray, angle: int) -> np.ndarray:
    if angle == 90:
        return cv2.rotate(img, cv2.ROTATE_90_CLOCKWISE)
    if angle == 180:
        return cv2.rotate(img, cv2.ROTATE_180)
    if angle == 270:
        return cv2.rotate(img, cv2.ROTATE_90_COUNTERCLOCKWISE)
    return img


def _estimate_skew_angle(gray: np.ndarray) -> float:
    """Estimate fine scan tilt angle in degrees (within [-10, +10]) from text lines / table lines."""
    h, w = gray.shape[:2]
    scale = min(1.0, 1400.0 / max(h, w))
    small = cv2.resize(gray, None, fx=scale, fy=scale, interpolation=cv2.INTER_AREA) if scale < 1.0 else gray

    blur = cv2.GaussianBlur(small, (3, 3), 0)
    binary = cv2.threshold(blur, 0, 255, cv2.THRESH_BINARY_INV | cv2.THRESH_OTSU)[1]

    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (25, 2))
    dilated = cv2.dilate(binary, kernel, iterations=1)

    contours, _ = cv2.findContours(dilated, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    angles: List[float] = []
    weights: List[float] = []

    for cnt in contours:
        rect = cv2.minAreaRect(cnt)
        (_, _), (rw, rh), raw_angle = rect
        long_side = max(rw, rh)
        short_side = max(1.0, min(rw, rh))
        if long_side < 60 or (long_side / short_side) < 3.0:
            continue
        if rw < rh:
            angle = raw_angle - 90.0
        else:
            angle = raw_angle
        if angle < -45.0:
            angle += 90.0
        elif angle > 45.0:
            angle -= 90.0
        if -10.0 <= angle <= 10.0:
            angles.append(angle)
            weights.append(long_side)

    if len(angles) < 3:
        return 0.0

    order = np.argsort(angles)
    cum = np.cumsum([weights[i] for i in order])
    mid = cum[-1] / 2.0
    idx = int(np.searchsorted(cum, mid))
    med = float(angles[order[min(idx, len(angles) - 1)]])
    return med


def _preprocess_page_image(
    image_bgr: np.ndarray,
    tesseract_exe: str,
    tessdata_dir: Optional[str],
) -> np.ndarray:
    """Apply orientation correction, fine deskew, and gentle background normalization."""
    osd_rot = _detect_osd_rotation(image_bgr, tesseract_exe, tessdata_dir)
    if osd_rot:
        image_bgr = _rotate_90_multiples(image_bgr, osd_rot)

    gray = cv2.cvtColor(image_bgr, cv2.COLOR_BGR2GRAY)

    skew = _estimate_skew_angle(gray)
    if 0.2 <= abs(skew) <= 10.0:
        h, w = image_bgr.shape[:2]
        center = (w / 2.0, h / 2.0)
        mat = cv2.getRotationMatrix2D(center, skew, 1.0)
        image_bgr = cv2.warpAffine(
            image_bgr,
            mat,
            (w, h),
            flags=cv2.INTER_CUBIC,
            borderMode=cv2.BORDER_CONSTANT,
            borderValue=(255, 255, 255),
        )
        gray = cv2.cvtColor(image_bgr, cv2.COLOR_BGR2GRAY)

    p92 = float(np.percentile(gray, 92))
    if p92 < 244.0:
        bg = cv2.GaussianBlur(gray, (0, 0), sigmaX=35, sigmaY=35)
        bg = np.clip(bg, 120, 255).astype(np.float32)
        gain = 255.0 / bg
        leveled = np.clip(image_bgr.astype(np.float32) * gain[:, :, None], 0, 255).astype(np.uint8)
        image_bgr = leveled

    return image_bgr


def _cluster_positions(indices: np.ndarray, gap: int = 8) -> List[int]:
    if len(indices) == 0:
        return []
    clusters: List[List[int]] = [[int(indices[0])]]
    for idx in indices[1:]:
        v = int(idx)
        if v - clusters[-1][-1] <= gap:
            clusters[-1].append(v)
        else:
            clusters.append([v])
    return [int(round(sum(c) / len(c))) for c in clusters]


def _detect_bordered_tables(image_bgr: np.ndarray) -> List[DetectedTable]:
    """Detect bordered grid tables via OpenCV morphological line extraction."""
    gray = cv2.cvtColor(image_bgr, cv2.COLOR_BGR2GRAY)
    h, w = gray.shape[:2]

    binary = cv2.adaptiveThreshold(
        gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY_INV, 21, 10
    )

    h_kernel_len = max(40, w // 22)
    v_kernel_len = max(40, h // 28)

    h_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (h_kernel_len, 1))
    v_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (1, v_kernel_len))

    h_lines = cv2.morphologyEx(binary, cv2.MORPH_OPEN, h_kernel, iterations=1)
    v_lines = cv2.morphologyEx(binary, cv2.MORPH_OPEN, v_kernel, iterations=1)

    h_lines = cv2.dilate(h_lines, cv2.getStructuringElement(cv2.MORPH_RECT, (5, 3)), iterations=1)
    v_lines = cv2.dilate(v_lines, cv2.getStructuringElement(cv2.MORPH_RECT, (3, 5)), iterations=1)

    grid = cv2.bitwise_or(h_lines, v_lines)
    intersections = cv2.bitwise_and(h_lines, v_lines)

    contours, _ = cv2.findContours(grid, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    tables: List[DetectedTable] = []

    for cnt in contours:
        x, y, tw, th = cv2.boundingRect(cnt)
        if tw < w * 0.25 or th < 70:
            continue

        roi_inter = intersections[y : y + th, x : x + tw]
        num_inter_labels, _ = cv2.connectedComponents(roi_inter)
        if num_inter_labels - 1 < 6:
            continue

        roi_h = h_lines[y : y + th, x : x + tw]
        roi_v = v_lines[y : y + th, x : x + tw]

        row_proj = np.sum(roi_h > 0, axis=1)
        col_proj = np.sum(roi_v > 0, axis=0)

        y_raw = np.where(row_proj >= tw * 0.35)[0]
        x_raw = np.where(col_proj >= th * 0.35)[0]

        y_rel = _cluster_positions(y_raw, gap=10)
        x_rel = _cluster_positions(x_raw, gap=10)

        if len(y_rel) < 3 or len(x_rel) < 3:
            continue

        y_clean = [y_rel[0]]
        for yv in y_rel[1:]:
            if yv - y_clean[-1] >= 16:
                y_clean.append(yv)
        x_clean = [x_rel[0]]
        for xv in x_rel[1:]:
            if xv - x_clean[-1] >= 20:
                x_clean.append(xv)

        if len(y_clean) < 3 or len(x_clean) < 3:
            continue

        abs_x = [x + xv for xv in x_clean]
        abs_y = [y + yv for yv in y_clean]
        tables.append(
            DetectedTable(
                bbox=(abs_x[0], abs_y[0], abs_x[-1], abs_y[-1]),
                x_lines=abs_x,
                y_lines=abs_y,
            )
        )

    tables.sort(key=lambda t: t.bbox[1])
    return tables


def _detect_graphic_regions(
    image_bgr: np.ndarray,
    tables: List[DetectedTable],
    dpi: int,
) -> Tuple[List[DetectedGraphic], np.ndarray]:
    """Detect seals (公章), colored charts/logos, and large monochrome figures on scanned pages.

    Returns (detected_graphics, ocr_cleaned_bgr):
    - Standalone graphics (charts/photos/logos) are whitened on ocr_cleaned_bgr so their internal
      labels don't turn into garbled prose paragraphs.
    - Red seals overlapping black text have ONLY their red ink neutralized on ocr_cleaned_bgr so
      the underlying text remains 100% readable while the original red seal crop is embedded in Word.
    """
    h, w = image_bgr.shape[:2]
    scale = float(max(72, dpi)) / 300.0
    ocr_bgr = image_bgr.copy()

    # Mask out bordered tables so table header shading is never mistaken for a graphic
    table_mask = np.zeros((h, w), dtype=np.uint8)
    for t in tables:
        tx0, ty0, tx1, ty1 = t.bbox
        table_mask[max(0, ty0 - 4) : min(h, ty1 + 4), max(0, tx0 - 4) : min(w, tx1 + 4)] = 255

    hsv = cv2.cvtColor(image_bgr, cv2.COLOR_BGR2HSV)
    hue = hsv[:, :, 0]
    sat = hsv[:, :, 1]
    val = hsv[:, :, 2]
    gray = cv2.cvtColor(image_bgr, cv2.COLOR_BGR2GRAY)

    graphics: List[DetectedGraphic] = []
    used_mask = table_mask.copy()

    # ------------------------------------------------------------------
    # 1. Red official seals / stamps (公章)
    # ------------------------------------------------------------------
    red_mask = (
        (((hue <= 14) | (hue >= 166)) & (sat >= 65) & (val >= 45) & (val <= 245))
        .astype(np.uint8)
        * 255
    )
    red_mask[table_mask > 0] = 0

    seal_k = max(9, int(round(21 * scale)))
    red_dil = cv2.dilate(red_mask, cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (seal_k, seal_k)))
    red_contours, _ = cv2.findContours(red_dil, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    min_seal_dim = max(45, int(round(75 * scale)))
    for cnt in red_contours:
        x, y, cw, ch = cv2.boundingRect(cnt)
        if cw < min_seal_dim or ch < min_seal_dim:
            continue
        if cw > w * 0.45 or ch > h * 0.45:
            continue
        aspect = cw / float(max(1, ch))
        if not (0.40 <= aspect <= 2.5):
            continue
        red_px = int(np.count_nonzero(red_mask[y : y + ch, x : x + cw]))
        if red_px < int(round(350 * scale * scale)):
            continue
        # Tighten to actual red pixels
        ys_r, xs_r = np.where(red_mask[y : y + ch, x : x + cw] > 0)
        if len(xs_r) == 0:
            continue
        sx0 = max(0, x + int(xs_r.min()) - 6)
        sy0 = max(0, y + int(ys_r.min()) - 6)
        sx1 = min(w, x + int(xs_r.max()) + 7)
        sy1 = min(h, y + int(ys_r.max()) + 7)

        # Check if black text overlaps inside or right beside the seal bbox
        roi_gray = gray[sy0:sy1, sx0:sx1]
        roi_sat = sat[sy0:sy1, sx0:sx1]
        black_text_px = int(np.count_nonzero((roi_gray < 120) & (roi_sat < 45)))
        overlaps_text = black_text_px >= int(round(80 * scale * scale))

        graphics.append(DetectedGraphic(bbox=(sx0, sy0, sx1, sy1), kind="seal", overlaps_text=overlaps_text))
        used_mask[sy0:sy1, sx0:sx1] = 255

        # Clean red ink from ocr_bgr so Tesseract reads stamped-over text cleanly
        if overlaps_text:
            roi_red = red_mask[sy0:sy1, sx0:sx1] > 0
            # Replace red pixels with bright red channel / white while leaving black strokes intact
            sub_ocr = ocr_bgr[sy0:sy1, sx0:sx1]
            r_chan = sub_ocr[:, :, 2]
            clean_val = np.clip(r_chan.astype(np.int32) + 30, 0, 255).astype(np.uint8)
            sub_ocr[roi_red, 0] = clean_val[roi_red]
            sub_ocr[roi_red, 1] = clean_val[roi_red]
            sub_ocr[roi_red, 2] = clean_val[roi_red]
        else:
            ocr_bgr[sy0:sy1, sx0:sx1] = (255, 255, 255)

    # ------------------------------------------------------------------
    # 2. Colored charts, diagrams, photos, and logos
    # ------------------------------------------------------------------
    color_mask = ((sat >= 55) & (val <= 242)).astype(np.uint8) * 255
    color_mask[used_mask > 0] = 0

    # Dilate to group bars/elements of a chart or logo into one region
    chart_kx = max(15, int(round(42 * scale)))
    chart_ky = max(15, int(round(36 * scale)))
    color_dil = cv2.dilate(color_mask, cv2.getStructuringElement(cv2.MORPH_RECT, (chart_kx, chart_ky)))
    col_contours, _ = cv2.findContours(color_dil, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    # Precompute enclosing chart/figure boxes including pastel shaded banners (e.g. light blue header RGB 239,246,255)
    min_chan = np.min(image_bgr, axis=2)
    frame_bin = (min_chan < 245).astype(np.uint8) * 255
    frame_bin[used_mask > 0] = 0
    frame_bin = cv2.morphologyEx(
        frame_bin, cv2.MORPH_CLOSE, cv2.getStructuringElement(cv2.MORPH_RECT, (7, 7))
    )
    frame_contours, _ = cv2.findContours(frame_bin, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    frame_boxes: List[Tuple[int, int, int, int]] = []
    for fcnt in frame_contours:
        fx, fy, fw, fh = cv2.boundingRect(fcnt)
        if fw >= int(round(120 * scale)) and fh >= int(round(90 * scale)) and fw <= w * 0.94 and fh <= h * 0.65:
            frame_boxes.append((fx, fy, fx + fw, fy + fh))

    min_gfx_w = max(80, int(round(110 * scale)))
    min_gfx_h = max(70, int(round(95 * scale)))
    for cnt in col_contours:
        x, y, cw, ch = cv2.boundingRect(cnt)
        if cw < min_gfx_w or ch < min_gfx_h:
            continue
        if cw > w * 0.95 and ch > h * 0.85:
            continue
        color_px = int(np.count_nonzero(color_mask[y : y + ch, x : x + cw]))
        if color_px < int(round(cw * ch * 0.035)):
            continue
        ys_c, xs_c = np.where(color_mask[y : y + ch, x : x + cw] > 0)
        if len(xs_c) == 0:
            continue
        gx0 = max(0, x + int(xs_c.min()) - 8)
        gy0 = max(0, y + int(ys_c.min()) - 8)
        gx1 = min(w, x + int(xs_c.max()) + 9)
        gy1 = min(h, y + int(ys_c.max()) + 9)
        # Skip single-line colored headings (height too short after tightening)
        if (gy1 - gy0) < min_gfx_h:
            continue

        # If enclosed cleanly inside a chart border frame, expand to capture full frame & axis labels
        for fx0, fy0, fx1, fy1 in frame_boxes:
            if fx0 <= gx0 + 15 and fy0 <= gy0 + 15 and fx1 >= gx1 - 15 and fy1 >= gy1 - 15:
                if (fx1 - fx0) <= (gx1 - gx0) * 2.2 and (fy1 - fy0) <= (gy1 - gy0) * 2.2:
                    gx0, gy0, gx1, gy1 = max(0, fx0 - 4), max(0, fy0 - 4), min(w, fx1 + 4), min(h, fy1 + 4)
                    break

        graphics.append(DetectedGraphic(bbox=(gx0, gy0, gx1, gy1), kind="graphic", overlaps_text=False))
        used_mask[gy0:gy1, gx0:gx1] = 255
        ocr_bgr[gy0:gy1, gx0:gx1] = (255, 255, 255)

    # ------------------------------------------------------------------
    # 3. Large monochrome photos / diagrams / logos (single large non-text CC)
    # ------------------------------------------------------------------
    mono_bin = (gray < 205).astype(np.uint8) * 255
    mono_bin[used_mask > 0] = 0
    num_cc, _labels, stats_cc, _ = cv2.connectedComponentsWithStats(mono_bin, connectivity=8)
    min_mono_w = max(110, int(round(150 * scale)))
    min_mono_h = max(100, int(round(130 * scale)))
    for cc_idx in range(1, num_cc):
        cx = int(stats_cc[cc_idx, cv2.CC_STAT_LEFT])
        cy = int(stats_cc[cc_idx, cv2.CC_STAT_TOP])
        cw = int(stats_cc[cc_idx, cv2.CC_STAT_WIDTH])
        ch = int(stats_cc[cc_idx, cv2.CC_STAT_HEIGHT])
        area = int(stats_cc[cc_idx, cv2.CC_STAT_AREA])
        if cw < min_mono_w or ch < min_mono_h:
            continue
        if cw > w * 0.94 and ch > h * 0.85:
            continue
        aspect = cw / float(max(1, ch))
        if not (0.15 <= aspect <= 6.5):
            continue
        fill = area / float(max(1, cw * ch))
        if fill < 0.08:
            continue
        gx0 = max(0, cx - 6)
        gy0 = max(0, cy - 6)
        gx1 = min(w, cx + cw + 6)
        gy1 = min(h, cy + ch + 6)
        graphics.append(DetectedGraphic(bbox=(gx0, gy0, gx1, gy1), kind="graphic", overlaps_text=False))
        used_mask[gy0:gy1, gx0:gx1] = 255
        ocr_bgr[gy0:gy1, gx0:gx1] = (255, 255, 255)

    graphics.sort(key=lambda g: (g.bbox[1], g.bbox[0]))
    return graphics, ocr_bgr


def _embed_graphic_to_docx(
    doc: Document,
    image_bgr: np.ndarray,
    gfx: DetectedGraphic,
    page_width_px: int,
    page_content_width_in: float,
    dpi: int,
) -> None:
    """Crop a detected graphic or seal from the original scan and embed cleanly in Word."""
    gx0, gy0, gx1, gy1 = gfx.bbox
    crop = image_bgr[gy0:gy1, gx0:gx1]
    if crop.size == 0 or crop.shape[0] < 10 or crop.shape[1] < 10:
        return
    ok, png_buf = cv2.imencode(".png", crop)
    if not ok:
        return

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(6)

    cx = (gx0 + gx1) / 2.0
    if cx < page_width_px * 0.36:
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    elif cx > page_width_px * 0.64:
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    raw_w_in = (gx1 - gx0) / float(max(72, dpi))
    width_in = max(0.45, min(page_content_width_in, raw_w_in))
    p.add_run().add_picture(io.BytesIO(png_buf.tobytes()), width=Inches(width_in))


def _line_exists_vertical(v_lines_mask: np.ndarray, x: int, y0: int, y1: int) -> bool:
    h, w = v_lines_mask.shape[:2]
    x0 = max(0, x - 5)
    x1 = min(w, x + 6)
    yy0 = max(0, y0 + 4)
    yy1 = min(h, y1 - 4)
    if yy1 <= yy0:
        return True
    strip = v_lines_mask[yy0:yy1, x0:x1]
    row_has = np.any(strip > 0, axis=1)
    return float(np.mean(row_has)) >= 0.42


def _line_exists_horizontal(h_lines_mask: np.ndarray, y: int, x0: int, x1: int) -> bool:
    h, w = h_lines_mask.shape[:2]
    y0 = max(0, y - 5)
    y1 = min(h, y + 6)
    xx0 = max(0, x0 + 4)
    xx1 = min(w, x1 - 4)
    if xx1 <= xx0:
        return True
    strip = h_lines_mask[y0:y1, xx0:xx1]
    col_has = np.any(strip > 0, axis=0)
    return float(np.mean(col_has)) >= 0.42


def _detect_cell_bg_hex(cell_bgr: np.ndarray) -> Optional[str]:
    """Detect light shaded table cell background color (e.g. header shading)."""
    if cell_bgr.size == 0:
        return None
    b = int(np.percentile(cell_bgr[:, :, 0], 82))
    g = int(np.percentile(cell_bgr[:, :, 1], 82))
    r = int(np.percentile(cell_bgr[:, :, 2], 82))
    if r >= 244 and g >= 244 and b >= 244:
        return None
    if (r + g + b) / 3.0 < 140:
        return None
    return f"{r:02X}{g:02X}{b:02X}"


def _ocr_single_cell_crop(
    crop: np.ndarray,
    tesseract_exe: str,
    tessdata_dir: Optional[str],
) -> Tuple[str, List[OcrLine], float]:
    """OCR a single table cell crop with adaptive upscaling and confidence-guided chi_sim retry."""
    if crop.size == 0 or crop.shape[0] < 8 or crop.shape[1] < 8:
        return "", [], 1.0
    crop_gray = cv2.cvtColor(crop, cv2.COLOR_BGR2GRAY)
    if float(np.mean(crop_gray < 200)) <= 0.0015:
        return "", [], 1.0

    # Measure tight ink height so small 10-11pt single-line cells get crisp 1.5x upscaling
    ink_rows = np.where(np.sum(crop_gray < 200, axis=1) >= 2)[0]
    tight_ink_h = int(ink_rows[-1] - ink_rows[0] + 1) if len(ink_rows) >= 4 else crop.shape[0]

    scale_factor = 1.5 if (crop.shape[0] < 58 or tight_ink_h < 46) else 1.0
    padded = cv2.copyMakeBorder(crop, 22, 22, 22, 22, cv2.BORDER_CONSTANT, value=(255, 255, 255))
    if scale_factor != 1.0:
        padded = cv2.resize(padded, None, fx=scale_factor, fy=scale_factor, interpolation=cv2.INTER_CUBIC)

    pad_scaled = int(round(22 * scale_factor))
    tsv = _run_tesseract(
        padded,
        tesseract_exe=tesseract_exe,
        tessdata_dir=tessdata_dir,
        lang="chi_sim+eng",
        psm=6,
        output_format="tsv",
    )
    lines = _parse_tsv_lines(tsv, pad_x=pad_scaled, pad_y=pad_scaled, allow_wide_merge=True)
    if not lines:
        return "", [], scale_factor

    avg_cell_conf = sum(ln.avg_conf for ln in lines) / len(lines)
    joined_raw = lines[0].text
    for ln in lines[1:]:
        joined_raw = join_wrapped_lines(joined_raw, ln.text)

    has_cjk = any("\u4e00" <= ch <= "\u9fff" for ch in joined_raw)
    has_digit_sym_noise = bool(re.search(r"\d\s*[#%@;]", joined_raw))
    if avg_cell_conf < 82.0 and (has_cjk or has_digit_sym_noise):
        tsv_zh = _run_tesseract(
            padded,
            tesseract_exe=tesseract_exe,
            tessdata_dir=tessdata_dir,
            lang="chi_sim",
            psm=6,
            output_format="tsv",
        )
        lines_zh = _parse_tsv_lines(tsv_zh, pad_x=pad_scaled, pad_y=pad_scaled, allow_wide_merge=True)
        if lines_zh:
            zh_conf = sum(ln.avg_conf for ln in lines_zh) / len(lines_zh)
            zh_raw = lines_zh[0].text
            for ln in lines_zh[1:]:
                zh_raw = join_wrapped_lines(zh_raw, ln.text)
            # Accept chi_sim when confidence improves OR when it turns noisy "# / %" after digits into a clean CJK unit
            zh_clean_unit = bool(has_digit_sym_noise and re.search(r"\d\s*[\u4e00-\u9fff]", zh_raw) and "#" not in zh_raw)
            if zh_conf > avg_cell_conf + 2.0 or (zh_clean_unit and zh_conf >= 42.0):
                lines = lines_zh
                joined_raw = zh_raw

    return clean_cjk_spaces(joined_raw, is_ocr=True), lines, scale_factor


def _ocr_table_to_docx(
    doc: Document,
    image_bgr: np.ndarray,
    table_info: DetectedTable,
    page_content_width_in: float,
    tesseract_exe: str,
    tessdata_dir: Optional[str],
    dpi: int,
) -> None:
    """OCR a detected bordered table cell-by-cell (with merged cell support) into a native Word table."""
    xs = table_info.x_lines
    ys = table_info.y_lines
    nrows = len(ys) - 1
    ncols = len(xs) - 1

    gray = cv2.cvtColor(image_bgr, cv2.COLOR_BGR2GRAY)
    binary = cv2.adaptiveThreshold(
        gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY_INV, 21, 10
    )
    h_mask = cv2.morphologyEx(
        binary, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (30, 1))
    )
    v_mask = cv2.morphologyEx(
        binary, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, 30))
    )

    tbl = doc.add_table(rows=nrows, cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _set_cell_borders(tbl, style="grid")

    total_px_w = max(1, xs[-1] - xs[0])
    table_width_in = min(page_content_width_in, total_px_w / float(dpi))
    if table_width_in >= page_content_width_in * 0.55:
        table_width_in = page_content_width_in

    col_widths_in = [table_width_in * ((xs[c + 1] - xs[c]) / float(total_px_w)) for c in range(ncols)]
    tblPr = tbl._tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(int(round(table_width_in * 1440))))
    tblW.set(qn("w:type"), "dxa")

    tblGrid = tbl._tbl.tblGrid
    if tblGrid is not None:
        for gc in list(tblGrid):
            tblGrid.remove(gc)
        for width_in in col_widths_in:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(int(round(width_in * 1440))))
            tblGrid.append(gc)

    for c_idx, width_in in enumerate(col_widths_in):
        tbl.columns[c_idx].width = Inches(width_in)

    visited = [[False] * ncols for _ in range(nrows)]

    for r in range(nrows):
        for c in range(ncols):
            if visited[r][c]:
                continue

            c_end = c
            while c_end + 1 < ncols and not _line_exists_vertical(v_mask, xs[c_end + 1], ys[r], ys[r + 1]):
                if visited[r][c_end + 1]:
                    break
                c_end += 1

            r_end = r
            while r_end + 1 < nrows:
                has_border = False
                for cc in range(c, c_end + 1):
                    if _line_exists_horizontal(h_mask, ys[r_end + 1], xs[cc], xs[cc + 1]):
                        has_border = True
                        break
                if has_border:
                    break
                if any(visited[r_end + 1][cc] for cc in range(c, c_end + 1)):
                    break
                r_end += 1

            for rr in range(r, r_end + 1):
                for cc in range(c, c_end + 1):
                    visited[rr][cc] = True

            cell = tbl.cell(r, c)
            if r_end > r or c_end > c:
                cell.merge(tbl.cell(r_end, c_end))

            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _set_cell_margins(cell)

            span_w = sum(col_widths_in[c : c_end + 1])
            cell.width = Inches(span_w)

            inset = 5
            cx0 = min(xs[c_end + 1] - 1, xs[c] + inset)
            cy0 = min(ys[r_end + 1] - 1, ys[r] + inset)
            cx1 = max(cx0 + 2, xs[c_end + 1] - inset)
            cy1 = max(cy0 + 2, ys[r_end + 1] - inset)
            crop = image_bgr[cy0:cy1, cx0:cx1]

            bg_hex = _detect_cell_bg_hex(crop)
            if bg_hex:
                _set_cell_shading(cell, bg_hex)

            cell_text, lines, scale_factor = _ocr_single_cell_crop(crop, tesseract_exe, tessdata_dir)

            cell.text = ""
            cp = cell.paragraphs[0]
            cp.paragraph_format.space_before = Pt(1)
            cp.paragraph_format.space_after = Pt(1)
            cp.paragraph_format.line_spacing = 1.15

            crop_w = float(max(1, crop.shape[1]))
            if r == 0:
                cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            elif lines and len(lines) == 1:
                vis_left = max(0.0, lines[0].left / scale_factor)
                vis_right = min(crop_w, lines[0].right / scale_factor)
                text_w = max(1.0, vis_right - vis_left)
                left_gap = vis_left
                right_gap = max(0.0, crop_w - vis_right)
                if text_w < crop_w * 0.84:
                    if abs(left_gap - right_gap) <= max(18.0, crop_w * 0.14):
                        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    elif right_gap < left_gap * 0.45 and left_gap > 24.0:
                        cp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    else:
                        cp.alignment = WD_ALIGN_PARAGRAPH.LEFT
                else:
                    cp.alignment = WD_ALIGN_PARAGRAPH.LEFT
            elif c > 0 and re.match(r"^[¥￥$]?\s*[-+]?[\d,]+(?:\.\d+)?[%％]?$", cell_text):
                cp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            else:
                cp.alignment = WD_ALIGN_PARAGRAPH.LEFT

            run = cp.add_run(cell_text)
            _set_ea_font(
                run,
                ea_font="微软雅黑",
                latin_font="Calibri",
                size_pt=10.0,
                bold=(r == 0),
            )


def _ocr_borderless_table_to_docx(
    doc: Document,
    band_bgr: np.ndarray,
    row_bounds: List[Tuple[int, int]],
    col_bounds: List[Tuple[int, int]],
    has_h_rules: bool,
    page_content_width_in: float,
    tesseract_exe: str,
    tessdata_dir: Optional[str],
    dpi: int,
) -> None:
    """Emit a detected borderless or three-line table as a native editable Word table."""
    bh, bw = band_bgr.shape[:2]
    nrows = len(row_bounds)
    ncols = len(col_bounds)
    if nrows < 2 or ncols < 2:
        return

    tbl = doc.add_table(rows=nrows, cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _set_cell_borders(tbl, style="three_line" if has_h_rules else "subtle_grid")

    # Compute column partition boundaries halfway through gutters
    col_edges: List[int] = [max(0, col_bounds[0][0] - 8)]
    for i in range(ncols - 1):
        mid = (col_bounds[i][1] + col_bounds[i + 1][0]) // 2
        col_edges.append(mid)
    col_edges.append(min(bw, col_bounds[-1][1] + 8))

    total_px_w = max(1, col_edges[-1] - col_edges[0])
    table_width_in = min(page_content_width_in, total_px_w / float(max(72, dpi)))
    if table_width_in >= page_content_width_in * 0.55:
        table_width_in = page_content_width_in

    col_widths_in = [
        table_width_in * (max(1, col_edges[c + 1] - col_edges[c]) / float(total_px_w))
        for c in range(ncols)
    ]

    tblPr = tbl._tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(int(round(table_width_in * 1440))))
    tblW.set(qn("w:type"), "dxa")

    tblGrid = tbl._tbl.tblGrid
    if tblGrid is not None:
        for gc in list(tblGrid):
            tblGrid.remove(gc)
        for width_in in col_widths_in:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(int(round(width_in * 1440))))
            tblGrid.append(gc)

    for c_idx, width_in in enumerate(col_widths_in):
        tbl.columns[c_idx].width = Inches(width_in)

    for r_idx, (ry0, ry1) in enumerate(row_bounds):
        cy0 = max(0, ry0 - 4)
        cy1 = min(bh, ry1 + 4)
        for c_idx in range(ncols):
            cx0 = col_edges[c_idx]
            cx1 = col_edges[c_idx + 1]
            crop = band_bgr[cy0:cy1, cx0:cx1]
            cell_text, lines, scale_factor = _ocr_single_cell_crop(crop, tesseract_exe, tessdata_dir)

            cell = tbl.cell(r_idx, c_idx)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            cell.width = Inches(col_widths_in[c_idx])
            _set_cell_margins(cell, top_dxa=70, bottom_dxa=70, left_dxa=100, right_dxa=100)
            if has_h_rules and r_idx == 0:
                _set_cell_bottom_border(cell, sz="8", color="333333")

            cell.text = ""
            cp = cell.paragraphs[0]
            cp.paragraph_format.space_before = Pt(1)
            cp.paragraph_format.space_after = Pt(1)
            cp.paragraph_format.line_spacing = 1.15

            crop_w = float(max(1, crop.shape[1]))
            if r_idx == 0:
                cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            elif c_idx > 0 and re.match(r"^[¥￥$]?\s*[-+]?[\d,]+(?:\.\d+)?[%％]?$", cell_text):
                cp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            elif lines and len(lines) == 1:
                vis_left = max(0.0, lines[0].left / scale_factor)
                vis_right = min(crop_w, lines[0].right / scale_factor)
                text_w = max(1.0, vis_right - vis_left)
                left_gap = vis_left
                right_gap = max(0.0, crop_w - vis_right)
                if text_w < crop_w * 0.78 and abs(left_gap - right_gap) <= max(18.0, crop_w * 0.14):
                    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                elif right_gap < left_gap * 0.45 and left_gap > 24.0:
                    cp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                else:
                    cp.alignment = WD_ALIGN_PARAGRAPH.LEFT
            else:
                cp.alignment = WD_ALIGN_PARAGRAPH.LEFT

            run = cp.add_run(cell_text)
            _set_ea_font(
                run,
                ea_font="微软雅黑",
                latin_font="Calibri",
                size_pt=10.0,
                bold=(r_idx == 0),
            )


def _parse_tsv_lines(
    tsv_text: str,
    pad_x: int = 0,
    pad_y: int = 0,
    allow_wide_merge: bool = False,
) -> List[OcrLine]:
    """Parse Tesseract TSV output into clean geometric lines with noise filtering.

    Preserves column separation by refusing to merge distant horizontal fragments across column gutters.
    """
    reader = csv.DictReader(io.StringIO(tsv_text), delimiter="\t")
    grouped: Dict[Tuple[int, int, int], List[dict]] = {}

    for row in reader:
        try:
            level = int(row.get("level") or 0)
            if level != 5:
                continue
            txt = (row.get("text") or "").strip()
            if not txt:
                continue
            conf = float(row.get("conf") or -1.0)
            left = int(row.get("left") or 0) - pad_x
            top = int(row.get("top") or 0) - pad_y
            width = int(row.get("width") or 0)
            height = int(row.get("height") or 0)
        except (ValueError, TypeError):
            continue

        if conf < 15.0 and len(txt) <= 2 and not any("\u4e00" <= ch <= "\u9fff" for ch in txt):
            continue
        if txt in ("|", "_", "~", "—", "-") and conf < 45.0 and height > width * 3:
            continue
        if height <= 4 or width <= 2:
            continue

        key = (
            int(row.get("block_num") or 0),
            int(row.get("par_num") or 0),
            int(row.get("line_num") or 0),
        )
        grouped.setdefault(key, []).append(
            {
                "left": left,
                "top": top,
                "right": left + width,
                "bottom": top + height,
                "height": height,
                "conf": max(0.0, conf),
                "text": txt,
            }
        )

    raw_lines: List[OcrLine] = []
    for (blk, par, _ln_num), words in grouped.items():
        words.sort(key=lambda w: w["left"])
        heights = sorted(w["height"] for w in words)
        med_h = heights[len(heights) // 2]

        # Split words if Tesseract accidentally glued two columns across a huge horizontal gap
        word_groups: List[List[dict]] = [[words[0]]]
        gap_limit = max(med_h * 2.4, 48)
        for w in words[1:]:
            prev_w = word_groups[-1][-1]
            if (not allow_wide_merge) and (w["left"] - prev_w["right"]) > gap_limit:
                word_groups.append([w])
            else:
                word_groups[-1].append(w)

        for grp in word_groups:
            tokens = [w["text"] for w in grp]
            line_text = join_tokens_cjk(tokens, is_ocr=True)
            if not line_text:
                continue
            l_left = min(w["left"] for w in grp)
            l_top = min(w["top"] for w in grp)
            l_right = max(w["right"] for w in grp)
            l_bottom = max(w["bottom"] for w in grp)
            g_heights = sorted(w["height"] for w in grp)
            g_med_h = g_heights[len(g_heights) // 2]
            avg_conf = sum(w["conf"] for w in grp) / len(grp)
            raw_lines.append(
                OcrLine(
                    left=l_left,
                    top=l_top,
                    right=l_right,
                    bottom=l_bottom,
                    height=g_med_h,
                    text=line_text,
                    avg_conf=avg_conf,
                    word_count=len(grp),
                    block_num=blk,
                    par_num=par,
                )
            )

    if not raw_lines:
        return []

    # Sort top-to-bottom, then left-to-right
    raw_lines.sort(key=lambda ln: (ln.top, ln.left))

    # Merge fragments that actually lie on the SAME visual horizontal line WITHOUT crossing column gutters
    merged: List[OcrLine] = [raw_lines[0]]
    for ln in raw_lines[1:]:
        prev = merged[-1]
        y_overlap = min(prev.bottom, ln.bottom) - max(prev.top, ln.top)
        min_h = max(1, min(prev.height, ln.height))
        gap = ln.left - prev.right
        max_merge_gap = max(prev.height, ln.height) * (4.0 if allow_wide_merge else 2.2)
        if y_overlap >= min_h * 0.52 and ln.left >= prev.right - 10 and gap <= max_merge_gap:
            combined_text = join_tokens_cjk([prev.text, ln.text], is_ocr=True)
            merged[-1] = OcrLine(
                left=min(prev.left, ln.left),
                top=min(prev.top, ln.top),
                right=max(prev.right, ln.right),
                bottom=max(prev.bottom, ln.bottom),
                height=max(prev.height, ln.height),
                text=combined_text,
                avg_conf=(prev.avg_conf + ln.avg_conf) / 2.0,
                word_count=prev.word_count + ln.word_count,
                block_num=prev.block_num,
                par_num=prev.par_num,
            )
        else:
            merged.append(ln)

    return merged


def _refine_low_conf_cjk_lines(
    band_bgr: np.ndarray,
    lines: List[OcrLine],
    tesseract_exe: str,
    tessdata_dir: Optional[str],
) -> List[OcrLine]:
    """Re-OCR low-confidence CJK lines with pure chi_sim (psm 7) to avoid eng-LSTM corruption on dates/numbers."""
    bh, bw = band_bgr.shape[:2]
    refined: List[OcrLine] = []
    for ln in lines:
        has_cjk = any("\u4e00" <= ch <= "\u9fff" for ch in ln.text)
        has_ascii_alpha = any(ch.isascii() and ch.isalpha() for ch in ln.text)
        conf_thresh = 91.0 if (has_cjk and not has_ascii_alpha) else 82.0
        if has_cjk and ln.avg_conf < conf_thresh:
            mx = max(12, ln.height // 2)
            my = max(10, ln.height // 3)
            x0 = max(0, ln.left - mx)
            y0 = max(0, ln.top - my)
            x1 = min(bw, ln.right + mx)
            y1 = min(bh, ln.bottom + my)
            crop = band_bgr[y0:y1, x0:x1]
            if crop.size > 0 and crop.shape[0] >= 10 and crop.shape[1] >= 16:
                padded = cv2.copyMakeBorder(
                    crop, 18, 18, 18, 18, cv2.BORDER_CONSTANT, value=(255, 255, 255)
                )
                try:
                    tsv_zh = _run_tesseract(
                        padded,
                        tesseract_exe=tesseract_exe,
                        tessdata_dir=tessdata_dir,
                        lang="chi_sim",
                        psm=7,
                        output_format="tsv",
                    )
                    zh_lines = _parse_tsv_lines(tsv_zh, pad_x=18, pad_y=18, allow_wide_merge=True)
                    if zh_lines:
                        zh_text = clean_cjk_spaces(
                            " ".join(z.text for z in zh_lines), is_ocr=True
                        )
                        zh_conf = sum(z.avg_conf for z in zh_lines) / len(zh_lines)
                        if zh_text and zh_conf > ln.avg_conf + 2.0:
                            ln = OcrLine(
                                left=ln.left,
                                top=ln.top,
                                right=ln.right,
                                bottom=ln.bottom,
                                height=ln.height,
                                text=zh_text,
                                avg_conf=zh_conf,
                                word_count=sum(z.word_count for z in zh_lines),
                                block_num=ln.block_num,
                                par_num=ln.par_num,
                            )
                except Exception:
                    pass
        refined.append(ln)
    return refined


def _estimate_pt_from_px(height_px: float, dpi: int) -> float:
    """Convert Tesseract line pixel bbox height to snapped Word pt size with bold-title bbox calibration."""
    raw_pt = height_px * 72.0 / float(max(72, dpi))
    if raw_pt > 17.0:
        raw_pt *= 0.80
    return _snap_font_pt(raw_pt)


def _find_contiguous_runs(mask_1d: np.ndarray, min_len: int = 1, max_gap: int = 0) -> List[Tuple[int, int]]:
    """Return list of (start, end_exclusive) runs where boolean 1D array is True."""
    idx = np.where(mask_1d)[0]
    if len(idx) == 0:
        return []
    runs: List[Tuple[int, int]] = []
    start = int(idx[0])
    prev = start
    for v_np in idx[1:]:
        v = int(v_np)
        if v - prev - 1 <= max_gap:
            prev = v
        else:
            if (prev + 1 - start) >= min_len:
                runs.append((start, prev + 1))
            start = v
            prev = v
    if (prev + 1 - start) >= min_len:
        runs.append((start, prev + 1))
    return runs


def _detect_band_zones(band_bgr: np.ndarray, dpi: int) -> List[dict]:
    """Analyze a prose band for multi-column prose zones and borderless/three-line tables.

    Returns ordered list of zones:
      {"kind": "single", "y0": int, "y1": int}
      {"kind": "multi_col_prose", "y0": int, "y1": int, "cols": [(cx0, cx1), ...]}
      {"kind": "borderless_table", "y0": int, "y1": int, "rows": [(ry0, ry1), ...], "cols": [(cx0, cx1), ...], "has_h_rules": bool}
    """
    bh, bw = band_bgr.shape[:2]
    if bh < 30 or bw < 100:
        return [{"kind": "single", "y0": 0, "y1": bh}]

    gray = cv2.cvtColor(band_bgr, cv2.COLOR_BGR2GRAY)
    ink = gray < 210
    row_ink_counts = np.sum(ink, axis=1)
    raw_y_runs = _find_contiguous_runs(row_ink_counts >= 4, min_len=2, max_gap=3)
    if len(raw_y_runs) < 2:
        return [{"kind": "single", "y0": 0, "y1": bh}]

    # Separate thin horizontal rule lines (e.g. 3-line academic tables) from text rows
    h_rules: List[Tuple[int, int, int, int]] = []  # (x0, y0, x1, y1)
    text_rows: List[Tuple[int, int]] = []
    for ry0, ry1 in raw_y_runs:
        rh = ry1 - ry0
        col_ink = np.any(ink[ry0:ry1, :], axis=0)
        xs = np.where(col_ink)[0]
        if len(xs) == 0:
            continue
        rx0, rx1 = int(xs[0]), int(xs[-1]) + 1
        rw = rx1 - rx0
        fill_x = len(xs) / float(max(1, rw))
        if rh <= max(14, int(round(16 * dpi / 300.0))) and rw >= max(120, int(bw * 0.28)) and fill_x >= 0.55:
            h_rules.append((rx0, ry0, rx1, ry1))
        elif rh >= max(10, int(round(12 * dpi / 300.0))) and rw >= 16:
            # Merge very close vertical fragments (e.g. dot over i / broken CJK radical)
            if text_rows and (ry0 - text_rows[-1][1]) <= 5 and (ry1 - text_rows[-1][0]) <= int(round(75 * dpi / 300.0)):
                text_rows[-1] = (text_rows[-1][0], ry1)
            else:
                text_rows.append((ry0, ry1))

    if len(text_rows) < 2:
        return [{"kind": "single", "y0": 0, "y1": bh}]

    med_h = float(np.median([ry1 - ry0 for ry0, ry1 in text_rows]))
    min_gutter = max(32, int(round(med_h * 1.02)))

    # Precompute 1D column presence (>= 2 dark pixels per column in row) for each text row
    row_col_masks: List[np.ndarray] = []
    row_x_bounds: List[Tuple[int, int]] = []
    row_is_multi: List[bool] = []
    for ry0, ry1 in text_rows:
        cm = np.sum(ink[ry0:ry1, :], axis=0) >= 2
        row_col_masks.append(cm)
        xs = np.where(cm)[0]
        if len(xs) == 0:
            row_x_bounds.append((0, 0))
            row_is_multi.append(False)
            continue
        rx0, rx1 = int(xs[0]), int(xs[-1]) + 1
        row_x_bounds.append((rx0, rx1))
        # Check if row has an internal empty gap >= min_gutter with real ink on both sides
        sub = ~cm[rx0:rx1]
        gaps = _find_contiguous_runs(sub, min_len=min_gutter, max_gap=1)
        has_split = any((g0 >= 14 and (rx1 - rx0 - g1) >= 14) for g0, g1 in gaps)
        row_is_multi.append(has_split)

    if sum(row_is_multi) < 2:
        return [{"kind": "single", "y0": 0, "y1": bh}]

    def _compute_gutters_and_cols(indices: List[int]) -> Tuple[List[Tuple[int, int]], List[Tuple[int, int]]]:
        """Return (gutters, col_spans) for a subset of text row indices (strict zero-clipping union)."""
        if not indices:
            return [], []
        stacked = np.zeros(bw, dtype=np.int32)
        for idx in indices:
            stacked += row_col_masks[idx].astype(np.int32)
        # Strict union (tol = 0): never clip wider header cells and never swallow a full-width prose row!
        occupied = stacked > 0
        occ_xs = np.where(occupied)[0]
        if len(occ_xs) == 0:
            return [], []
        zx0, zx1 = int(occ_xs[0]), int(occ_xs[-1]) + 1
        empty = ~occupied[zx0:zx1]
        raw_gutters = _find_contiguous_runs(empty, min_len=min_gutter, max_gap=0)
        gutters = [(zx0 + g0, zx0 + g1) for g0, g1 in raw_gutters if g0 >= 12 and (zx1 - zx0 - g1) >= 12]
        if not gutters:
            return [], []
        cols: List[Tuple[int, int]] = []
        starts = [zx0] + [g[1] for g in gutters]
        ends = [g[0] for g in gutters] + [zx1]
        for cs, ce in zip(starts, ends):
            c_xs = np.where(occupied[cs:ce])[0]
            if len(c_xs) > 0:
                cols.append((cs + int(c_xs[0]), cs + int(c_xs[-1]) + 1))
        return gutters, cols

    # Greedily extract contiguous multi-column / borderless-table row runs
    zones: List[dict] = []
    n_rows = len(text_rows)
    i = 0
    plain_start = 0

    def _flush_single(r_start: int, r_end: int) -> None:
        if r_start >= r_end:
            return
        y0 = 0 if r_start == 0 else max(0, (text_rows[r_start - 1][1] + text_rows[r_start][0]) // 2)
        y1 = bh if r_end == n_rows else min(bh, (text_rows[r_end - 1][1] + text_rows[r_end][0]) // 2)
        if y1 - y0 >= 16:
            zones.append({"kind": "single", "y0": y0, "y1": y1})

    while i < n_rows:
        if not row_is_multi[i]:
            i += 1
            continue

        # Try starting a multi-column zone at i
        run_indices = [i]
        j = i + 1
        while j < n_rows:
            v_gap = text_rows[j][0] - text_rows[j - 1][1]
            if v_gap > med_h * 4.8:
                break
            # If we already have >= 2 rows and a bottom horizontal rule sits between row j-1 and row j
            # (with no further horizontal rule below row j), terminate the three-line table cleanly!
            if len(run_indices) >= 2:
                prev_bot = text_rows[j - 1][1]
                curr_top = text_rows[j][0]
                rule_between = any(prev_bot <= hr[1] and hr[3] <= curr_top for hr in h_rules)
                rule_below = any(hr[1] >= text_rows[j][1] for hr in h_rules)
                if rule_between and not rule_below:
                    break
            cand = run_indices + [j]
            gutters, cols = _compute_gutters_and_cols(cand)
            if gutters and len(cols) >= 2:
                run_indices = cand
                j += 1
            else:
                break

        # Validate the zone: must have >= 2 rows that span across at least 2 columns
        gutters, cols = _compute_gutters_and_cols(run_indices)
        if not gutters or len(cols) < 2 or len(run_indices) < 2:
            i += 1
            continue

        # Count how many rows have ink in >= 2 columns, and how many rows each column is active in
        two_sided_rows = 0
        col_active_counts = [0] * len(cols)
        col_fills: List[List[float]] = [[] for _ in cols]
        for r_idx in run_indices:
            cm = row_col_masks[r_idx]
            active_in_row = 0
            for c_i, (cx0, cx1) in enumerate(cols):
                xs = np.where(cm[cx0:cx1])[0]
                if len(xs) >= 4:
                    active_in_row += 1
                    col_active_counts[c_i] += 1
                    span_w = (int(xs[-1]) - int(xs[0]) + 1) / float(max(1, cx1 - cx0))
                    col_fills[c_i].append(span_w)
            if active_in_row >= 2:
                two_sided_rows += 1

        # Trim any leading/trailing single-column row that sits far away (> 2.2 * med_h)
        if two_sided_rows < 2 or min(col_active_counts) < 2:
            i += 1
            continue

        # Flush preceding single-column rows
        _flush_single(plain_start, run_indices[0])

        zy0 = max(0, text_rows[run_indices[0]][0] - 8)
        zy1 = min(bh, text_rows[run_indices[-1]][1] + 8)
        z_rows = [text_rows[idx] for idx in run_indices]
        zone_w = max(1, cols[-1][1] - cols[0][0])

        # Check if thin horizontal rules bracket or divide this zone (three-line table!)
        near_rules = [
            hr for hr in h_rules
            if (zy0 - int(med_h * 2.2)) <= hr[1] <= (zy1 + int(med_h * 2.2))
            and (min(hr[2], cols[-1][1]) - max(hr[0], cols[0][0])) >= zone_w * 0.55
        ]
        has_h_rules = len(near_rules) >= 2

        # Classify zone: Multi-Column Prose vs Borderless/Three-Line Table
        k_cols = len(cols)
        col_widths = [cx1 - cx0 for cx0, cx1 in cols]
        col_med_fills = [
            float(np.median(fills[:-1])) if len(fills) >= 2 else (fills[0] if fills else 0.0)
            for fills in col_fills
        ]

        is_table = False
        is_multi_col_prose = False

        if has_h_rules and len(run_indices) >= 2:
            is_table = True
        elif k_cols >= 3 and len(run_indices) >= 3:
            # 3-column prose only if all 3 columns are wide AND filled continuously (>= 72%)
            all_wide = min(col_widths) >= zone_w * 0.22
            prose_filled = sum(1 for mf in col_med_fills if mf >= 0.72) >= 2
            if all_wide and prose_filled and min(col_widths) >= med_h * 5.0:
                is_multi_col_prose = True
            else:
                is_table = True
        elif k_cols == 2:
            both_wide = min(col_widths) >= zone_w * 0.24 and min(col_widths) >= med_h * 5.5
            high_fill = (
                (col_med_fills[0] >= 0.70 and col_med_fills[1] >= 0.70)
                or (max(col_med_fills) >= 0.78 and min(col_med_fills) >= 0.62)
            )
            if both_wide and high_fill:
                is_multi_col_prose = True
            elif len(run_indices) >= 3:
                is_table = True

        if is_table:
            zones.append(
                {
                    "kind": "borderless_table",
                    "y0": zy0,
                    "y1": zy1,
                    "rows": z_rows,
                    "cols": cols,
                    "has_h_rules": has_h_rules,
                }
            )
        elif is_multi_col_prose:
            zones.append(
                {
                    "kind": "multi_col_prose",
                    "y0": zy0,
                    "y1": zy1,
                    "cols": cols,
                }
            )
        else:
            zones.append({"kind": "single", "y0": zy0, "y1": zy1})

        plain_start = run_indices[-1] + 1
        i = plain_start

    _flush_single(plain_start, n_rows)
    return zones if zones else [{"kind": "single", "y0": 0, "y1": bh}]


def _emit_prose_band_to_docx(
    doc: Document,
    band_bgr: np.ndarray,
    page_width_px: int,
    dpi: int,
    tesseract_exe: str,
    tessdata_dir: Optional[str],
    page_margins: Optional[Tuple[float, float]] = None,
    page_body_h: Optional[float] = None,
    after_table: bool = False,
    is_column_crop: bool = False,
) -> Tuple[Optional[Tuple[float, float]], Optional[float]]:
    """OCR a single-column prose band and reconstruct paragraphs, headings & alignment."""
    if band_bgr.size == 0 or band_bgr.shape[0] < 16:
        return page_margins, page_body_h
    gray = cv2.cvtColor(band_bgr, cv2.COLOR_BGR2GRAY)
    if float(np.mean(gray < 210)) < 0.0005:
        return page_margins, page_body_h

    pad = 24
    padded = cv2.copyMakeBorder(
        band_bgr, pad, pad, pad, pad, cv2.BORDER_CONSTANT, value=(255, 255, 255)
    )
    tsv = _run_tesseract(
        padded,
        tesseract_exe=tesseract_exe,
        tessdata_dir=tessdata_dir,
        lang="chi_sim+eng",
        psm=3 if not is_column_crop else 6,
        output_format="tsv",
    )
    lines = _parse_tsv_lines(tsv, pad_x=pad, pad_y=pad, allow_wide_merge=is_column_crop)
    if not lines:
        return page_margins, page_body_h

    lines = _refine_low_conf_cjk_lines(band_bgr, lines, tesseract_exe, tessdata_dir)

    # Guard against Tesseract TSV punctuation box spikes (e.g. a short tail line containing "。"
    # reporting height=69px when actual tight ink height is 45px) WITHOUT shrinking normal body heights.
    bh_b, bw_b = gray.shape[:2]
    calibrated_lines: List[OcrLine] = []
    for ln in lines:
        lx0 = max(0, ln.left)
        ly0 = max(0, ln.top)
        lx1 = min(bw_b, ln.right)
        ly1 = min(bh_b, ln.bottom)
        adj_h = ln.height
        if ly1 > ly0 + 4 and lx1 > lx0 + 4:
            sub_g = gray[ly0:ly1, lx0:lx1]
            ink_rows = np.where(np.sum(sub_g < 200, axis=1) >= 2)[0]
            if len(ink_rows) >= 6:
                measured = int(ink_rows[-1] - ink_rows[0] + 1)
                # Only clamp if TSV box height was grossly inflated (> 1.32x actual ink height)
                if measured >= 10 and ln.height > measured * 1.32:
                    adj_h = int(round(measured * 1.05))
        if adj_h != ln.height:
            ln = OcrLine(
                left=ln.left,
                top=ln.top,
                right=ln.right,
                bottom=ln.bottom,
                height=adj_h,
                text=ln.text,
                avg_conf=ln.avg_conf,
                word_count=ln.word_count,
                block_num=ln.block_num,
                par_num=ln.par_num,
            )
        calibrated_lines.append(ln)
    lines = calibrated_lines

    page_center = page_width_px / 2.0
    prose_candidates = [
        ln.height
        for ln in lines
        if not looks_like_heading_or_list(ln.text)
        and len(ln.text) >= 10
        and (ln.height * 72.0 / float(max(72, dpi))) <= 16.0
        and not (
            not is_column_crop
            and abs(((ln.left + ln.right) / 2.0) - page_center) <= page_width_px * 0.055
            and (ln.right - ln.left) < page_width_px * 0.72
        )
    ]
    if prose_candidates:
        pct_q = 50 if len(prose_candidates) < 5 else 35
        band_body_h = float(np.percentile(prose_candidates, pct_q))
        body_h = page_body_h if page_body_h is not None else band_body_h
        next_page_body_h: Optional[float] = body_h
    else:
        band_body_h = float(np.percentile([ln.height for ln in lines], 35))
        body_h = page_body_h if page_body_h is not None else band_body_h
        next_page_body_h = page_body_h
    body_pt = _estimate_pt_from_px(body_h, dpi)
    char_w = max(body_h * 0.95, 16.0)

    wide_lines = [ln for ln in lines if (ln.right - ln.left) >= page_width_px * (0.45 if is_column_crop else 0.35)]
    if page_margins is not None and not is_column_crop:
        content_left, content_right = page_margins
        if len(wide_lines) >= 2:
            band_left = float(np.percentile([ln.left for ln in wide_lines], 15))
            band_right = float(np.percentile([ln.right for ln in wide_lines], 85))
            content_left = min(content_left, band_left)
            content_right = max(content_right, band_right)
    elif wide_lines:
        content_left = float(np.percentile([ln.left for ln in wide_lines], 15))
        content_right = float(np.percentile([ln.right for ln in wide_lines], 85))
    else:
        content_left = float(min(ln.left for ln in lines))
        content_right = float(max(ln.right for ln in lines))
    content_width = max(100.0, content_right - content_left)

    def classify_line(ln: OcrLine) -> Tuple[str, float, bool, bool]:
        """Return (alignment, font_pt, is_bold, has_indent)."""
        lw = float(ln.right - ln.left)
        l_center = (ln.left + ln.right) / 2.0
        est_pt = _estimate_pt_from_px(ln.height, dpi)
        is_large = ln.height >= body_h * 1.13

        if (
            not is_column_crop
            and lw < content_width * 0.80
            and abs(l_center - page_center) <= page_width_px * 0.055
            and (is_large or len(ln.text) <= 28)
        ):
            return ("center", max(est_pt, body_pt + 2.0) if is_large else est_pt, True, False)

        if (
            not is_column_crop
            and lw < content_width * 0.55
            and ln.left > page_center * 0.92
            and abs(ln.right - content_right) <= char_w * 2.5
        ):
            return ("right", body_pt, False, False)

        is_heading = (is_large and not ln.text.rstrip().endswith(("。", "，", "；", "、"))) or (
            looks_like_heading_or_list(ln.text)
            and lw < content_width * 0.72
            and not ends_with_sentence_punct(ln.text)
            and len(ln.text) <= 32
        )
        if is_heading:
            heading_pt = max(est_pt, body_pt + 2.0) if is_large else max(body_pt + 1.0, 12.0)
            return ("left", _snap_font_pt(heading_pt), True, False)

        has_indent = (ln.left - content_left) >= char_w * 1.15
        return ("left", body_pt, False, has_indent)

    paragraphs: List[dict] = []
    for ln in lines:
        align, font_pt, is_bold, has_indent = classify_line(ln)
        if not paragraphs:
            paragraphs.append(
                {
                    "text": ln.text,
                    "align": align,
                    "font_pt": font_pt,
                    "bold": is_bold,
                    "indent": has_indent,
                    "last_line": ln,
                }
            )
            continue

        prev_p = paragraphs[-1]
        prev_ln: OcrLine = prev_p["last_line"]
        v_gap = ln.top - prev_ln.bottom

        can_join = (
            prev_p["align"] == "left"
            and align == "left"
            and not prev_p["bold"]
            and not is_bold
            and not has_indent
            and not looks_like_heading_or_list(ln.text)
            and not looks_like_label_line(ln.text)
            and not (looks_like_label_line(prev_ln.text) and (prev_ln.right < content_right - char_w * 3.0))
            and v_gap <= body_h * 1.48
            and (
                (prev_ln.right >= content_right - char_w * 2.8)
                or (not ends_with_sentence_punct(prev_ln.text) and (prev_ln.right - prev_ln.left) >= content_width * 0.55)
            )
        )

        if can_join:
            prev_p["text"] = clean_cjk_spaces(
                join_wrapped_lines(prev_p["text"], ln.text), is_ocr=True
            )
            prev_p["last_line"] = ln
        else:
            paragraphs.append(
                {
                    "text": ln.text,
                    "align": align,
                    "font_pt": font_pt,
                    "bold": is_bold,
                    "indent": has_indent,
                    "last_line": ln,
                }
            )

    for p_idx, item in enumerate(paragraphs):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.line_spacing = 1.25
        if item["align"] == "center":
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.space_before = Pt(8 if (after_table and p_idx == 0) else 6)
            pf.space_after = Pt(8)
        elif item["align"] == "right":
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            pf.space_before = Pt(8 if (after_table and p_idx == 0) else 4)
            pf.space_after = Pt(4)
        elif item["bold"]:
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pf.space_before = Pt(10 if (after_table and p_idx == 0) else 8)
            pf.space_after = Pt(4)
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            pf.space_before = Pt(8 if (after_table and p_idx == 0) else 0)
            pf.space_after = Pt(5)
            if item["indent"]:
                pf.first_line_indent = Pt(item["font_pt"] * 2.0)

        run = p.add_run(clean_cjk_spaces(item["text"], is_ocr=True))
        _set_ea_font(
            run,
            ea_font="微软雅黑" if item["bold"] else "宋体",
            latin_font="Calibri" if item["bold"] else "Times New Roman",
            size_pt=item["font_pt"],
            bold=item["bold"],
        )

    out_margins = page_margins if is_column_crop else (content_left, content_right)
    return out_margins, next_page_body_h


def _process_band_with_layout(
    doc: Document,
    band_bgr: np.ndarray,
    page_width_px: int,
    page_content_w_in: float,
    dpi: int,
    tesseract_exe: str,
    tessdata_dir: Optional[str],
    page_margins: Optional[Tuple[float, float]] = None,
    page_body_h: Optional[float] = None,
    after_table: bool = False,
) -> Tuple[Optional[Tuple[float, float]], Optional[float], bool]:
    """Process a vertical band with automatic multi-column prose & borderless-table detection.

    Returns (updated_page_margins, updated_page_body_h, ended_with_table).
    """
    if band_bgr.size == 0 or band_bgr.shape[0] < 16:
        return page_margins, page_body_h, after_table
    gray = cv2.cvtColor(band_bgr, cv2.COLOR_BGR2GRAY)
    if float(np.mean(gray < 210)) < 0.0005:
        return page_margins, page_body_h, after_table

    zones = _detect_band_zones(band_bgr, dpi)
    bh, bw = band_bgr.shape[:2]
    ended_table = after_table

    for zone in zones:
        kind = zone["kind"]
        zy0, zy1 = int(zone["y0"]), int(zone["y1"])
        if kind == "single":
            sub = band_bgr[zy0:zy1, :]
            before_count = len(doc.paragraphs)
            page_margins, page_body_h = _emit_prose_band_to_docx(
                doc,
                sub,
                page_width_px,
                dpi,
                tesseract_exe,
                tessdata_dir,
                page_margins=page_margins,
                page_body_h=page_body_h,
                after_table=ended_table,
                is_column_crop=False,
            )
            if len(doc.paragraphs) > before_count:
                ended_table = False
        elif kind == "multi_col_prose":
            cols = zone["cols"]
            for cx0, cx1 in cols:
                crop_x0 = max(0, cx0 - 12)
                crop_x1 = min(bw, cx1 + 12)
                col_bgr = band_bgr[zy0:zy1, crop_x0:crop_x1]
                before_count = len(doc.paragraphs)
                _, page_body_h = _emit_prose_band_to_docx(
                    doc,
                    col_bgr,
                    col_bgr.shape[1],
                    dpi,
                    tesseract_exe,
                    tessdata_dir,
                    page_margins=None,
                    page_body_h=page_body_h,
                    after_table=ended_table,
                    is_column_crop=True,
                )
                if len(doc.paragraphs) > before_count:
                    ended_table = False
        elif kind == "borderless_table":
            if ended_table:
                _add_table_separator_paragraph(doc)
            _ocr_borderless_table_to_docx(
                doc=doc,
                band_bgr=band_bgr,
                row_bounds=zone["rows"],
                col_bounds=zone["cols"],
                has_h_rules=bool(zone["has_h_rules"]),
                page_content_width_in=page_content_w_in,
                tesseract_exe=tesseract_exe,
                tessdata_dir=tessdata_dir,
                dpi=dpi,
            )
            ended_table = True

    return page_margins, page_body_h, ended_table


def append_ocr_page_to_doc(
    doc: Document,
    pdf_page: pymupdf.Page,
    tesseract_exe: str,
    tessdata_dir: Optional[str],
    dpi: int = 300,
    is_first_page: bool = True,
    preserve_images: bool = True,
) -> None:
    """Render one scanned PDF page, preprocess, detect graphics/tables/columns/prose, and append to Word doc."""
    zoom = dpi / 72.0
    max_edge = max(pdf_page.rect.width * zoom, pdf_page.rect.height * zoom)
    if max_edge > 4200.0:
        scale_down = 4200.0 / max_edge
        zoom *= scale_down
        effective_dpi = int(round(dpi * scale_down))
    else:
        effective_dpi = dpi

    pix = pdf_page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
    img_rgb = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
    image_bgr = cv2.cvtColor(img_rgb, cv2.COLOR_RGB2BGR)

    # Preprocess FIRST (OSD 90/180/270 + fine deskew + illumination leveling)
    image_bgr = _preprocess_page_image(image_bgr, tesseract_exe, tessdata_dir)
    img_h, img_w = image_bgr.shape[:2]

    target_w_pt = img_w * 72.0 / float(max(72, effective_dpi))
    target_h_pt = img_h * 72.0 / float(max(72, effective_dpi))
    is_landscape = target_w_pt > target_h_pt

    if is_first_page:
        sec = doc.sections[0]
        sec.orientation = WD_ORIENT.LANDSCAPE if is_landscape else WD_ORIENT.PORTRAIT
        sec.page_width = Pt(target_w_pt)
        sec.page_height = Pt(target_h_pt)
        sec.top_margin = Inches(0.85)
        sec.bottom_margin = Inches(0.85)
        sec.left_margin = Inches(0.9)
        sec.right_margin = Inches(0.9)
    else:
        prev_sec = doc.sections[-1]
        prev_w_pt = prev_sec.page_width.pt if prev_sec.page_width else target_w_pt
        prev_h_pt = prev_sec.page_height.pt if prev_sec.page_height else target_h_pt
        if abs(prev_w_pt - target_w_pt) > 10.0 or abs(prev_h_pt - target_h_pt) > 10.0:
            sec = doc.add_section()
            sec.orientation = WD_ORIENT.LANDSCAPE if is_landscape else WD_ORIENT.PORTRAIT
            sec.page_width = Pt(target_w_pt)
            sec.page_height = Pt(target_h_pt)
            sec.top_margin = Inches(0.85)
            sec.bottom_margin = Inches(0.85)
            sec.left_margin = Inches(0.9)
            sec.right_margin = Inches(0.9)
        else:
            doc.add_page_break()
            sec = prev_sec

    page_content_w_in = max(
        2.0,
        (target_w_pt / 72.0) - (sec.left_margin.inches + sec.right_margin.inches),
    )

    # 1. Detect bordered tables
    tables = _detect_bordered_tables(image_bgr)

    # 2. Detect seals, logos, charts, photos & produce OCR-cleaned copy
    graphics: List[DetectedGraphic] = []
    ocr_bgr = image_bgr
    if preserve_images:
        graphics, ocr_bgr = _detect_graphic_regions(image_bgr, tables, effective_dpi)
    else:
        # Still clean red seals for better OCR even if user disabled image embedding
        _, ocr_bgr = _detect_graphic_regions(image_bgr, tables, effective_dpi)

    # 3. Separate standalone graphics (charts/photos/standalone seals) vs text-overlapping seals
    #    Standalone graphics take their own vertical block; overlapping seals are emitted right after
    #    the prose band that contains them so stamped-over text is NEVER clipped!
    standalone_blocks: List[Tuple[int, str, object]] = []
    for tbl in tables:
        standalone_blocks.append((tbl.bbox[1], "table", tbl))
    overlapping_seals: List[DetectedGraphic] = []
    for gfx in graphics:
        if gfx.kind == "seal" and gfx.overlaps_text:
            overlapping_seals.append(gfx)
        else:
            # Check if prose ink sits beside this graphic in the same horizontal band
            gx0, gy0, gx1, gy1 = gfx.bbox
            side_gray = cv2.cvtColor(ocr_bgr[gy0:gy1, :], cv2.COLOR_BGR2GRAY)
            side_ink_px = int(np.count_nonzero(side_gray < 200))
            if side_ink_px >= 250:
                # Graphic sits alongside text (e.g. seal beside signature line) -> keep text intact and emit image after band
                overlapping_seals.append(gfx)
            else:
                standalone_blocks.append((gy0, "graphic", gfx))

    standalone_blocks.sort(key=lambda item: item[0])

    cursor_y = 0
    page_margins: Optional[Tuple[float, float]] = None
    page_body_h: Optional[float] = None
    if tables:
        page_margins = (
            float(min(t.bbox[0] for t in tables)),
            float(max(t.bbox[2] for t in tables)),
        )
    ended_table = False
    emitted_seals: set[int] = set()

    def _emit_seals_in_range(y_from: int, y_to: int) -> None:
        nonlocal ended_table
        for idx_s, sg in enumerate(overlapping_seals):
            if idx_s in emitted_seals:
                continue
            mid_y = (sg.bbox[1] + sg.bbox[3]) // 2
            if y_from <= mid_y <= y_to:
                _embed_graphic_to_docx(doc, image_bgr, sg, img_w, page_content_w_in, effective_dpi)
                emitted_seals.add(idx_s)
                ended_table = False

    for _y0_sort, bkind, payload in standalone_blocks:
        if bkind == "table":
            tbl = payload  # type: ignore[assignment]
            _tx0, ty0, _tx1, ty1 = tbl.bbox
            if ty0 - cursor_y >= 20:
                prose_band = ocr_bgr[cursor_y:ty0, :]
                page_margins, page_body_h, ended_table = _process_band_with_layout(
                    doc,
                    prose_band,
                    img_w,
                    page_content_w_in,
                    effective_dpi,
                    tesseract_exe,
                    tessdata_dir,
                    page_margins=page_margins,
                    page_body_h=page_body_h,
                    after_table=ended_table,
                )
                _emit_seals_in_range(cursor_y, ty0)
            if ended_table:
                _add_table_separator_paragraph(doc)
            _ocr_table_to_docx(
                doc, image_bgr, tbl, page_content_w_in, tesseract_exe, tessdata_dir, effective_dpi
            )
            cursor_y = max(cursor_y, min(img_h, ty1 + 4))
            ended_table = True
        elif bkind == "graphic":
            gfx = payload  # type: ignore[assignment]
            _gx0, gy0, _gx1, gy1 = gfx.bbox
            if gy0 - cursor_y >= 20:
                prose_band = ocr_bgr[cursor_y:gy0, :]
                page_margins, page_body_h, ended_table = _process_band_with_layout(
                    doc,
                    prose_band,
                    img_w,
                    page_content_w_in,
                    effective_dpi,
                    tesseract_exe,
                    tessdata_dir,
                    page_margins=page_margins,
                    page_body_h=page_body_h,
                    after_table=ended_table,
                )
                _emit_seals_in_range(cursor_y, gy0)
            _embed_graphic_to_docx(doc, image_bgr, gfx, img_w, page_content_w_in, effective_dpi)
            cursor_y = max(cursor_y, min(img_h, gy1 + 4))
            ended_table = False

    if img_h - cursor_y >= 20:
        tail_band = ocr_bgr[cursor_y:img_h, :]
        page_margins, page_body_h, ended_table = _process_band_with_layout(
            doc,
            tail_band,
            img_w,
            page_content_w_in,
            effective_dpi,
            tesseract_exe,
            tessdata_dir,
            page_margins=page_margins,
            page_body_h=page_body_h,
            after_table=ended_table,
        )
        _emit_seals_in_range(cursor_y, img_h)

    # Flush any remaining overlapping seals that fell outside band ranges
    for idx_s, sg in enumerate(overlapping_seals):
        if idx_s not in emitted_seals:
            _embed_graphic_to_docx(doc, image_bgr, sg, img_w, page_content_w_in, effective_dpi)


def convert_ocr_pages_to_docx(
    pdf_path: str,
    docx_path: str,
    pages: List[int],
    tesseract_exe: str,
    tessdata_dir: Optional[str],
    dpi: int = 300,
    preserve_images: bool = True,
    progress_cb=None,
) -> None:
    """Convert a list of scanned PDF pages into a clean layout-preserving .docx file."""
    pdf = pymupdf.open(pdf_path)
    doc = Document()
    try:
        total = len(pages)
        for i, page_idx in enumerate(pages):
            if progress_cb:
                progress_cb(i + 1, total, f"正在对第 {page_idx + 1} 页执行 Tesseract 中文 OCR 识别...")
            append_ocr_page_to_doc(
                doc=doc,
                pdf_page=pdf[page_idx],
                tesseract_exe=tesseract_exe,
                tessdata_dir=tessdata_dir,
                dpi=dpi,
                is_first_page=(i == 0),
                preserve_images=preserve_images,
            )
        doc.save(docx_path)
    finally:
        pdf.close()
