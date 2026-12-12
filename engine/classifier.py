"""Per-page PDF classifier: distinguishes text pages, searchable/pure scans, and corrupt text layers."""

from __future__ import annotations

from dataclasses import dataclass
from typing import List, Tuple

import pymupdf

from text_cleaner import analyze_text_quality


@dataclass
class PageClassification:
    page_index: int
    route: str  # 'text' or 'ocr'
    reason: str
    meaningful_chars: int
    garbled_ratio: float
    image_coverage: float
    hidden_chars: int = 0


def _compute_image_coverage(page: pymupdf.Page) -> float:
    page_area = float(page.rect.width * page.rect.height)
    if page_area <= 0:
        return 0.0
    covered = 0.0
    try:
        info_list = page.get_image_info(xrefs=False)
        for info in info_list:
            bbox = info.get("bbox")
            if not bbox or len(bbox) != 4:
                continue
            r = pymupdf.Rect(bbox) & page.rect
            if not r.is_empty:
                covered += float(r.width * r.height)
    except Exception:
        return 0.0
    return min(1.0, covered / page_area)


def _extract_visible_and_hidden_text(page: pymupdf.Page) -> Tuple[str, int]:
    """Return (visible_text, hidden_nonspace_char_count) using PyMuPDF get_texttrace().

    Searchable scanned PDFs store OCR text with PDF text rendering mode 3 (invisible, span['type'] == 3),
    which pdf2docx strips out ("Words count: 0"), yielding zero paragraphs if misrouted to 'text'.
    """
    raw_text = page.get_text("text") or ""
    try:
        traces = page.get_texttrace()
    except Exception:
        return raw_text, 0

    if not traces:
        return raw_text, 0

    visible_chars: List[str] = []
    hidden_count = 0
    for span in traces:
        span_type = int(span.get("type", 0))
        opacity = float(span.get("opacity", 1.0))
        is_hidden = (span_type == 3) or (opacity <= 0.01)
        chars = span.get("chars") or ()
        if is_hidden:
            for item in chars:
                cp = item[0]
                if cp > 0:
                    ch = chr(cp)
                    if not ch.isspace():
                        hidden_count += 1
        else:
            for item in chars:
                cp = item[0]
                if cp > 0:
                    visible_chars.append(chr(cp))

    if hidden_count == 0:
        # No invisible text layer at all: preserve standard extracted text
        return raw_text, 0
    return "".join(visible_chars), hidden_count


def classify_pdf_pages(doc: pymupdf.Document, mode: str = "auto") -> List[PageClassification]:
    """Classify each page into 'text' or 'ocr' route."""
    results: List[PageClassification] = []
    for idx in range(len(doc)):
        page = doc[idx]
        visible_text, hidden_chars = _extract_visible_and_hidden_text(page)
        q = analyze_text_quality(visible_text)
        total_chars = int(q["total"])
        meaningful = int(q["meaningful"])
        garbled_ratio = float(q["garbled_ratio"])
        img_cov = _compute_image_coverage(page)

        if mode == "ocr":
            route = "ocr"
            reason = "用户指定强制 OCR 模式"
        elif mode == "text":
            if meaningful == 0 and img_cov >= 0.20:
                route = "ocr"
                if hidden_chars > 0:
                    reason = f"可搜索扫描件（仅含隐藏文字层={hidden_chars}字，可见文字=0），自动切换 OCR"
                else:
                    reason = "页面无可见文字，自动切换 OCR"
            elif meaningful < 8 and img_cov >= 0.70:
                route = "ocr"
                reason = "整页扫描图像几乎无可见文字，自动切换 OCR"
            else:
                route = "text"
                reason = "文字型页面（用户指定高保真模式）"
        else:
            # Smart auto mode:
            # 1. Searchable scan (invisible OCR text layer over scan image) -> OCR
            if meaningful < 8 and hidden_chars >= 10 and img_cov >= 0.25:
                route = "ocr"
                reason = (
                    f"可搜索扫描件（隐藏文字层={hidden_chars}字，可见文字={meaningful}，"
                    f"图像覆盖率={img_cov:.0%}），走 OCR 重建可编辑文本"
                )
            # 2. Pure image scan (zero visible text with meaningful image area) -> OCR
            elif meaningful == 0 and img_cov >= 0.15:
                route = "ocr"
                reason = f"纯扫描图片页（可见文字=0，图像覆盖率={img_cov:.0%}）"
            # 3. Corrupt / mojibake font encoding -> OCR
            elif total_chars >= 10 and garbled_ratio > 0.08:
                route = "ocr"
                reason = f"检测到文字层编码损坏（乱码率={garbled_ratio:.1%}），自动走 OCR 重建"
            # 4. Full-page scan with tiny visible watermark / page number -> OCR
            #    NOTE: Born-digital cover/diagram pages with visible title text (>= 4 chars) and
            #    moderate image coverage (20%..69%) stay on 'text' route so native text + image are kept!
            elif meaningful < 15 and img_cov >= 0.70:
                route = "ocr"
                reason = f"整页扫描图像含极少可见文字（可见文字={meaningful}，图像覆盖率={img_cov:.0%}）"
            elif meaningful < 30 and img_cov >= 0.80:
                route = "ocr"
                reason = f"整页扫描图像含少量残留文字（可见文字={meaningful}，图像覆盖率={img_cov:.0%}）"
            else:
                route = "text"
                reason = f"标准文字型页面（可见文字={meaningful}，图像覆盖率={img_cov:.0%}）"

        results.append(
            PageClassification(
                page_index=idx,
                route=route,
                reason=reason,
                meaningful_chars=meaningful,
                garbled_ratio=garbled_ratio,
                image_coverage=img_cov,
                hidden_chars=hidden_chars,
            )
        )
    return results
