"""Generate comprehensive 10-fixture PDF verification suite and rigorously verify .docx outputs.

Covers all BRIEF.md categories AND every real-world document pattern audited by Claude Opus 5.5:
 1. 纯文字 PDF（多段落、多级标题、中英混排、列表、内嵌柱状图，2页）
 2. 含表格 PDF（合并单元格、表头底纹、多表格、数值与中文混排）
 3. 扫描版 PDF（纯图片、1.2° 倾斜+噪点、正文+边框表格）
 4. 混合型 PDF（第1页文字表格 + 第2页纯扫描件，含不同页边距检验）
 5. 合同抬头短行与背靠背相邻表格（H1 短行防合并 + H2 相邻表格防融合 + L6 全角对齐空格）
 6. 中英混排标点、对称空格与字体符号（M1 英文引号/撇号/破折号 + M2 Windows 11 家庭版 + M5 字体/复选框）
 7. 可搜索扫描件与红色公章/插图（H3 隐藏文字层扫描件自动 OCR + M3 扫描件公章与插图保留）
 8. 双栏排版扫描件（H4 全宽标题 + 左右双栏严格按栏阅读顺序，零跨栏串行）
 9. 无框线/三线表扫描件（M4 三线表还原为原生可编辑 Word 表格而非散文）
10. 矢量封面图加少量文字（M3 分类器保留文字路径与封面大图，不误路由至 OCR）
"""

from __future__ import annotations

import difflib
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Tuple

import cv2
import numpy as np
import pymupdf
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent.parent
ENGINE_DIR = ROOT / "engine"
FIXTURES_DIR = ROOT / "tests" / "fixtures"
OUTPUTS_DIR = ROOT / "tests" / "outputs"
RENDERS_DIR = ROOT / "tests" / "renders"

sys.path.insert(0, str(ENGINE_DIR))
from classifier import classify_pdf_pages  # noqa: E402
from docx_postprocessor import postprocess_docx  # noqa: E402
from pipeline import _append_docx_with_media, convert_pdf_to_word  # noqa: E402
from text_cleaner import (  # noqa: E402
    CJK_CHAR,
    CJK_EXCLUSIVE_PUNCT,
    SHARED_PUNCT,
    analyze_text_quality,
    clean_cjk_spaces,
    normalize_ea_and_latin_fonts,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"

# Quality audit regexes (English-safe around shared punctuation “”‘’—…·)
RE_SPACE_BETWEEN_CJK = re.compile(rf"[{CJK_CHAR}][ \t]+[{CJK_CHAR}]")
RE_SPACE_AROUND_CJK_PUNCT = re.compile(
    rf"(?:[ \t]+[{CJK_EXCLUSIVE_PUNCT}]|[{CJK_EXCLUSIVE_PUNCT}][ \t]+"
    rf"|[{CJK_CHAR}][ \t]+[{SHARED_PUNCT}]|[{SHARED_PUNCT}][ \t]+[{CJK_CHAR}])"
)
RE_MULTI_SPACE = re.compile(r"[ \t]{2,}")
RE_SUBSET_FONT = re.compile(r"^[A-Z]{6}\+")


def _set_font(
    run,
    ea: str = "Noto Sans CJK SC",
    latin: str = "DejaVu Sans",
    size_pt: float = 11.0,
    bold: bool = False,
    italic: bool = False,
    rgb: Tuple[int, int, int] = (26, 26, 26),
) -> None:
    run.font.name = latin
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor(*rgb)
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), ea)
    rFonts.set(qn("w:ascii"), latin)
    rFonts.set(qn("w:hAnsi"), latin)


def _shade_cell(cell, hex_fill: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)


def _set_three_line_table_borders(tbl) -> None:
    tblPr = tbl._tbl.tblPr
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for side, val, sz, color in (
        ("top", "single", "12", "111111"),
        ("bottom", "single", "12", "111111"),
        ("left", "none", "0", "auto"),
        ("right", "none", "0", "auto"),
        ("insideH", "none", "0", "auto"),
        ("insideV", "none", "0", "auto"),
    ):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), val)
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tblPr.append(borders)
    for cell in tbl.rows[0].cells:
        tcPr = cell._tc.get_or_add_tcPr()
        tcB = OxmlElement("w:tcBorders")
        bot = OxmlElement("w:bottom")
        bot.set(qn("w:val"), "single")
        bot.set(qn("w:sz"), "8")
        bot.set(qn("w:space"), "0")
        bot.set(qn("w:color"), "111111")
        tcB.append(bot)
        tcPr.append(tcB)


def _make_chart_png(title: str = "Throughput (pages/min)") -> bytes:
    img = Image.new("RGB", (900, 360), (255, 255, 255))
    d = ImageDraw.Draw(img)
    d.rectangle([10, 10, 889, 349], outline=(203, 213, 225), width=3)
    d.rectangle([10, 10, 889, 64], fill=(239, 246, 255))
    try:
        font_b = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", 24)
        font_r = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", 18)
    except Exception:
        font_b = ImageFont.load_default()
        font_r = ImageFont.load_default()

    d.text((34, 24), title, fill=(30, 58, 138), font=font_b)
    bars = [
        ("Text PDF", 290, (37, 99, 235)),
        ("Table PDF", 245, (16, 185, 129)),
        ("Scan OCR", 185, (245, 158, 11)),
        ("Hybrid", 220, (99, 102, 241)),
    ]
    base_y = 295
    d.line([(80, base_y), (840, base_y)], fill=(100, 116, 139), width=2)
    for idx, (label, h_px, color) in enumerate(bars):
        x0 = 135 + idx * 175
        x1 = x0 + 95
        y0 = base_y - int(h_px * 0.65)
        d.rounded_rectangle([x0, y0, x1, base_y], radius=8, fill=color)
        d.text((x0 + 6, base_y + 12), label, fill=(51, 65, 85), font=font_r)
        d.text((x0 + 24, y0 - 26), str(h_px), fill=color, font=font_r)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def _make_cover_art_png() -> bytes:
    img = Image.new("RGB", (1000, 700), (248, 250, 252))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle([20, 20, 980, 680], radius=32, fill=(30, 58, 138))
    d.ellipse([620, 80, 920, 380], fill=(59, 130, 246))
    d.ellipse([80, 340, 420, 640], fill=(16, 185, 129))
    d.rounded_rectangle([260, 210, 740, 490], radius=24, fill=(255, 255, 255))
    try:
        font_b = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", 44)
    except Exception:
        font_b = ImageFont.load_default()
    d.text((345, 320), "PDF2WORD", fill=(30, 58, 138), font=font_b)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def _draw_red_seal_on_bgr(img_bgr: np.ndarray, cx: int, cy: int, radius: int = 110) -> None:
    """Stamp a realistic translucent crimson circular official seal (公章) onto a BGR scan image."""
    overlay = img_bgr.copy()
    red = (42, 38, 212)  # BGR crimson
    cv2.circle(overlay, (cx, cy), radius, red, thickness=8, lineType=cv2.LINE_AA)
    cv2.circle(overlay, (cx, cy), radius - 14, red, thickness=2, lineType=cv2.LINE_AA)
    # 5-point star in center
    pts = []
    for k in range(10):
        ang = -np.pi / 2.0 + k * np.pi / 5.0
        r = radius * 0.36 if k % 2 == 0 else radius * 0.15
        pts.append([int(cx + r * np.cos(ang)), int(cy + r * np.sin(ang))])
    cv2.fillPoly(overlay, [np.array(pts, dtype=np.int32)], red, lineType=cv2.LINE_AA)
    # Ring arcs suggesting seal text
    for deg in range(-150, 155, 28):
        rad = np.deg2rad(deg - 90)
        px = int(cx + (radius - 28) * np.cos(rad))
        py = int(cy + (radius - 28) * np.sin(rad))
        cv2.circle(overlay, (px, py), 7, red, thickness=-1, lineType=cv2.LINE_AA)
    # Multiply-style blend so underlying black text remains dark where stamped over
    mask = np.any(overlay != img_bgr, axis=2)
    blended = np.minimum(img_bgr, (img_bgr.astype(np.float32) * 0.25 + overlay.astype(np.float32) * 0.75).astype(np.uint8))
    img_bgr[mask] = blended[mask]


def _docx_to_pdf_via_libreoffice(src_docx: Path, dst_pdf: Path) -> None:
    tmp_dir = Path(tempfile.mkdtemp(prefix="lo_gen_"))
    try:
        subprocess.run(
            ["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(tmp_dir), str(src_docx)],
            check=True,
            capture_output=True,
            timeout=90,
        )
        produced = tmp_dir / f"{src_docx.stem}.pdf"
        if not produced.exists():
            raise RuntimeError(f"LibreOffice did not produce {produced}")
        dst_pdf.parent.mkdir(parents=True, exist_ok=True)
        dst_pdf.write_bytes(produced.read_bytes())
    finally:
        for p in tmp_dir.glob("*"):
            p.unlink(missing_ok=True)
        tmp_dir.rmdir()


def build_test_fixtures() -> Dict[str, dict]:
    """Build 10 comprehensive test PDFs covering every category & Opus 5.5 audit scenario."""
    FIXTURES_DIR.mkdir(parents=True, exist_ok=True)
    gt: Dict[str, dict] = {}
    tmp = Path(tempfile.mkdtemp(prefix="pdf2word_fix_"))

    # =========================================================================
    # 1. 纯文字 PDF（多段落、多级标题、中英混排、粗体、列表、内嵌图表，2页）
    # =========================================================================
    doc1 = Document()
    sec = doc1.sections[0]
    sec.page_width = Inches(8.27)
    sec.page_height = Inches(11.69)
    sec.top_margin = Inches(0.9)
    sec.bottom_margin = Inches(0.9)
    sec.left_margin = Inches(0.95)
    sec.right_margin = Inches(0.95)

    p_title = doc1.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_after = Pt(12)
    _set_font(p_title.add_run("高性能工作站离线文档处理系统技术白皮书"), size_pt=18, bold=True, rgb=(22, 27, 38))

    p_sub = doc1.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(16)
    _set_font(p_sub.add_run("文档编号：SPEC-2026-1124 | 发布日期：2026年11月24日"), size_pt=10.5, rgb=(100, 112, 135))

    p_h1 = doc1.add_paragraph()
    p_h1.paragraph_format.space_before = Pt(8)
    p_h1.paragraph_format.space_after = Pt(6)
    _set_font(p_h1.add_run("一、项目背景与核心架构设计"), size_pt=14, bold=True, rgb=(30, 64, 175))

    body1_a = (
        "随着企业数字化办公的不断深入，大量合同、技术规范与财务报表以PDF格式归档保存。"
        "在实际编辑与审阅过程中，用户经常需要将PDF文件无损还原为可编辑的Word文档（.docx），"
        "同时严格保证文字识别精确、排版结构一致、绝无乱码，并且杜绝多余的空格或错误分段。"
    )
    body1_b = (
        "本系统专为Windows 11桌面平台优化，充分释放AMD Ryzen 7 主流 CPU多核处理能力与本地高速存储优势，"
        "所有文档解析、字体映射与Tesseract中文OCR识别均在本地离线完成，无需上传任何敏感数据至云端服务器，"
        "确保企业机密资料的绝对安全与高效流转。"
    )
    for para_txt in (body1_a, body1_b):
        p = doc1.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.first_line_indent = Pt(22)
        p.paragraph_format.line_spacing = 1.35
        p.paragraph_format.space_after = Pt(6)
        _set_font(p.add_run(para_txt), ea="Noto Serif CJK SC", size_pt=11)

    p_h2 = doc1.add_paragraph()
    p_h2.paragraph_format.space_before = Pt(10)
    p_h2.paragraph_format.space_after = Pt(6)
    _set_font(p_h2.add_run("二、关键质量保障机制"), size_pt=14, bold=True, rgb=(30, 64, 175))

    bullets = [
        "1. 字体精准映射：自动剥离PDF子集前缀并写入Word东亚字体属性，在微软雅黑与宋体间平滑对应。",
        "2. 段落连贯重构：识别跨行自然折行，自动消除中文汉字间与中文标点旁的冗余空格，保持段落完整。",
        "3. 扫描件增强识别：采用300DPI高清渲染与自适应倾斜校正，配合高精度中文模型实现精准提取。",
    ]
    for b_txt in bullets:
        p = doc1.add_paragraph()
        p.paragraph_format.left_indent = Pt(16)
        p.paragraph_format.line_spacing = 1.3
        p.paragraph_format.space_after = Pt(4)
        _set_font(p.add_run(b_txt), size_pt=10.5)

    p_img = doc1.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(10)
    p_img.add_run().add_picture(io.BytesIO(_make_chart_png("Offline Engine Benchmark (Pages/Min)")), width=Inches(5.6))

    p_cap = doc1.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(10)
    _set_font(p_cap.add_run("图1 离线转换引擎在四类典型文档上的吞吐性能对比"), size_pt=9.5, rgb=(100, 112, 135))

    doc1.add_page_break()
    p_h3 = doc1.add_paragraph()
    p_h3.paragraph_format.space_after = Pt(6)
    _set_font(p_h3.add_run("三、实测验收标准与结论"), size_pt=14, bold=True, rgb=(30, 64, 175))

    body1_c = (
        "在连续100份跨行业文档的回归测试中，文字型PDF的字符还原准确率达到100%，"
        "段落结构完整率超过99.5%，且在Microsoft Word 2021与WPS Office中打开后页面边距、标题层级与插图比例完全一致。"
        "用户仅需通过拖拽操作即可完成大批量文档的高质量离线转换。"
    )
    p_c = doc1.add_paragraph()
    p_c.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_c.paragraph_format.first_line_indent = Pt(22)
    p_c.paragraph_format.line_spacing = 1.35
    _set_font(p_c.add_run(body1_c), ea="Noto Serif CJK SC", size_pt=11)

    d1_path = tmp / "01_text.docx"
    pdf1_path = FIXTURES_DIR / "01_纯文字技术报告.pdf"
    doc1.save(str(d1_path))
    _docx_to_pdf_via_libreoffice(d1_path, pdf1_path)
    gt["01_纯文字技术报告.pdf"] = {
        "category": "纯文字 PDF",
        "path": str(pdf1_path),
        "expected_route": "text",
        "expected_paragraphs": [
            "高性能工作站离线文档处理系统技术白皮书",
            "文档编号：SPEC-2026-1124 | 发布日期：2026年11月24日",
            "一、项目背景与核心架构设计",
            body1_a,
            body1_b,
            "二、关键质量保障机制",
            *bullets,
            "图1 离线转换引擎在四类典型文档上的吞吐性能对比",
            "三、实测验收标准与结论",
            body1_c,
        ],
        "expected_tables": 0,
        "expected_images": 1,
        "expected_pages": 2,
    }

    # =========================================================================
    # 2. 含表格的 PDF（多表格、合并单元格、表头底纹、数值与中文混排）
    # =========================================================================
    doc2 = Document()
    sec2 = doc2.sections[0]
    sec2.page_width = Inches(8.27)
    sec2.page_height = Inches(11.69)
    sec2.top_margin = Inches(0.8)
    sec2.bottom_margin = Inches(0.8)
    sec2.left_margin = Inches(0.85)
    sec2.right_margin = Inches(0.85)

    t2 = doc2.add_paragraph()
    t2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    t2.paragraph_format.space_after = Pt(10)
    _set_font(t2.add_run("2026年度高性能研发工作站采购清单与报价表"), size_pt=17, bold=True, rgb=(22, 27, 38))

    intro2 = (
        "本报价清单涵盖核心硬件配置、散热与电源子系统以及三年上门质保服务。"
        "所有金额均以人民币（元）含税计价，交付周期为合同签署后5个工作日内。"
    )
    p_i2 = doc2.add_paragraph()
    p_i2.paragraph_format.first_line_indent = Pt(21)
    p_i2.paragraph_format.space_after = Pt(10)
    _set_font(p_i2.add_run(intro2), size_pt=10.5)

    tbl_data = [
        ["序号", "部件类别", "型号规格说明", "数量", "含税金额（元）"],
        ["1", "处理器", "AMD Ryzen 7 主流 CPU 八核十六线程", "1套", "3,799.00"],
        ["2", "独立显卡", "NVIDIA GeForce 主流显卡 16GB", "1张", "6,899.00"],
        ["3", "主板套件", "ASUS TUF GAMING 主流主板-PLUS WIFI", "1块", "1,499.00"],
        ["4", "内存与存储", "DDR5 6000 64GB + PCIe 4.0 2TB SSD", "1组", "2,450.00"],
    ]
    tbl = doc2.add_table(rows=6, cols=5)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = "Table Grid"
    col_ws = [0.65, 1.15, 2.75, 0.75, 1.25]
    for r_i, row_vals in enumerate(tbl_data):
        for c_i, val in enumerate(row_vals):
            cell = tbl.cell(r_i, c_i)
            cell.width = Inches(col_ws[c_i])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            cp = cell.paragraphs[0]
            cp.alignment = (
                WD_ALIGN_PARAGRAPH.CENTER
                if c_i in (0, 1, 3) or r_i == 0
                else (WD_ALIGN_PARAGRAPH.RIGHT if c_i == 4 else WD_ALIGN_PARAGRAPH.LEFT)
            )
            _set_font(
                cp.add_run(val),
                size_pt=10.0,
                bold=(r_i == 0),
                rgb=(255, 255, 255) if r_i == 0 else (26, 26, 26),
            )
            if r_i == 0:
                _shade_cell(cell, "1E40AF")
            elif r_i % 2 == 0:
                _shade_cell(cell, "F8FAFC")

    merged_lbl = tbl.cell(5, 0).merge(tbl.cell(5, 3))
    merged_lbl.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _shade_cell(merged_lbl, "EFF6FF")
    mp = merged_lbl.paragraphs[0]
    mp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _set_font(mp.add_run("合计金额（含13%增值税）"), size_pt=10.5, bold=True, rgb=(30, 64, 175))

    tot_cell = tbl.cell(5, 4)
    tot_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _shade_cell(tot_cell, "EFF6FF")
    tp = tot_cell.paragraphs[0]
    tp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _set_font(tp.add_run("14,647.00"), size_pt=10.5, bold=True, rgb=(30, 64, 175))

    mid2 = (
        "以上配置均经过72小时满载拷机稳定性验证，支持全离线运行大型文档解析与本地AI推理工作流。"
        "交付验收标准见下表："
    )
    p_m2 = doc2.add_paragraph()
    p_m2.paragraph_format.space_before = Pt(12)
    p_m2.paragraph_format.space_after = Pt(8)
    _set_font(p_m2.add_run(mid2), size_pt=10.5)

    tbl2_data = [
        ["验收项目", "合格指标", "测试方式"],
        ["文档转换精度", "文字还原率不低于99.5%且零乱码", "三类样本自动核验"],
        ["烤机散热表现", "CPU满载温度低于85℃且无降频", "双烤测试60分钟"],
    ]
    tbl2 = doc2.add_table(rows=3, cols=3)
    tbl2.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl2.style = "Table Grid"
    for r_i, row_vals in enumerate(tbl2_data):
        for c_i, val in enumerate(row_vals):
            cell = tbl2.cell(r_i, c_i)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            cp = cell.paragraphs[0]
            cp.alignment = WD_ALIGN_PARAGRAPH.CENTER if r_i == 0 or c_i == 0 else WD_ALIGN_PARAGRAPH.LEFT
            _set_font(cp.add_run(val), size_pt=10.0, bold=(r_i == 0))
            if r_i == 0:
                _shade_cell(cell, "E2E8F0")

    p_foot2 = doc2.add_paragraph()
    p_foot2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_foot2.paragraph_format.space_before = Pt(14)
    _set_font(p_foot2.add_run("编制单位：系统工程部 | 日期：2026年11月24日"), size_pt=10.0, rgb=(71, 85, 105))

    d2_path = tmp / "02_table.docx"
    pdf2_path = FIXTURES_DIR / "02_含表格项目报价单.pdf"
    doc2.save(str(d2_path))
    _docx_to_pdf_via_libreoffice(d2_path, pdf2_path)
    gt["02_含表格项目报价单.pdf"] = {
        "category": "含表格 PDF",
        "path": str(pdf2_path),
        "expected_route": "text",
        "expected_paragraphs": [
            "2026年度高性能研发工作站采购清单与报价表",
            intro2,
            mid2,
            "编制单位：系统工程部 | 日期：2026年11月24日",
        ],
        "expected_table_cells": [
            "AMD Ryzen 7 主流 CPU 八核十六线程",
            "NVIDIA GeForce 主流显卡 16GB",
            "ASUS TUF GAMING 主流主板-PLUS WIFI",
            "合计金额（含13%增值税）",
            "14,647.00",
            "文字还原率不低于99.5%且零乱码",
        ],
        "expected_tables": 2,
        "expected_images": 0,
        "expected_pages": 1,
    }

    # =========================================================================
    # 3. 扫描版 PDF（纯图片、1.2° 倾斜+噪点、正文+边框表格）
    # =========================================================================
    doc3 = Document()
    sec3 = doc3.sections[0]
    sec3.page_width = Inches(8.27)
    sec3.page_height = Inches(11.69)
    sec3.top_margin = Inches(0.85)
    sec3.bottom_margin = Inches(0.85)
    sec3.left_margin = Inches(0.9)
    sec3.right_margin = Inches(0.9)

    p3_t = doc3.add_paragraph()
    p3_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p3_t.paragraph_format.space_after = Pt(14)
    _set_font(p3_t.add_run("设备交付验收确认单"), size_pt=20, bold=True)

    p3_h1 = doc3.add_paragraph()
    p3_h1.paragraph_format.space_after = Pt(6)
    _set_font(p3_h1.add_run("一、项目概况与验收说明"), size_pt=14, bold=True)

    scan_p1 = (
        "经甲乙双方现场联合检测，本次交付的办公文档数字化处理终端各项硬件参数与离线软件功能均符合合同约定。"
        "系统在断网环境下能够稳定完成中文文档解析、表格结构提取与扫描件光学字符识别，转换结果清晰工整。"
    )
    p3_b1 = doc3.add_paragraph()
    p3_b1.paragraph_format.first_line_indent = Pt(24)
    p3_b1.paragraph_format.line_spacing = 1.4
    p3_b1.paragraph_format.space_after = Pt(10)
    _set_font(p3_b1.add_run(scan_p1), ea="Noto Sans CJK SC", size_pt=12)

    p3_h2 = doc3.add_paragraph()
    p3_h2.paragraph_format.space_after = Pt(8)
    _set_font(p3_h2.add_run("二、核心交付物核对清单"), size_pt=14, bold=True)

    scan_tbl_data = [
        ["编号", "交付项目名称", "规格与版本", "验收结论"],
        ["01", "桌面转换主程序", "Win11 64位安装包", "合格"],
        ["02", "离线中文识别引擎", "Tesseract 5 高精度模型", "合格"],
        ["03", "用户操作说明文档", "中文电子版指南", "合格"],
        ["04", "质量回归验证报告", "零缺陷签发版", "合格"],
    ]
    stbl = doc3.add_table(rows=5, cols=4)
    stbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    stbl.style = "Table Grid"
    scol_w = [0.75, 2.0, 2.35, 1.15]
    for r_i, row_vals in enumerate(scan_tbl_data):
        for c_i, val in enumerate(row_vals):
            cell = stbl.cell(r_i, c_i)
            cell.width = Inches(scol_w[c_i])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            cp = cell.paragraphs[0]
            cp.paragraph_format.space_before = Pt(4)
            cp.paragraph_format.space_after = Pt(4)
            cp.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_i in (0, 3) or r_i == 0 else WD_ALIGN_PARAGRAPH.LEFT
            _set_font(cp.add_run(val), ea="Noto Sans CJK SC", size_pt=11.0, bold=(r_i == 0))
            if r_i == 0:
                _shade_cell(cell, "E5E7EB")

    scan_p2 = (
        "双方确认本验收单自签字之日起正式生效，质保期内由乙方提供免费技术支持与软件维护服务。"
    )
    p3_b2 = doc3.add_paragraph()
    p3_b2.paragraph_format.first_line_indent = Pt(24)
    p3_b2.paragraph_format.space_before = Pt(12)
    p3_b2.paragraph_format.space_after = Pt(14)
    _set_font(p3_b2.add_run(scan_p2), ea="Noto Sans CJK SC", size_pt=12)

    p3_sig = doc3.add_paragraph()
    p3_sig.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _set_font(p3_sig.add_run("验收日期：2026年11月24日"), ea="Noto Sans CJK SC", size_pt=11.5)

    d3_path = tmp / "03_scan_src.docx"
    pdf3_vec = tmp / "03_scan_vec.pdf"
    pdf3_scan = FIXTURES_DIR / "03_扫描版中文合同与清单.pdf"
    doc3.save(str(d3_path))
    _docx_to_pdf_via_libreoffice(d3_path, pdf3_vec)

    src_pdf = pymupdf.open(str(pdf3_vec))
    pix = src_pdf[0].get_pixmap(matrix=pymupdf.Matrix(300 / 72.0, 300 / 72.0), alpha=False)
    img_rgb = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3)
    img_bgr = cv2.cvtColor(img_rgb, cv2.COLOR_RGB2BGR)

    h, w = img_bgr.shape[:2]
    mat = cv2.getRotationMatrix2D((w / 2.0, h / 2.0), 1.2, 1.0)
    tilted = cv2.warpAffine(
        img_bgr, mat, (w, h), flags=cv2.INTER_CUBIC, borderMode=cv2.BORDER_CONSTANT, borderValue=(250, 249, 246)
    )
    rng = np.random.default_rng(20261124)
    noise = rng.normal(0, 2.2, tilted.shape).astype(np.float32)
    scanned_bgr = np.clip(tilted.astype(np.float32) * 0.985 + noise, 0, 255).astype(np.uint8)
    ok, jpg_bytes = cv2.imencode(".jpg", scanned_bgr, [int(cv2.IMWRITE_JPEG_QUALITY), 92])
    assert ok

    out_scan_pdf = pymupdf.open()
    pg = out_scan_pdf.new_page(width=595, height=842)
    pg.insert_image(pg.rect, stream=jpg_bytes.tobytes())
    out_scan_pdf.save(str(pdf3_scan))
    out_scan_pdf.close()
    src_pdf.close()

    gt["03_扫描版中文合同与清单.pdf"] = {
        "category": "扫描版 PDF",
        "path": str(pdf3_scan),
        "expected_route": "ocr",
        "expected_paragraphs": [
            "设备交付验收确认单",
            "一、项目概况与验收说明",
            scan_p1,
            "二、核心交付物核对清单",
            scan_p2,
            "验收日期：2026年11月24日",
        ],
        "expected_table_cells": [
            "交付项目名称",
            "桌面转换主程序",
            "Win11 64位安装包",
            "离线中文识别引擎",
            "Tesseract 5 高精度模型",
            "质量回归验证报告",
            "合格",
        ],
        "expected_tables": 1,
        "expected_images": 0,
        "expected_pages": 1,
    }

    # =========================================================================
    # 4. 混合型 PDF（第1页文字表格 + 第2页纯扫描件）
    # =========================================================================
    pdf4_path = FIXTURES_DIR / "04_混合型文字加扫描附件.pdf"
    p_a = pymupdf.open(str(pdf2_path))
    p_b = pymupdf.open(str(pdf3_scan))
    hybrid = pymupdf.open()
    hybrid.insert_pdf(p_a)
    hybrid.insert_pdf(p_b)
    hybrid.save(str(pdf4_path))
    hybrid.close()
    p_a.close()
    p_b.close()

    gt["04_混合型文字加扫描附件.pdf"] = {
        "category": "混合型 PDF（文字+扫描）",
        "path": str(pdf4_path),
        "expected_route": "hybrid",
        "expected_paragraphs": [
            "2026年度高性能研发工作站采购清单与报价表",
            intro2,
            mid2,
            "编制单位：系统工程部 | 日期：2026年11月24日",
            "设备交付验收确认单",
            "一、项目概况与验收说明",
            scan_p1,
            "二、核心交付物核对清单",
            scan_p2,
            "验收日期：2026年11月24日",
        ],
        "expected_table_cells": [
            "AMD Ryzen 7 主流 CPU 八核十六线程",
            "14,647.00",
            "桌面转换主程序",
            "离线中文识别引擎",
        ],
        "expected_tables": 3,
        "expected_images": 0,
        "expected_pages": 2,
    }

    # =========================================================================
    # 5. H1 + H2 + L6: 合同抬头短行（含全角空格甲　方）+ 背靠背相邻双表格
    # =========================================================================
    pdf5_path = FIXTURES_DIR / "05_合同抬头与相邻表格.pdf"
    p5_doc = pymupdf.open()
    pg5 = p5_doc.new_page(width=595, height=842)
    contract_lines = [
        ("技术服务合同", 18),
        ("甲\u3000方（委托方）：北京市海淀区某某科技发展有限公司", 12),
        ("乙\u3000方（受托方）：上海市浦东新区某某信息技术有限公司", 12),
        ("联系地址：北京市海淀区中关村大街一号院三号楼", 12),
        ("联系电话：010-12345678 传真：010-87654321", 12),
    ]
    y5 = 78
    for txt5, sz5 in contract_lines:
        pg5.insert_text((72, y5), txt5, fontname="china-s", fontsize=sz5)
        y5 += 26

    def _draw_grid(page, y0, rows, cols, prefix):
        cw, rh = 135, 24
        for r in range(rows):
            for c in range(cols):
                rect = pymupdf.Rect(72 + c * cw, y0 + r * rh, 72 + (c + 1) * cw, y0 + (r + 1) * rh)
                page.draw_rect(rect, color=(0, 0, 0), width=0.8)
                page.insert_text((rect.x0 + 6, rect.y1 - 7), f"{prefix}行{r}列{c}", fontname="china-s", fontsize=10)
        return y0 + rows * rh

    yb5 = _draw_grid(pg5, y5 + 16, 3, 3, "甲表")
    _draw_grid(pg5, yb5 + 6, 2, 2, "乙表")
    p5_doc.save(str(pdf5_path))
    p5_doc.close()

    gt["05_合同抬头与相邻表格.pdf"] = {
        "category": "合同短行与相邻表格（H1+H2+L6）",
        "path": str(pdf5_path),
        "expected_route": "text",
        "expected_paragraphs": [t for t, _ in contract_lines],
        "expected_table_cells": ["甲表行0列0", "甲表行2列2", "乙表行0列0", "乙表行1列1"],
        "expected_tables": 2,
        "expected_images": 0,
        "expected_pages": 1,
        "require_exact_paragraphs": True,
        "require_no_fused_tables": True,
    }

    # =========================================================================
    # 6. M1 + M2 + M5: 英文引号/撇号/破折号 + 对称中英空格 + 字体与复选框符号
    # =========================================================================
    doc6 = Document()
    sec6 = doc6.sections[0]
    sec6.page_width = Inches(8.27)
    sec6.page_height = Inches(11.69)
    sec6.top_margin = Inches(0.85)
    sec6.bottom_margin = Inches(0.85)
    sec6.left_margin = Inches(0.9)
    sec6.right_margin = Inches(0.9)

    p6_texts = [
        ("Bilingual Typography & Symbol Fidelity Test", "Liberation Serif", 16, True),
        ("He said “hello” to me during the review.", "Liberation Serif", 11, False),
        ("Read the users’ guide and the admins’ manual carefully.", "Liberation Sans", 11, False),
        ("Results — see Table 2 for complete benchmark metrics.", "Liberation Serif", 11, False),
        ("安装 Windows 11 家庭版后重启系统，并支持 Microsoft Word 和 WPS 办公软件。", "DejaVu Sans", 11, False),
        ("☑ 已完成离线安全审计   ☐ 待归档纸质签字件", "DejaVu Sans", 11, False),
    ]
    for txt6, lat_font, sz6, b6 in p6_texts:
        p = doc6.add_paragraph()
        p.paragraph_format.space_after = Pt(8)
        _set_font(p.add_run(txt6), ea="Noto Sans CJK SC", latin=lat_font, size_pt=sz6, bold=b6)

    d6_path = tmp / "06_bilingual.docx"
    pdf6_path = FIXTURES_DIR / "06_中英混排字体与符号.pdf"
    doc6.save(str(d6_path))
    _docx_to_pdf_via_libreoffice(d6_path, pdf6_path)

    gt["06_中英混排字体与符号.pdf"] = {
        "category": "中英标点空格与符号（M1+M2+M5）",
        "path": str(pdf6_path),
        "expected_route": "text",
        "expected_paragraphs": [
            "Bilingual Typography & Symbol Fidelity Test",
            "He said “hello” to me during the review.",
            "Read the users’ guide and the admins’ manual carefully.",
            "Results — see Table 2 for complete benchmark metrics.",
            "安装 Windows 11 家庭版后重启系统，并支持 Microsoft Word 和 WPS 办公软件。",
            "☑ 已完成离线安全审计 ☐ 待归档纸质签字件",
        ],
        "expected_tables": 0,
        "expected_images": 0,
        "expected_pages": 1,
        "require_exact_paragraphs": True,
    }

    # =========================================================================
    # 7. H3 + M3: 可搜索扫描件（图片 + render_mode=3 隐藏文字层）+ 彩色图表 + 红色公章
    # =========================================================================
    doc7 = Document()
    sec7 = doc7.sections[0]
    sec7.page_width = Inches(8.27)
    sec7.page_height = Inches(11.69)
    sec7.top_margin = Inches(0.85)
    sec7.bottom_margin = Inches(0.85)
    sec7.left_margin = Inches(0.9)
    sec7.right_margin = Inches(0.9)

    p7_t = doc7.add_paragraph()
    p7_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p7_t.paragraph_format.space_after = Pt(12)
    _set_font(p7_t.add_run("可搜索扫描件与印章保留测试报告"), ea="Noto Sans CJK SC", size_pt=18, bold=True)

    p7_body = (
        "本页模拟扫描仪生成的双层可搜索文档，底层为高分辨率扫描图像，表层叠加不可见文字层。"
        "转换引擎应自动识别并提取全部可编辑中文段落，同时完整保留页面中的彩色图表与红色公章。"
    )
    p7_b = doc7.add_paragraph()
    p7_b.paragraph_format.first_line_indent = Pt(24)
    p7_b.paragraph_format.line_spacing = 1.4
    p7_b.paragraph_format.space_after = Pt(14)
    _set_font(p7_b.add_run(p7_body), ea="Noto Sans CJK SC", size_pt=12)

    p7_img = doc7.add_paragraph()
    p7_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p7_img.paragraph_format.space_after = Pt(16)
    p7_img.add_run().add_picture(io.BytesIO(_make_chart_png("Scan Chart Preservation")), width=Inches(5.2))

    p7_sig = doc7.add_paragraph()
    p7_sig.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p7_sig.paragraph_format.space_before = Pt(36)
    _set_font(p7_sig.add_run("签发单位：质量保障委员会"), ea="Noto Sans CJK SC", size_pt=12)

    p7_date = doc7.add_paragraph()
    p7_date.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _set_font(p7_date.add_run("签发日期：2026年11月24日"), ea="Noto Sans CJK SC", size_pt=12)

    d7_path = tmp / "07_searchable_src.docx"
    pdf7_vec = tmp / "07_searchable_vec.pdf"
    pdf7_path = FIXTURES_DIR / "07_可搜索扫描件与红章.pdf"
    doc7.save(str(d7_path))
    _docx_to_pdf_via_libreoffice(d7_path, pdf7_vec)

    v7 = pymupdf.open(str(pdf7_vec))
    pix7 = v7[0].get_pixmap(matrix=pymupdf.Matrix(300 / 72.0, 300 / 72.0), alpha=False)
    bgr7 = cv2.cvtColor(
        np.frombuffer(pix7.samples, dtype=np.uint8).reshape(pix7.height, pix7.width, 3),
        cv2.COLOR_RGB2BGR,
    )
    # Stamp crimson official seal over the bottom-right signature area
    _draw_red_seal_on_bgr(bgr7, cx=int(pix7.width * 0.78), cy=int(pix7.height * 0.60), radius=120)
    ok7, png7 = cv2.imencode(".png", bgr7)
    assert ok7

    out7 = pymupdf.open()
    pg7 = out7.new_page(width=595, height=842)
    pg7.insert_image(pg7.rect, stream=png7.tobytes())
    # Overlay invisible OCR text layer (render_mode=3) just like a scanner / Acrobat searchable PDF
    pg7.insert_textbox(
        pymupdf.Rect(65, 65, 530, 500),
        "可搜索扫描件与印章保留测试报告\n" + p7_body + "\n签发单位：质量保障委员会\n签发日期：2026年11月24日",
        fontname="china-s",
        fontsize=12,
        render_mode=3,
    )
    out7.save(str(pdf7_path))
    out7.close()
    v7.close()

    gt["07_可搜索扫描件与红章.pdf"] = {
        "category": "可搜索扫描件与红章（H3+M3）",
        "path": str(pdf7_path),
        "expected_route": "ocr",
        "expected_paragraphs": [
            "可搜索扫描件与印章保留测试报告",
            p7_body,
            "签发单位：质量保障委员会",
            "签发日期：2026年11月24日",
        ],
        "expected_tables": 0,
        "expected_images": 2,  # 1 colored chart + 1 crimson official seal
        "expected_pages": 1,
    }

    # =========================================================================
    # 8. H4: 双栏排版扫描件（全宽标题 + 左右双栏正文）
    # =========================================================================
    src8 = pymupdf.open()
    sp8 = src8.new_page(width=595, height=842)
    title8 = "双栏技术简报排版还原测试"
    left8 = (
        "左栏第一段内容讲述系统架构设计原则与模块划分方法，确保离线引擎在各类文档上稳定运行。"
        "左栏第二段继续说明前端沙箱隔离、跨进程通信协议以及批量队列调度的核心实现细节。"
    )
    right8 = (
        "右栏第一段内容说明回归测试流程以及验收标准的具体要求，覆盖文字、表格与扫描件场景。"
        "右栏第二段总结安装包校验规范，确保中文程序名、卸载清单与依赖库完整无误地交付。"
    )
    sp8.insert_textbox(pymupdf.Rect(60, 55, 535, 95), title8, fontname="china-s", fontsize=18, align=1)
    sp8.insert_textbox(pymupdf.Rect(55, 115, 282, 520), left8, fontname="china-s", fontsize=12)
    sp8.insert_textbox(pymupdf.Rect(313, 115, 540, 520), right8, fontname="china-s", fontsize=12)
    pix8 = sp8.get_pixmap(matrix=pymupdf.Matrix(300 / 72.0, 300 / 72.0), alpha=False)
    pdf8_path = FIXTURES_DIR / "08_双栏排版扫描件.pdf"
    out8 = pymupdf.open()
    pg8 = out8.new_page(width=595, height=842)
    pg8.insert_image(pg8.rect, stream=pix8.tobytes("png"))
    out8.save(str(pdf8_path))
    out8.close()
    src8.close()

    gt["08_双栏排版扫描件.pdf"] = {
        "category": "双栏扫描件（H4）",
        "path": str(pdf8_path),
        "expected_route": "ocr",
        "expected_paragraphs": [title8, left8, right8],
        "expected_tables": 0,
        "expected_images": 0,
        "expected_pages": 1,
        "require_exact_paragraphs": True,
    }

    # =========================================================================
    # 9. M4: 无框线三线表扫描件（仅横线、无竖线，多列对齐数据）
    # =========================================================================
    doc9 = Document()
    sec9 = doc9.sections[0]
    sec9.page_width = Inches(8.27)
    sec9.page_height = Inches(11.69)
    sec9.top_margin = Inches(0.85)
    sec9.bottom_margin = Inches(0.85)
    sec9.left_margin = Inches(0.9)
    sec9.right_margin = Inches(0.9)

    p9_t = doc9.add_paragraph()
    p9_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p9_t.paragraph_format.space_after = Pt(12)
    _set_font(p9_t.add_run("季度性能指标三线表汇总"), ea="Noto Sans CJK SC", size_pt=18, bold=True)

    p9_intro = "以下三线表无竖向框线，用于检验扫描件无框线表格结构还原为原生可编辑 Word 表格的能力。"
    p9_i = doc9.add_paragraph()
    p9_i.paragraph_format.space_after = Pt(14)
    _set_font(p9_i.add_run(p9_intro), ea="Noto Sans CJK SC", size_pt=11.5)

    t9_data = [
        ["模块名称", "平均耗时", "内存峰值", "测试结果"],
        ["文字排版引擎", "0.25秒", "86MB", "通过"],
        ["扫描识别引擎", "2.10秒", "310MB", "通过"],
        ["混合文档合并", "1.40秒", "220MB", "通过"],
        ["中文后处理器", "0.08秒", "42MB", "通过"],
    ]
    t9 = doc9.add_table(rows=5, cols=4)
    t9.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_three_line_table_borders(t9)
    t9_ws = [2.1, 1.4, 1.4, 1.2]
    for r_i, row_vals in enumerate(t9_data):
        for c_i, val in enumerate(row_vals):
            cell = t9.cell(r_i, c_i)
            cell.width = Inches(t9_ws[c_i])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            cp = cell.paragraphs[0]
            cp.paragraph_format.space_before = Pt(5)
            cp.paragraph_format.space_after = Pt(5)
            cp.alignment = WD_ALIGN_PARAGRAPH.CENTER if r_i == 0 or c_i == 3 else WD_ALIGN_PARAGRAPH.LEFT
            _set_font(cp.add_run(val), ea="Noto Sans CJK SC", size_pt=11.0, bold=(r_i == 0))

    p9_end = "以上全部指标均在离线桌面环境下实测采集完成。"
    p9_e = doc9.add_paragraph()
    p9_e.paragraph_format.space_before = Pt(16)
    _set_font(p9_e.add_run(p9_end), ea="Noto Sans CJK SC", size_pt=11.5)

    d9_path = tmp / "09_borderless_src.docx"
    pdf9_vec = tmp / "09_borderless_vec.pdf"
    pdf9_path = FIXTURES_DIR / "09_无框线三线表扫描件.pdf"
    doc9.save(str(d9_path))
    _docx_to_pdf_via_libreoffice(d9_path, pdf9_vec)

    v9 = pymupdf.open(str(pdf9_vec))
    pix9 = v9[0].get_pixmap(matrix=pymupdf.Matrix(300 / 72.0, 300 / 72.0), alpha=False)
    out9 = pymupdf.open()
    pg9 = out9.new_page(width=595, height=842)
    pg9.insert_image(pg9.rect, stream=pix9.tobytes("png"))
    out9.save(str(pdf9_path))
    out9.close()
    v9.close()

    gt["09_无框线三线表扫描件.pdf"] = {
        "category": "无框线三线表扫描件（M4）",
        "path": str(pdf9_path),
        "expected_route": "ocr",
        "expected_paragraphs": ["季度性能指标三线表汇总", p9_intro, p9_end],
        "expected_table_cells": ["模块名称", "文字排版引擎", "扫描识别引擎", "混合文档合并", "中文后处理器", "通过"],
        "expected_tables": 1,
        "expected_images": 0,
        "expected_pages": 1,
    }

    # =========================================================================
    # 10. M3 (classifier): 矢量封面页（大图占 ~45% 面积 + 少量 10 字矢量标题）
    # =========================================================================
    doc10 = Document()
    sec10 = doc10.sections[0]
    sec10.page_width = Inches(8.27)
    sec10.page_height = Inches(11.69)
    sec10.top_margin = Inches(1.0)
    sec10.bottom_margin = Inches(1.0)
    sec10.left_margin = Inches(1.0)
    sec10.right_margin = Inches(1.0)

    p10_t = doc10.add_paragraph()
    p10_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p10_t.paragraph_format.space_after = Pt(24)
    _set_font(p10_t.add_run("产品用户使用手册"), ea="Noto Sans CJK SC", size_pt=24, bold=True, rgb=(30, 58, 138))

    p10_i = doc10.add_paragraph()
    p10_i.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p10_i.add_run().add_picture(io.BytesIO(_make_cover_art_png()), width=Inches(5.8))

    d10_path = tmp / "10_cover.docx"
    pdf10_path = FIXTURES_DIR / "10_封面图加少量文字.pdf"
    doc10.save(str(d10_path))
    _docx_to_pdf_via_libreoffice(d10_path, pdf10_path)

    gt["10_封面图加少量文字.pdf"] = {
        "category": "矢量封面页（M3分类器）",
        "path": str(pdf10_path),
        "expected_route": "text",
        "expected_paragraphs": ["产品用户使用手册"],
        "expected_tables": 0,
        "expected_images": 1,
        "expected_pages": 1,
        "require_exact_paragraphs": True,
    }

    for f in tmp.glob("*"):
        f.unlink(missing_ok=True)
    tmp.rmdir()

    return gt


def inspect_docx_quality(docx_path: Path, truth: dict) -> Dict[str, Any]:
    """Deeply inspect converted .docx with WHITESPACE-PRESERVING accuracy and structural checks."""
    doc = Document(str(docx_path))

    all_paras = [p.text for p in doc.paragraphs]
    non_empty_paras = [t for t in all_paras if t.strip()]
    empty_para_count = 0
    soft_br_count = 0
    subset_fonts: List[str] = []
    font_sizes: set[int] = set()
    bold_paras = 0
    centered_paras = 0

    # Check body XML for adjacent fused <w:tbl><w:tbl> and stray empty paragraphs
    body_children = list(doc.element.body)
    adjacent_fused_tables = 0
    for idx_b in range(len(body_children) - 1):
        if body_children[idx_b].tag == qn("w:tbl") and body_children[idx_b + 1].tag == qn("w:tbl"):
            adjacent_fused_tables += 1

    # Check duplicate wp:docPr IDs
    doc_pr_ids = [
        el.get("id")
        for el in doc.element.body.findall(f".//{{{WP_NS}}}docPr")
        if el.get("id") is not None
    ]
    duplicate_doc_pr_ids = len(doc_pr_ids) != len(set(doc_pr_ids))

    for p in doc.paragraphs:
        el = p._p
        pPr = el.find(qn("w:pPr"))
        has_visual = (
            el.find(f".//{{{W_NS}}}drawing") is not None
            or el.find(f".//{{{W_NS}}}pict") is not None
            or (pPr is not None and pPr.find(qn("w:sectPr")) is not None)
            or any(br.get(qn("w:type")) in ("page", "column") for br in el.findall(f".//{{{W_NS}}}br"))
        )
        prev_el = el.getprevious()
        next_el = el.getnext()
        is_required_table_sep = (
            prev_el is not None
            and next_el is not None
            and prev_el.tag == qn("w:tbl")
            and next_el.tag == qn("w:tbl")
        )
        if not p.text.strip() and not has_visual and not is_required_table_sep:
            empty_para_count += 1
        for br in el.findall(f".//{{{W_NS}}}br"):
            if br.get(qn("w:type")) not in ("page", "column"):
                soft_br_count += 1
        jc = pPr.find(qn("w:jc")) if pPr is not None else None
        if jc is not None and jc.get(qn("w:val")) == "center" and p.text.strip():
            centered_paras += 1
        if any(r.bold for r in p.runs if r.text.strip()):
            bold_paras += 1
        for r in el.findall(qn("w:r")):
            rPr = r.find(qn("w:rPr"))
            if rPr is not None:
                rf = rPr.find(qn("w:rFonts"))
                if rf is not None:
                    for attr in (qn("w:eastAsia"), qn("w:ascii"), qn("w:hAnsi")):
                        v = rf.get(attr)
                        if v and RE_SUBSET_FONT.match(v):
                            subset_fonts.append(v)
                sz = rPr.find(qn("w:sz"))
                if sz is not None and sz.get(qn("w:val")) and sz.get(qn("w:val")).isdigit():
                    font_sizes.add(int(sz.get(qn("w:val"))))

    table_texts: List[str] = []
    table_shapes: List[Tuple[int, int]] = []
    for tbl in doc.tables:
        table_shapes.append((len(tbl.rows), len(tbl.columns)))
        seen_cells = set()
        for row in tbl.rows:
            for cell in row.cells:
                tc_el = cell._tc
                if tc_el in seen_cells:
                    continue
                seen_cells.add(tc_el)
                txt = "\n".join(cp.text for cp in cell.paragraphs if cp.text.strip())
                if txt:
                    table_texts.append(txt)

    all_text_blocks = non_empty_paras + table_texts
    full_text = "\n".join(all_text_blocks)

    q = analyze_text_quality(full_text)

    cjk_space_violations: List[str] = []
    cjk_punct_space_violations: List[str] = []
    multi_space_violations: List[str] = []
    edge_space_violations: List[str] = []
    for block in all_text_blocks:
        for m in RE_SPACE_BETWEEN_CJK.finditer(block):
            cjk_space_violations.append(m.group(0))
        for m in RE_SPACE_AROUND_CJK_PUNCT.finditer(block):
            cjk_punct_space_violations.append(m.group(0))
        for m in RE_MULTI_SPACE.finditer(block):
            multi_space_violations.append(repr(block[:50]))
        if block != block.strip(" \t\r\n"):
            edge_space_violations.append(repr(block[:50]))

    # PRIMARY accuracy metric: WHITESPACE-PRESERVING similarity (counts missing/extra/lopsided spaces!)
    exp_lines = [p.strip(" \t\r\n") for p in truth.get("expected_paragraphs", [])]
    act_lines = [p.strip(" \t\r\n") for p in non_empty_paras]
    exp_with_spaces = "\n".join(exp_lines)
    act_with_spaces = "\n".join(act_lines)
    text_sim_with_spaces = (
        difflib.SequenceMatcher(None, exp_with_spaces, act_with_spaces).ratio()
        if exp_with_spaces
        else 1.0
    )

    # Secondary pure-character similarity (no whitespace) for diagnostic comparison
    def norm_no_ws(s: str) -> str:
        return re.sub(r"\s+", "", s)

    char_sim_no_spaces = (
        difflib.SequenceMatcher(None, norm_no_ws(exp_with_spaces), norm_no_ws(act_with_spaces)).ratio()
        if exp_with_spaces
        else 1.0
    )

    is_ocr_doc = truth.get("expected_route") in ("ocr", "hybrid")
    missing_paras: List[str] = []
    for ep in exp_lines:
        if ep in act_lines:
            continue
        best_ws = max(
            (difflib.SequenceMatcher(None, ep, ap).ratio() for ap in act_lines),
            default=0.0,
        )
        # Strict threshold for text PDFs (must preserve exact spaces!); slight OCR tolerance for scans
        thresh = 0.94 if is_ocr_doc else 0.995
        if best_ws < thresh:
            missing_paras.append(f"{ep[:42]}... (best_ws_sim={best_ws:.3f})")

    missing_cells: List[str] = []
    for ec in truth.get("expected_table_cells", []):
        if any(ec in tc for tc in table_texts):
            continue
        best_c = max(
            (difflib.SequenceMatcher(None, ec, tc).ratio() for tc in table_texts),
            default=0.0,
        )
        thresh_c = 0.90 if is_ocr_doc else 0.99
        if best_c < thresh_c:
            missing_cells.append(f"{ec} (best_ws_sim={best_c:.3f})")

    image_count = len(doc.element.body.findall(f".//{{{W_NS}}}drawing")) + len(
        doc.element.body.findall(f".//{{{W_NS}}}pict")
    )

    return {
        "paragraphCount": len(non_empty_paras),
        "expectedParagraphCount": len(exp_lines),
        "emptyParagraphCount": empty_para_count,
        "softBreakCount": soft_br_count,
        "adjacentFusedTables": adjacent_fused_tables,
        "duplicateDocPrIds": duplicate_doc_pr_ids,
        "tableCount": len(doc.tables),
        "expectedTableCount": truth.get("expected_tables", 0),
        "tableShapes": table_shapes,
        "imageCount": image_count,
        "expectedImageCount": truth.get("expected_images", 0),
        "distinctFontSizes": sorted(font_sizes),
        "boldParagraphs": bold_paras,
        "centeredParagraphs": centered_paras,
        "subsetFontLeaks": subset_fonts,
        "garbledChars": int(q["garbled"]),
        "garbledRatio": round(q["garbled_ratio"], 6),
        "cjkSpaceViolations": cjk_space_violations,
        "cjkPunctSpaceViolations": cjk_punct_space_violations,
        "multiSpaceViolations": multi_space_violations,
        "edgeSpaceViolations": edge_space_violations,
        "textSimilarityWithSpaces": round(text_sim_with_spaces, 4),
        "charSimilarityNoSpaces": round(char_sim_no_spaces, 4),
        "missingParagraphs": missing_paras,
        "missingTableCells": missing_cells,
        "sampleParagraphs": non_empty_paras,
        "sampleTableTexts": table_texts,
    }


def run_unit_subsystem_checks() -> Dict[str, Any]:
    """Run targeted unit/integration checks for M1, M2, M5, H5, L1–L6, M6, M7."""
    failures: List[str] = []

    # 1. M1 / M2 / L6 text_cleaner spacing checks
    spacing_cases = [
        ("He said “hello” to me", "He said “hello” to me"),
        ("the users’ guide and the admins’ manual", "the users’ guide and the admins’ manual"),
        ("Results — see Table 2", "Results — see Table 2"),
        ("安装 Windows 11 家庭版后重启", "安装 Windows 11 家庭版后重启"),
        ("甲\u3000方：张三", "甲\u3000方：张三"),
        ("支持 Microsoft Word 和 WPS", "支持 Microsoft Word 和 WPS"),
        ("以PDF 格式归档保存", "以PDF格式归档保存"),
        ("2026 年11 月24 日", "2026年11月24日"),
        ("连续100 份", "连续100份"),
        ("中文 “引号” 测试", "中文“引号”测试"),
    ]
    for src_s, exp_s in spacing_cases:
        got = clean_cjk_spaces(src_s)
        if got != exp_s:
            failures.append(f"text_cleaner mismatch: {src_s!r} -> {got!r} (expected {exp_s!r})")

    # 2. M5 font preservation + Wingdings/Symbol checkbox handling
    font_cases = [
        (("方正小标宋", "方正小标宋"), ("方正小标宋", "Times New Roman")),
        (("ABCDEF+FZXBSJW--GB1-0", "ABCDEF+FZXBSJW--GB1-0"), ("方正小标宋简体", "Times New Roman")),
        (("华文中宋", "Cambria"), ("华文中宋", "Cambria")),
        (("等线", "Georgia"), ("等线", "Georgia")),
        (("SimSun", "Segoe UI"), ("宋体", "Segoe UI")),
    ]
    for (rea, rlat), expected_pair in font_cases:
        got_pair = normalize_ea_and_latin_fonts(rea, rlat)
        if got_pair != expected_pair:
            failures.append(f"font map mismatch: {(rea, rlat)} -> {got_pair} (expected {expected_pair})")

    with tempfile.TemporaryDirectory(prefix="pdf2word_unit_") as td:
        # Test Wingdings mapped checkbox (\uf0fe -> ☑) AND unmapped Wingdings (\uf028 preserves Wingdings font!)
        w_docx = os.path.join(td, "wingdings.docx")
        wd = Document()
        p = wd.add_paragraph()
        r1 = p.add_run("\uf0fe")
        r1_rf = OxmlElement("w:rFonts")
        r1_rf.set(qn("w:ascii"), "ABCDEF+Wingdings")
        r1_rf.set(qn("w:hAnsi"), "ABCDEF+Wingdings")
        r1._r.get_or_add_rPr().insert(0, r1_rf)
        r2 = p.add_run("\uf028")  # unmapped Wingdings telephone glyph
        r2_rf = OxmlElement("w:rFonts")
        r2_rf.set(qn("w:ascii"), "ABCDEF+Wingdings")
        r2_rf.set(qn("w:hAnsi"), "ABCDEF+Wingdings")
        r2._r.get_or_add_rPr().insert(0, r2_rf)
        r3 = p.add_run("Cambria text")
        r3_rf = OxmlElement("w:rFonts")
        r3_rf.set(qn("w:ascii"), "Cambria")
        r3_rf.set(qn("w:eastAsia"), "方正小标宋")
        r3._r.get_or_add_rPr().insert(0, r3_rf)
        wd.save(w_docx)
        postprocess_docx(w_docx)
        wd_out = Document(w_docx)
        out_runs = wd_out.paragraphs[0].runs
        if out_runs[0].text != "☑":
            failures.append(f"Wingdings mapped checkbox failed: got {out_runs[0].text!r}")
        r2_out_font = out_runs[1]._r.find(qn("w:rPr")).find(qn("w:rFonts")).get(qn("w:ascii"))
        if out_runs[1].text != "\uf028" or r2_out_font != "Wingdings":
            failures.append(f"Unmapped Wingdings glyph clobbered: text={out_runs[1].text!r} font={r2_out_font!r}")
        r3_out_rf = out_runs[2]._r.find(qn("w:rPr")).find(qn("w:rFonts"))
        if r3_out_rf.get(qn("w:ascii")) != "Cambria" or r3_out_rf.get(qn("w:eastAsia")) != "方正小标宋":
            failures.append(
                f"Font preservation failed: ascii={r3_out_rf.get(qn('w:ascii'))!r}, ea={r3_out_rf.get(qn('w:eastAsia'))!r}"
            )

        # 3. L2 + L3: Hybrid merge preserves differing margins AND gives unique wp:docPr IDs to multiple images in one paragraph
        m1 = Document()
        m1.sections[0].left_margin = Inches(0.5)
        m1.add_paragraph("Segment 1")
        m1_path = os.path.join(td, "m1.docx")
        m1.save(m1_path)

        m2 = Document()
        m2.sections[0].left_margin = Inches(1.5)
        mp2 = m2.add_paragraph()
        chart_bytes = _make_chart_png("Multi-Image Block")
        mp2.add_run().add_picture(io.BytesIO(chart_bytes), width=Inches(2.0))
        mp2.add_run().add_picture(io.BytesIO(chart_bytes), width=Inches(2.0))
        m2_path = os.path.join(td, "m2.docx")
        m2.save(m2_path)

        master = Document(m1_path)
        _append_docx_with_media(master, m2_path, add_page_break=True)
        merged_path = os.path.join(td, "merged.docx")
        master.save(merged_path)
        m_chk = Document(merged_path)
        if len(m_chk.sections) != 2:
            failures.append(f"L2 margin section break failed: sections={len(m_chk.sections)}")
        else:
            lm0 = round(m_chk.sections[0].left_margin.inches, 2)
            lm1 = round(m_chk.sections[1].left_margin.inches, 2)
            if lm0 != 0.5 or lm1 != 1.5:
                failures.append(f"L2 margins not preserved: {lm0} vs {lm1}")
        ids = [el.get("id") for el in m_chk.element.body.findall(f".//{{{WP_NS}}}docPr")]
        if len(ids) != 2 or len(set(ids)) != 2:
            failures.append(f"L3 duplicate wp:docPr IDs: {ids}")

    # 4. H5 safe defaults static check
    settings_src = (ROOT / "src" / "main" / "settingsStore.ts").read_text(encoding="utf-8")
    app_src = (ROOT / "src" / "renderer" / "App.tsx").read_text(encoding="utf-8")
    if "overwriteExisting: false" not in settings_src or "overwriteExisting: false" not in app_src:
        failures.append("H5: overwriteExisting default is not false in settingsStore.ts / App.tsx")
    if "valid[0].parentDir" in app_src:
        failures.append("H5: App.tsx still defaults outputDir to valid[0].parentDir")

    # 5. M6 / M7 / L1 NSIS static check
    nsis_src = (ROOT / "installer.nsi").read_text(encoding="utf-8")
    if nsis_src.count("SetShellVarContext all") < 2:
        failures.append("M7: installer.nsi missing SetShellVarContext all in install & uninstall sections")
    if "explorer.exe" not in nsis_src or "MUI_FINISHPAGE_RUN_FUNCTION LaunchAppAsUser" not in nsis_src:
        failures.append("M6: installer.nsi missing non-elevated LaunchAppAsUser via explorer.exe")
    if re.search(r"^\s*RMDir\s+/r\b", nsis_src, re.MULTILINE):
        failures.append("L1: installer.nsi still uses unsafe RMDir /r")

    return {"passed": len(failures) == 0, "failures": failures}


def render_pdf_and_docx_previews(pdf_path: Path, docx_path: Path, tag: str) -> None:
    RENDERS_DIR.mkdir(parents=True, exist_ok=True)
    for old in RENDERS_DIR.glob(f"{tag}_*.png"):
        old.unlink(missing_ok=True)
    subprocess.run(
        ["pdftoppm", "-png", "-r", "140", str(pdf_path), str(RENDERS_DIR / f"{tag}_orig")],
        check=True,
        capture_output=True,
    )
    tmp_dir = Path(tempfile.mkdtemp(prefix="lo_ren_"))
    try:
        subprocess.run(
            ["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(tmp_dir), str(docx_path)],
            check=True,
            capture_output=True,
            timeout=90,
        )
        lo_pdf = tmp_dir / f"{docx_path.stem}.pdf"
        if lo_pdf.exists():
            subprocess.run(
                ["pdftoppm", "-png", "-r", "140", str(lo_pdf), str(RENDERS_DIR / f"{tag}_conv")],
                check=True,
                capture_output=True,
            )
    finally:
        for f in tmp_dir.glob("*"):
            f.unlink(missing_ok=True)
        tmp_dir.rmdir()


def main() -> int:
    OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)
    gt = build_test_fixtures()

    tessdata = ROOT / "resources" / "runtime" / "tessdata"
    if not tessdata.is_dir():
        tessdata = ROOT / ".build-cache" / "tessdata_best"
    tessdata_str = str(tessdata) if tessdata.is_dir() else "/usr/share/tesseract-ocr/5/tessdata"
    tesseract_bin = shutil.which("tesseract") or "/usr/bin/tesseract"

    unit_checks = run_unit_subsystem_checks()
    report: Dict[str, Any] = {
        "tessdata": tessdata_str,
        "tesseract": tesseract_bin,
        "accuracyMetric": "textSimilarityWithSpaces (whitespace-preserving SequenceMatcher)",
        "unitChecks": unit_checks,
        "results": {},
    }
    all_passed = unit_checks["passed"]

    for name, truth in gt.items():
        pdf_path = Path(truth["path"])
        out_docx = OUTPUTS_DIR / f"{pdf_path.stem}.docx"

        # Check classifier route explicitly
        pdf_doc = pymupdf.open(str(pdf_path))
        cls = classify_pdf_pages(pdf_doc, mode="auto")
        pdf_doc.close()
        routes = [c.route for c in cls]

        stats = convert_pdf_to_word(
            input_pdf=str(pdf_path),
            output_docx=str(out_docx),
            mode="auto",
            ocr_dpi=300,
            preserve_images=True,
            clean_cjk_spacing=True,
            merge_broken_paragraphs=True,
            tesseract_exe=tesseract_bin,
            tessdata_dir=tessdata_str,
        )
        audit = inspect_docx_quality(out_docx, truth)
        render_pdf_and_docx_previews(pdf_path, out_docx, pdf_path.stem[:2])

        issues: List[str] = []
        exp_route = truth.get("expected_route")
        if exp_route == "text" and any(r != "text" for r in routes):
            issues.append(f"路由异常: 预期全部 text，实际={routes}")
        elif exp_route == "ocr" and any(r != "ocr" for r in routes):
            issues.append(f"路由异常: 预期全部 ocr，实际={routes}")
        elif exp_route == "hybrid" and not ("text" in routes and "ocr" in routes):
            issues.append(f"路由异常: 预期混合 text+ocr，实际={routes}")

        if audit["garbledChars"] > 0:
            issues.append(f"存在乱码字符: {audit['garbledChars']}")
        if audit["cjkSpaceViolations"]:
            issues.append(f"存在汉字间多余空格: {audit['cjkSpaceViolations'][:5]}")
        if audit["cjkPunctSpaceViolations"]:
            issues.append(f"存在中文标点旁多余空格: {audit['cjkPunctSpaceViolations'][:5]}")
        if audit["multiSpaceViolations"]:
            issues.append(f"存在连续多空格: {audit['multiSpaceViolations'][:3]}")
        if audit["edgeSpaceViolations"]:
            issues.append(f"存在段首/段尾空格: {audit['edgeSpaceViolations'][:3]}")
        if audit["softBreakCount"] > 0:
            issues.append(f"存在多余软换行(<w:br/>): {audit['softBreakCount']}")
        if audit["emptyParagraphCount"] > 0:
            issues.append(f"存在多余空段落: {audit['emptyParagraphCount']}")
        if audit["adjacentFusedTables"] > 0:
            issues.append(f"存在相邻表格融合（缺少隔断段落）: {audit['adjacentFusedTables']}")
        if audit["duplicateDocPrIds"]:
            issues.append("存在重复 wp:docPr ID")
        if audit["subsetFontLeaks"]:
            issues.append(f"存在未清理的PDF子集字体名: {audit['subsetFontLeaks'][:3]}")
        if audit["tableCount"] != audit["expectedTableCount"]:
            issues.append(f"表格数量不一致: 实际={audit['tableCount']} 预期={audit['expectedTableCount']}")
        if audit["imageCount"] < audit["expectedImageCount"]:
            issues.append(f"图片缺失: 实际={audit['imageCount']} 预期={audit['expectedImageCount']}")
        if audit["missingParagraphs"]:
            issues.append(f"段落缺失/空格或识别偏差: {audit['missingParagraphs']}")
        if audit["missingTableCells"]:
            issues.append(f"表格内容偏差: {audit['missingTableCells']}")

        min_sim = 0.995 if exp_route == "text" else 0.96
        if audit["textSimilarityWithSpaces"] < min_sim:
            issues.append(
                f"含空格整体文本相似度低于阈值: {audit['textSimilarityWithSpaces']} < {min_sim}"
            )

        max_para_delta = 0 if truth.get("require_exact_paragraphs") else 1
        if abs(audit["paragraphCount"] - audit["expectedParagraphCount"]) > max_para_delta:
            issues.append(
                f"段落数量偏差过大: 实际={audit['paragraphCount']} 预期={audit['expectedParagraphCount']}"
            )

        passed = len(issues) == 0
        if not passed:
            all_passed = False

        report["results"][name] = {
            "category": truth["category"],
            "routes": routes,
            "passed": passed,
            "issues": issues,
            "stats": stats,
            "audit": {k: v for k, v in audit.items() if k not in ("sampleParagraphs", "sampleTableTexts")},
            "sampleParagraphs": audit["sampleParagraphs"],
            "sampleTableTexts": audit["sampleTableTexts"],
        }

    # LibreOffice baseline comparison on Test 1 & Test 2
    lo_bench: Dict[str, Any] = {}
    lo_tmp = Path(tempfile.mkdtemp(prefix="lo_cmp_"))
    try:
        for fname in ("01_纯文字技术报告.pdf", "02_含表格项目报价单.pdf"):
            pdf_p = FIXTURES_DIR / fname
            subprocess.run(
                [
                    "soffice",
                    "--headless",
                    "--infilter=writer_pdf_import",
                    "--convert-to",
                    "docx",
                    "--outdir",
                    str(lo_tmp),
                    str(pdf_p),
                ],
                check=True,
                capture_output=True,
                timeout=90,
            )
            lo_docx = lo_tmp / f"{pdf_p.stem}.docx"
            if lo_docx.exists():
                lo_audit = inspect_docx_quality(lo_docx, gt[fname])
                lo_bench[fname] = {
                    "paragraphCount": lo_audit["paragraphCount"],
                    "expectedParagraphCount": lo_audit["expectedParagraphCount"],
                    "tableCount": lo_audit["tableCount"],
                    "expectedTableCount": lo_audit["expectedTableCount"],
                    "textSimilarityWithSpaces": lo_audit["textSimilarityWithSpaces"],
                }
    finally:
        for f in lo_tmp.glob("*"):
            f.unlink(missing_ok=True)
        lo_tmp.rmdir()

    report["libreOfficeBaselineComparison"] = lo_bench

    report_path = ROOT / "tests" / "verification_report.json"
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    print("=== UNIT & SUBSYSTEM CHECKS ===")
    print("PASSED" if unit_checks["passed"] else f"FAILED: {unit_checks['failures']}")
    print("\n=== 10-FIXTURE CONVERSION VERIFICATION SUMMARY (WHITESPACE-SENSITIVE) ===")
    for name, res in report["results"].items():
        status = "PASS" if res["passed"] else "FAIL"
        a = res["audit"]
        print(
            f"[{status}] {name} ({res['category']}) | ws_sim={a['textSimilarityWithSpaces']} "
            f"(no_ws={a['charSimilarityNoSpaces']}) | paras={a['paragraphCount']}/{a['expectedParagraphCount']} | "
            f"tables={a['tableCount']}/{a['expectedTableCount']} (fused={a['adjacentFusedTables']}) | "
            f"imgs={a['imageCount']}/{a['expectedImageCount']} | garbled={a['garbledChars']} | "
            f"cjk_sp={len(a['cjkSpaceViolations'])} | empty_p={a['emptyParagraphCount']}"
        )
        for iss in res["issues"]:
            print(f"   ! {iss}")
    return 0 if all_passed else 2


if __name__ == "__main__":
    raise SystemExit(main())
