"""End-to-end probes through engine.pipeline (read-only on project; outputs to scratch/out)."""
import os, sys
sys.path.insert(0, "../engine")
sys.dont_write_bytecode = True
import pymupdf
from docx import Document
from pipeline import convert_pdf_to_word
from classifier import classify_pdf_pages

OUT = os.path.join(os.path.dirname(__file__), "out")
TESS = "/usr/bin/tesseract"
TD = "~/workspace/pdf2word/resources/runtime/tessdata"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def body_seq(path):
    b = Document(path).element.body
    return [c.tag.split('}')[1] for c in b]


def paras(path):
    return [p.text for p in Document(path).paragraphs if p.text.strip()]


def run(name, pdf, **kw):
    out = os.path.join(OUT, name + ".docx")
    st = convert_pdf_to_word(pdf, out, tesseract_exe=TESS, tessdata_dir=TD, **kw)
    return out, st


# 1. Contract header lines (text PDF)
pdf1 = os.path.join(OUT, "p1_contract.pdf")
doc = pymupdf.open(); pg = doc.new_page()
y = 80
for t in ["技术服务合同",
          "甲方（委托方）：北京市海淀区某某科技发展有限公司",
          "乙方（受托方）：上海市浦东新区某某信息技术有限公司",
          "联系地址：北京市海淀区中关村大街一号院三号楼",
          "联系电话：010-12345678 传真：010-87654321"]:
    pg.insert_text((72, y), t, fontname="china-s", fontsize=12 if y > 80 else 18); y += 26
doc.save(pdf1)
o, st = run("p1_contract", pdf1)
print("[1] contract lines ->", st["paragraphCount"], "paragraphs")
for p in paras(o): print("    ", p)

# 2. Two adjacent bordered tables (text PDF)
pdf2 = os.path.join(OUT, "p2_tables.pdf")
doc = pymupdf.open(); pg = doc.new_page()
pg.insert_text((72, 70), "相邻两个表格测试：", fontname="china-s", fontsize=12)
def grid(y0, rows, cols, label):
    cw, rh = 140, 24
    for r in range(rows):
        for c in range(cols):
            rect = pymupdf.Rect(72 + c * cw, y0 + r * rh, 72 + (c + 1) * cw, y0 + (r + 1) * rh)
            pg.draw_rect(rect, color=(0, 0, 0), width=0.8)
            pg.insert_text((rect.x0 + 6, rect.y1 - 7), f"{label}{r}{c}", fontname="china-s", fontsize=10)
    return y0 + rows * rh
yb = grid(90, 3, 3, "甲")
grid(yb + 6, 2, 2, "乙")
doc.save(pdf2)
o, st = run("p2_tables", pdf2)
print("[2] adjacent tables -> tableCount", st["tableCount"], "body:", body_seq(o))

# 3. Searchable scan: page image + invisible OCR text layer
src = pymupdf.open(); sp = src.new_page()
body = "本合同自双方签字盖章之日起生效，有效期三年。" * 6
sp.insert_textbox(pymupdf.Rect(72, 72, 520, 400), "扫描件（可搜索）测试\n" + body, fontname="china-s", fontsize=12)
pix = sp.get_pixmap(dpi=200)
pdf3 = os.path.join(OUT, "p3_searchable_scan.pdf")
doc = pymupdf.open(); pg = doc.new_page()
pg.insert_image(pg.rect, stream=pix.tobytes("png"))
pg.insert_textbox(pymupdf.Rect(72, 72, 520, 400), "扫描件（可搜索）测试\n" + body, fontname="china-s", fontsize=12, render_mode=3)
doc.save(pdf3)
cls = classify_pdf_pages(pymupdf.open(pdf3))
print("[3] searchable scan route:", cls[0].route, "|", cls[0].reason)
o, st = run("p3_searchable_scan", pdf3)
print("    stats:", st, "| body:", body_seq(o)[:8])

# 4. Two-column scanned page (image only)
src = pymupdf.open(); sp = src.new_page()
left = "左栏第一段内容讲述系统架构设计原则与模块划分方法。" * 4
right = "右栏第二段内容说明测试流程以及验收标准的具体要求。" * 4
sp.insert_textbox(pymupdf.Rect(60, 80, 290, 500), left, fontname="china-s", fontsize=12)
sp.insert_textbox(pymupdf.Rect(320, 80, 550, 500), right, fontname="china-s", fontsize=12)
pix = sp.get_pixmap(dpi=300)
pdf4 = os.path.join(OUT, "p4_two_column_scan.pdf")
doc = pymupdf.open(); pg = doc.new_page()
pg.insert_image(pg.rect, stream=pix.tobytes("png"))
doc.save(pdf4)
o, st = run("p4_two_column_scan", pdf4)
print("[4] two-column scan ->", st["engineSummary"], st["paragraphCount"], "paragraphs")
for p in paras(o): print("    ", p[:120])
