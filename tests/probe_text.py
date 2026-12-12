"""Read-only probes of engine text cleaning / paragraph merging. Writes only to scratch/out."""
import os, sys, shutil
sys.path.insert(0, "../engine")
sys.dont_write_bytecode = True
from text_cleaner import clean_cjk_spaces
from docx import Document
from docx_postprocessor import postprocess_docx

OUT = os.path.join(os.path.dirname(__file__), "out")
os.makedirs(OUT, exist_ok=True)

print("== clean_cjk_spaces probes ==")
cases = [
    'He said “hello” to me',
    'the users’ guide and the admins’ manual',
    'Results — see Table 2',
    '安装 Windows 11 家庭版后重启',
    '甲　方：张三',
    '支持 Microsoft Word 和 WPS',
]
for c in cases:
    print(repr(c), "->", repr(clean_cjk_spaces(c)))

print("\n== paragraph merge probes ==")
src = os.path.join(OUT, "merge_in.docx")
d = Document()
for t in [
    "甲方（委托方）：北京市海淀区某某科技发展有限公司",
    "乙方（受托方）：上海市浦东新区某某信息技术有限公司",
    "联系地址：北京市海淀区中关村大街一号院三号楼",
    "联系电话：010-12345678 传真：010-87654321",
]:
    d.add_paragraph(t)
d.save(src)
dst = os.path.join(OUT, "merge_out.docx")
shutil.copy(src, dst)
stats = postprocess_docx(dst)
print("stats:", stats)
for p in Document(dst).paragraphs:
    print("  P:", p.text)

print("\n== adjacent tables (pdf2docx dummy paragraph) ==")
src = os.path.join(OUT, "tables_in.docx")
d = Document()
d.add_paragraph("表格之前的说明文字，用于测试相邻表格。")
t1 = d.add_table(rows=2, cols=2); t1.style = "Table Grid"
t1.cell(0, 0).text = "A1"; t1.cell(1, 1).text = "B2"
d.add_paragraph("")  # dummy separator as emitted by pdf2docx Blocks.make_table(pre_table=True)
t2 = d.add_table(rows=2, cols=3); t2.style = "Table Grid"
t2.cell(0, 0).text = "X1"; t2.cell(1, 2).text = "Y3"
d.save(src)
dst = os.path.join(OUT, "tables_out.docx")
shutil.copy(src, dst)
postprocess_docx(dst)
body = Document(dst).element.body
print("  body sequence:", [c.tag.split('}')[1] for c in body])
