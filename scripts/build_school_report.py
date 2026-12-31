"""Build the NTHU 全球處 student conference report from the NSTC report .docx.

Usage: python3 build_school_report.py <content.json> <nstc_report.docx> <out.docx>

Sections listed in content["school"]["report_sections"] (default 一、二、四、六) go into
「出國報告」, renumbered 一、二、三、四 with 「其他」 renamed 「致謝」; section 三 goes into
「發表論文全文或摘要」. Photos in the NSTC report's tables are copied too.
"""
import copy
import json
import sys

import docx
import docx.text.paragraph
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

SRC, NSTC, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
C = json.load(open(SRC, encoding="utf-8"))
H, S = C["header"], C.get("school", {})
KEEP = S.get("report_sections", ["一", "二", "四", "六"])
NUM = "一二三四五六"

d = docx.Document()
sec = d.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Cm(2)
st = d.styles["Normal"]
st.font.name = "Times New Roman"
st.font.size = Pt(12)
st.element.rPr.rFonts.set(qn("w:eastAsia"), "標楷體")
st.paragraph_format.space_after = Pt(0)
st.paragraph_format.line_spacing = 1.0

# Walk the NSTC body in order, grouping paragraphs and tables under each 一、…六、 heading.
src = docx.Document(NSTC)
body = src.element.body
groups, titles, cur = {}, {}, None
first_table = True
for el in body.iterchildren():
    tag = el.tag.split("}")[1]
    if tag == "p":
        p = docx.text.paragraph.Paragraph(el, src)
        txt = p.text.strip()
        if txt[:2] in tuple(n + "、" for n in NUM) and p.runs and p.runs[0].bold:
            cur = txt[0]
            groups[cur], titles[cur] = [], txt[2:]
            continue
        if cur and txt:
            groups[cur].append(el)
    elif tag == "tbl":
        if first_table:  # header table
            first_table = False
            continue
        if cur:
            groups[cur].append(el)

tp = d.add_paragraph()
tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = tp.add_run("全球處補助研究生出席國際會議報告")
r.bold, r.font.size = True, Pt(16)
q = d.add_paragraph(f"全球處補助序號：{S.get('serial', '')}")
q.alignment = WD_ALIGN_PARAGRAPH.RIGHT

rows = [
    ("姓    名", H["name"]),
    ("會議期間", S.get("conf_period", H["conf_dates"].replace("\n", ""))),
    ("會議名稱", f"中文：{H['conf_name_zh']}\n英文：{H['conf_name_en']}"),
    ("出國報告\n(至少兩頁以上)", None),
    ("發表論文\n全文或摘要\n(請勿以附件方式給予)", None),
]
t = d.add_table(rows=len(rows), cols=2)
t.style = "Table Grid"
t.alignment = WD_TABLE_ALIGNMENT.CENTER
for i, (label, value) in enumerate(rows):
    c0, c1 = t.rows[i].cells
    c0.width, c1.width = Cm(3.2), Cm(13.8)
    c0.text = label
    c0.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    if value is not None:
        c1.text = value


def fill(cell, elements):
    """Copy paragraph/table XML (with images) from the NSTC report into a table cell."""
    tc = cell._tc
    for p in list(tc.findall(qn("w:p"))):
        tc.remove(p)
    for el in elements:
        new = copy.deepcopy(el)
        tc.append(new)
        # images reference relationship ids in the source part; re-link them here
        for blip in new.iter(qn("a:blip")):
            rid = blip.get(qn("r:embed"))
            img = src.part.related_parts[rid]
            blip.set(qn("r:embed"), d.part.relate_to(img, RT.IMAGE))
    if not tc.findall(qn("w:p")) or tc[-1].tag != qn("w:p"):
        tc.append(docx.oxml.OxmlElement("w:p"))  # a cell must end with a paragraph


def title_para(text):
    p = docx.Document().add_paragraph()
    run = p.add_run(text)
    run.bold = True
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    return p._p


report = []
for i, key in enumerate(KEEP):
    name = "致謝" if titles[key] == "其他" else titles[key]
    report.append(title_para(f"{NUM[i]}、{name}"))
    report.extend(groups[key])
fill(t.rows[3].cells[1], report)
fill(t.rows[4].cells[1], groups["三"])

n = d.add_paragraph("※受補助之學生請於回國後將此表填妥，上傳至校務資訊系統，始得辦理後續核銷作業。")
n.paragraph_format.space_before = Pt(6)
n.runs[0].font.size = Pt(10)

d.save(OUT)
print("saved", OUT)
