"""Build an NSTC 附件四 conference trip report (.docx) from a content JSON.

Usage: python3 build_nstc_report.py <content.json> <out.docx>

See assets/example.content.json for the format. Paragraph text supports **bold**.
Block types inside each section:
  {"sub": "（一）出國目的"}                  sub-heading
  {"p": "..."}                              paragraph (first-line indent)
  {"p": "...", "indent": false}             paragraph without indent
  {"todo": "..."}                           red 【待補】 line
  {"paper": true}                           paper text pulled from content["paper"]["docx"]
  {"photos": true}                          photo grid from content["photos"]
A missing paper .docx or photo becomes a red 【待補】 line, so a draft can be built early.
Relative paths in the JSON resolve against the JSON file's folder.
"""
import json
import os
import sys
import tempfile

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image, ImageOps

SRC, OUT = sys.argv[1], sys.argv[2]
C = json.load(open(SRC, encoding="utf-8"))
BASE = os.path.dirname(os.path.abspath(SRC))


def path(p):
    return p if os.path.isabs(p) else os.path.join(BASE, p)


d = docx.Document()
sec = d.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Cm(2.5)
st = d.styles["Normal"]
st.font.name = "Times New Roman"
st.font.size = Pt(12)
st.element.rPr.rFonts.set(qn("w:eastAsia"), "標楷體")
st.paragraph_format.space_after = Pt(0)
st.paragraph_format.line_spacing = 1.0


def para(text="", bold=False, align=None, size=None, indent=True, after=0, color=None, container=None):
    p = (container or d).add_paragraph()
    if indent:
        p.paragraph_format.first_line_indent = Pt(24)
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_after = Pt(after)
    for i, part in enumerate(text.split("**")):
        if not part:
            continue
        r = p.add_run(part)
        r.bold = bold or (i % 2 == 1)
        if size:
            r.font.size = Pt(size)
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
    return p


def heading(text):
    para(text, bold=True, indent=False, after=4).paragraph_format.space_before = Pt(10)


def sub(text):
    para(text, bold=True, indent=False, after=2).paragraph_format.space_before = Pt(6)


def add_paper():
    P = C["paper"]
    if P.get("intro"):
        para(P["intro"], indent=True, after=4)
    src = path(P["docx"]) if P.get("docx") else ""
    if not os.path.isfile(src):
        para("【待補】論文全文或摘要（在 JSON 的 paper.docx 填入檔案路徑）", color="C00000")
        return
    skip = tuple(P.get("skip_prefix", ["Figure"]))
    stop = P.get("stop_at", "References:")
    for p in docx.Document(src).paragraphs:
        txt = p.text.strip()
        if not txt or txt.startswith(skip):
            continue
        if txt == stop:
            break
        for r in para(txt, indent=False, after=3).runs:
            r.font.size = Pt(11)


def add_photos(container):
    """2-column borderless grid; each photo fits a 7.4 x 5.6 cm box, captioned 「圖 n、…」."""
    P = C["photos"]
    tmp = tempfile.mkdtemp()
    folder = path(P.get("dir", ""))
    items = [i for i in P["items"] if os.path.isfile(os.path.join(folder, i[0]))]
    for name, caption in P["items"]:
        if [name, caption] not in items:
            para(f"【待補】照片：{caption}（{name}）", color="C00000", container=container)
    if not items:
        return
    t = container.add_table(((len(items) + 1) // 2) * 2, 2)
    for i, (name, caption) in enumerate(items):
        r, c = divmod(i, 2)
        im = ImageOps.exif_transpose(Image.open(os.path.join(folder, name))).convert("RGB")
        im.thumbnail((1600, 1600))
        small = os.path.join(tmp, f"{i}.jpg")
        im.save(small, "JPEG", quality=85)
        w, h = im.size
        k = min(7.4 / w, 5.6 / h)
        p = t.cell(r * 2, c).paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(small, width=Cm(w * k), height=Cm(h * k))
        q = t.cell(r * 2 + 1, c).paragraphs[0]
        q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        q.paragraph_format.space_after = Pt(6)
        q.add_run(f"圖 {i + 1}、{caption}").font.size = Pt(10)


H = C["header"]
para("國家科學及技術委員會補助專題研究計畫出席國際學術會議", bold=True,
     align=WD_ALIGN_PARAGRAPH.CENTER, size=14, indent=False)
para("心得報告", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=14, indent=False, after=6)
para(f"日期：{H.get('date', '　年　月　日')}", align=WD_ALIGN_PARAGRAPH.RIGHT, indent=False, after=6)

rows = [
    ("計畫編號", H["plan_no"], None, None),
    ("計畫名稱", H["plan_name"], None, None),
    ("出國人員姓名", H["name"], "服務機構及職稱", H["affiliation"]),
    ("會議時間", H["conf_dates"], "會議地點", H["location"]),
    ("會議名稱", f"(中文) {H['conf_name_zh']}\n(英文) {H['conf_name_en']}", None, None),
    ("發表題目", f"(中文) {H['title_zh']}\n(英文) {H['title_en']}", None, None),
]
t = d.add_table(rows=len(rows), cols=4)
t.style = "Table Grid"
t.alignment = WD_TABLE_ALIGNMENT.CENTER
for i, (a, b, c, e) in enumerate(rows):
    cells = t.rows[i].cells
    cells[0].text = a
    if c is None:
        cells[1].merge(cells[3]).text = b
    else:
        cells[1].text, cells[2].text, cells[3].text = b, c, e
for row in t.rows:
    row.cells[0].width = Cm(3)
    for cell in row.cells:
        for p in cell.paragraphs:
            for r in p.runs:
                r.font.size = Pt(11)

for s in C["sections"]:
    heading(s["heading"])
    for b in s["blocks"]:
        if "sub" in b:
            sub(b["sub"])
        elif "todo" in b:
            para("【待補】" + b["todo"], color="C00000")
        elif b.get("paper"):
            add_paper()
        elif b.get("photos"):
            add_photos(d)
        else:
            para(b["p"], indent=b.get("indent", True), after=b.get("after", 0))

d.save(OUT)
print("saved", OUT)
