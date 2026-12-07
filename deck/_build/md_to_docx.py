# 간단한 마크다운(제목, 목록, 표, 굵은 글씨)을 Word 문서로 바꾼다. 사용법: python3 md_to_docx.py 입력.md 출력.docx
import re, sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
FONT = "Pretendard"; INK = RGBColor(0x1C, 0x17, 0x14); RED = RGBColor(0xA8, 0x32, 0x2D)
d = Document(); s = d.sections[0]
s.page_width, s.page_height = Cm(21), Cm(29.7); s.left_margin = s.right_margin = Cm(2.2); s.top_margin = Cm(2.0); s.bottom_margin = Cm(1.8)
st = d.styles["Normal"]; st.font.name = FONT; st.font.size = Pt(10.5); st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
def fnt(r, size=10.5, bold=False, color=INK):
    r.font.name = FONT; r.font.size = Pt(size); r.font.bold = bold; r.font.color.rgb = color
    rPr = r._r.get_or_add_rPr(); rf = rPr.find(qn("w:rFonts"))
    if rf is None: rf = OxmlElement("w:rFonts"); rPr.insert(0, rf)
    for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"): rf.set(qn(a), FONT)
def runs(p, text, size=10.5, color=INK, bold=False):
    for part in re.split(r"(\*\*[^*]+\*\*)", text):
        if not part: continue
        b = part.startswith("**") and part.endswith("**")
        r = p.add_run(part[2:-2] if b else part.replace("`", "")); fnt(r, size, bold or b, color)
def para(text, size=10.5, after=3, before=0, color=INK, bold=False, indent=None, hang=None, keep=False):
    p = d.add_paragraph(); pf = p.paragraph_format; pf.space_after = Pt(after); pf.space_before = Pt(before); pf.line_spacing = 1.45; pf.keep_with_next = keep
    if indent is not None: pf.left_indent = Cm(indent)
    if hang is not None: pf.first_line_indent = Cm(-hang)
    runs(p, text, size, color, bold); return p
def shade(c, fill):
    tcPr = c._tc.get_or_add_tcPr(); sh = OxmlElement("w:shd"); sh.set(qn("w:val"), "clear"); sh.set(qn("w:color"), "auto"); sh.set(qn("w:fill"), fill); tcPr.append(sh)
lines = open(sys.argv[1], encoding="utf-8").read().split("\n"); i = 0
while i < len(lines):
    ln = lines[i]
    if ln.startswith("|"):
        rows = []
        while i < len(lines) and lines[i].startswith("|"):
            cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
            if not all(re.fullmatch(r":?-+:?", c) for c in cells): rows.append(cells)
            i += 1
        t = d.add_table(rows=len(rows), cols=len(rows[0])); t.style = "Table Grid"
        for ri, r in enumerate(rows):
            for ci, tx in enumerate(r):
                c = t.rows[ri].cells[ci]; p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(2); p.paragraph_format.space_before = Pt(2)
                runs(p, tx, 10, INK, ri == 0)
                if ri == 0: shade(c, "F4F0EA")
        para("", after=2); continue
    if ln.startswith("# "): para(ln[2:], 20, 6, 0, INK, True, keep=True)
    elif ln.startswith("## "): para(ln[3:], 13.5, 4, 10, RED, True, keep=True)
    elif ln.strip() == "": pass
    elif re.match(r"^- ", ln): para("•  " + ln[2:], indent=0.9, hang=0.5, after=2)
    elif re.match(r"^\d+\. ", ln): m = re.match(r"^(\d+\. )(.*)", ln); para(m.group(1) + m.group(2), indent=0.9, hang=0.6, after=2)
    elif ln.startswith("  - "): para("–  " + ln[4:], indent=1.5, hang=0.5, after=1)
    elif re.match(r"^\*\*.+\*\*$", ln.strip()): para(ln.strip(), 11.5, 3, 8, INK, False, keep=True)
    else: para(ln)
    i += 1
d.save(sys.argv[2])
