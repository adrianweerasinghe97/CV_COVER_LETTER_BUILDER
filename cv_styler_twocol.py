"""
cv_styler_twocol.py — two-column CV in the common AU/Seek template style.

Layout:
  - Blue header banner: name (large, white) + contact row (white)
  - Borderless 2-column table body:
      LEFT sidebar  -> Key skills, Education, Currently learning, Certifications
      RIGHT main    -> Summary, Experience (Career history), Projects

NOTE: two-column layouts carry ATS-parsing risk. Use this version for direct
human handoff (email, networking, careers fairs). Use the single-column
cv_styler.py for online portals that run ATS. See README notes.

Section routing is by header name (case-insensitive). Anything not recognised
as a sidebar section defaults to the main column.
"""

import re
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.shared import Pt, RGBColor, Inches
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# palette
BANNER_BLUE = "6E8FB5"      # header banner fill
ACCENT = RGBColor(0x20, 0x20, 0x20)   # black section headers (like the template)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
DARK = RGBColor(0x20, 0x20, 0x20)
GREY = RGBColor(0x80, 0x80, 0x80)     # dates / muted text

BODY_FONT = "Calibri"

NAME_SIZE = 24
CONTACT_SIZE = 9.5
SECTION_SIZE = 13
TITLE_SIZE = 10.5
BODY_SIZE = 10

SIDEBAR_SECTIONS = {
    "key skills", "skills", "education", "currently learning",
    "certifications", "interests", "references",
}

DATE_RE = re.compile(
    r"((?:[A-Z][a-z]+ )?\d{4}\s*[–-]\s*(?:Present|(?:[A-Z][a-z]+ )?\d{4})|Present)"
)


def _shade(cell_or_para_element, fill):
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    cell_or_para_element.append(shd)


def _no_table_borders(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "none")
        e.set(qn("w:sz"), "0")
        borders.append(e)
    tblPr.append(borders)


def _spacing(p, before=0, after=0, line=None):
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if line is not None:
        pf.line_spacing = line


def _rule(paragraph, color="BBBBBB", size=6):
    pPr = paragraph._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), color)
    pbdr.append(bottom)
    pPr.append(pbdr)


def _inline(paragraph, text, size=BODY_SIZE, color=DARK, bold=False, italic=False):
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    pieces = []
    for m in pattern.finditer(text):
        if m.start() > pos:
            pieces.append((text[pos:m.start()], bold, italic))
        tok = m.group(0)
        if tok.startswith("**"):
            pieces.append((tok[2:-2], True, italic))
        else:
            pieces.append((tok[1:-1], bold, True))
        pos = m.end()
    if pos < len(text):
        pieces.append((text[pos:], bold, italic))
    if not pieces:
        pieces = [(text, bold, italic)]
    for content, b, i in pieces:
        run = paragraph.add_run(content)
        run.font.name = BODY_FONT
        run.font.size = Pt(size)
        run.font.color.rgb = color
        run.bold = b
        run.italic = i


def _parse_sections(lines):
    """Return (name, contact_lines, sections) where sections is a list of
    (title, [body_lines])."""
    i = 0
    while i < len(lines) and not lines[i].strip():
        i += 1

    name = ""
    if i < len(lines) and lines[i].startswith("# "):
        name = lines[i][2:].strip()
        i += 1

    contact = []
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln.startswith("## ") or ln.startswith(">"):
            break
        contact.append(re.sub(r"^[-*+]\s+", "", ln))
        i += 1

    sections = []
    current_title = None
    current_body = []
    while i < len(lines):
        ln = lines[i].rstrip()
        if ln.strip().startswith("## "):
            if current_title is not None:
                sections.append((current_title, current_body))
            current_title = ln.strip()[3:].strip()
            current_body = []
        else:
            if current_title is not None:
                current_body.append(ln)
        i += 1
    if current_title is not None:
        sections.append((current_title, current_body))

    return name, contact, sections


def _render_section(container, title, body_lines, sidebar=False):
    sec = container.add_paragraph()
    _spacing(sec, before=10 if not sidebar else 8, after=3, line=1.0)
    r = sec.add_run(title)
    r.font.name = BODY_FONT
    r.font.size = Pt(SECTION_SIZE if not sidebar else SECTION_SIZE - 1)
    r.font.bold = True
    r.font.color.rgb = ACCENT
    _rule(sec)

    for raw in body_lines:
        line = raw.strip()
        if not line:
            continue

        if line.startswith("### "):
            title_text = line[4:].strip()
            m = DATE_RE.search(title_text)
            tp = container.add_paragraph()
            _spacing(tp, before=6, after=0, line=1.0)
            if m:
                left = title_text[:m.start()].rstrip(" —-•|").strip()
                _inline(tp, left, size=TITLE_SIZE, bold=True)
                dp = container.add_paragraph()
                _spacing(dp, before=0, after=1, line=1.0)
                dr = dp.add_run(m.group(1).strip())
                dr.font.name = BODY_FONT
                dr.font.size = Pt(BODY_SIZE - 0.5)
                dr.font.color.rgb = GREY
                dr.bold = True
            else:
                _inline(tp, title_text, size=TITLE_SIZE, bold=True)
            continue

        if line.startswith("#### "):
            p = container.add_paragraph()
            _spacing(p, before=2, after=0)
            _inline(p, line[5:].strip(), size=BODY_SIZE, bold=True)
            continue

        if line.startswith("> "):
            p = container.add_paragraph()
            _spacing(p, before=1, after=3, line=1.15)
            _inline(p, line[2:].strip(), size=BODY_SIZE)
            continue

        bullet = re.match(r"^[-*+]\s+(.*)", line)
        if bullet:
            p = container.add_paragraph(style="List Bullet")
            _spacing(p, before=0, after=1, line=1.05)
            _inline(p, bullet.group(1), size=BODY_SIZE)
            continue

        p = container.add_paragraph()
        _spacing(p, before=0, after=2, line=1.15)
        _inline(p, line, size=BODY_SIZE)


def convert_markdown_to_twocol_docx(md_path: Path):
    md_path = Path(md_path)
    if not md_path.exists():
        return None
    docx_path = md_path.with_suffix(".docx")

    doc = Document()
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(0.0)      # banner goes edge to edge at top
    section.bottom_margin = Inches(0.5)
    section.left_margin = Inches(0.5)
    section.right_margin = Inches(0.5)

    normal = doc.styles["Normal"]
    normal.font.name = BODY_FONT
    normal.font.size = Pt(BODY_SIZE)

    lines = md_path.read_text(encoding="utf-8").splitlines()
    name, contact, sections = _parse_sections(lines)

    # ---- header banner (single-cell shaded table, full width) ----
    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    banner.autofit = False
    bcell = banner.cell(0, 0)
    bcell.width = Inches(7.5)
    _shade(bcell._tc.get_or_add_tcPr(), BANNER_BLUE)
    # vertical padding inside banner
    namep = bcell.paragraphs[0]
    namep.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _spacing(namep, before=10, after=2)
    nr = namep.add_run(name)
    nr.font.name = BODY_FONT
    nr.font.size = Pt(NAME_SIZE)
    nr.bold = True
    nr.font.color.rgb = WHITE

    cp = bcell.add_paragraph()
    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _spacing(cp, before=0, after=10)
    joined = "   |   ".join(c for c in contact if c)
    cr = cp.add_run(joined)
    cr.font.name = BODY_FONT
    cr.font.size = Pt(CONTACT_SIZE)
    cr.font.color.rgb = WHITE

    # spacer
    sp = doc.add_paragraph()
    _spacing(sp, before=0, after=4)

    # ---- two-column body table ----
    body = doc.add_table(rows=1, cols=2)
    body.alignment = WD_TABLE_ALIGNMENT.CENTER
    body.autofit = False
    _no_table_borders(body)
    left_cell = body.cell(0, 0)
    right_cell = body.cell(0, 1)
    left_cell.width = Inches(2.4)
    right_cell.width = Inches(5.1)

    # clear default empty paragraph in each cell
    left_cell.paragraphs[0].text = ""
    right_cell.paragraphs[0].text = ""

    for title, bodylines in sections:
        if title.strip().lower() in SIDEBAR_SECTIONS:
            _render_section(left_cell, title, bodylines, sidebar=True)
        else:
            _render_section(right_cell, title, bodylines, sidebar=False)

    doc.save(docx_path)
    return docx_path


if __name__ == "__main__":
    import sys
    print("Saved:", convert_markdown_to_twocol_docx(Path(sys.argv[1])))
