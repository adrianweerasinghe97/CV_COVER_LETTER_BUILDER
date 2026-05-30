"""
cv_styler.py — turns a structured CV markdown file into a polished, single-column,
ATS-safe Word document. Single column is deliberate (multi-column breaks ATS parsers).

The styling target: clean header block, section headers with a coloured bottom rule,
right-aligned dates beside role/project titles, comfortable spacing.

Markdown conventions this expects (matches what the agent produces):
    # Name                          -> document title (header block)
    Contact line(s) immediately after the H1, before the first H2
    ## Section                      -> section header with rule (SUMMARY, EXPERIENCE...)
    ### Title @ Dates               -> role/project; text after the LAST " — " or " @ "
                                       that looks like a date range becomes right-aligned
    > quote                         -> italic block (summary paragraph)
    - bullet                        -> bullet list
    **bold** / *italic*             -> inline formatting
"""

import re
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.enum.section import WD_SECTION
from docx.shared import Pt, RGBColor, Inches, Twips
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ---- palette / type scale -------------------------------------------------
NAME_SIZE = 24
SECTION_SIZE = 11.5
TITLE_SIZE = 11
BODY_SIZE = 10.5
CONTACT_SIZE = 9.5

ACCENT = RGBColor(0x1A, 0x3C, 0x5E)      # deep navy for name + section headers
RULE_GREY = "C8C8C8"                       # subtle grey for section rules
DARK = RGBColor(0x26, 0x26, 0x26)         # near-black body text
GREY = RGBColor(0x70, 0x70, 0x70)         # contact line / dates

BODY_FONT = "Calibri"
HEADING_FONT = "Calibri"


# date range detector, e.g. "January 2024 – January 2025", "Present", "2021 - 2022"
DATE_RE = re.compile(
    r"((?:[A-Z][a-z]+ )?\d{4}\s*[–-]\s*(?:Present|(?:[A-Z][a-z]+ )?\d{4})|Present)"
)


def _set_cell_or_para_spacing(paragraph, before=0, after=0, line=None):
    pf = paragraph.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if line is not None:
        pf.line_spacing = line


def _add_bottom_border(paragraph, color="C8C8C8", size=4):
    """Add a bottom border rule to a paragraph (used under section headers)."""
    p = paragraph._p
    pPr = p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), "3")
    bottom.set(qn("w:color"), color)
    pbdr.append(bottom)
    pPr.append(pbdr)


def _letter_spacing(run, twips):
    """Apply character spacing (in twips) to a run for a refined header look."""
    rPr = run._element.get_or_add_rPr()
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:val"), str(twips))
    rPr.append(spacing)


def _inline(paragraph, text, size=BODY_SIZE, color=DARK, bold=False, italic=False):
    """Add runs to a paragraph, parsing **bold** and *italic*."""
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


def _title_with_dates(doc, title_text):
    """Add a role/project title. If a trailing date range is detected, right-align it
    on the same line using a right tab stop."""
    m = DATE_RE.search(title_text)
    para = doc.add_paragraph()
    _set_cell_or_para_spacing(para, before=6, after=1, line=1.0)

    if m:
        dates = m.group(1).strip()
        left = title_text[:m.start()].rstrip(" —-•|").strip()
        # right tab stop at the content width (US Letter, 1" margins -> 6.5")
        tab_stops = para.paragraph_format.tab_stops
        tab_stops.add_tab_stop(Inches(6.5), WD_TAB_ALIGNMENT.RIGHT)
        _inline(para, left, size=TITLE_SIZE, color=DARK, bold=True)
        run = para.add_run("\t" + dates)
        run.font.name = BODY_FONT
        run.font.size = Pt(BODY_SIZE)
        run.font.color.rgb = GREY
        run.italic = True
    else:
        _inline(para, title_text, size=TITLE_SIZE, color=DARK, bold=True)


def convert_markdown_to_styled_docx(md_path: Path):
    md_path = Path(md_path)
    if not md_path.exists():
        return None

    docx_path = md_path.with_suffix(".docx")
    doc = Document()

    # page geometry: US Letter, 0.8" margins for a tighter, modern look
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(0.7)
    section.bottom_margin = Inches(0.7)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)

    normal = doc.styles["Normal"]
    normal.font.name = BODY_FONT
    normal.font.size = Pt(BODY_SIZE)
    normal.font.color.rgb = DARK

    lines = md_path.read_text(encoding="utf-8").splitlines()

    # ---- header block: H1 name + following non-empty lines until first H2 ----
    i = 0
    # skip leading blanks
    while i < len(lines) and not lines[i].strip():
        i += 1

    if i < len(lines) and lines[i].startswith("# "):
        name = lines[i][2:].strip()
        namep = doc.add_paragraph()
        _set_cell_or_para_spacing(namep, before=0, after=2, line=1.0)
        run = namep.add_run(name)
        run.font.name = HEADING_FONT
        run.font.size = Pt(NAME_SIZE)
        run.font.bold = True
        run.font.color.rgb = ACCENT
        i += 1

        # contact lines: everything up to the first blank line or first H2/quote
        contact_bits = []
        while i < len(lines):
            ln = lines[i].strip()
            if not ln or ln.startswith("## ") or ln.startswith(">"):
                break
            # strip markdown bullet if present
            ln = re.sub(r"^[-*+]\s+", "", ln)
            contact_bits.append(ln)
            i += 1
        if contact_bits:
            cp = doc.add_paragraph()
            _set_cell_or_para_spacing(cp, before=0, after=8, line=1.0)
            joined = "  •  ".join(b for b in contact_bits if b)
            r = cp.add_run(joined)
            r.font.name = BODY_FONT
            r.font.size = Pt(CONTACT_SIZE)
            r.font.color.rgb = GREY

    # ---- body ----
    while i < len(lines):
        raw = lines[i].rstrip()
        line = raw.strip()
        i += 1

        if not line:
            continue

        if line.startswith("## "):
            sec = doc.add_paragraph()
            _set_cell_or_para_spacing(sec, before=11, after=3, line=1.0)
            r = sec.add_run(line[3:].strip().upper())
            r.font.name = HEADING_FONT
            r.font.size = Pt(SECTION_SIZE)
            r.font.bold = True
            r.font.color.rgb = ACCENT
            _letter_spacing(r, 40)
            _add_bottom_border(sec, color=RULE_GREY, size=4)
            continue

        if line.startswith("### "):
            _title_with_dates(doc, line[4:].strip())
            continue

        if line.startswith("#### "):
            p = doc.add_paragraph()
            _set_cell_or_para_spacing(p, before=3, after=1)
            _inline(p, line[5:].strip(), size=BODY_SIZE, bold=True)
            continue

        if line.startswith("> "):
            p = doc.add_paragraph()
            _set_cell_or_para_spacing(p, before=1, after=4, line=1.1)
            _inline(p, line[2:].strip(), size=BODY_SIZE, color=DARK, italic=True)
            continue

        bullet = re.match(r"^[-*+]\s+(.*)", line)
        if bullet:
            p = doc.add_paragraph(style="List Bullet")
            _set_cell_or_para_spacing(p, before=0, after=1, line=1.05)
            _inline(p, bullet.group(1), size=BODY_SIZE)
            continue

        num = re.match(r"^\d+\.\s+(.*)", line)
        if num:
            p = doc.add_paragraph(style="List Number")
            _set_cell_or_para_spacing(p, before=0, after=1, line=1.05)
            _inline(p, num.group(1), size=BODY_SIZE)
            continue

        # plain paragraph
        p = doc.add_paragraph()
        _set_cell_or_para_spacing(p, before=0, after=3, line=1.1)
        _inline(p, line, size=BODY_SIZE)

    doc.save(docx_path)
    return docx_path


if __name__ == "__main__":
    import sys
    out = convert_markdown_to_styled_docx(Path(sys.argv[1]))
    print("Saved:", out)
