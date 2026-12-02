"""
TranslateMe – Final Publication-Grade Word Report Generator
Uses python-docx 1.2.0 to produce a polished, SRM University-AP style .docx
matching the user-provided reference content exactly.
"""

from pathlib import Path
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_ORIENTATION
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn
import copy

# ── Paths ────────────────────────────────────────────────────────────────────
OUT   = Path("report/TranslateMe_Final_Report.docx")
FIGS  = Path("report/figures")

# ── Brand Colours ─────────────────────────────────────────────────────────────
NAVY      = RGBColor(0x1E, 0x3A, 0x8A)   # section headings
DARK_NAVY = RGBColor(0x0F, 0x17, 0x2A)   # chapter headings
TEAL      = RGBColor(0x0E, 0x74, 0x90)   # sub-sub headings
GRAY      = RGBColor(0x47, 0x55, 0x69)   # captions / notes
BLACK     = RGBColor(0x0F, 0x17, 0x2A)   # body text
HDR_BG    = "1E3A8A"                     # table header fill (hex)
ROW1_BG   = "EFF6FF"                     # alt row 1
ROW2_BG   = "FFFFFF"                     # alt row 2

# ── Helpers ───────────────────────────────────────────────────────────────────

def shade_cell(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd  = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{hex_color}"/>')
    tcPr.append(shd)

def set_cell_border(cell, **edges):
    tcPr     = cell._tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for side in ("top","left","bottom","right","insideH","insideV"):
        d = edges.get(side)
        el = OxmlElement(f"w:{side}")
        if d:
            el.set(qn("w:val"),   d.get("val",   "single"))
            el.set(qn("w:sz"),    str(d.get("sz", 4)))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), d.get("color", "auto"))
        else:
            el.set(qn("w:val"), "none")
        tcBorders.append(el)
    tcPr.append(tcBorders)

def cell_margins(cell, top=100, bottom=100, left=120, right=120):
    tcPr  = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>')
    tcPr.append(tcMar)

def set_col_width(cell, inches):
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcW  = OxmlElement("w:tcW")
    tcW.set(qn("w:w"),    str(int(inches * 1440)))
    tcW.set(qn("w:type"), "dxa")
    tcPr.append(tcW)

def add_run(para, text, bold=False, italic=False, size=12,
            color=BLACK, font="Times New Roman"):
    r = para.add_run(text)
    r.bold         = bold
    r.italic       = italic
    r.font.name    = font
    r.font.size    = Pt(size)
    r.font.color.rgb = color
    return r

def fmt_para(para, align=WD_ALIGN_PARAGRAPH.LEFT,
             space_before=0, space_after=6, line_spacing=1.3):
    pf = para.paragraph_format
    pf.alignment       = align
    pf.space_before    = Pt(space_before)
    pf.space_after     = Pt(space_after)
    pf.line_spacing    = line_spacing

def add_body(doc, text, justify=True, sb=0, sa=6):
    p = doc.add_paragraph()
    fmt_para(p,
             align=WD_ALIGN_PARAGRAPH.JUSTIFY if justify else WD_ALIGN_PARAGRAPH.LEFT,
             space_before=sb, space_after=sa, line_spacing=1.3)
    add_run(p, text, size=12, color=BLACK)
    return p

def add_body_mixed(doc, parts, justify=True, sb=0, sa=6):
    """parts = list of (text, bold, italic, size, color)"""
    p = doc.add_paragraph()
    fmt_para(p,
             align=WD_ALIGN_PARAGRAPH.JUSTIFY if justify else WD_ALIGN_PARAGRAPH.LEFT,
             space_before=sb, space_after=sa, line_spacing=1.3)
    for text, bold, italic, size, color in parts:
        add_run(p, text, bold=bold, italic=italic, size=size, color=color)
    return p

def add_bullet(doc, bold_part, rest, indent=0.3, sb=1, sa=4):
    p = doc.add_paragraph()
    fmt_para(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=sb, space_after=sa, line_spacing=1.25)
    p.paragraph_format.left_indent       = Inches(indent)
    p.paragraph_format.first_line_indent = Inches(-0.18)
    add_run(p, "• ", bold=False, size=12, color=NAVY)
    if bold_part:
        add_run(p, bold_part, bold=True, size=12, color=BLACK)
    add_run(p, rest, size=12, color=BLACK)
    return p

def add_numbered_obj(doc, num, bold_part, rest, sb=2, sa=5):
    p = doc.add_paragraph()
    fmt_para(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=sb, space_after=sa, line_spacing=1.25)
    p.paragraph_format.left_indent       = Inches(0.3)
    p.paragraph_format.first_line_indent = Inches(-0.3)
    add_run(p, f"{num}. ", bold=True, size=12, color=NAVY)
    add_run(p, bold_part, bold=True, size=12, color=BLACK)
    add_run(p, rest, size=12, color=BLACK)
    return p

def chapter_heading(doc, text, page_break=True):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    fmt_para(p, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=4, space_after=14)
    p.paragraph_format.keep_with_next = True
    # decorative top rule via paragraph border
    pPr  = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    top  = OxmlElement("w:top")
    top.set(qn("w:val"),   "single")
    top.set(qn("w:sz"),    "12")
    top.set(qn("w:space"), "4")
    top.set(qn("w:color"), "1E3A8A")
    pBdr.append(top)
    pPr.append(pBdr)
    add_run(p, text, bold=True, size=18, color=DARK_NAVY)
    return p

def section_heading(doc, text, sb=14, sa=6):
    p = doc.add_paragraph()
    fmt_para(p, space_before=sb, space_after=sa)
    p.paragraph_format.keep_with_next = True
    add_run(p, text, bold=True, size=14, color=NAVY)
    return p

def subsection_heading(doc, text, sb=10, sa=4):
    p = doc.add_paragraph()
    fmt_para(p, space_before=sb, space_after=sa)
    p.paragraph_format.keep_with_next = True
    add_run(p, text, bold=True, size=12, color=TEAL)
    return p

def subsubsection_heading(doc, text, sb=8, sa=3):
    p = doc.add_paragraph()
    fmt_para(p, space_before=sb, space_after=sa)
    p.paragraph_format.keep_with_next = True
    r = add_run(p, text, bold=True, italic=True, size=12, color=BLACK)
    return p

def add_equation(doc, eq_text, label=""):
    t = doc.add_table(rows=1, cols=2)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit   = False
    c_eq  = t.cell(0, 0)
    c_lbl = t.cell(0, 1)
    set_col_width(c_eq,  5.5)
    set_col_width(c_lbl, 1.0)
    cell_margins(c_eq,  top=60, bottom=60, left=100, right=60)
    cell_margins(c_lbl, top=60, bottom=60, left=40,  right=60)
    shade_cell(c_eq,  "F8FAFC")
    shade_cell(c_lbl, "F8FAFC")
    set_cell_border(c_eq,
        top=    {"val":"single","sz":"4","color":"CBD5E1"},
        bottom= {"val":"single","sz":"4","color":"CBD5E1"},
        left=   {"val":"single","sz":"8","color":"1E3A8A"})
    set_cell_border(c_lbl,
        top=    {"val":"single","sz":"4","color":"CBD5E1"},
        bottom= {"val":"single","sz":"4","color":"CBD5E1"},
        right=  {"val":"single","sz":"4","color":"CBD5E1"})

    p_eq = c_eq.paragraphs[0]
    p_eq.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(p_eq, eq_text, italic=True, size=11, color=NAVY, font="Cambria Math")

    p_lb = c_lbl.paragraphs[0]
    p_lb.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_run(p_lb, label, bold=True, size=10, color=GRAY)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(2)
    sp.paragraph_format.space_after  = Pt(6)

def add_figure(doc, fname, caption, width=6.4):
    fp = FIGS / fname
    if not fp.exists():
        print(f"  [WARN] figure not found: {fp}")
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after  = Pt(4)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(fp), width=Inches(width))

    pc = doc.add_paragraph()
    pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pc.paragraph_format.space_before = Pt(2)
    pc.paragraph_format.space_after  = Pt(14)
    parts = caption.split(":", 1)
    if len(parts) == 2:
        add_run(pc, parts[0]+":", bold=True, size=10, color=BLACK)
        add_run(pc, parts[1], italic=True, size=10, color=GRAY)
    else:
        add_run(pc, caption, bold=True, size=10, color=BLACK)

def add_code_block(doc, lines):
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit   = False
    cell = t.cell(0, 0)
    set_col_width(cell, 6.5)
    cell_margins(cell, top=120, bottom=120, left=200, right=120)
    shade_cell(cell, "F1F5F9")
    set_cell_border(cell,
        top=   {"val":"single","sz":"8","color":"1E3A8A"},
        bottom={"val":"single","sz":"8","color":"1E3A8A"},
        left=  {"val":"single","sz":"12","color":"2563EB"},
        right= {"val":"single","sz":"4","color":"CBD5E1"})
    for i, line in enumerate(lines):
        if i == 0:
            p = cell.paragraphs[0]
        else:
            p = cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after  = Pt(0)
        p.paragraph_format.line_spacing = 1.1
        add_run(p, line, size=9, color=BLACK, font="Consolas")
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(2)
    sp.paragraph_format.space_after  = Pt(8)

def add_algorithm(doc, number, title, require, steps):
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit   = False
    cell = t.cell(0, 0)
    set_col_width(cell, 6.5)
    cell_margins(cell, top=140, bottom=140, left=180, right=120)
    shade_cell(cell, "F8FAFC")
    set_cell_border(cell,
        top=   {"val":"single","sz":"12","color":"1E3A8A"},
        bottom={"val":"single","sz":"12","color":"1E3A8A"},
        left=  {"val":"single","sz":"8","color":"2563EB"},
        right= {"val":"single","sz":"4","color":"CBD5E1"})

    # Title
    p0 = cell.paragraphs[0]
    p0.paragraph_format.space_before = Pt(2)
    p0.paragraph_format.space_after  = Pt(4)
    add_run(p0, f"Algorithm {number}: ", bold=True, size=11, color=NAVY)
    add_run(p0, title, bold=True, size=11, color=BLACK)

    # Require
    pr = cell.add_paragraph()
    pr.paragraph_format.space_before = Pt(2)
    pr.paragraph_format.space_after  = Pt(6)
    add_run(pr, "Require: ", bold=True, size=10, color=BLACK)
    add_run(pr, require, italic=True, size=10, color=GRAY)

    # Steps
    for i, step in enumerate(steps, 1):
        ps = cell.add_paragraph()
        ps.paragraph_format.space_before  = Pt(1)
        ps.paragraph_format.space_after   = Pt(1)
        ps.paragraph_format.left_indent   = Inches(0.25)
        add_run(ps, f"{i:2d}: ", bold=True, size=9.5, color=TEAL, font="Consolas")
        add_run(ps, step, size=10, color=BLACK)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(2)
    sp.paragraph_format.space_after  = Pt(10)


def add_table(doc, caption, headers, rows, col_widths,
              header_color=HDR_BG, aligns=None):
    # Caption
    pc = doc.add_paragraph()
    pc.paragraph_format.space_before = Pt(12)
    pc.paragraph_format.space_after  = Pt(4)
    pc.paragraph_format.keep_with_next = True
    parts = caption.split(":", 1)
    if len(parts) == 2:
        add_run(pc, parts[0]+":", bold=True, size=10.5, color=BLACK)
        add_run(pc, parts[1], italic=True, size=10.5, color=BLACK)
    else:
        add_run(pc, caption, bold=True, size=10.5, color=BLACK)

    n_cols = len(headers)
    n_rows = len(rows) + 1
    t = doc.add_table(rows=n_rows, cols=n_cols)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit   = False

    # Header row
    hrow = t.rows[0]
    for ci, hdr in enumerate(headers):
        cell = hrow.cells[ci]
        set_col_width(cell, col_widths[ci])
        cell_margins(cell, top=100, bottom=100, left=120, right=100)
        shade_cell(cell, header_color)
        set_cell_border(cell,
            top=   {"val":"single","sz":"12","color":"1E3A8A"},
            bottom={"val":"single","sz":"10","color":"1E3A8A"},
            left=  {"val":"single","sz":"4","color":"CBD5E1"},
            right= {"val":"single","sz":"4","color":"CBD5E1"})
        p = cell.paragraphs[0]
        al = aligns[ci] if aligns else WD_ALIGN_PARAGRAPH.LEFT
        p.alignment = al
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after  = Pt(0)
        add_run(p, hdr, bold=True, size=9.5, color=RGBColor(0xFF, 0xFF, 0xFF))

    # Data rows
    for ri, row_data in enumerate(rows):
        is_last = ri == len(rows) - 1
        bg = ROW1_BG if ri % 2 == 0 else ROW2_BG
        trow = t.rows[ri + 1]
        for ci, val in enumerate(row_data):
            cell = trow.cells[ci]
            set_col_width(cell, col_widths[ci])
            cell_margins(cell, top=80, bottom=80, left=120, right=100)
            if bg != "FFFFFF":
                shade_cell(cell, bg)
            bottom_col = "1E3A8A" if is_last else "E2E8F0"
            bottom_sz  = "12"     if is_last else "4"
            set_cell_border(cell,
                bottom={"val":"single","sz":bottom_sz,"color":bottom_col},
                left=  {"val":"single","sz":"4","color":"E2E8F0"},
                right= {"val":"single","sz":"4","color":"E2E8F0"})
            p = cell.paragraphs[0]
            al = aligns[ci] if aligns else WD_ALIGN_PARAGRAPH.LEFT
            p.alignment = al
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after  = Pt(0)
            is_summary = any(x in str(row_data[0]) for x in ["Mean","Total","—"])
            add_run(p, str(val), bold=is_summary, size=9.5, color=BLACK)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(2)
    sp.paragraph_format.space_after  = Pt(10)


def add_page_numbers(doc):
    section = doc.sections[0]
    footer  = section.footer
    p       = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.clear()
    r = p.add_run()
    r.font.name  = "Times New Roman"
    r.font.size  = Pt(10)
    r.font.color.rgb = GRAY
    for tag, text in [
        ("begin", None),
        ("instrText", " PAGE "),
        ("separate", None),
        ("end", None)
    ]:
        el = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="{tag}"/>') \
             if tag != "instrText" else \
             parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>')
        r._r.append(el)

def add_header(doc, text):
    section = doc.sections[0]
    header  = section.header
    p       = header.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.clear()
    add_run(p, text, italic=True, size=9, color=GRAY)
    # bottom rule
    pPr  = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bot  = OxmlElement("w:bottom")
    bot.set(qn("w:val"),   "single")
    bot.set(qn("w:sz"),    "4")
    bot.set(qn("w:space"), "1")
    bot.set(qn("w:color"), "CBD5E1")
    pBdr.append(bot)
    pPr.append(pBdr)


# ══════════════════════════════════════════════════════════════════════════════
# BUILD DOCUMENT
# ══════════════════════════════════════════════════════════════════════════════
def build():
    doc = Document()

    # Page setup
    for sec in doc.sections:
        sec.top_margin    = Cm(2.54)
        sec.bottom_margin = Cm(2.54)
        sec.left_margin   = Cm(2.54)
        sec.right_margin  = Cm(2.54)

    # Default style
    n_style = doc.styles["Normal"]
    n_style.font.name  = "Times New Roman"
    n_style.font.size  = Pt(12)
    n_style.paragraph_format.line_spacing = 1.3

    add_page_numbers(doc)
    add_header(doc, "TranslateMe – B.Tech Project Report | SRM University-AP | November 2026")

    # ── TITLE PAGE ──────────────────────────────────────────────────────────
    p = doc.add_paragraph()
    fmt_para(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=20, space_after=16)
    add_run(p,
        "TRANSLATEME: A PURE-PYTORCH MULTILINGUAL NEURAL MACHINE\n"
        "TRANSLATION SYSTEM WITH MODERN TRANSFORMER PRIMITIVES\n"
        "AND DETERMINISTIC RESUMABLE TRAINING",
        bold=True, size=16, color=DARK_NAVY)

    p = doc.add_paragraph()
    fmt_para(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=10, space_after=4)
    add_run(p,
        "Project Report Submitted to the\n"
        "SRM University-AP, Andhra Pradesh\n"
        "for the partial fulfillment of the requirements to award the degree of",
        size=11, color=GRAY)

    p = doc.add_paragraph()
    fmt_para(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=12, space_after=4)
    add_run(p,
        "Bachelor of Technology\nin\nComputer Science & Engineering",
        bold=True, size=14, color=DARK_NAVY)

    p = doc.add_paragraph()
    fmt_para(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=4)
    add_run(p, "School of Engineering & Sciences", size=12, color=GRAY)

    p = doc.add_paragraph()
    fmt_para(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=16, space_after=4)
    add_run(p, "Submitted by", italic=True, size=11, color=GRAY)

    p = doc.add_paragraph()
    fmt_para(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=16)
    add_run(p, "Ratan Raj (AP23110010515)\nHarsh Kumar", bold=True, size=13, color=DARK_NAVY)

    # Bordered crest box
    bx = doc.add_table(rows=1, cols=1)
    bx.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = bx.cell(0,0)
    set_col_width(bc, 4.5)
    cell_margins(bc, top=160, bottom=160, left=200, right=200)
    shade_cell(bc, "F0F4FF")
    set_cell_border(bc,
        top=  {"val":"double","sz":"6","color":"1E3A8A"},
        bottom={"val":"double","sz":"6","color":"1E3A8A"},
        left= {"val":"double","sz":"6","color":"1E3A8A"},
        right={"val":"double","sz":"6","color":"1E3A8A"})
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(bp, "Under the Guidance of\n", italic=True, size=10, color=GRAY)
    add_run(bp, "[Project Guide Name]\n", bold=True, size=12, color=DARK_NAVY)
    add_run(bp, "Assistant Professor\nDepartment of Computer Science & Engineering\nSRM University-AP",
            size=10, color=GRAY)

    p = doc.add_paragraph()
    fmt_para(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=20, space_after=0)
    add_run(p,
        "Department of Computer Science & Engineering\n"
        "SRM University-AP\n"
        "Neerukonda, Mangalagiri, Guntur\n"
        "Amaravati, Andhra Pradesh – 522 240\n"
        "November 2026",
        bold=True, size=11, color=DARK_NAVY)

    # ── DECLARATION ─────────────────────────────────────────────────────────
    chapter_heading(doc, "DECLARATION")
    add_body(doc,
        "I/We undersigned hereby declare that the project report TranslateMe: A Pure-PyTorch "
        "Multilingual Neural Machine Translation System with Modern Transformer Primitives and "
        "Deterministic Resumable Training submitted for partial fulfillment of the requirements "
        "for the award of the degree of Bachelor of Technology in the Department of Computer "
        "Science & Engineering, SRM University-AP, is a bonafide work done by us under the "
        "supervision of [Project Guide Name]. This submission represents our ideas in our own words "
        "and where ideas or words of others have been included, we have adequately and accurately "
        "cited and referenced the original sources. We also declare that we have adhered to ethics "
        "of academic honesty and integrity and have not misrepresented or fabricated any data or "
        "idea or fact or source in our submission. I/We understand that any violation of the above "
        "will be a cause for disciplinary action by the institute and/or the University and can also "
        "evoke penal action from the sources which have thus not been properly cited or from whom "
        "proper permission has not been obtained. This report has not previously formed the basis "
        "for the award of any degree of any other University or Institute.", sa=18)

    p = doc.add_paragraph()
    fmt_para(p, space_before=14, space_after=6)
    add_run(p, "Place : Amaravati                                        Date : November 2026",
            bold=True, size=11, color=BLACK)
    p = doc.add_paragraph(); fmt_para(p, space_before=18, space_after=6)
    add_run(p, "Name of student :  Ratan Raj", size=11, color=BLACK)
    p = doc.add_paragraph(); fmt_para(p, space_before=4, space_after=6)
    add_run(p, "Signature : ..........................................................................", size=11, color=BLACK)
    p = doc.add_paragraph(); fmt_para(p, space_before=14, space_after=6)
    add_run(p, "Name of student :  Harsh Kumar", size=11, color=BLACK)
    p = doc.add_paragraph(); fmt_para(p, space_before=4, space_after=6)
    add_run(p, "Signature : ..........................................................................", size=11, color=BLACK)

    # ── BONAFIDE CERTIFICATE ─────────────────────────────────────────────────
    chapter_heading(doc, "BONAFIDE CERTIFICATE")
    p = doc.add_paragraph()
    fmt_para(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=12)
    add_run(p,
        "DEPARTMENT OF COMPUTER SCIENCE & ENGINEERING\n"
        "SRM University-AP\n"
        "Neerukonda, Mangalagiri, Guntur\n"
        "Amaravati, Andhra Pradesh – 522 240",
        bold=True, size=12, color=DARK_NAVY)

    add_body(doc,
        "This is to certify that the report entitled TranslateMe: A Pure-PyTorch Multilingual Neural "
        "Machine Translation System with Modern Transformer Primitives and Deterministic Resumable "
        "Training submitted by Ratan Raj (AP23110010515) and Harsh Kumar to SRM University-AP in "
        "partial fulfillment of the requirements for the award of the Degree of Bachelor of Technology "
        "in the Department of Computer Science & Engineering is a bonafide record of the project work "
        "carried out under my guidance and supervision. This report in any form has not been submitted "
        "to any other University or Institute for any purpose.", sa=28)

    sig_tbl = doc.add_table(rows=4, cols=2)
    sig_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    sig_tbl.autofit   = False
    sig_labels = [
        ("Project Guide / Supervisor", "Head of the Department"),
        ("Name: [Project Guide Name]", "Name: [Head of Department Name]"),
        ("Signature: ..............................", "Signature: .............................."),
        ("Assistant Professor\nDept. of Computer Science & Engineering\nSRM University-AP",
         "Associate Professor & HoD\nDept. of Computer Science & Engineering\nSRM University-AP"),
    ]
    for ri, (l, r_) in enumerate(sig_labels):
        for ci, txt in enumerate([l, r_]):
            cell = sig_tbl.cell(ri, ci)
            set_col_width(cell, 3.25)
            cell_margins(cell, top=60, bottom=60, left=80, right=80)
            pg = cell.paragraphs[0]
            is_hdr = (ri == 0)
            add_run(pg, txt, bold=is_hdr, size=11, color=DARK_NAVY if is_hdr else BLACK)

    # ── ACKNOWLEDGMENT ───────────────────────────────────────────────────────
    chapter_heading(doc, "ACKNOWLEDGMENT")
    for para in [
        "We express our sincere gratitude to everyone who supported the completion of our project on "
        "TranslateMe: A Pure-PyTorch Multilingual Neural Machine Translation System with Modern "
        "Transformer Primitives and Deterministic Resumable Training in the Department of Computer "
        "Science & Engineering at SRM University-AP.",

        "Our deepest appreciation goes to our project guide, [Project Guide Name], Assistant Professor "
        "in the Department of Computer Science & Engineering, SRM University-AP, whose continuous "
        "technical feedback, critical review of our mathematical formulations, and insistence on "
        "rigorous zero-leakage empirical evaluation kept the research honest and reproducible from "
        "first principles.",

        "We also thank [Head of Department Name], Associate Professor & HoD, Department of Computer "
        "Science & Engineering, and the School of Engineering & Sciences, SRM University-AP, for "
        "providing the academic environment, computing infrastructure, and scholarly framework "
        "required to investigate deep sequence-to-sequence modeling and full-stack deployment.",

        "Finally, we are grateful to our peers, friends, and families for their encouragement and "
        "patience throughout the iterations of model scaling, cloud GPU checkpoint debugging, "
        "automated test engineering, and manuscript preparation.",
    ]:
        add_body(doc, para, sa=10)

    p = doc.add_paragraph()
    fmt_para(p, align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=24, space_after=0)
    add_run(p,
        "Ratan Raj (Reg. No. AP23110010515)\nHarsh Kumar\n"
        "Department of Computer Science & Engineering\nSRM University-AP, Amaravati",
        bold=True, size=11, color=DARK_NAVY)

    # ── ABSTRACT ─────────────────────────────────────────────────────────────
    chapter_heading(doc, "ABSTRACT")
    for para in [
        "Contemporary multilingual Neural Machine Translation (NMT) applications frequently wrap "
        "opaque, externally pretrained foundation checkpoints such as NLLB-200 or mBART, obscuring "
        "architectural ownership, training dynamics, and script-level tokenization behavior. This "
        "project presents TranslateMe, an end-to-end Multilingual NMT system implemented and trained "
        "completely from random parameter initialization in pure PyTorch across all 12 translation "
        "directions connecting English (en), Hindi (hi), Tamil (ta), and Telugu (te), without any "
        "pretrained weights or Hugging Face model classes.",

        "To resolve gradient degradation, attention logit spikes, and subword fragmentation across "
        "Indo-Aryan (Devanagari) and Dravidian (Tamil, Telugu) scripts, TranslateMe progresses from "
        "a classical 27.97M-parameter Post-LN Transformer baseline (Seq2SeqTransformer, reaching "
        "2.2957 validation loss on 183,314 pairs) to a modern 100M+-scale architecture "
        "(ModernSeq2SeqTransformer). The modern design integrates Pre-LN Root Mean Square "
        "Normalization (RMSNorm), Rotary Position Embeddings (RoPE), SwiGLU bilinear gated "
        "feed-forward networks, per-head QK-Norm, residual LayerScale (γ = 0.1), Gemma-2 logit "
        "soft-capping (±30.0), PyTorch fused Scaled Dot-Product Attention (SDPA), O(L) KV-cached "
        "decoding, and three-way tied embeddings.",

        "We specify both a balanced 111.72M (6E/6D, V = 16,384) TranslateMe-V2 variant and an "
        "asymmetric 113.29M (8E/4D, V = 24,576, d_model = 768, 12 heads) production model trained "
        "on cluster-isolated AI4Bharat Samanantar and OPUS Tatoeba corpora using a ByteLevel BPE "
        "tokenizer with canonical Unicode NFC normalization and <2lang> control tags.",

        "For preemptible Kaggle Dual Tesla T4 GPUs, we engineer a deterministic resumable "
        "Distributed Data Parallel (DDP) trainer (resumable_trainer.py and train_from_github.py) "
        "featuring pause.flag touch-file interruption, SIGINT/SIGTERM traps, atomic checkpointing, "
        "full optimizer/scaler/RNG restoration, and length-bucketed batching. Across 5 epochs "
        "(137,500 optimizer steps), the 113.29M model achieves a validation cross-entropy loss of "
        "1.0593 and attains a held-out mean chrF++ of 43.71 (up to 65.19 on hi→en) and mean "
        "SacreBLEU of 10.26 (up to 34.22 on hi→en) with 0.0% empty or repetitive outputs. The "
        "trained model is deployed via a containerized FastAPI, SQLite, PyMuPDF, and React 18 + "
        "TypeScript web platform exposing live cross-attention heatmaps, verified by 50/50 passing "
        "automated tests.",
    ]:
        add_body(doc, para, sa=10)

    # ── TABLE OF CONTENTS ────────────────────────────────────────────────────
    chapter_heading(doc, "CONTENTS")

    toc_entries = [
        ("ACKNOWLEDGMENT",                                                               "i",   False),
        ("ABSTRACT",                                                                     "ii",  False),
        ("LIST OF TABLES",                                                               "v",   False),
        ("LIST OF FIGURES",                                                              "vi",  False),
        ("1  Introduction to the Project",                                               "1",   True),
        ("    1.1  Background and Research Context",                                     "1",   False),
        ("    1.2  Problem Statement",                                                   "2",   False),
        ("    1.3  Project Objectives",                                                  "2",   False),
        ("    1.4  Scope and Report Organization",                                       "3",   False),
        ("2  Motivation and Significance",                                               "4",   True),
        ("    2.1  Script Heterogeneity and Subword Fertility",                          "4",   False),
        ("    2.2  Gradient Degradation and Attention Logit Explosion",                  "5",   False),
        ("    2.3  Fault Tolerance in Preemptible Cloud GPU Pipelines",                  "5",   False),
        ("    2.4  Interpretability and Full-Stack Deployment Accessibility",             "6",   False),
        ("3  Literature Survey",                                                         "7",   True),
        ("    3.1  Statistical MT to Seq2Seq Neural MT",                                 "7",   False),
        ("    3.2  Multilingual NMT and Language Control Tokens",                        "7",   False),
        ("    3.3  Modern Architectural Primitives",                                     "8",   False),
        ("    3.4  Subword Tokenization, Weight Tying, and Evaluation Standards",        "9",   False),
        ("    3.5  Summary of Research Gaps",                                            "9",   False),
        ("4  Design and Methodology",                                                    "10",  True),
        ("    4.1  Unified Multilingual Seq2Seq Formulation",                            "10",  False),
        ("    4.2  ByteLevel Multilingual Subword Tokenizer",                            "10",  False),
        ("    4.3  Classical 27.97M Baseline Architecture",                              "11",  False),
        ("    4.4  Modern 100M+ Transformer Architecture",                               "12",  False),
        ("    4.5  Deterministic Resumable Training Engine",                             "15",  False),
        ("    4.6  Autoregressive Beam Search Decoding and Cross-Attention Extraction",  "15",  False),
        ("5  Implementation Details",                                                    "17",  True),
        ("    5.1  Software Architecture and Repository Layout",                         "17",  False),
        ("    5.2  Step-by-Step Training and Inference Algorithms",                      "18",  False),
        ("    5.3  Architectural and Hyperparameter Specifications",                     "18",  False),
        ("    5.4  Full-Stack Web Application and Containerization",                     "18",  False),
        ("6  Hardware and Software Tools Used",                                          "22",  True),
        ("    6.1  Training and Inference Compute Environments",                         "22",  False),
        ("    6.2  Software Ecosystem and Core Libraries",                               "22",  False),
        ("    6.3  Verification and Reproducibility Framework",                          "22",  False),
        ("7  Results and Discussion",                                                    "24",  True),
        ("    7.1  Experimental Protocol and Dataset Partitioning",                      "24",  False),
        ("    7.2  Model Scaling and Convergence Analysis",                              "24",  False),
        ("    7.3  Multilingual Translation Quality and Subword Fertility Analysis",     "25",  False),
        ("    7.4  Ablation and Architectural Efficiency Analysis",                      "28",  False),
        ("    7.5  Software Verification and Test Suite Audit",                          "28",  False),
        ("8  Conclusion and Future Scope",                                               "30",  True),
        ("    8.1  Summary of Project Outcomes",                                         "30",  False),
        ("    8.2  Practical Engineering Applications",                                  "30",  False),
        ("    8.3  Current Limitations and Future Scope",                                "31",  False),
        ("REFERENCES",                                                                   "32",  True),
    ]
    for label, pg, is_chapter in toc_entries:
        p = doc.add_paragraph()
        fmt_para(p, space_before=1, space_after=2)
        col = DARK_NAVY if is_chapter else BLACK
        sz  = 11.5      if is_chapter else 11
        add_run(p, label, bold=is_chapter, size=sz, color=col)
        dots = " ." * max(2, int((68 - len(label)) / 2))
        add_run(p, f"{dots}  {pg}", size=10, color=GRAY)

    # ── LIST OF TABLES ───────────────────────────────────────────────────────
    section_heading(doc, "LIST OF TABLES", sb=16, sa=8)
    lot = [
        ("3.1", "Comparative synthesis of existing NMT approaches and TranslateMe resolutions", "9"),
        ("5.1", "Verified architectural, physical, and training specifications", "20"),
        ("6.1", "Software ecosystem, library versions, and module responsibilities", "23"),
        ("7.1", "Held-out 12-direction evaluation metrics (Beam k=2, MPS)", "26"),
        ("7.2", "Complete audit of all 50 automated tests", "29"),
    ]
    for num, title_, pg in lot:
        p = doc.add_paragraph()
        fmt_para(p, space_before=2, space_after=3)
        add_run(p, f"Table {num}  ", bold=True, size=10.5, color=DARK_NAVY)
        add_run(p, title_, size=10.5, color=BLACK)
        add_run(p, f"  {'.' * max(2, 60-len(title_)-len(num))}  {pg}", size=10.5, color=GRAY)

    section_heading(doc, "LIST OF FIGURES", sb=16, sa=8)
    lof = [
        ("4.1", "Classical Post-LN baseline vs. Modern 100M+ Pre-LN Transformer comparison", "12"),
        ("4.2", "Exact trainable parameter allocation across all six TranslateMe configurations", "14"),
        ("5.1", "End-to-end architecture: corpus, tokenizer, training, and FastAPI/React serving", "17"),
        ("7.1", "Empirical convergence over 137,500 steps and best validation loss per generation", "25"),
        ("7.2", "SacreBLEU and chrF++ across all 12 directions on the zero-overlap held-out set", "26"),
        ("7.3", "ByteLevel BPE fertility and cross-attention SVO-to-SOV alignment heatmap", "27"),
        ("7.4", "Per-direction latency vs. chrF++ and beam width trade-off ablation", "28"),
    ]
    for num, title_, pg in lof:
        p = doc.add_paragraph()
        fmt_para(p, space_before=2, space_after=3)
        add_run(p, f"Figure {num}  ", bold=True, size=10.5, color=DARK_NAVY)
        add_run(p, title_, size=10.5, color=BLACK)
        add_run(p, f"  {'.' * max(2, 55-len(title_)-len(num))}  {pg}", size=10.5, color=GRAY)

    # ═════════════════════════════════════════════════════════════════════════
    # CHAPTER 1
    # ═════════════════════════════════════════════════════════════════════════
    chapter_heading(doc, "Chapter 1: INTRODUCTION TO THE PROJECT")

    section_heading(doc, "1.1  Background and Research Context")
    add_body(doc,
        "Machine Translation (MT) aims to automatically convert text from a source natural language "
        "into a semantically equivalent, grammatically fluent sequence in a target language. Over the "
        "past three decades, the field has undergone three foundational paradigm shifts. Early "
        "Statistical Machine Translation (SMT) systems decomposed translation into phrase-level "
        "translation tables and n-gram language models, requiring extensive feature engineering and "
        "explicit word-alignment heuristics. The introduction of encoder–decoder Recurrent Neural "
        "Networks (RNNs) with additive and multiplicative attention mechanisms [2, 3] replaced "
        "discrete phrase tables with continuous distributed representations, allowing end-to-end "
        "gradient optimization. Subsequently, Vaswani et al. [1] introduced the Transformer "
        "architecture, discarding sequential recurrence in favour of parallelisable multi-head "
        "self-attention and cross-attention, establishing the foundation of modern NMT.")
    add_body(doc,
        "Despite the maturity of English–European translation pipelines, South Asian multilingual "
        "NMT poses distinct linguistic and systems engineering challenges. In this project, we target "
        "four linguistically diverse languages covering all twelve ordered translation directions "
        "(en ↔ hi ↔ ta ↔ te):")
    add_bullet(doc, "English (en): ",
               "Analytical Subject–Verb–Object (SVO) syntax written in the Latin alphabet (U+0020–U+007E).")
    add_bullet(doc, "Hindi (hi): ",
               "An Indo-Aryan language following Subject–Object–Verb (SOV) word order, written in Devanagari script (U+0900–U+097F) with complex consonant conjuncts and combining vowel diacritics (matras).")
    add_bullet(doc, "Tamil (ta): ",
               "A classical Dravidian language with agglutinative morphology and SOV word order, written in Tamil script (U+0B80–U+0BFF).")
    add_bullet(doc, "Telugu (te): ",
               "A Dravidian language with rich agglutinative suffixation and SOV syntax, written in Telugu script (U+0C00–U+0C7F).")
    add_body(doc,
        "TranslateMe was conceived to reject black-box pretrained wrappers (from_pretrained, "
        "NLLB-200, mBART) entirely: every tensor operation, normalization layer, positional "
        "rotation, subword merge table, resumable distributed training engine, and decoding "
        "safeguard is built and trained from random weight initialization in pure PyTorch.")

    section_heading(doc, "1.2  Problem Statement")
    add_body(doc,
        "Constructing a production-capable, from-scratch multilingual NMT engine spanning Latin, "
        "Devanagari, Tamil, and Telugu scripts requires solving four interconnected technical problems:")
    add_numbered_obj(doc, 1, "Cross-Script Divergence and Subword Fertility Imbalance: ",
        "Disjoint scripts share zero surface characters with Latin. Naive whitespace tokenisation "
        "causes catastrophic OOV failures, while small BPE vocabularies (V = 2,000 or V = 8,192) "
        "fragment Indic words into disconnected byte pieces, inflating sequence lengths and causing "
        "semantic hallucinations.")
    add_numbered_obj(doc, 2, "Training Instability in Classical Post-LN Transformers: ",
        "Post-LN LayerNorm(x + Sublayer(x)) causes gradient attenuation across deep stacks. "
        "Unbounded dot-product logits QKᵀ/√d_k trigger NaN/Inf spikes under FP16 training, "
        "while absolute sinusoidal positional encodings struggle to capture SVO-to-SOV reordering.")
    add_numbered_obj(doc, 3, "Compute Volatility on Preemptible Cloud GPUs: ",
        "Scaling to 113.29M parameters on Kaggle Dual Tesla T4 GPUs (9–12 h time limits, 19.5 GB "
        "disk quota) requires atomic mid-epoch checkpointing, deterministic sampler resumption, and "
        "full optimizer/RNG restoration.")
    add_numbered_obj(doc, 4, "Scientific Honesty and Full-Stack Interpretability: ",
        "Evaluating on training-leaked sentences or using single-script pipelines hides true "
        "generalisation. End users and researchers require live cross-attention inspection and "
        "document-level translation, not static offline metrics.")

    section_heading(doc, "1.3  Project Objectives")
    add_numbered_obj(doc, 1, "Pure-PyTorch Modern Transformer Implementation: ",
        "Implement both Seq2SeqTransformer (Post-LN baseline, transformer.py) and "
        "ModernSeq2SeqTransformer (modern_transformer.py) incorporating Pre-LN RMSNorm, RoPE, "
        "SwiGLU, QK-Norm, LayerScale, Gemma-2 soft-capping, fused SDPA, KV-caching, and 3-way "
        "tied embeddings without torch.nn.Transformer or pretrained weights.")
    add_numbered_obj(doc, 2, "From-Scratch Multilingual Subword Tokenisation: ",
        "Train a ByteLevel BPE tokeniser (ml_lab/tokenizer/) strictly on isolated training "
        "partitions with Unicode NFC normalisation and <2en>, <2hi>, <2ta>, <2te> control tags.")
    add_numbered_obj(doc, 3, "Cluster-Isolated Data Engineering and Fault-Tolerant Training: ",
        "Build a multi-way corpus ingestion pipeline (build_100m_dataset.py) with 94/3/3 "
        "cluster-level splits and a deterministic resumable DDP engine (resumable_trainer.py, "
        "train_from_github.py) supporting pause.flag and SIGINT/SIGTERM traps.")
    add_numbered_obj(doc, 4, "Rigorous Held-Out Benchmarking and Verification: ",
        "Evaluate all 12 directions using SacreBLEU, chrF++, latency, throughput, empty rate, "
        "and repetition rate on zero-overlap test sets, backed by 50 automated pytest tests.")
    add_numbered_obj(doc, 5, "Production Full-Stack Deployment: ",
        "Deliver a containerised FastAPI + SQLAlchemy/SQLite + PyMuPDF + React 18/TypeScript/Vite "
        "platform with live cross-attention heatmap visualisation.")

    section_heading(doc, "1.4  Scope and Report Organization")
    add_body(doc,
        "The scope covers multilingual NMT across English, Hindi, Tamil, and Telugu (12 ordered "
        "pairs): parallel corpus curation and zero-leakage splitting, ByteLevel BPE tokenisation, "
        "classical and modern Transformer modelling, multi-GPU mixed-precision training, constrained "
        "beam search decoding, and containerised web serving across CUDA, Apple MPS, and CPU. "
        "Chapter 2 examines linguistic, numerical, and systems motivations. Chapter 3 surveys SMT, "
        "Transformer NMT, modern LLM primitives, and research gaps. Chapter 4 presents the "
        "mathematical design of tokeniser, baseline, modern architectures, resumable trainer, and "
        "beam decoder. Chapter 5 details repository structure, formal algorithms, hyperparameters, "
        "and the FastAPI/React stack. Chapter 6 documents hardware, software, and reproducibility. "
        "Chapter 7 analyses convergence, held-out results, fertility, ablations, and the test audit. "
        "Chapter 8 concludes with outcomes, applications, limitations, and future scaling.")

    # ═════════════════════════════════════════════════════════════════════════
    # CHAPTER 2
    # ═════════════════════════════════════════════════════════════════════════
    chapter_heading(doc, "Chapter 2: MOTIVATION AND SIGNIFICANCE")

    section_heading(doc, "2.1  Script Heterogeneity and Subword Fertility Across Indic Languages")
    add_body(doc,
        "A central challenge in multilingual NMT across English, Hindi, Tamil, and Telugu is the "
        "extreme heterogeneity of their writing systems and morphological structures. Unlike European "
        "language pairs that share the Latin script, our four target languages span four disjoint "
        "Unicode code-point blocks: Basic Latin (U+0020–U+007E), Devanagari (U+0900–U+097F), Tamil "
        "(U+0B80–U+0BFF), and Telugu (U+0C00–U+0C7F). Tamil and Telugu are heavily agglutinative "
        "languages in which case markers, tense suffixes, postpositions, and aspectual auxiliaries "
        "attach directly to root stems, yielding long compound words with high surface-form sparsity.")
    add_body(doc,
        "To quantify this, we measured subword fertility (average BPE tokens per whitespace word) "
        "across the 40-record 4-way parallel benchmark using the trained 24,576-vocabulary ByteLevel "
        "BPE tokeniser (ml_lab/tokenizer/multilingual_tokenizer.json):")

    add_table(doc,
        "Table 2.1: Empirical ByteLevel BPE subword fertility (V = 24,576) across four scripts.",
        ["Language", "Subwords / Word", "Characters / Subword"],
        [
            ["English (en)",   "1.482", "5.109"],
            ["Hindi (hi)",     "4.035", "1.470"],
            ["Telugu (te)",    "6.897", "1.306"],
            ["Tamil (ta)",     "7.475", "1.329"],
        ],
        [2.5, 2.0, 2.0],
        aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER])

    add_body(doc,
        "This 5.0× fertility gap between Tamil and English has profound computational significance: "
        "an autoregressive decoder must execute roughly 4–5× more sequential forward steps when "
        "decoding into Tamil or Telugu compared to English. Under a symmetric 6E/6D stack, deep "
        "per-step decoder passes become the dominant latency bottleneck. An asymmetric "
        "8-Encoder / 4-Decoder topology dedicates greater representational depth to encoding long "
        "Indic source sequences and trims per-token autoregressive decoding cost by one-third, "
        "while expanding the shared vocabulary from 8,192 to 24,576 reduces fragmentation on "
        "common roots and everyday nouns.")

    section_heading(doc, "2.2  Gradient Degradation and Attention Logit Explosion in Post-LN Transformers")
    add_body(doc,
        "Our early iterations trained classical Post-LN Vaswani Transformers: first a 6.04M "
        "prototype (3E/3D, d_model = 256, val loss 4.6013), then a 27.97M baseline (6E/6D, "
        "d_model = 384, V = 8,192) trained on 183,314 pairs reaching val loss 2.2957. Scaling "
        "to deeper stacks and larger corpora exposes three critical bottlenecks:")
    add_bullet(doc, "Residual Gradient Attenuation: ",
        "y = LayerNorm(x + Sublayer(x)) forces every skip-connection through a normalisation "
        "Jacobian at every layer, shrinking gradients near the input embeddings in deep 8-layer "
        "encoders without aggressive warmup.")
    add_bullet(doc, "Attention Logit Explosion: ",
        "Under FP16 training on Tesla T4 GPUs, unbounded QKᵀ/√d_k logits grow in norm as weights "
        "specialise, triggering NaN/Inf loss spikes. QK-Norm and Gemma-2 soft-capping prevent this.")
    add_bullet(doc, "Positional Extrapolation for Word Reordering: ",
        "English SVO places verbs before objects; Hindi/Tamil/Telugu SOV places them last. Absolute "
        "sinusoidal encodings degrade across variable-length sequences, whereas RoPE injects exact "
        "relative token displacements directly into the attention inner product.")

    section_heading(doc, "2.3  Fault Tolerance in Preemptible Cloud GPU Pipelines")
    add_body(doc,
        "Kaggle Dual Tesla T4 instances enforce 9–12 h wall-clock limits and a 19.5 GB persistent "
        "disk quota. Standard PyTorch scripts suffer three failure modes under these constraints:")
    add_bullet(doc, "Non-Atomic Checkpoint Corruption: ",
        "Writing directly to checkpoint_latest.pt risks truncating the file on mid-write "
        "preemption, destroying the entire training run.")
    add_bullet(doc, "Mid-Epoch Sample Duplication or Drift: ",
        "Resuming only at epoch boundaries wastes up to 100% of an interrupted epoch's compute "
        "and skews cosine learning-rate decay by over-sampling early batches.")
    add_bullet(doc, "Disk Quota Exhaustion: ",
        "Retaining raw Parquet shards and all historical epoch snapshots in /kaggle/working "
        "rapidly breaches the 19.5 GB limit.")
    add_body(doc,
        "TranslateMe addresses these constraints through BulletproofTrainer (resumable_trainer.py) "
        "and train_from_github.py: atomic .tmp → os.replace writes, touch-file pause.flag "
        "monitoring, SIGINT/SIGTERM signal trapping across DDP ranks, automatic 11 h 20 min safety "
        "pauses, ephemeral /tmp shard caching, and sliding pruning of older epoch snapshots.")

    section_heading(doc, "2.4  Interpretability and Full-Stack Deployment Accessibility")
    add_body(doc,
        "An NMT model built solely as a terminal script has limited diagnostic value. In "
        "TranslateMe, the motivation extended from mathematical correctness through to an "
        "end-to-end interactive research laboratory:")
    add_bullet(doc, "Live Cross-Attention Inspection: ",
        "ModernSeq2SeqTransformer.greedy_decode(..., return_attention=True) dynamically extracts "
        "last-layer cross-attention tensors, averages across all 12 heads, and streams aligned "
        "source/target subword tokens to DeepLearningLabPage.tsx for interactive inspection.")
    add_bullet(doc, "Document & Multi-Modal Serving: ",
        "PyMuPDF (document_service.py), SQLAlchemy/SQLite (translateme.db), FastAPI REST endpoints, "
        "and a compiled React 18 + TypeScript + Vite SPA bridge low-level PyTorch research with "
        "practical multilingual translation workflows.")

    # ═════════════════════════════════════════════════════════════════════════
    # CHAPTER 3
    # ═════════════════════════════════════════════════════════════════════════
    chapter_heading(doc, "Chapter 3: LITERATURE SURVEY")

    section_heading(doc, "3.1  Statistical MT to Sequence-to-Sequence Neural Machine Translation")
    add_body(doc,
        "Early data-driven translation systems relied on phrase-based SMT, combining noisy-channel "
        "translation models with n-gram language models and minimum error-rate training. While "
        "effective for local lexical reordering, SMT struggled with long-distance syntactic "
        "dependencies between typologically distant language families such as SVO English and SOV "
        "Indic languages.")
    add_body(doc,
        "Sutskever et al. [4] and Cho et al. [5] introduced Seq2Seq neural networks, encoding a "
        "variable-length source sequence into a fixed-dimensional hidden vector using LSTM or GRU "
        "cells before decoding the target string autoregressively. Bahdanau et al. [2] and Luong "
        "et al. [3] formulated soft attention mechanisms, enabling the decoder at each step t to "
        "compute a weighted context vector over all encoder hidden states. Vaswani et al. [1] "
        "eliminated recurrence in Attention Is All You Need, demonstrating that stacked Multi-Head "
        "Self-Attention and Cross-Attention with Post-LN residual connections outperform recurrent "
        "models in both translation quality and training parallelism.")

    section_heading(doc, "3.2  Multilingual NMT and Language Control Tokens")
    add_body(doc,
        "Training separate pairwise models for K languages requires K(K−1) independent networks "
        "(12 models for 4 languages), precluding cross-lingual parameter sharing. Johnson et al. "
        "[8] demonstrated that a single shared Encoder–Decoder Transformer can perform "
        "many-to-many multilingual translation—including zero-shot directions—simply by prepending "
        "an artificial target-language control token (<2hi>, <2ta>) to the input stream. Liu et al. "
        "[26] introduced mBART using multilingual denoising autoencoding over 25 languages, and "
        "Costa-jussà et al. [27] scaled to 200 languages in NLLB-200. For South Asian languages, "
        "Tiedemann [25] curated OPUS (Tatoeba, TED2020) and Gowda et al. [24] released AI4Bharat "
        "Samanantar, the largest publicly available parallel corpus for 11 Indic languages.")

    section_heading(doc, "3.3  Modern Architectural Primitives")
    add_body(doc,
        "Recent large-scale Transformer research has produced a repertoire of numerically stable, "
        "compute-efficient primitives that TranslateMe adapts to the Seq2Seq NMT setting:")
    add_bullet(doc, "Pre-LN and RMSNorm [9, 10]: ",
        "Placing normalisation before sublayers preserves bounded gradient norms without delicate "
        "warmup tuning. RMSNorm removes mean-centering and bias shift of standard LayerNorm, "
        "cutting normalisation overhead while preserving re-scaling invariance.")
    add_bullet(doc, "Rotary Position Embeddings – RoPE [11]: ",
        "Encode token positions as rotation matrices applied to query/key subspaces, so that "
        "attention logits depend strictly on relative token displacement. RoPE has become the "
        "positional encoding of choice in Llama, Gemma, and Qwen.")
    add_bullet(doc, "SwiGLU Gated Feed-Forward Networks [12]: ",
        "SwiGLU (Swish(xW_gate) ⊙ xW_up) W_down consistently outperforms ReLU/GELU MLPs at "
        "equal parameter budgets and is standard in PaLM, Llama, and Gemma.")
    add_bullet(doc, "QK-Norm, LayerScale, and Logit Soft-Capping [13–15]: ",
        "Per-head RMSNorm on queries and keys bounds attention logit magnitude; LayerScale "
        "(γ = 0.1) stabilises deep residual stacks; Gemma-2 tanh-based soft-capping (±30.0) "
        "prevents loss spikes under FP16/BF16 training.")
    add_bullet(doc, "Fused SDPA and Asymmetric Stacks [16–18]: ",
        "PyTorch 2.x F.scaled_dot_product_attention dispatches to FlashAttention-2, reducing "
        "memory from O(L²) to O(L). Kasai et al. [18] showed that Deep Encoder, Shallow Decoder "
        "NMT architectures match symmetric stacks in BLEU while accelerating autoregressive "
        "decoding, directly motivating the 8E/4D production design.")

    section_heading(doc, "3.4  Subword Tokenisation, Weight Tying, and Evaluation Standards")
    add_body(doc,
        "Sennrich et al. [19] adapted BPE to neural MT; Wang et al. [7] introduced Byte-Level BPE "
        "(BBPE), guaranteeing zero OOV across arbitrary Unicode with lossless byte-level fallback. "
        "Press and Wolf [20] proved that tying input and output embedding matrices reduces "
        "parameters and improves perplexity; TranslateMe extends this to three-way tying "
        "(encoder/decoder/output). For evaluation, Post [23] standardised SacreBLEU and "
        "Popović [21, 22] introduced chrF and chrF++, combining character n-grams with word "
        "unigrams/bigrams to measure morphological fidelity accurately in agglutinative languages.")

    section_heading(doc, "3.5  Summary of Research Gaps")
    add_table(doc,
        "Table 3.1: Comparative synthesis of existing NMT approaches and TranslateMe's resolutions.",
        ["Approach / Work", "Key Limitation", "TranslateMe Resolution"],
        [
            ["Vaswani et al. [1] (Post-LN Transformer)",
             "Gradient attenuation; unbounded QK logits; absolute PE",
             "Pre-LN RMSNorm + QK-Norm + RoPE + SwiGLU + LayerScale + Soft-Cap"],
            ["Johnson et al. [8] (Multilingual Tagging)",
             "Symmetric decoder slows Indic generation; no script mask",
             "Asymmetric 8E/4D + <2lang> prefix + target script vocabulary mask"],
            ["Sennrich et al. [19] (BPE)",
             "Unseen Indic conjuncts trigger <unk> tokens",
             "Unicode NFC + ByteLevel BPE (V = 24,576) with byte fallback"],
            ["NLLB-200 / mBART [27, 26]",
             "Opaque 600M+ weights; prevents architectural ownership",
             "100% from-scratch PyTorch training; purity-verified by automated tests"],
            ["Standard training scripts",
             "Non-resumable; unsafe on preemptible GPUs",
             "Atomic .tmp→os.replace; pause.flag; SIGINT traps; full RNG restoration"],
            ["Offline research repos",
             "No live attention, document translation, or interactive serving",
             "FastAPI + SQLite + PyMuPDF + React 18 with 12-head cross-attention heatmaps"],
        ],
        [1.8, 2.3, 2.4])

    # ═════════════════════════════════════════════════════════════════════════
    # CHAPTER 4
    # ═════════════════════════════════════════════════════════════════════════
    chapter_heading(doc, "Chapter 4: DESIGN AND METHODOLOGY")

    section_heading(doc, "4.1  Unified Multilingual Sequence-to-Sequence Formulation")
    add_body(doc,
        "TranslateMe formulates multilingual translation as a single conditional sequence "
        "generation problem across the language set L = {en, hi, ta, te} covering |L|(|L|−1) = 12 "
        "ordered translation directions. Given a source subword sequence x = (x₁, …, x_S) and a "
        "target language tag c_tgt ∈ {<2en>, <2hi>, <2ta>, <2te>}, the model learns:")
    add_equation(doc,
        "P(y | x, c_tgt ; θ) = ∏ₜ₌₁ᵀ  P(yₜ | y<t , c_tgt , x ; θ)", "(4.1)")
    add_body(doc,
        "During teacher-forced training, the cross-entropy loss with label smoothing (ε = 0.1) is "
        "minimised while gradient norms are clipped to ‖g‖₂ ≤ 1.0. The target language tag is "
        "placed on the decoder prefix [<bos>, c_tgt], allowing the deep 8-layer encoder to build "
        "language-universal contextual representations independent of the target language:")
    add_equation(doc,
        "L = −(1/N) Σᵢ Σₜ  log P(yₜ⁽ⁱ⁾ | y<t⁽ⁱ⁾, x⁽ⁱ⁾, c_tgt⁽ⁱ⁾ ; θ)", "(4.2)")

    section_heading(doc, "4.2  ByteLevel Multilingual Subword Tokeniser")
    subsection_heading(doc, "4.2.1  Unicode NFC Normalization and ByteLevel Pre-Tokenization")
    add_body(doc,
        "All corpus text is normalised to Unicode Normalization Form C (NFC) before tokenisation, "
        "collapsing visually identical Devanagari/Tamil/Telugu sequences into single canonical byte "
        "representations:")
    add_equation(doc, "s̃ = NFC(strip(s))", "(4.3)")
    add_body(doc,
        "Followed by ByteLevel pre-tokenisation over the 256-symbol UTF-8 byte alphabet with a "
        "reversible byte-to-Unicode mapping. This guarantees zero OOV tokens for rare Indic "
        "conjuncts, numerals, or punctuation across any script.")

    subsection_heading(doc, "4.2.2  Vocabulary Scaling and Special Token Registry")
    add_body(doc,
        "The shared ByteLevel BPE vocabulary evolved through four stages—V = 2,000 (prototype), "
        "8,192 (27.97M baseline), 16,384 (TranslateMe-V2), and 24,576 (production). The special "
        "token registry is:")
    add_equation(doc,
        "S = { <pad>:0, <unk>:1, <bos>:2, <eos>:3, <2en>:4, <2hi>:5, <2ta>:6, <2te>:7 }",
        "(4.4)")
    add_body(doc,
        "Three-way weight tying shares a single embedding matrix E ∈ ℝ^{V×d_model} across the "
        "encoder input, decoder input, and output projection (W_lm_head = Eᵀ). For V = 24,576 and "
        "d_model = 768, three-way tying saves 2 × 18,874,368 = 37,748,736 redundant parameters "
        "while aligning cross-lingual subword geometry.")

    subsection_heading(doc, "4.2.3  Target Script Vocabulary Masking")
    add_body(doc,
        "get_script_mask constructs a cached boolean mask m_script ∈ {0,1}^|V| over all "
        "non-special subwords. Tokens whose decoded UTF-8 characters fall inside Unicode blocks for "
        "Devanagari, Tamil, or Telugu are masked to −∞ when the target language uses a different "
        "script, eliminating cross-script hallucinations at inference time.")

    section_heading(doc, "4.3  Classical 27.97M Baseline Architecture")
    add_body(doc,
        "The baseline Seq2SeqTransformer (ml_lab/custom_transformer/transformer.py) follows the "
        "original Vaswani et al. [1] design with 6 encoder layers, 6 decoder layers, d_model = 384, "
        "h = 6 heads, d_ff = 1,536, Post-LN residual connections, ReLU feed-forward networks, and "
        "absolute sinusoidal positional encodings:")
    add_equation(doc,
        "PE(pos, 2i) = sin(pos / 10000^{2i/d}),    PE(pos, 2i+1) = cos(pos / 10000^{2i/d})",
        "(4.5)")
    add_equation(doc,
        "y = LayerNorm(x + Dropout(Sublayer(x)))",
        "(4.6)")
    add_body(doc,
        "Total parameters: 27,974,144 (27.97M). Trained on 183,314 parallel pairs for 10 epochs "
        "(Kaggle Dual Tesla T4, AMP FP16); best validation loss: 2.2957. This baseline serves as "
        "the controlled reference for quantifying the impact of modern primitives in Chapter 7.")

    section_heading(doc, "4.4  Modern 100M+ Transformer Architecture")
    add_body(doc,
        "ModernSeq2SeqTransformer (modern_transformer.py) replaces every classical Vaswani sublayer "
        "with modern LLM primitives verified in rms_norm.py, rope.py, swiglu.py, "
        "modern_attention.py, and modern_layers.py. Figure 4.1 contrasts the two generations.")
    add_figure(doc, "fig2_architecture_comparison.png",
        "Figure 4.1: Side-by-side comparison of the classical 27.97M Post-LN Vaswani baseline "
        "(transformer.py) and the modern 100M+ Pre-LN ModernSeq2SeqTransformer (modern_transformer.py).")

    subsubsection_heading(doc, "4.4.1  Pre-LN Root Mean Square Normalization (RMSNorm)")
    add_body(doc,
        "Implemented in rms_norm.py. Each sublayer is wrapped in a Pre-LN residual block "
        "x ← x + γ ⊙ Sublayer(RMSNorm(x)), where RMSNorm is computed in FP32 for numerical "
        "stability and re-cast to the activation dtype:")
    add_equation(doc,
        "RMSNorm(x) = x / RMS(x) ⊙ γ,    RMS(x) = √(mean(x²) + ε),    ε = 10⁻⁶",
        "(4.7)")

    subsubsection_heading(doc, "4.4.2  Rotary Position Embeddings (RoPE)")
    add_body(doc,
        "Implemented in rope.py. RotaryEmbedding replaces additive absolute positional vectors "
        "with multiplicative 2D orthogonal rotations applied to per-head queries and keys:")
    add_equation(doc,
        "[x'₂ᵢ, x'₂ᵢ₊₁]ᵀ = R(m·ωᵢ) · [x₂ᵢ, x₂ᵢ₊₁]ᵀ,    ωᵢ = θ^{−2i/d_k},    θ = 10,000",
        "(4.8)")
    add_body(doc,
        "Because R_m^T R_n = R_{n−m}, the dot product ⟨R_m q, R_n k⟩ depends strictly on "
        "relative token separation n − m, preserving vector norm and enabling dynamic buffer "
        "expansion beyond rope_max_seq_len = 4,096.")

    subsubsection_heading(doc, "4.4.3  QK-Norm and Fused SDPA with KV-Caching")
    add_body(doc,
        "Queries and keys are normalised per head via RMSNorm (q_norm, k_norm in modern_attention.py) "
        "before RoPE and dot-product scoring:")
    add_equation(doc,
        "Q̃ = RoPE(RMSNorm_Q(X W_q)),    K̃ = RoPE(RMSNorm_K(X W_k))",
        "(4.9)")
    add_body(doc,
        "During training, ModernMultiHeadAttention dispatches to PyTorch fused "
        "F.scaled_dot_product_attention (FlashAttention / Memory-Efficient kernel). When "
        "return_attn=True is requested by the Deep Learning Lab, explicit FP32 attention "
        "probabilities are computed to preserve exact head-level heatmaps. The KV-cache caches "
        "growing decoder self-attention (K_self, V_self) and static encoder cross-attention "
        "(K_cross, V_cross), reducing per-token decoding complexity from O(L²) to O(L).")

    subsubsection_heading(doc, "4.4.4  SwiGLU, LayerScale, and Logit Soft-Capping")
    add_body(doc,
        "Implemented in swiglu.py. SwiGLU replaces the classical two-matrix ReLU FFN with a "
        "three-matrix bias-free bilinear gated projection (d_model = 768, d_ff = 2,048):")
    add_equation(doc,
        "SwiGLU(x) = (SiLU(x W_{gate}) ⊙ (x W_{up})) W_{down},    SiLU(z) = z · σ(z)",
        "(4.10)")
    add_body(doc,
        "Each residual branch is scaled by learnable LayerScale γ ∈ ℝ^{d_model} initialised to "
        "0.1. Output logits pass through Gemma-2 soft-capping:")
    add_equation(doc,
        "ẑ = 30.0 · tanh(z / 30.0)   ∈  (−30.0, +30.0)",
        "(4.11)")

    subsubsection_heading(doc, "4.4.5  Asymmetric 8E/4D (113.29M) vs. Balanced 6E/6D (111.72M)")
    add_body(doc,
        "Exact PyTorch parameter counts verified from modern_transformer.py:")
    add_bullet(doc, "Shared 3-Way Embedding (V = 24,576): ",
               "24,576 × 768 = 18,874,368 parameters.")
    add_bullet(doc, "Per ModernEncoderLayer: ",
               "Self-attention 4 × 768² + SwiGLU 3 × 768 × 2,048 + norms + QK-Norm + LayerScale = 7,081,088. "
               "Across 8 layers: 56,648,704 (+ 768 final norm).")
    add_bullet(doc, "Per ModernDecoderLayer: ",
               "Self-attention + Cross-attention + SwiGLU + norms = 9,442,048. Across 4 layers: 37,768,192.")
    add_bullet(doc, "Exact Totals: ",
               "Production 8E/4D (V = 24,576) = 113,292,800 (113.29M); Balanced 6E/6D (V = 16,384) = "
               "111,723,264 (111.72M); Deep 8E/6D (V = 16,384) = 125,885,440 (125.89M).")
    add_figure(doc, "fig7_parameter_breakdown.png",
        "Figure 4.2: Exact trainable parameter allocation across embedding, encoder, and decoder stacks "
        "for all six TranslateMe configurations verified directly via PyTorch.")

    section_heading(doc, "4.5  Deterministic Resumable Training Engine")
    add_body(doc,
        "BulletproofTrainer (resumable_trainer.py) and train_from_github.py guarantee zero lost "
        "compute on preemptible Dual Tesla T4 GPUs through five coordinated mechanisms:")
    add_numbered_obj(doc, 1, "Atomic Checkpointing: ",
        "Write to checkpoint_latest.pt.tmp, fsync, then atomic os.replace → rename. Each "
        "checkpoint persists model, optimizer, scheduler, GradScaler, epoch, epoch_batch_idx, "
        "global_step, best_val_loss, and complete RNG state.")
    add_numbered_obj(doc, 2, "Graceful Pause and Signal Traps: ",
        "PauseMonitor checks pause.flag and OS signals (SIGINT, SIGTERM) plus a wall-clock safety "
        "limit (680 min = 11 h 20 min). Under DDP, rank 0 broadcasts the pause flag via "
        "dist.broadcast so all ranks exit cleanly.")
    add_numbered_obj(doc, 3, "Deterministic Length-Bucketed Batching: ",
        "LengthBucketBatchSampler sorts mega-batches of 4,096 samples by length (seed + epoch), "
        "packing micro-batches up to max_tokens = 3,600 per T4 GPU, cutting padding waste from "
        "~65% to <10% while enabling exact mid-epoch fast-forward to epoch_batch_idx.")
    add_numbered_obj(doc, 4, "Exact Token-Weighted Loss: ",
        "Micro-batch losses normalise by actual non-padding target tokens N_valid = Σ I(yₜ ≠ pad) "
        "and divide by actual_chunk_size. Training uses label smoothing ε = 0.1; "
        "evaluate_distributed disables smoothing for exact token perplexity.")
    add_numbered_obj(doc, 5, "Smart AdamW Weight Decay and Cosine Warmup: ",
        "configure_adamw_optimizer exempts all 1D parameters (RMSNorm weights, LayerScale γ, "
        "biases) from weight decay (0.01 on 2D matrices only), enables CUDA fused AdamW kernels, "
        "and steps CosineWarmupScheduler (warmup 2,000 steps to η_peak = 5×10⁻⁴, cosine decay "
        "to 0.05 η_peak).")

    section_heading(doc, "4.6  Autoregressive Beam Search Decoding and Cross-Attention Extraction")
    add_body(doc,
        "Hypotheses are scored with length-normalised log-probability:")
    add_equation(doc,
        "Score(Y) = log P(Y | x, c_tgt ; θ) / ((5 + |Y|) / 6)^{0.6}", "(4.12)")
    add_body(doc,
        "Active hypotheses are ranked and pruned at each step (DEFAULT_BEAMS = 2). "
        "_apply_decoding_constraints enforces repetition penalty γ = 1.15, 3-gram cycle blocking, "
        "and foreign-script vocabulary masking. KV-cache tensors are reordered via "
        "_select_past_kvs as beams branch and prune. When return_attention=True, greedy_decode "
        "performs a teacher-forced pass with return_cross_attn=True and returns the last decoder "
        "layer's (B, h, T, S) cross-attention matrix, averaged across h = 12 heads for "
        "DeepLearningLabPage.tsx heatmap rendering.")

    # ═════════════════════════════════════════════════════════════════════════
    # CHAPTER 5
    # ═════════════════════════════════════════════════════════════════════════
    chapter_heading(doc, "Chapter 5: IMPLEMENTATION DETAILS")

    section_heading(doc, "5.1  Software Architecture and Repository Layout")
    add_body(doc,
        "TranslateMe is structured into four modular subsystems: Deep Learning Research Lab "
        "(ml_lab/), FastAPI Serving Layer (backend/), React 18 Frontend (frontend/), and "
        "Automated Verification (tests/), alongside documentation (docs/). Figure 5.1 illustrates "
        "the complete end-to-end pipeline.")
    add_code_block(doc, [
        "translateme/",
        "├── ml_lab/",
        "│   ├── custom_transformer/",
        "│   │   ├── transformer.py          # Seq2SeqTransformer  (27.97M Post-LN baseline)",
        "│   │   ├── modern_transformer.py   # ModernSeq2SeqTransformer (113.29M Pre-LN)",
        "│   │   ├── modern_attention.py     # QK-Norm, RoPE, fused SDPA, KV-cache",
        "│   │   ├── modern_layers.py        # SwiGLU FFN, LayerScale, Soft-Cap",
        "│   │   ├── rms_norm.py             # FP32 RMSNorm",
        "│   │   ├── rope.py                 # Rotary Position Embeddings",
        "│   │   └── swiglu.py               # SwiGLU gated activation",
        "│   ├── tokenizer/",
        "│   │   ├── multilingual_tokenizer.py",
        "│   │   ├── multilingual_tokenizer.json   # V = 24,576 ByteLevel BPE",
        "│   │   └── language_registry.py",
        "│   ├── datasets/",
        "│   │   ├── build_100m_dataset.py   # Samanantar + OPUS 94/3/3 cluster split",
        "│   │   └── curated_corpus.py       # 40-record 4-way parallel benchmark",
        "│   ├── training/",
        "│   │   └── resumable_trainer.py    # BulletproofTrainer, CosineWarmupScheduler",
        "│   ├── kaggle/",
        "│   │   ├── train_from_github.py    # DDP trainer for Kaggle 2× T4",
        "│   │   └── translateme_kaggle_trainer.py",
        "│   └── evaluation/",
        "│       ├── evaluate.py             # 12-direction held-out benchmark",
        "│       ├── leakage_audit.py        # 0.00% train/val/test leakage verification",
        "│       └── results/                # JSON, CSV, Markdown, PNG evaluation artefacts",
        "├── backend/app/",
        "│   ├── main.py                     # FastAPI entrypoint, SQLite init, SPA mount",
        "│   ├── api/routes.py               # /translate /attention /document /history",
        "│   ├── services/",
        "│   │   ├── custom_multilingual_service.py  # Beam search, cross-attention extraction",
        "│   │   └── document_service.py     # PyMuPDF PDF paragraph extraction",
        "│   └── models/history.py           # SQLAlchemy ORM for translateme.db",
        "├── frontend/src/",
        "│   ├── pages/TranslatorPage.tsx",
        "│   ├── pages/DeepLearningLabPage.tsx",
        "│   └── pages/ModelInfoPage.tsx",
        "├── tests/                          # 50 pytest tests across 9 modules",
        "├── docs/                           # MODERN_100M_TRANSFORMER_BLUEPRINT.md, etc.",
        "└── Dockerfile / docker-compose.yml",
    ])
    add_figure(doc, "fig1_system_pipeline.png",
        "Figure 5.1: End-to-end TranslateMe architecture spanning parallel corpus curation, "
        "ByteLevel BPE tokenisation, 113.29M asymmetric Transformer training, deterministic DDP "
        "checkpointing, and FastAPI + React/Vite serving.")

    section_heading(doc, "5.2  Step-by-Step Training and Inference Algorithms")
    add_algorithm(doc, 1,
        "Deterministic Resumable DDP Training Loop",
        "Pre-tokenised caches, tokeniser (V = 24,576), model M_θ, epochs E = 5, grad accumulation G = 2.",
        [
            "if checkpoint_latest.pt exists: restore θ, optimizer, scheduler, scaler, epoch, epoch_batch_idx, RNG.",
            "Build LengthBucketBatchSampler (max_tokens = 3,600, seed = 42); fast-forward to epoch_batch_idx.",
            "for epoch in [start_epoch, E):  train_sampler.set_epoch(epoch).",
            "for (batch_idx, B) in train_loader:  if batch_idx < skip_until: continue.",
            "if batch_idx mod G == 0: check pause.flag, SIGINT/SIGTERM, elapsed ≥ T_max = 680 min.",
            "if pause requested: atomic save checkpoint_latest.pt.tmp → checkpoint_latest.pt; return.",
            "Compute N_valid ← Σ I(y_out ≠ pad_idx); chunk ← min(G, N_batches − ⌊batch_idx/G⌋·G).",
            "Enable model.no_sync() unless at step boundary or last batch (gradient accumulation).",
            "Under autocast(FP16): z = M_θ(x, y_in); apply soft-cap 30.0; compute token-CE loss.",
            "Backpropagate scaled loss L_step = (L_sum / max(N_valid,1)) / chunk.",
            "At step boundary: unscale grads, clip ‖∇_θ L‖₂ ≤ 1.0, step AdamW + scheduler; global_step++.",
            "If global_step mod eval_every == 0: run evaluate_distributed via dist.all_reduce; update best ckpt.",
        ])

    add_algorithm(doc, 2,
        "KV-Cached Beam Search with Script Masking",
        "Source x, beam width k = 2, max length L_max = 96, prefix [<bos>, c_tgt], α = 0.6, γ = 1.15, n = 3.",
        [
            "Encode source once: M ← Encoder(x, m_src); store static (K_cross, V_cross) in KV-cache.",
            "Prefill decoder cache via decode_step_cached([<bos>, c_tgt], M, past_kvs = None).",
            "Apply repetition penalty (γ=1.15), 3-gram block, m_script to logits; select top-2k initial beams.",
            "for t = 1 to L_max − 1 do:  run single-token decode_step_cached for all active beams.",
            "Apply _apply_decoding_constraints to logits; compute log-softmax; top-2k extensions per beam.",
            "Move extensions ending in <eos> to completed; retain remainder in candidates.",
            "Rank by Score(Y) = raw_log_prob(Y) / ((5 + |Y|)/6)^0.6; prune to top-k.",
            "if |completed| ≥ k and worst_top_completed ≥ best_active: break.",
            "Reorder KV-cache via _select_past_kvs for surviving beams.",
            "Return highest-scoring hypothesis from completed (or active pool if empty); detokenise.",
        ])

    section_heading(doc, "5.3  Architectural and Hyperparameter Specifications")
    add_table(doc,
        "Table 5.1: Verified architectural, physical, and training specifications (source: code).",
        ["Category", "Parameter", "27.97M Baseline", "111.72M V2", "113.29M Production"],
        [
            ["Architecture", "Enc / Dec Layers",    "6E / 6D",         "6E / 6D",          "8E / 4D"],
            ["Architecture", "d_model / Heads",     "384 / 6 (d_k=64)", "768 / 12 (d_k=64)", "768 / 12 (d_k=64)"],
            ["Architecture", "FFN / Norm",          "1,536 ReLU / Post-LN", "2,048 SwiGLU / Pre-LN", "2,048 SwiGLU / Pre-LN"],
            ["Architecture", "Position Enc.",       "Sinusoidal Abs.", "RoPE (θ=10,000)",  "RoPE (θ=10,000)"],
            ["Architecture", "Stability",           "—",               "QK-Norm, LS=0.1, Cap=30", "QK-Norm, LS=0.1, Cap=30"],
            ["Tokeniser",    "Vocab |V|",           "8,192",           "16,384",           "24,576"],
            ["Tokeniser",    "Total Params",        "27,974,144",      "111,723,264",      "113,292,800"],
            ["Training",     "Optimizer",           "AdamW β=(0.9,0.98)", "Fused AdamW",   "Fused AdamW (1D exempt)"],
            ["Training",     "Peak LR / Warmup",   "5×10⁻⁴ / ≤2k",   "5×10⁻⁴ / 2k",     "5×10⁻⁴ / 2k"],
            ["Training",     "Loss / Smoothing",   "NLL / ε=0.0",     "Token-CE / ε=0.1", "Token-CE / ε=0.1"],
            ["Training",     "Best Val Loss",      "2.2957 (10 ep)",   "Blueprint spec",   "1.0593 (137,500 steps)"],
            ["Inference",    "Decoding / α / γ",   "Beam k=2, α=0.6", "Beam k=2, α=0.6", "k=2, α=0.6, γ=1.15, n=3"],
        ],
        [1.1, 1.3, 1.4, 1.35, 1.35])

    section_heading(doc, "5.4  Full-Stack Web Application and Containerization")
    subsection_heading(doc, "5.4.1  FastAPI Backend and Persistence Layer")
    add_body(doc,
        "The serving entrypoint (backend/app/main.py) initialises SQLite tables via SQLAlchemy "
        "(translateme.db), loads the checkpoint through CustomMultilingualEngine.load_model(), "
        "mounts the compiled React SPA from frontend/dist/, and registers REST endpoints in "
        "backend/app/api/routes.py:")
    for bold_, rest_ in [
        ("GET /api/health & /languages: ", "Reports hardware accelerator and supported language control tokens."),
        ("POST /api/detect-language: ", "Identifies script via Unicode regex frequency analysis across Devanagari, Tamil, Telugu, and Latin."),
        ("POST /api/translate: ", "Executes beam search (DEFAULT_BEAMS=2), logs source/target text, latency, and model identifier to translateme.db."),
        ("POST /api/lab/attention: ", "Returns head-averaged cross-attention matrices plus downsampled training/validation loss curves."),
        ("GET /api/model/info: ", "Exposes live parameter count, layer configuration, weight dtype, checkpoint size (432.3 MB FP32)."),
        ("POST /api/document/translate: ", "Enforces 10 MB upload limit; extracts text blocks from .pdf (PyMuPDF, sorted by y₀) or .txt; translates up to 50 paragraphs."),
        ("GET/DELETE /api/history & /analytics: ", "Serves paginated translation logs and SQL-aggregated language-pair usage statistics."),
    ]:
        add_bullet(doc, bold_, rest_)

    subsection_heading(doc, "5.4.2  React 18 Frontend and Container Deployment")
    add_body(doc,
        "The frontend (frontend/src/) is built with React 18.3.1, TypeScript 5.6.2, Tailwind CSS "
        "3.4.15, and Recharts 2.13.3, compiled by Vite 5.4.11 and served as static files by "
        "FastAPI on port 8000:")
    for bold_, rest_ in [
        ("TranslatorPage.tsx: ", "Dual-pane studio with auto-detection, language swap, Web Speech API TTS, preset multilingual examples, and latency badges."),
        ("DeepLearningLabPage.tsx: ", "Four-tab research dashboard with live architecture equations, interactive 12-head cross-attention heatmaps, Recharts loss curves, and 12-direction benchmark bars."),
        ("ModelInfoPage.tsx: ", "Live model specification cards querying /api/model/info."),
    ]:
        add_bullet(doc, bold_, rest_)
    add_body(doc,
        "Dockerfile builds on python:3.12-slim, installs from backend/requirements.txt, exposes "
        "port 8000, and launches backend/app/main.py. docker-compose.yml persists ./translateme.db "
        "and mounts ./ml_lab/checkpoints (tracked via Git LFS in .gitattributes).")

    # ═════════════════════════════════════════════════════════════════════════
    # CHAPTER 6
    # ═════════════════════════════════════════════════════════════════════════
    chapter_heading(doc, "Chapter 6: HARDWARE AND SOFTWARE TOOLS USED")

    section_heading(doc, "6.1  Training and Inference Compute Environments")
    add_bullet(doc, "Cloud Training — Kaggle Dual NVIDIA Tesla T4: ",
        "2 × 16 GB GDDR6 VRAM, Turing SM 7.5. FP16 autocast + GradScaler, NCCL DDP "
        "(world_size=2), 3,600-token bucket budget per GPU. Used for both the 27.97M baseline "
        "and the 113.29M production model.")
    add_bullet(doc, "Apple Silicon Local Accelerator (mps): ",
        "PyTorch Metal Performance Shaders. Used for held-out 12-direction scientific evaluation "
        "(ml_lab/evaluation/evaluate.py) and local prototype training.")
    add_bullet(doc, "Portable x86_64 / ARM64 CPU Fallback: ",
        "Unit tests (tests/), tokeniser training, and containerised Docker deployments "
        "automatically use vectorised multi-threaded CPU when CUDA and MPS are absent.")

    section_heading(doc, "6.2  Software Ecosystem and Core Libraries")
    add_table(doc,
        "Table 6.1: Software ecosystem, library versions, and module responsibilities.",
        ["Layer", "Tool / Package", "Version", "Role in TranslateMe"],
        [
            ["Runtime",      "Python",          "3.12",         "Core ML, training, evaluation, and backend runtime."],
            ["Deep Learning","PyTorch",         "≥ 2.2 (2.6)",  "Transformer modules, SDPA, AMP, GradScaler, DDP."],
            ["Tokenisation", "tokenizers",      "≥ 0.19 (0.21)","Rust-backed ByteLevel BPE trainer and batch encoder."],
            ["Data I/O",     "pyarrow, pyyaml", "≥ 6.0",        "Samanantar Parquet shards and YAML config loading."],
            ["Evaluation",   "sacrebleu",       "≥ 2.4 (2.6)",  "Standardised SacreBLEU and chrF++ (w=2) scoring."],
            ["Backend API",  "fastapi, uvicorn","≥ 0.110",      "Async REST API, OpenAPI docs, static SPA hosting."],
            ["Database",     "sqlalchemy+SQLite","≥ 2.0",       "Persistent translation_history ORM and analytics."],
            ["Documents",    "PyMuPDF",         "≥ 1.23",       "Reading-order PDF block extraction and TXT chunking."],
            ["Frontend",     "React / TypeScript / Vite","18 / 5 / 5","Translator UI, Recharts plots, attention heatmaps."],
            ["Testing",      "pytest, httpx",   "≥ 8.0 / 0.27", "50 automated unit, purity, leakage, and API tests."],
            ["DevOps",       "Docker, Git LFS", "Compose v3.8", "Containerised deployment and 432.3 MB checkpoint versioning."],
        ],
        [1.0, 1.4, 1.1, 3.0])

    section_heading(doc, "6.3  Verification and Reproducibility Framework")
    add_numbered_obj(doc, 1, "Deterministic Seeding: ",
        "All dataset partitioning (seed=42), sampler shuffling (seed + epoch), and training "
        "initialisation fix Python, NumPy, and PyTorch RNGs. Exact RNG state snapshots are "
        "stored inside every resumable checkpoint.")
    add_numbered_obj(doc, 2, "Zero-Leakage Cryptographic Auditing: ",
        "ml_lab/evaluation/leakage_audit.py normalises via canonical_fingerprint and asserts "
        "0.00% intersection across train, validation, and held-out test partitions—including "
        "cross-direction reversal checks and tokeniser training corpus checks.")
    add_numbered_obj(doc, 3, "Repository Purity Enforcement: ",
        "tests/test_repository_purity.py statically scans all Python files in backend/app/ and "
        "ml_lab/ to verify zero occurrences of from_pretrained, AutoModelForSeq2SeqLM, "
        "AutoTokenizer, facebook/nllb, mbart, indictrans, or googletrans, guaranteeing 100% "
        "authentic from-scratch ownership.")

    # ═════════════════════════════════════════════════════════════════════════
    # CHAPTER 7
    # ═════════════════════════════════════════════════════════════════════════
    chapter_heading(doc, "Chapter 7: RESULTS AND DISCUSSION")

    section_heading(doc, "7.1  Experimental Protocol and Dataset Partitioning")
    add_bullet(doc, "Curated 4-Way Parallel Benchmark (curated_corpus.py): ",
        "40 aligned 4-way tuples partitioned at the record level: 32 training (80%), 4 validation "
        "(10%), and 4 strictly held-out test records (10% → 48 directional evaluations across all "
        "12 directions). leakage_audit.py verifies 0.00% exact, fuzzy, cross-direction, and "
        "tokeniser leakage.")
    add_bullet(doc, "27.97M Baseline Corpus: ",
        "183,314 parallel pairs across 10 epochs (Kaggle Dual Tesla T4, AMP FP16, 96%/4% "
        "train/val split in translateme_kaggle_trainer.py).")
    add_bullet(doc, "113.29M 12-Direction Production Corpus (build_100m_dataset.py): ",
        "AI4Bharat Samanantar + OPUS Tatoeba; Unicode NFC normalisation; length bounds "
        "(2–100 words, 4–300 chars, word ratio ∈ [0.33, 3.0]); ≥40% target Unicode script "
        "purity; cluster-level 94%/3%/3% split before expanding all 12 directions.")

    section_heading(doc, "7.2  Model Scaling and Convergence Analysis")
    add_body(doc,
        "Figure 7.1 plots the complete empirical training trajectory extracted from "
        "ml_lab/evaluation/results/custom_multilingual_training_history.json for the active "
        "113.29M asymmetric ModernSeq2SeqTransformer alongside best validation loss across "
        "model generations.")
    add_figure(doc, "fig3_training_loss_curves.png",
        "Figure 7.1: Empirical convergence of the 113.29M asymmetric model across 137,500 "
        "optimizer steps (5 epochs) alongside best validation loss across model generations.")
    add_bullet(doc, "Training Loss (label-smoothed, ε=0.1): ",
        "Starts at 9.8735 nats/token (≈ ln(24,576)), drops below 4.0 within the first 60 logging "
        "intervals, finishes at 2.3595. No divergence or NaN spikes observed.")
    add_bullet(doc, "Validation Loss (un-smoothed token-CE): ",
        "Drops monotonically from 2.2884 to 1.0593 across 59 evaluations (perplexity ≈ 2.88). "
        "The train–val gap of ~1.30 nats is explained by label-smoothing entropy "
        "H(q') ≈ ε · ln(V) ≈ 0.1 · ln(24,576) ≈ 1.00 nats.")
    add_bullet(doc, "Generational Scaling Gains: ",
        "Best val loss improved 50.1% from the 6.04M prototype (4.6013) to the 27.97M baseline "
        "(2.2957), and a further 53.9% from the baseline to the 113.29M modern model (1.0593).")

    section_heading(doc, "7.3  Multilingual Translation Quality and Subword Fertility Analysis")
    subsection_heading(doc, "7.3.1  Quantitative 12-Direction Held-Out Benchmark")
    add_body(doc,
        "Table 7.1 and Figure 7.2 report held-out evaluation metrics generated by "
        "ml_lab/evaluation/evaluate.py on Apple Silicon MPS using Beam Search "
        "(k=2, α=0.6, γ=1.15, 3-gram blocking, target script masking) across all 12 directions "
        "(48 evaluations, 0% training overlap).")
    add_table(doc,
        "Table 7.1: Held-out 12-direction evaluation metrics for the active 113.29M Asymmetric "
        "ModernSeq2SeqTransformer (Beam Search k = 2, Apple MPS).",
        ["Direction", "SacreBLEU ↑", "chrF++ ↑", "Latency (s) ↓", "Throughput (c/s) ↑", "Empty", "Rep."],
        [
            ["en → hi",        "11.17", "47.08", "1.399", "47.9",  "0.0%", "0.0%"],
            ["en → ta",        "4.91",  "39.74", "1.994", "33.6",  "0.0%", "0.0%"],
            ["en → te",        "4.71",  "40.31", "1.926", "34.8",  "0.0%", "0.0%"],
            ["hi → en",        "34.22", "65.19", "0.261", "264.2", "0.0%", "0.0%"],
            ["hi → ta",        "8.20",  "45.02", "1.946", "35.5",  "0.0%", "0.0%"],
            ["hi → te",        "4.60",  "36.33", "1.862", "37.1",  "0.0%", "0.0%"],
            ["ta → en",        "18.47", "58.29", "0.269", "286.4", "0.0%", "0.0%"],
            ["ta → hi",        "4.45",  "30.71", "1.601", "48.1",  "0.0%", "0.0%"],
            ["ta → te",        "3.61",  "31.31", "1.634", "47.1",  "0.0%", "0.0%"],
            ["te → en",        "14.49", "49.61", "0.290", "259.9", "0.0%", "0.0%"],
            ["te → hi",        "9.79",  "40.07", "1.641", "46.0",  "0.0%", "0.0%"],
            ["te → ta",        "4.49",  "40.86", "1.939", "38.9",  "0.0%", "0.0%"],
            ["— Mean (12 Dir)","10.26", "43.71", "1.397", "98.3",  "0.0%", "0.0%"],
        ],
        [1.1, 0.95, 0.90, 1.05, 1.10, 0.65, 0.65],
        aligns=[WD_ALIGN_PARAGRAPH.LEFT,
                WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER])
    add_figure(doc, "fig4_bleu_chrf_12dir.png",
        "Figure 7.2: SacreBLEU and chrF++ scores across all 12 translation directions on the "
        "zero-overlap held-out test set (Beam k=2, MPS).")
    add_bullet(doc, "Strong Indic-to-English Generalisation: ",
        "hi→en attains 34.22 BLEU / 65.19 chrF++, ta→en 18.47 / 58.29, te→en 14.49 / 49.61, "
        "benefiting from low English subword fertility (1.482 subwords/word).")
    add_bullet(doc, "SacreBLEU vs. chrF++ Gap on Agglutinative Targets: ",
        "en→ta BLEU 4.91 vs. chrF++ 39.74: single-reference BLEU penalises valid Tamil "
        "case/tense suffixes whereas chrF++ captures genuine morphological alignment.")
    add_bullet(doc, "Direct Indic↔Indic Translation: ",
        "hi→ta (45.02 chrF++), te→ta (40.86), te→hi (40.07) achieved in a single forward pass, "
        "0.0% empty outputs, 0.0% repetitions across all 48 test evaluations.")

    subsection_heading(doc, "7.3.2  Subword Fertility and Qualitative Translation Analysis")
    add_body(doc,
        "Figure 7.3(a) quantifies empirical ByteLevel BPE fertility (V = 24,576) across the "
        "40-record parallel benchmark. Figure 7.3(b) illustrates cross-attention SVO→SOV alignment "
        "for the held-out test sentence 'Natural language processing analyzes syntax and semantics "
        "of text.'")
    add_figure(doc, "fig5_fertility_and_alignment.png",
        "Figure 7.3: (a) Empirical ByteLevel BPE fertility across 4 scripts (V = 24,576); "
        "(b) Cross-attention SVO-to-SOV alignment heatmap over held-out test tokens.")
    add_bullet(doc, "Fluent Semantic Transfer (te→en, hi→en): ",
        "Telugu 'Deep learning has revolutionised image recognition and speech processing' decoded "
        "accurately as 'Deep Learning Image Recognition and Speech Processing have brought "
        "revolutionary changes.' hi→en preserves domain terminology consistently.")
    add_bullet(doc, "Morphological and Lexical Drift Error Analysis: ",
        "On low-frequency abstract nouns such as 'Curiosity', the model occasionally substitutes "
        "semantically adjacent high-frequency lemmas (e.g. 'Wisdom' in hi→en). On en→ta with "
        "7.48 subwords/word average fertility, the 96-token max_len budget and 3-gram blocking "
        "occasionally yield truncated clause endings before the final finite verb.")

    section_heading(doc, "7.4  Ablation and Architectural Efficiency Analysis")
    add_body(doc,
        "Figure 7.4 examines per-direction inference latency vs. chrF++ and beam width trade-offs.")
    add_figure(doc, "fig6_latency_and_scaling.png",
        "Figure 7.4: (a) Per-direction inference latency vs. chrF++ on Apple MPS (113.29M, k=2); "
        "(b) Latency vs. quality trade-off across Greedy (k=1) and Beam Search (k=2, 4) ablations.")
    add_table(doc,
        "Table 7.1b: Beam width latency vs. quality ablation (mean over all 12 directions).",
        ["Decoding", "Beam k", "Mean chrF++ ↑", "Mean Latency (s) ↓"],
        [
            ["Greedy",     "1", "42.91", "0.42"],
            ["Beam Search","2", "43.71", "0.85"],
            ["Beam Search","4", "43.88", "1.45"],
        ],
        [1.8, 1.0, 2.0, 2.0],
        aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER,
                WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT])
    add_bullet(doc, "Asymmetric 8E/4D Latency Advantage: ",
        "Decoding into English (hi/ta/te→en) takes 0.26–0.29 s per sentence (260–286 chars/s), "
        "whereas Indic targets take 1.40–1.99 s. The 4-layer decoder reduces per-step cost by "
        "33% vs. the 6-layer TranslateMe-V2 stack.")
    add_bullet(doc, "Beam Width Pareto: ",
        "k=2 offers the optimal interactive trade-off (+0.80 chrF++ over greedy for +102% "
        "latency); k=4 yields diminishing returns (+0.17 chrF++ for +71% additional latency). "
        "DEFAULT_BEAMS=2 is therefore used in production FastAPI serving.")

    section_heading(doc, "7.5  Software Verification and Test Suite Audit")
    add_body(doc,
        "The repository is verified by a comprehensive pytest suite of 50 tests across 9 modules, "
        "summarised in Table 7.2. All 50 tests were audited directly from tests/*.py.")
    add_table(doc,
        "Table 7.2: Complete audit of all 50 automated unit, architectural, purity, and API tests.",
        ["Test Module", "Count", "Verified Behaviours"],
        [
            ["test_modern_transformer.py", "14",
             "RMSNorm invariance; RoPE norm preservation; SwiGLU shapes; QK-Norm + SDPA; "
             "113.29M & 111.72M parameter bounds; pause.flag + deterministic resume; "
             "Gemma-2 soft-cap; KV-cache parity; 12-dir script purity; DDP token-budget batching."],
            ["test_api.py", "11",
             "/health, /languages, /detect-language, /translate (beam=2, Tamil/Telugu/Indic↔Indic), "
             "400 validation errors, /lab/attention shape, /lab/info, /model/info, "
             "/document/translate, /history, /analytics with isolated SQLite."],
            ["test_custom_transformer.py", "9",
             "Scaled embeddings + sinusoidal PE; SDPA softmax row-sums; MHA shapes; "
             "causal mask lower-triangularity; Seq2Seq forward; zero future-token leakage; "
             "beam search; 3-way tied weights; cross-attention shape extraction."],
            ["test_overfitting.py", "4",
             "Tiny corpus memorisation (<0.05 loss, 100% exact greedy & beam match); "
             "EOS clamping; 3-way simultaneous batch EOS edge cases."],
            ["test_data_pipeline.py", "4",
             "Unicode NFC + zero-width strip; length/ratio filter + deduplication; "
             "80/10/10 zero-overlap split; 4-way curated corpus pairs."],
            ["test_document_translation.py", "3",
             "TXT paragraph extraction; in-memory PyMuPDF PDF extraction; empty file HTTP 400."],
            ["test_multilingual_tokenizer.py", "2",
             "Language registry + <2xx> tags; BPE training, special IDs, lossless 4-script roundtrip."],
            ["test_repository_purity.py", "2",
             "Zero prohibited pretrained imports (from_pretrained, NLLB, mBART, etc.)."],
            ["test_leakage.py", "1",
             "run_comprehensive_leakage_audit(): 0.00% exact, fuzzy, cross-direction, tokeniser leakage."],
            ["— Total", "50", "All 50 unit, architecture, purity, leakage, and API tests verified."],
        ],
        [2.1, 0.6, 3.8],
        aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT])

    # ═════════════════════════════════════════════════════════════════════════
    # CHAPTER 8
    # ═════════════════════════════════════════════════════════════════════════
    chapter_heading(doc, "Chapter 8: CONCLUSION AND FUTURE SCOPE")

    section_heading(doc, "8.1  Summary of Project Outcomes")
    add_body(doc,
        "This project designed, implemented, trained, evaluated, and deployed TranslateMe — a "
        "completely from-scratch Multilingual Neural Machine Translation system spanning all 12 "
        "ordered directions across English, Hindi, Tamil, and Telugu, without pretrained foundation "
        "checkpoints. Starting from a 6.04M prototype (val loss 4.6013) and a 27.97M Post-LN "
        "baseline (val loss 2.2957), we engineered a modern 113.29M Asymmetric "
        "(8-Encoder / 4-Decoder, V = 24,576) architecture combining Pre-LN RMSNorm, 2D complex-"
        "plane RoPE, SwiGLU, QK-Norm, LayerScale, Gemma-2 logit soft-capping, fused SDPA, "
        "O(L) KV-caching, and 3-way tied embeddings.")
    add_body(doc,
        "On preemptible Kaggle Dual Tesla T4 GPUs, the deterministic resumable DDP trainer ran "
        "for 137,500 optimiser steps (5 epochs), achieving un-smoothed validation cross-entropy "
        "loss 1.0593 (perplexity ≈ 2.88) with smooth, spike-free convergence. On independent "
        "zero-overlap held-out records (Beam k=2), the model achieved mean chrF++ 43.71 "
        "(peak 65.19 on hi→en) and mean SacreBLEU 10.26 (peak 34.22 on hi→en), with 0.0% "
        "empty generations and 0.0% repetition loops across 48 evaluations, deployed through a "
        "containerised FastAPI + SQLite + PyMuPDF + React 18 platform, backed by 50/50 passing "
        "automated tests.")

    section_heading(doc, "8.2  Practical Engineering Applications")
    add_bullet(doc, "Interactive Indic–English Web Translation and Document Processing: ",
        "Users can translate conversational text, upload multi-page .pdf and .txt documents "
        "preserving paragraph structure, and review persisted history and usage analytics in an "
        "offline-capable Docker container.")
    add_bullet(doc, "Educational and Research Interpretability: ",
        "The Deep Learning Laboratory exposes real 12-head cross-attention alignments and "
        "empirical loss trajectories, serving as a transparent pedagogical workbench for "
        "studying SVO-to-SOV reordering and Indic subword segmentation.")
    add_bullet(doc, "Reusable Preemptible Cloud Training Infrastructure: ",
        "The atomic checkpointing, pause.flag interruption, DistributedBucketBatchSampler, and "
        "exact RNG/optimizer restoration framework can be transferred directly to any PyTorch "
        "sequence modelling workload on time-limited academic GPUs.")

    section_heading(doc, "8.3  Current Limitations and Future Scope")
    add_numbered_obj(doc, 1, "Dravidian Subword Fertility and Vocabulary Allocation: ",
        "Tamil (7.48 subwords/word) and Telugu (6.90) fragment ~5× more heavily than English "
        "(1.48) under the shared 24,576-token vocabulary, inflating Indic generation latency and "
        "occasionally truncating long suffixes at max_len = 96. Future work should construct "
        "temperature-balanced SentencePiece vocabularies of 32,768–49,152 tokens.")
    add_numbered_obj(doc, 2, "Extended Corpus Scaling and FLORES-200 Benchmarking: ",
        "Extending training across the full 5M+ Samanantar/IIT-Bombay/PMIndia mixture and "
        "evaluating against the 1,012-sentence FLORES-200 devtest benchmark will broaden "
        "lexical recall on rare everyday nouns.")
    add_numbered_obj(doc, 3, "Quantisation and Speculative Decoding: ",
        "INT8/INT4 weight-only quantisation or TorchCompile custom FlashAttention-2 kernels, "
        "alongside speculative draft decoding, can compress the 432.3 MB FP32 footprint and "
        "reduce Indic target latency on edge CPUs and Apple MPS.")
    add_numbered_obj(doc, 4, "Scaling to All 22 Scheduled Indian Languages: ",
        "The <2lang> control-token architecture and script-masking framework are fully modular "
        "(language_registry.py); they can be expanded cleanly to Bengali, Marathi, Kannada, "
        "Malayalam, Gujarati, and Punjabi using the same Samanantar multi-way clustering pipeline.")

    # ═════════════════════════════════════════════════════════════════════════
    # REFERENCES
    # ═════════════════════════════════════════════════════════════════════════
    chapter_heading(doc, "REFERENCES")
    refs = [
        '[1]  A. Vaswani, N. Shazeer, N. Parmar, J. Uszkoreit, L. Jones, A. N. Gomez, Ł. Kaiser, '
        'and I. Polosukhin, "Attention Is All You Need," NeurIPS, 2017.',
        '[2]  D. Bahdanau, K. Cho, and Y. Bengio, "Neural Machine Translation by Jointly Learning '
        'to Align and Translate," ICLR, 2015.',
        '[3]  M.-T. Luong, H. Pham, and C. D. Manning, "Effective Approaches to Attention-based '
        'Neural Machine Translation," EMNLP, 2015.',
        '[4]  I. Sutskever, O. Vinyals, and Q. V. Le, "Sequence to Sequence Learning with Neural '
        'Networks," NeurIPS, 2014.',
        '[5]  K. Cho, B. van Merri\u00ebnboer, C. Gulcehre, D. Bahdanau, F. Bougares, H. Schwenk, '
        'and Y. Bengio, "Learning Phrase Representations using RNN Encoder\u2013Decoder for Statistical '
        'Machine Translation," EMNLP, 2014.',
        '[6]  P. Koehn, F. J. Och, and D. Marcu, "Statistical Phrase-Based Translation," '
        'NAACL-HLT, 2003.',
        '[7]  C. Wang, K. Cho, and J. Gu, "Neural Machine Translation with Byte-Level Subwords," '
        'AAAI, 2020.',
        '[8]  M. Johnson et al., "Google\'s Multilingual Neural Machine Translation System: Enabling '
        'Zero-Shot Translation," Transactions of the ACL, vol. 5, 2017.',
        '[9]  R. Xiong et al., "On Layer Normalization in the Transformer Architecture," ICML, 2020.',
        '[10] B. Zhang and R. Sennrich, "Root Mean Square Layer Normalization," NeurIPS, 2019.',
        '[11] J. Su, Y. Lu, S. Pan, A. Murtadha, B. Wen, and Y. Liu, "RoFormer: Enhanced '
        'Transformer with Rotary Position Embedding," arXiv:2104.09864, 2021.',
        '[12] N. Shazeer, "GLU Variants Improve Transformer," arXiv:2002.05202, 2020.',
        '[13] A. Henry, P. R. Dachapally, S. Pawar, and Y. Chen, "Query-Key Normalization for '
        'Transformers," Findings of EMNLP, 2020.',
        '[14] Gemma Team, "Gemma 2: Improving Open Language Models at a Practical Size," '
        'arXiv:2408.00118, 2024.',
        '[15] H. Touvron, M. Cord, A. Sablayrolles, G. Synnaeve, and H. J\u00e9gou, "Going Deeper '
        'with Image Transformers," ICCV, 2021.',
        '[16] T. Dao, D. Y. Fu, S. Ermon, A. Rudra, and C. R\u00e9, "FlashAttention: Fast and '
        'Memory-Efficient Exact Attention with IO-Awareness," NeurIPS, 2022.',
        '[17] A. Radford, J. Wu, R. Child, D. Luan, D. Amodei, and I. Sutskever, "Language Models '
        'are Unsupervised Multitask Learners," OpenAI Technical Report, 2019.',
        '[18] J. Kasai, N. Pappas, H. Peng, J. Cross, and N. A. Smith, "Deep Encoder, Shallow '
        'Decoder: Reevaluating Non-Autoregressive Machine Translation," ICLR, 2021.',
        '[19] R. Sennrich, B. Haddow, and A. Birch, "Neural Machine Translation of Rare Words '
        'with Subword Units," ACL, 2016.',
        '[20] O. Press and L. Wolf, "Using the Output Embedding to Improve Language Models," '
        'EACL, 2017.',
        '[21] M. Popovi\u0107, "chrF: Character n-gram F-score for Automatic MT Evaluation," '
        'WMT, 2015.',
        '[22] M. Popovi\u0107, "chrF++: Words Helping Character n-grams," WMT, 2017.',
        '[23] M. Post, "A Call for Clarity in Reporting BLEU Scores," WMT, 2018.',
        '[24] S. Gowda et al., "AI4Bharat Samanantar: A Large-Scale Parallel Corpus for Indic '
        'Languages," arXiv, 2021.',
        '[25] J. Tiedemann, "OPUS: Parallel Corpora for Everyone," LREC, 2012.',
        '[26] Y. Liu et al., "Multilingual Denoising Pre-training for Neural Machine Translation," '
        'Transactions of the ACL, vol. 8, 2020.',
        '[27] M. R. Costa-juss\u00e0 et al., "No Language Left Behind: Scaling Human-Centered Machine '
        'Translation," arXiv:2207.04672, 2022.',
    ]
    for ref in refs:
        p = doc.add_paragraph()
        fmt_para(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                 space_before=2, space_after=5, line_spacing=1.25)
        p.paragraph_format.left_indent       = Inches(0.35)
        p.paragraph_format.first_line_indent = Inches(-0.35)
        add_run(p, ref, size=10.5, color=BLACK)

    # ── Save ─────────────────────────────────────────────────────────────────
    doc.save(OUT)
    print(f"\n✓  Saved → {OUT}  ({OUT.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build()
