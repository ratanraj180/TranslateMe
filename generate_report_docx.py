"""
TranslateMe Academic Project Report Generator
Builds TranslateMe_Project_Report.docx modeling SRM University-AP academic standard.
"""

import os
import sys
from pathlib import Path
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

DOCX_OUT = Path("TranslateMe_Project_Report.docx")
FIG_DIR = Path("report_figures")

# Colors
COLOR_TEXT_MAIN = RGBColor(0x11, 0x18, 0x27)       # Near black (#111827)
COLOR_TEXT_MUTED = RGBColor(0x4B, 0x55, 0x63)      # Slate gray (#4B5563)
COLOR_PRIMARY = RGBColor(0x1E, 0x3A, 0x8A)         # Deep Navy (#1E3A8A)
COLOR_SECONDARY = RGBColor(0x06, 0x5F, 0x46)       # Deep Emerald (#065F46)
HEX_HEADER_BG = "F1F5F9"                           # Table header shading (#F1F5F9)
HEX_BORDER = "CBD5E1"                              # Subtle border (#CBD5E1)
HEX_CODE_BG = "F8FAFC"                             # Algorithm box (#F8FAFC)


# ---------------------------------------------------------------------------
# XML & Styling Helpers
# ---------------------------------------------------------------------------

def set_cell_margins(cell, top=120, bottom=120, left=160, right=160):
    """Set inner cell padding in twips (dxa). 20 twips = 1 pt."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(f'''
        <w:tcMar {nsdecls("w")}>
            <w:top w:w="{top}" w:type="dxa"/>
            <w:bottom w:w="{bottom}" w:type="dxa"/>
            <w:left w:w="{left}" w:type="dxa"/>
            <w:right w:w="{right}" w:type="dxa"/>
        </w:tcMar>
    ''')
    tcPr.append(tcMar)


def set_cell_shading(cell, color_hex=HEX_HEADER_BG):
    """Set background fill color of a table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    tcPr.append(shd)


def set_table_borders(table, color=HEX_BORDER, sz="4", val="single"):
    """Set subtle horizontal borders and remove vertical borders for academic look."""
    tblPr = table._tbl.tblPr
    borders = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:left w:val="none"/>
            <w:right w:val="none"/>
            <w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:insideV w:val="none"/>
        </w:tblBorders>
    ''')
    tblPr.append(borders)


def format_table_general(table, col_widths=None):
    """Apply academic formatting: center alignment, no split rows, repeat header."""
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table)
    for idx, row in enumerate(table.rows):
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        if idx == 0:
            trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
            for cell in row.cells:
                set_cell_shading(cell, HEX_HEADER_BG)
        for c_idx, cell in enumerate(row.cells):
            set_cell_margins(cell, top=100, bottom=100, left=140, right=140)
            if col_widths and c_idx < len(col_widths):
                cell.width = col_widths[c_idx]


def add_page_number_to_section(section, fmt="decimal", start_num=1):
    """Configure footer with centered page number and specific numbering format."""
    sectPr = section._sectPr
    # Remove any existing pgNumType
    for child in list(sectPr):
        if child.tag.endswith("pgNumType"):
            sectPr.remove(child)

    pgNumType = OxmlElement('w:pgNumType')
    pgNumType.set(qn('w:fmt'), fmt)
    if start_num is not None:
        pgNumType.set(qn('w:start'), str(start_num))
    sectPr.append(pgNumType)

    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.text = ""
    run = p.add_run()
    run.font.name = "Times New Roman"
    run.font.size = Pt(11)
    run.font.color.rgb = COLOR_TEXT_MUTED

    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def setup_document_styles(doc):
    """Configure standard page geometry (A4, 1-inch margins) and typography."""
    sec = doc.sections[0]
    sec.page_width = Inches(8.267)    # 210 mm
    sec.page_height = Inches(11.693)  # 297 mm
    sec.top_margin = Inches(1.0)
    sec.bottom_margin = Inches(1.0)
    sec.left_margin = Inches(1.0)
    sec.right_margin = Inches(1.0)

    # Base Normal Style
    style_normal = doc.styles['Normal']
    style_normal.font.name = 'Times New Roman'
    style_normal.font.size = Pt(12)
    style_normal.font.color.rgb = COLOR_TEXT_MAIN
    style_normal.paragraph_format.line_spacing = 1.5
    style_normal.paragraph_format.space_after = Pt(6)
    style_normal.paragraph_format.space_before = Pt(0)
    style_normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY


# ---------------------------------------------------------------------------
# Heading & Content Insertion Helpers
# ---------------------------------------------------------------------------

def add_chapter_title(doc, chapter_num, title_text):
    """Add formal Chapter header (Chapter X on line 1, Title in bold uppercase on line 2)."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True

    run_ch = p.add_run(f"Chapter {chapter_num}\n")
    run_ch.font.name = "Times New Roman"
    run_ch.font.size = Pt(15)
    run_ch.font.bold = True
    run_ch.font.color.rgb = COLOR_PRIMARY

    run_title = p.add_run(title_text.upper())
    run_title.font.name = "Times New Roman"
    run_title.font.size = Pt(16)
    run_title.font.bold = True
    run_title.font.color.rgb = COLOR_TEXT_MAIN

    p.paragraph_format.space_after = Pt(20)


def add_section_heading(doc, num_str, title_text):
    """Add Section Heading (13 pt bold uppercase, left-aligned)."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True

    run = p.add_run(f"{num_str}   {title_text.upper()}")
    run.font.name = "Times New Roman"
    run.font.size = Pt(13)
    run.font.bold = True
    run.font.color.rgb = COLOR_TEXT_MAIN
    return p


def add_subsection_heading(doc, num_str, title_text):
    """Add Subsection Heading (12 pt bold title case, left-aligned)."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(11)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True

    run = p.add_run(f"{num_str}  {title_text}")
    run.font.name = "Times New Roman"
    run.font.size = Pt(12)
    run.font.bold = True
    run.font.color.rgb = COLOR_TEXT_MAIN
    return p


def add_p(doc, text, bold_prefix=None, italic_prefix=None):
    """Add a body paragraph with 1.5 line spacing, 6 pt space after, justified."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.space_before = Pt(0)

    if bold_prefix:
        r_b = p.add_run(bold_prefix)
        r_b.font.name = "Times New Roman"
        r_b.font.size = Pt(12)
        r_b.font.bold = True

    if italic_prefix:
        r_i = p.add_run(italic_prefix)
        r_i.font.name = "Times New Roman"
        r_i.font.size = Pt(12)
        r_i.font.italic = True

    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(12)
    return p


def add_bullet(doc, text, bold_prefix=None):
    """Add a bullet point paragraph with neat indent."""
    p = doc.add_paragraph(style='List Bullet')
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.35
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.space_before = Pt(0)

    if bold_prefix:
        r_b = p.add_run(bold_prefix)
        r_b.font.name = "Times New Roman"
        r_b.font.size = Pt(12)
        r_b.font.bold = True

    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(12)
    return p


def add_equation(doc, eq_text, eq_num_str):
    """Add a formatted display equation with right-aligned equation number."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing = 1.3
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)

    # Tab stops: center at 3.13 in, right at 6.26 in
    p.paragraph_format.tab_stops.add_tab_stop(Inches(3.13), docx.enum.text.WD_TAB_ALIGNMENT.CENTER)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(6.25), docx.enum.text.WD_TAB_ALIGNMENT.RIGHT)

    r_tab1 = p.add_run("\t")
    r_eq = p.add_run(eq_text)
    r_eq.font.name = "Cambria Math"
    r_eq.font.size = Pt(11.5)
    r_eq.font.italic = True

    r_tab2 = p.add_run("\t")
    r_num = p.add_run(f"({eq_num_str})")
    r_num.font.name = "Times New Roman"
    r_num.font.size = Pt(11)
    r_num.font.bold = True
    return p


def add_figure_image(doc, fig_path, caption_str, width_in=6.1):
    """Embed high-DPI figure with centered caption below and keep_with_next."""
    if not Path(fig_path).exists():
        print(f"Warning: Figure path not found: {fig_path}")
        return

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(10)
    p_img.paragraph_format.space_after = Pt(4)
    p_img.paragraph_format.keep_with_next = True

    run_img = p_img.add_run()
    run_img.add_picture(str(fig_path), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(2)
    p_cap.paragraph_format.space_after = Pt(14)
    p_cap.paragraph_format.line_spacing = 1.25

    # Split caption prefix e.g. "Figure 5.1:" and title
    if ":" in caption_str:
        prefix, rest = caption_str.split(":", 1)
        r_pre = p_cap.add_run(prefix + ":")
        r_pre.font.name = "Times New Roman"
        r_pre.font.size = Pt(10.5)
        r_pre.font.bold = True
        r_txt = p_cap.add_run(rest)
        r_txt.font.name = "Times New Roman"
        r_txt.font.size = Pt(10.5)
    else:
        r = p_cap.add_run(caption_str)
        r.font.name = "Times New Roman"
        r.font.size = Pt(10.5)
        r.font.bold = True


def add_table_caption(doc, caption_str):
    """Add table caption above table with keep_with_next."""
    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_cap.paragraph_format.space_before = Pt(12)
    p_cap.paragraph_format.space_after = Pt(4)
    p_cap.paragraph_format.line_spacing = 1.25
    p_cap.paragraph_format.keep_with_next = True

    if ":" in caption_str:
        prefix, rest = caption_str.split(":", 1)
        r_pre = p_cap.add_run(prefix + ":")
        r_pre.font.name = "Times New Roman"
        r_pre.font.size = Pt(10.5)
        r_pre.font.bold = True
        r_txt = p_cap.add_run(rest)
        r_txt.font.name = "Times New Roman"
        r_txt.font.size = Pt(10.5)
    else:
        r = p_cap.add_run(caption_str)
        r.font.name = "Times New Roman"
        r.font.size = Pt(10.5)
        r.font.bold = True
    return p_cap


def add_algorithm_box(doc, alg_title, input_text, output_text, steps):
    """Add a styled formal algorithm block with borders and step lines."""
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    cell = table.cell(0, 0)
    cell.width = Inches(6.25)
    set_cell_shading(cell, HEX_CODE_BG)
    set_cell_margins(cell, top=140, bottom=140, left=180, right=180)

    # Border: box style
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(f'''
        <w:tcBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_BORDER}"/>
            <w:bottom w:val="single" w:sz="6" w:space="0" w:color="{HEX_BORDER}"/>
            <w:left w:val="single" w:sz="6" w:space="0" w:color="{HEX_BORDER}"/>
            <w:right w:val="single" w:sz="6" w:space="0" w:color="{HEX_BORDER}"/>
        </w:tcBorders>
    ''')
    tcPr.append(tcBorders)

    p = cell.paragraphs[0]
    p.paragraph_format.line_spacing = 1.25
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    r_title = p.add_run(f"Algorithm: {alg_title}\n")
    r_title.font.name = "Times New Roman"
    r_title.font.size = Pt(11)
    r_title.font.bold = True
    r_title.font.color.rgb = COLOR_PRIMARY

    # Input / Output
    p_io = cell.add_paragraph()
    p_io.paragraph_format.line_spacing = 1.2
    p_io.paragraph_format.space_after = Pt(6)
    r_in = p_io.add_run("Input:  ")
    r_in.font.bold = True
    r_in.font.size = Pt(10)
    p_io.add_run(input_text + "\n").font.size = Pt(10)
    r_out = p_io.add_run("Output: ")
    r_out.font.bold = True
    r_out.font.size = Pt(10)
    p_io.add_run(output_text).font.size = Pt(10)

    # Dividing line in text
    p_div = cell.add_paragraph()
    p_div.paragraph_format.space_after = Pt(4)
    p_div.paragraph_format.line_spacing = 1.0
    r_div = p_div.add_run("—" * 60)
    r_div.font.color.rgb = RGBColor(0x94, 0xA3, 0xB8)

    # Steps
    for step in steps:
        p_step = cell.add_paragraph()
        p_step.paragraph_format.line_spacing = 1.2
        p_step.paragraph_format.space_before = Pt(1)
        p_step.paragraph_format.space_after = Pt(1)
        r_st = p_step.add_run(step)
        r_st.font.name = "Consolas"
        r_st.font.size = Pt(9.2)

    # Spacing after algorithm table
    p_after = doc.add_paragraph()
    p_after.paragraph_format.space_after = Pt(6)


def add_toc_line(doc, title, page_str, level=1):
    """Add a formal Table of Contents entry with dotted tab leaders."""
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.25
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)

    # Configure right-aligned tab stop at 6.25 inches with dot leader (leader=1)
    tab_stops = p.paragraph_format.tab_stops
    ts = tab_stops.add_tab_stop(Inches(6.25), docx.enum.text.WD_TAB_ALIGNMENT.RIGHT, docx.enum.text.WD_TAB_LEADER.DOTS)

    if level == 1:
        p.paragraph_format.space_before = Pt(4)
        run_t = p.add_run(title)
        run_t.font.name = "Times New Roman"
        run_t.font.size = Pt(11.5)
        run_t.font.bold = True
        run_t.font.color.rgb = COLOR_TEXT_MAIN

        p.add_run("\t")
        run_p = p.add_run(str(page_str))
        run_p.font.name = "Times New Roman"
        run_p.font.size = Pt(11.5)
        run_p.font.bold = True
    elif level == 2:
        run_indent = p.add_run("    ")
        run_t = p.add_run(title)
        run_t.font.name = "Times New Roman"
        run_t.font.size = Pt(11)
        run_t.font.color.rgb = COLOR_TEXT_MAIN

        p.add_run("\t")
        run_p = p.add_run(str(page_str))
        run_p.font.name = "Times New Roman"
        run_p.font.size = Pt(11)
    else:
        run_indent = p.add_run("        ")
        run_t = p.add_run(title)
        run_t.font.name = "Times New Roman"
        run_t.font.size = Pt(10.5)
        run_t.font.color.rgb = COLOR_TEXT_MUTED

        p.add_run("\t")
        run_p = p.add_run(str(page_str))
        run_p.font.name = "Times New Roman"
        run_p.font.size = Pt(10.5)


# ---------------------------------------------------------------------------
# FRONT MATTER BUILDERS
# ---------------------------------------------------------------------------

def build_front_matter_section1(doc):
    """Section 1: Title Page, Declaration, and Bonafide Certificate (clean/no numbers)."""
    # ----------------------------------------------------
    # Page 1: Title Page
    # ----------------------------------------------------
    p_t = doc.add_paragraph()
    p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_t.paragraph_format.space_before = Pt(14)
    p_t.paragraph_format.space_after = Pt(18)
    r_t = p_t.add_run("TRANSLATEME: A PURE-PYTORCH MULTILINGUAL NEURAL MACHINE TRANSLATION SYSTEM WITH MODERN TRANSFORMER PRIMITIVES AND DETERMINISTIC RESUMABLE TRAINING")
    r_t.font.name = "Times New Roman"
    r_t.font.size = Pt(15.5)
    r_t.font.bold = True
    r_t.font.color.rgb = COLOR_PRIMARY

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.line_spacing = 1.3
    p_sub.paragraph_format.space_after = Pt(16)
    r_sub = p_sub.add_run("Project Report Submitted to the\nSRM University-AP, Andhra Pradesh\nfor the partial fulfillment of the requirements to award the degree of")
    r_sub.font.name = "Times New Roman"
    r_sub.font.size = Pt(12)

    p_deg = doc.add_paragraph()
    p_deg.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_deg.paragraph_format.line_spacing = 1.3
    p_deg.paragraph_format.space_after = Pt(16)
    r_deg = p_deg.add_run("Bachelor of Technology\nin\nComputer Science & Engineering\nSchool of Engineering & Sciences")
    r_deg.font.name = "Times New Roman"
    r_deg.font.size = Pt(13)
    r_deg.font.bold = True

    p_by = doc.add_paragraph()
    p_by.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_by.paragraph_format.line_spacing = 1.3
    p_by.paragraph_format.space_after = Pt(14)
    p_by.add_run("submitted by\n").font.size = Pt(11.5)
    r_st1 = p_by.add_run("Ratan Raj (AP23110010515)\n")
    r_st1.font.bold = True
    r_st1.font.size = Pt(12.5)
    r_st2 = p_by.add_run("Harsh Kumar (AP23110010399)")
    r_st2.font.bold = True
    r_st2.font.size = Pt(12.5)

    p_g = doc.add_paragraph()
    p_g.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_g.paragraph_format.line_spacing = 1.3
    p_g.paragraph_format.space_after = Pt(12)
    p_g.add_run("Under the Guidance of\n").font.size = Pt(11.5)
    r_gn = p_g.add_run("Mr. Bojja Venu\n")
    r_gn.font.bold = True
    r_gn.font.size = Pt(12.5)
    p_g.add_run("Assistant Professor").font.size = Pt(11.5)

    # SRM Logo
    logo_path = FIG_DIR / "srm_logo.png"
    if logo_path.exists():
        p_logo = doc.add_paragraph()
        p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_logo.paragraph_format.space_before = Pt(8)
        p_logo.paragraph_format.space_after = Pt(12)
        p_logo.add_run().add_picture(str(logo_path), width=Inches(1.55))

    p_dept = doc.add_paragraph()
    p_dept.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dept.paragraph_format.line_spacing = 1.3
    p_dept.paragraph_format.space_after = Pt(0)
    r_dp = p_dept.add_run("Department of Computer Science & Engineering\n")
    r_dp.font.bold = True
    r_dp.font.size = Pt(13)
    p_dept.add_run("SRM University-AP\nNeerukonda, Mangalagiri, Guntur\nAmaravati, Andhra Pradesh - 522 240\nNovember 2026").font.size = Pt(11.5)

    doc.add_page_break()

    # ----------------------------------------------------
    # Page 2: Declaration
    # ----------------------------------------------------
    p_dec_h = doc.add_paragraph()
    p_dec_h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dec_h.paragraph_format.space_before = Pt(24)
    p_dec_h.paragraph_format.space_after = Pt(20)
    r_dh = p_dec_h.add_run("DECLARATION")
    r_dh.font.name = "Times New Roman"
    r_dh.font.size = Pt(16)
    r_dh.font.bold = True

    add_p(doc, "I/We undersigned hereby declare that the project report TranslateMe: A Pure-PyTorch Multilingual Neural Machine Translation System with Modern Transformer Primitives and Deterministic Resumable Training submitted for partial fulfillment of the requirements for the award of the degree of Bachelor of Technology in the Department of Computer Science & Engineering, SRM University-AP, is a bonafide work done by us under the supervision of Mr. Bojja Venu. This submission represents our ideas in our own words and where ideas or words of others have been included, we have adequately and accurately cited and referenced the original sources. We also declare that we have adhered to ethics of academic honesty and integrity and have not misrepresented or fabricated any data or idea or fact or source in our submission. I/We understand that any violation of the above will be a cause for disciplinary action by the institute and/or the University and can also evoke penal action from the sources which have thus not been properly cited or from whom proper permission has not been obtained. This report has not previously formed the basis for the award of any degree of any other University or Institute.")

    p_sig_sp = doc.add_paragraph()
    p_sig_sp.paragraph_format.space_before = Pt(36)

    # Declaration Signature Table
    sig_table = doc.add_table(rows=3, cols=4)
    sig_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_w = [Inches(1.8), Inches(1.8), Inches(1.3), Inches(1.8)]
    format_table_general(sig_table, col_w)
    set_table_borders(sig_table, color="FFFFFF") # Borderless

    sig_table.cell(0, 0).paragraphs[0].text = "Place : Amaravati"
    sig_table.cell(0, 2).paragraphs[0].text = "Date : November 2026"

    sig_table.cell(1, 0).paragraphs[0].text = "Name of student :"
    sig_table.cell(1, 1).paragraphs[0].text = "Ratan Raj (AP23110010515)"
    sig_table.cell(1, 2).paragraphs[0].text = "Signature :"
    sig_table.cell(1, 3).paragraphs[0].text = "....................................."

    sig_table.cell(2, 0).paragraphs[0].text = "Name of student :"
    sig_table.cell(2, 1).paragraphs[0].text = "Harsh Kumar (AP23110010399)"
    sig_table.cell(2, 2).paragraphs[0].text = "Signature :"
    sig_table.cell(2, 3).paragraphs[0].text = "....................................."

    doc.add_page_break()

    # ----------------------------------------------------
    # Page 3: Bonafide Certificate
    # ----------------------------------------------------
    p_bon_dept = doc.add_paragraph()
    p_bon_dept.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_bon_dept.paragraph_format.space_before = Pt(14)
    p_bon_dept.paragraph_format.space_after = Pt(2)
    r_bd = p_bon_dept.add_run("DEPARTMENT OF COMPUTER SCIENCE & ENGINEERING\nSRM University-AP\n")
    r_bd.font.bold = True
    r_bd.font.size = Pt(13)
    p_bon_dept.add_run("Neerukonda, Mangalagiri, Guntur, Amaravati, Andhra Pradesh - 522 240").font.size = Pt(10.5)

    if logo_path.exists():
        p_logo2 = doc.add_paragraph()
        p_logo2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_logo2.paragraph_format.space_before = Pt(8)
        p_logo2.paragraph_format.space_after = Pt(14)
        p_logo2.add_run().add_picture(str(logo_path), width=Inches(1.35))

    p_bon_h = doc.add_paragraph()
    p_bon_h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_bon_h.paragraph_format.space_after = Pt(16)
    r_bh = p_bon_h.add_run("BONAFIDE CERTIFICATE")
    r_bh.font.name = "Times New Roman"
    r_bh.font.size = Pt(15.5)
    r_bh.font.bold = True

    add_p(doc, "This is to certify that the report entitled TranslateMe: A Pure-PyTorch Multilingual Neural Machine Translation System with Modern Transformer Primitives and Deterministic Resumable Training submitted by Ratan Raj (AP23110010515) and Harsh Kumar (AP23110010399) to SRM University-AP in partial fulfillment of the requirements for the award of the Degree of Bachelor of Technology in the Department of Computer Science & Engineering is a bonafide record of the project work carried out under my guidance and supervision. This report in any form has not been submitted to any other University or Institute for any purpose.")

    p_sp3 = doc.add_paragraph()
    p_sp3.paragraph_format.space_before = Pt(46)

    cert_table = doc.add_table(rows=1, cols=2)
    cert_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    format_table_general(cert_table, [Inches(3.1), Inches(3.1)])
    set_table_borders(cert_table, color="FFFFFF")

    c_left = cert_table.cell(0, 0).paragraphs[0]
    c_left.paragraph_format.line_spacing = 1.3
    r_gl = c_left.add_run("Project Guide / Supervisor\n\nName: Mr. Bojja Venu\nSignature: ....................................\n\nAssistant Professor\nDept. of Computer Science & Engineering\nSRM University-AP")
    r_gl.font.name = "Times New Roman"
    r_gl.font.size = Pt(11)

    c_right = cert_table.cell(0, 1).paragraphs[0]
    c_right.paragraph_format.line_spacing = 1.3
    r_hl = c_right.add_run("Head of the Department\n\nName: Dr. V M Manikandan\nSignature: ....................................\n\nAssociate Professor & HoD\nDept. of Computer Science & Engineering\nSRM University-AP")
    r_hl.font.name = "Times New Roman"
    r_hl.font.size = Pt(11)


def build_front_matter_section2(doc):
    """Section 2: Acknowledgment (i), Abstract (ii), Contents (iii-iv), LOT (v), LOF (vi)."""
    # Create new section for Roman numeral page numbers
    sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
    sec2.footer.is_linked_to_previous = False
    add_page_number_to_section(sec2, fmt="lowerRoman", start_num=1)

    # ----------------------------------------------------
    # Page i: Acknowledgment
    # ----------------------------------------------------
    p_ack_h = doc.add_paragraph()
    p_ack_h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ack_h.paragraph_format.space_before = Pt(20)
    p_ack_h.paragraph_format.space_after = Pt(18)
    r_ah = p_ack_h.add_run("ACKNOWLEDGMENT")
    r_ah.font.name = "Times New Roman"
    r_ah.font.size = Pt(16)
    r_ah.font.bold = True

    add_p(doc, "We want to thank everyone who helped us complete this Undergraduate Research Opportunity Project (UROP) on TranslateMe: A Pure-PyTorch Multilingual Neural Machine Translation System with Modern Transformer Primitives and Deterministic Resumable Training in the Department of Computer Science & Engineering at SRM University-AP.")

    add_p(doc, "Our special thanks go to our project guide, Mr. Bojja Venu, Assistant Professor in the Department of Computer Science & Engineering, SRM University-AP. Weekly technical discussions with him kept our mathematical formulation honest, challenged our tensor implementations from first principles, and helped us design fair, zero-leakage experimental comparisons against classical and modern baseline architectures. His emphasis on scientific reproducibility, empirical rigor, and clean software abstractions greatly shaped our methodology.")

    add_p(doc, "We also express our sincere gratitude to Dr. V M Manikandan, Head of the Department of Computer Science & Engineering, along with the School of Engineering and Sciences, for access to academic workstation compute, GPU facilities, and support throughout the UROP term. The departmental environment fostered deep exploration into pure deep learning systems.")

    add_p(doc, "Lastly, we appreciate our peers, lab colleagues, and families for their constant encouragement while we debugged multi-GPU DDP training loops, handled cloud session timeouts, engineered automated testing suites, and compiled this final report.")

    p_ack_sig = doc.add_paragraph()
    p_ack_sig.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_ack_sig.paragraph_format.space_before = Pt(24)
    p_ack_sig.paragraph_format.line_spacing = 1.3
    r_as = p_ack_sig.add_run("Ratan Raj (Reg. No. AP23110010515)\nHarsh Kumar (Reg. No. AP23110010399)\nDepartment of Computer Science & Engineering\nSRM University-AP, Amaravati")
    r_as.font.name = "Times New Roman"
    r_as.font.size = Pt(11.5)
    r_as.font.bold = True

    doc.add_page_break()

    # ----------------------------------------------------
    # Page ii: Abstract
    # ----------------------------------------------------
    p_abs_h = doc.add_paragraph()
    p_abs_h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_abs_h.paragraph_format.space_before = Pt(20)
    p_abs_h.paragraph_format.space_after = Pt(18)
    r_absh = p_abs_h.add_run("ABSTRACT")
    r_absh.font.name = "Times New Roman"
    r_absh.font.size = Pt(16)
    r_absh.font.bold = True

    add_p(doc, "Contemporary multilingual Neural Machine Translation (NMT) applications frequently wrap opaque, externally pretrained foundation checkpoints such as Meta AI's NLLB-200 or mBART, obscuring architectural ownership, training dynamics, subword tokenization mechanics, and gradient propagation behavior. This project presents TranslateMe, an end-to-end Multilingual NMT system implemented and trained completely from random Gaussian parameter initialization in pure PyTorch across all 12 ordered translation directions connecting English (en), Hindi (hi), Tamil (ta), and Telugu (te), without relying on any pretrained weights or Hugging Face model classes.")

    add_p(doc, "To resolve gradient degradation, attention logit spikes, and subword fragmentation across Indo-Aryan (Devanagari) and Dravidian (Tamil, Telugu) scripts, TranslateMe progresses from a classical 27.97M-parameter Post-LN Transformer baseline (Seq2SeqTransformer, reaching 2.2957 validation loss on 183,314 pairs) to a modern 100M+-scale architecture (ModernSeq2SeqTransformer). The modern design integrates Pre-LN Root Mean Square Normalization (RMSNorm), Rotary Position Embeddings (RoPE), SwiGLU bilinear gated feed-forward networks, per-head QK-Norm, residual LayerScale (gamma=0.1), Gemma-2 logit soft-capping (+/- 30.0), PyTorch fused Scaled Dot-Product Attention (SDPA), O(L) KV-cached decoding, and three-way tied embeddings. We specify both a balanced 111.72M (6E/6D, V=16,384) TranslateMe-V2 variant and an asymmetric 113.29M (8E/4D, V=24,576, d_model=768, 12 heads) production model trained on cluster-isolated AI4Bharat Samanantar and OPUS Tatoeba corpora using a ByteLevel BPE tokenizer with canonical Unicode NFC normalization and <2lang> control tags.")

    add_p(doc, "For preemptible Kaggle Dual Tesla T4 GPUs, we engineer a deterministic resumable Distributed Data Parallel (DDP) trainer (resumable_trainer.py and train_from_github.py) featuring pause.flag touch-file interruption, SIGINT/SIGTERM traps, atomic checkpointing (.tmp -> os.replace), full optimizer/scaler/RNG restoration, and length-bucketed batching. Across 5 epochs (137,500 optimizer steps), the 113.29M model achieves a validation cross-entropy loss of 1.0593 and attains a held-out mean chrF++ of 43.71 (up to 65.19 on hi->en) and mean SacreBLEU of 10.26 (up to 34.22 on hi->en) with 0.0% empty or repetitive outputs. The trained model is deployed via a containerized FastAPI, SQLite, PyMuPDF, and React 18 + TypeScript web platform exposing live cross-attention heatmaps, verified by 50/50 passing automated tests.")

    doc.add_page_break()

    # ----------------------------------------------------
    # Page iii - iv: Contents
    # ----------------------------------------------------
    p_toc_h = doc.add_paragraph()
    p_toc_h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_toc_h.paragraph_format.space_before = Pt(20)
    p_toc_h.paragraph_format.space_after = Pt(16)
    r_th = p_toc_h.add_run("CONTENTS")
    r_th.font.name = "Times New Roman"
    r_th.font.size = Pt(16)
    r_th.font.bold = True

    # Detailed TOC with dotted tab leader lines
    add_toc_line(doc, "ACKNOWLEDGMENT", "i", level=1)
    add_toc_line(doc, "ABSTRACT", "ii", level=1)
    add_toc_line(doc, "LIST OF TABLES", "v", level=1)
    add_toc_line(doc, "LIST OF FIGURES", "vi", level=1)

    add_toc_line(doc, "Chapter 1.   INTRODUCTION TO THE PROJECT", "1", level=1)
    add_toc_line(doc, "1.1   Background and Research Context", "1", level=2)
    add_toc_line(doc, "1.2   Problem Statement", "2", level=2)
    add_toc_line(doc, "1.3   Project Objectives", "3", level=2)
    add_toc_line(doc, "1.4   Scope and Report Organization", "4", level=2)

    add_toc_line(doc, "Chapter 2.   MOTIVATION AND SIGNIFICANCE", "5", level=1)
    add_toc_line(doc, "2.1   Script Divergence and Subword Fertility Across Indic Languages", "5", level=2)
    add_toc_line(doc, "2.2   Gradient Degradation and Attention Logit Explosion in Post-LN Models", "6", level=2)
    add_toc_line(doc, "2.3   Compute Volatility and Fault Tolerance on Preemptible Cloud GPUs", "7", level=2)
    add_toc_line(doc, "2.4   Scientific Integrity, Zero Data Leakage, and Rigorous Evaluation", "8", level=2)
    add_toc_line(doc, "2.5   Full-Stack Interpretability and Practical Deployment Accessibility", "8", level=2)

    add_toc_line(doc, "Chapter 3.   LITERATURE SURVEY", "9", level=1)
    add_toc_line(doc, "3.1   Statistical MT to Sequence-to-Sequence Neural Machine Translation", "9", level=2)
    add_toc_line(doc, "3.2   Multilingual NMT and Language Control Tokens (<2xx>)", "10", level=2)
    add_toc_line(doc, "3.3   Modern Transformer Primitives (RMSNorm, RoPE, SwiGLU, QK-Norm)", "11", level=2)
    add_toc_line(doc, "3.4   Multilingual Subword Tokenization and Unicode Normalization", "12", level=2)
    add_toc_line(doc, "3.5   Checkpointing and Fault Tolerance on Ephemeral Cloud Accelerators", "12", level=2)
    add_toc_line(doc, "3.6   Summary of Research Gaps", "13", level=2)

    add_toc_line(doc, "Chapter 4.   DESIGN AND METHODOLOGY", "14", level=1)
    add_toc_line(doc, "4.1   Unified Multilingual Sequence-to-Sequence Formulation", "14", level=2)
    add_toc_line(doc, "4.2   ByteLevel Multilingual Subword Tokenizer", "15", level=2)
    add_toc_line(doc, "4.3   Classical 27.97M Baseline Architecture (transformer.py)", "16", level=2)
    add_toc_line(doc, "4.4   Modern 100M+ Transformer Architecture (modern_transformer.py)", "17", level=2)
    add_toc_line(doc, "4.4.1   Pre-LN Root Mean Square Normalization (RMSNorm)", "17", level=3)
    add_toc_line(doc, "4.4.2   Rotary Position Embeddings (RoPE 2D Rotations)", "18", level=3)
    add_toc_line(doc, "4.4.3   Per-Head QK-Norm and Fused SDPA with KV-Caching", "19", level=3)
    add_toc_line(doc, "4.4.4   SwiGLU Gated Feed-Forward, LayerScale, and Logit Soft-Capping", "20", level=3)
    add_toc_line(doc, "4.4.5   Asymmetric 8E/4D vs. Balanced 6E/6D Parameter Accounting", "21", level=3)
    add_toc_line(doc, "4.5   Deterministic Resumable Training Engine (resumable_trainer.py)", "22", level=2)
    add_toc_line(doc, "4.6   Autoregressive Beam Search Decoding & Live Cross-Attention", "23", level=2)

    add_toc_line(doc, "Chapter 5.   IMPLEMENTATION DETAILS", "24", level=1)
    add_toc_line(doc, "5.1   Software Architecture and Repository Layout", "24", level=2)
    add_toc_line(doc, "5.2   End-to-End System Pipeline and Architecture Diagrams", "25", level=2)
    add_toc_line(doc, "5.3   Differentiable Training and Inference Algorithms", "26", level=2)
    add_toc_line(doc, "5.4   Architectural, Physical, and Training Hyperparameters", "28", level=2)
    add_toc_line(doc, "5.5   Full-Stack Web Application and Containerization", "29", level=2)

    add_toc_line(doc, "Chapter 6.   HARDWARE AND SOFTWARE TOOLS USED", "31", level=1)
    add_toc_line(doc, "6.1   Compute Hardware Environments (CUDA, MPS, CPU)", "31", level=2)
    add_toc_line(doc, "6.2   Software Ecosystem and Core Libraries", "31", level=2)
    add_toc_line(doc, "6.3   Deployment Stack and Verification Framework", "32", level=2)

    add_toc_line(doc, "Chapter 7.   RESULTS AND DISCUSSION", "33", level=1)
    add_toc_line(doc, "7.1   Experimental Benchmark Protocol and Zero-Overlap Partitioning", "33", level=2)
    add_toc_line(doc, "7.2   Model Scaling and Convergence Analysis", "34", level=2)
    add_toc_line(doc, "7.3   Multilingual Translation Quality & Subword Fertility Across 12 Directions", "35", level=2)
    add_toc_line(doc, "7.4   Architectural Ablations and Inference Latency Trade-Offs", "37", level=2)
    add_toc_line(doc, "7.5   Automated Verification and Test Suite Audit (50 Tests)", "38", level=2)

    add_toc_line(doc, "Chapter 8.   CONCLUSION AND FUTURE SCOPE", "40", level=1)
    add_toc_line(doc, "8.1   Summary of Project Outcomes", "40", level=2)
    add_toc_line(doc, "8.2   Practical Engineering Applications", "40", level=2)
    add_toc_line(doc, "8.3   Current Limitations and Future Scope", "41", level=2)

    add_toc_line(doc, "REFERENCES", "42", level=1)

    doc.add_page_break()

    # ----------------------------------------------------
    # Page v: List of Tables
    # ----------------------------------------------------
    p_lot_h = doc.add_paragraph()
    p_lot_h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_lot_h.paragraph_format.space_before = Pt(20)
    p_lot_h.paragraph_format.space_after = Pt(16)
    r_loth = p_lot_h.add_run("LIST OF TABLES")
    r_loth.font.name = "Times New Roman"
    r_loth.font.size = Pt(16)
    r_loth.font.bold = True

    add_toc_line(doc, "3.1   Comparative synthesis of literature baselines vs. TranslateMe", "13", level=1)
    add_toc_line(doc, "5.1   Software architecture and module breakdown across TranslateMe subsystems", "25", level=1)
    add_toc_line(doc, "5.2   Architectural, physical, and training hyperparameter specifications", "28", level=1)
    add_toc_line(doc, "6.1   Software ecosystem, library versions, and module responsibilities", "32", level=1)
    add_toc_line(doc, "7.1   Held-out 12-direction evaluation metrics (SacreBLEU, chrF++, Latency, Throughput)", "35", level=1)
    add_toc_line(doc, "7.2   Architectural and decoding ablation comparisons across model generations", "37", level=1)
    add_toc_line(doc, "7.3   Qualitative translation error analysis across linguistic phenomena", "38", level=1)
    add_toc_line(doc, "7.4   Complete verification audit of all 50 automated tests in tests/", "39", level=1)

    doc.add_page_break()

    # ----------------------------------------------------
    # Page vi: List of Figures
    # ----------------------------------------------------
    p_lof_h = doc.add_paragraph()
    p_lof_h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_lof_h.paragraph_format.space_before = Pt(20)
    p_lof_h.paragraph_format.space_after = Pt(16)
    r_lofh = p_lof_h.add_run("LIST OF FIGURES")
    r_lofh.font.name = "Times New Roman"
    r_lofh.font.size = Pt(16)
    r_lofh.font.bold = True

    add_toc_line(doc, "4.1   Trainable parameter allocation across TranslateMe architecture generations", "21", level=1)
    add_toc_line(doc, "5.1   TranslateMe end-to-end training, tokenization, and full-stack serving pipeline", "25", level=1)
    add_toc_line(doc, "5.2   Architectural block comparison: Classical Post-LN vs. Modern Pre-LN Transformer", "26", level=1)
    add_toc_line(doc, "7.1   Empirical training and validation convergence curves across 137,500 steps", "34", level=1)
    add_toc_line(doc, "7.2   Subword fertility and character compression efficiency across 4 scripts", "36", level=1)
    add_toc_line(doc, "7.3   Cross-attention alignment matrix (SVO-to-SOV) and inference latency trade-offs", "36", level=1)
    add_toc_line(doc, "7.4   Held-out 12-direction evaluation: SacreBLEU and chrF++ scores", "37", level=1)


# ---------------------------------------------------------------------------
# CHAPTER 1: INTRODUCTION TO THE PROJECT
# ---------------------------------------------------------------------------

def build_chapter_1(doc):
    """Chapter 1: Background, Problem Statement, Objectives, Scope (~3-4 pages)."""
    add_chapter_title(doc, 1, "Introduction to the Project")

    add_section_heading(doc, "1.1", "Background and Research Context")
    add_p(doc, "Machine Translation (MT) aims to automatically convert natural language text from an arbitrary source language into a semantically equivalent, grammatically coherent, and stylistically fluent sequence in a target natural language. Over the past four decades, computational translation has undergone three foundational paradigm shifts. Early Statistical Machine Translation (SMT) frameworks relied upon phrase-based translation tables, lexical reordering models, and target-language n-gram language models trained via minimum error-rate training. Although phrase-based SMT achieved practical utility for closely related European language pairs sharing cognate vocabularies and similar syntactic conventions, it suffered from severe combinatorial explosions when modeling long-distance syntactic dependencies, structural reordering, and rich morphological inflections characteristic of typologically distant language families.")

    add_p(doc, "The emergence of deep neural Sequence-to-Sequence (Seq2Seq) modeling introduced continuous distributed vector representations optimized end-to-end via gradient backpropagation. Recurrent Neural Network (RNN) encoder-decoder architectures, reinforced by additive and multiplicative attention mechanisms, allowed neural networks to compute dynamic context vectors over variable-length source sequences. This eliminated the need for rigid phrase-table lookups and manual alignment heuristics. However, recurrent architectures remained fundamentally constrained by sequential computation dependencies along the time dimension, preventing efficient hardware parallelization across modern multi-core GPU accelerators and suffering from vanishing gradients across extended context horizons.")

    add_p(doc, "In 2017, Vaswani et al. introduced the Transformer architecture, completely replacing sequential recurrence with multi-head self-attention, cross-attention, and position-wise feed-forward networks. By enabling full sequence parallelization during training and computing direct pairwise attention across all sequence tokens regardless of distance, the Transformer became the definitive foundation for state-of-the-art Neural Machine Translation (NMT) and modern Large Language Models (LLMs).")

    add_p(doc, "Despite the maturity of commercial translation systems for European languages, multilingual NMT across South Asian languages presents severe linguistic, numerical, and systems engineering hurdles. India is one of the most linguistically diverse regions in the world, with over 1.4 billion citizens communicating across distinct language families and writing systems. In this project, we target four high-impact languages covering all twelve ordered translation directions (en <-> hi <-> ta <-> te):")

    add_bullet(doc, "An Indo-European analytical language characterized by Subject-Verb-Object (SVO) word order, limited inflectional morphology, and written in the basic Latin alphabet (Unicode range U+0020 to U+007E).", bold_prefix="English (en): ")
    add_bullet(doc, "An Indo-Aryan language spoken by over 600 million people, adhering to Subject-Object-Verb (SOV) sentence order and written in the Devanagari script (Unicode range U+0900 to U+097F). Hindi utilizes an abugida writing system featuring inherent vowels, combining vowel signs (matras), virama/halant conjunct ligatures, and rich postpositional case markers.", bold_prefix="Hindi (hi): ")
    add_bullet(doc, "A classical Dravidian language spoken predominantly in Tamil Nadu, Sri Lanka, and Singapore, featuring agglutinative morphology, SOV syntax, and written in the dedicated Tamil script (Unicode range U+0B80 to U+0BFF). In Tamil, grammatical relationships, tenses, cases, and honorifics attach as successive suffixes to root stems, yielding long compound word forms.", bold_prefix="Tamil (ta): ")
    add_bullet(doc, "A major Dravidian language spoken by over 95 million people in Andhra Pradesh and Telangana, characterized by extensive agglutinative suffixation, complex sandhi vowel-consonant transformations, SOV word order, and written in the Telugu script (Unicode range U+0C00 to U+0C7F).", bold_prefix="Telugu (te): ")

    add_p(doc, "In contemporary academic and industrial settings, engineering teams frequently implement translation by wrapping massive pretrained foundation models—such as Meta AI's No Language Left Behind (NLLB-200, spanning 600M to 54B parameters) or mBART—using high-level library abstractions (e.g., from_pretrained). While convenient for quick prototypes, treating translation as an opaque pre-packaged artifact obscures the underlying mathematics of sequence-to-sequence learning, conceals the subtle dynamics of cross-script subword tokenization, prevents custom architectural optimization, and makes the engineer dependent on external proprietary weights. TranslateMe was initiated to deliberately reject black-box foundation wrappers: every tokenization table, normalization layer, rotary positional rotation, gated feed-forward tensor, loss accumulation step, and beam search decoding constraint is developed and trained from random parameter initialization in pure PyTorch.")

    add_section_heading(doc, "1.2", "Problem Statement")
    add_p(doc, "Building an authentic, high-performance, from-scratch multilingual NMT system capable of translating across Latin, Devanagari, Tamil, and Telugu scripts demands overcoming four interconnected mathematical and engineering bottlenecks:")

    add_bullet(doc, "Latin, Devanagari, Tamil, and Telugu occupy non-overlapping Unicode code blocks with zero surface character sharing. Conventional word-level tokenization produces massive out-of-vocabulary (OOV) rates, while naive small-vocabulary subword tokenizers (e.g., 2,000 to 8,192 BPE tokens) excessively fragment Indic words into disconnected byte-level fragments. This high subword fertility inflates sequence lengths, slows autoregressive decoding, and triggers severe semantic hallucinations when translating unseen everyday nouns.", bold_prefix="1. Script Disparity and Subword Fertility Skew: ")
    add_bullet(doc, "The original 2017 Transformer uses Post-Layer Normalization (Post-LN), placing normalization layers inside residual connections. This design attenuates backpropagated gradients in deep encoder-decoder stacks. Furthermore, unbounded dot-product attention scores cause logit growth and softmax saturation during mixed-precision FP16 training, while fixed sinusoidal absolute positional encodings fail to generalize across extensive SVO-to-SOV word reorderings.", bold_prefix="2. Optimization Instability in Classical Architectures: ")
    add_bullet(doc, "Training a modern 100M+-parameter Transformer across millions of multilingual sentence pairs requires hundreds of GPU hours. On academic and preemptible cloud environments like Kaggle Dual NVIDIA Tesla T4 instances (which enforce strict 9 to 12 hour session kill timers and a 19.5 GB disk quota), standard training scripts suffer catastrophic failures: abrupt terminations corrupt non-atomic checkpoint files, lose in-flight gradient updates, duplicate training batches upon naive restarts, or exhaust disk storage with redundant snapshots.", bold_prefix="3. Compute Preemption and Checkpoint Corruption: ")
    add_bullet(doc, "Many academic prototypes report evaluation metrics on sentences contaminated by training corpus leakage or evaluate only a subset of language pairs. Furthermore, deployed systems often lack interactive diagnostic tools that allow researchers and end users to inspect live cross-attention matrices, analyze token-level alignments, and translate multi-page documents while maintaining paragraph continuity.", bold_prefix="4. Scientific Integrity and Deployment Accessibility: ")

    add_section_heading(doc, "1.3", "Project Objectives")
    add_p(doc, "To resolve the identified challenges with complete scientific transparency, TranslateMe establishes five core research and engineering objectives:")

    add_bullet(doc, "Implement both a classical 27.97M Post-LN baseline (Seq2SeqTransformer in transformer.py) and a modern 113.29M / 111.72M Pre-LN Transformer (ModernSeq2SeqTransformer in modern_transformer.py) featuring RMSNorm, Rotary Position Embeddings (RoPE), SwiGLU gated FFNs, QK-Norm, residual LayerScale, Gemma-2 logit soft-capping, fused SDPA, linear KV-caching, and three-way tied embeddings entirely using pure PyTorch primitives without external foundation dependencies.", bold_prefix="Objective 1 — Pure-PyTorch Modern Transformer Architecture: ")
    add_bullet(doc, "Construct a multilingual ByteLevel Byte-Pair Encoding (BPE) tokenizer (V = 24,576) trained strictly on isolated training partitions with canonical Unicode Normalization Form C (NFC) cleaning, lossless UTF-8 byte fallback, and explicit target-language direction tags (<2en>, <2hi>, <2ta>, <2te>).", bold_prefix="Objective 2 — From-Scratch Subword Tokenization: ")
    add_bullet(doc, "Curate a multi-million-sentence parallel corpus across all 12 directions from AI4Bharat Samanantar and OPUS Tatoeba, enforcing strict multi-sentence cluster-level 94/3/3 partitioning to guarantee 0.00% train/val/test data leakage. Pair this with a bulletproof resumable DDP training engine featuring touch-file pause.flag interruptions, OS signal traps (SIGINT/SIGTERM), atomic file replacement, and deterministic RNG restoration.", bold_prefix="Objective 3 — Cluster-Isolated Data Pipeline & Fault-Tolerant Engine: ")
    add_bullet(doc, "Evaluate all 12 translation directions on strictly held-out test records using SacreBLEU, chrF++, latency, throughput, empty rate, and repetition rate. Validate system invariants with an automated test suite of 50 unit and integration tests covering tensor shapes, gradient flow, mathematical causality, tokenizer purity, and API contracts.", bold_prefix="Objective 4 — Scientific Benchmarking and Rigorous Verification: ")
    add_bullet(doc, "Deliver a production-ready, containerized full-stack web application powered by FastAPI, SQLite persistence, PyMuPDF document extraction, and React 18 + TypeScript + Vite, exposing an interactive Deep Learning Laboratory with dynamic multi-head cross-attention heatmap visualizations.", bold_prefix="Objective 5 — Full-Stack Web Application & Document Serving: ")

    add_section_heading(doc, "1.4", "Scope and Report Organization")
    add_p(doc, "The scope of this report encompasses the entire lifecycle of the TranslateMe system, from raw corpus curation, tokenization theory, and mathematical derivation of modern transformer primitives, to multi-GPU training dynamics, empirical convergence logs, quantitative 12-direction benchmark evaluations, and Docker containerization. All twelve translation directions between English, Hindi, Tamil, and Telugu are treated with equal academic rigor.")

    add_p(doc, "The remainder of this report is organized as follows: Chapter 2 details the linguistic, numerical, and systems motivations behind each engineering decision. Chapter 3 surveys the literature from early SMT to modern LLM innovations and identifies critical research gaps. Chapter 4 provides the complete mathematical formulations for the tokenizer, classical baseline, modern 100M+ architecture, and resumable training engine. Chapter 5 documents implementation details, algorithm pseudocode, and hyperparameter tables. Chapter 6 details hardware and software ecosystems. Chapter 7 presents quantitative results, held-out benchmarks, fertility analysis, and test audits. Finally, Chapter 8 concludes the report and charts future scaling pathways.")


# ---------------------------------------------------------------------------
# CHAPTER 2: MOTIVATION AND SIGNIFICANCE
# ---------------------------------------------------------------------------

def build_chapter_2(doc):
    """Chapter 2: Motivation and Significance (~3-4 pages)."""
    add_chapter_title(doc, 2, "Motivation and Significance")

    add_section_heading(doc, "2.1", "Script Divergence and Subword Fertility Across Indic Languages")
    add_p(doc, "A fundamental challenge in developing multilingual NMT systems for South Asian languages is the extreme divergence in script orthography and morphological typology. In contrast to Western European languages (such as English, French, Spanish, and German) that share the 26-letter Latin alphabet and extensive cognate vocabularies, English, Hindi, Tamil, and Telugu inhabit completely disjoint Unicode code-point blocks:")

    add_bullet(doc, "Basic Latin and Latin-1 Supplement, containing unaccented consonants, vowels, and ASCII punctuation. English is morphologically analytic with relatively short words.", bold_prefix="English (U+0020 - U+007E): ")
    add_bullet(doc, "An abugida script where consonants possess an inherent vowel /a/ that is modified by combining vowel diacritics (matras), virama signs to suppress vowels, and complex conjunct ligatures.", bold_prefix="Hindi (U+0900 - U+097F): ")
    add_bullet(doc, "A Dravidian abugida featuring 12 vowels (uyireluttu), 18 consonants (meyyeluttu), one special character (aytam), and 216 combined consonant-vowel graphemes (uyirmeyyeluttu). Tamil is agglutinative, attaching numerous case and tense markers into singular lexical tokens.", bold_prefix="Tamil (U+0B80 - U+0BFF): ")
    add_bullet(doc, "A Dravidian script with rounded glyphs, complex subscript consonant clusters (vattulu), and intricate agglutinative suffix chains and sandhi compounding rules.", bold_prefix="Telugu (U+0C00 - U+0C7F): ")

    add_p(doc, "If raw training data mixes Canonically Composed (NFC) and Canonically Decomposed (NFD) Unicode representations, visually identical characters map to different byte sequences. For example, a Hindi consonant-matra pair might be represented either as a single precomposed Unicode code point or as a base consonant followed by a combining diacritic code point. Without strict Unicode NFC normalization, the tokenizer treats these identical surface forms as distinct symbols, splitting parameter updates and severely fragmenting the subword vocabulary.")

    add_p(doc, "To evaluate this script divergence quantitatively, we analyzed subword fertility (defined as the average number of subword tokens produced per whitespace-delimited word) using our trained 24,576-vocabulary ByteLevel BPE tokenizer across the 40-record multilingual benchmark corpus. While English exhibits a low fertility of 1.482 subwords/word (averaging 5.109 characters per subword), Hindi requires 4.035 subwords/word (1.470 chars/subword), Telugu requires 6.897 subwords/word (1.306 chars/subword), and Tamil requires 7.475 subwords/word (1.329 chars/subword).")

    add_p(doc, "This dramatic 5.0x fertility gap between Tamil and English has critical architectural implications for neural machine translation. When translating from English into Tamil or Telugu, the decoder must generate approximately five times more sequential autoregressive tokens than when translating in the reverse direction. In a symmetric 6-encoder / 6-decoder Transformer, the computational cost of autoregressive decoding into Indic targets becomes the dominant latency bottleneck during interactive inference. This directly motivated our development of an asymmetric 8-Encoder / 4-Decoder architecture, which dedicates deep representational capacity to encoding source sentences in a single parallel pass while reducing per-step decoder computation by 33%.")

    add_section_heading(doc, "2.2", "Gradient Degradation and Attention Logit Explosion in Post-LN Models")
    add_p(doc, "In our early research phases, we implemented and evaluated the classical 2017 Vaswani Transformer (transformer.py), first scaling a 6.04M prototype (3E/3D, d_model=256) which converged to a validation loss of 4.6013, followed by a 27.97M baseline (6E/6D, d_model=384, V=8,192) that achieved a validation loss of 2.2957 over 10 epochs on 183,314 parallel pairs. While the 27.97M model proved that from-scratch translation was feasible, extensive numerical logging exposed severe architectural limitations:")

    add_p(doc, "1. Gradient Attenuation Across the Residual Highway: In the classical Post-LN configuration, each sublayer computes y = LayerNorm(x + Sublayer(x)). Because the normalization operation is applied directly on the residual path, backpropagated gradients must pass through the LayerNorm Jacobian at every single layer. For deeper networks (such as 8-layer encoders), gradient magnitudes decay exponentially as they travel toward the input embedding layer unless an extremely delicate learning-rate warmup schedule is enforced. By transitioning to Pre-LN RMSNorm (x + LayerScale * Sublayer(RMSNorm(x))), an unimpeded identity mapping is maintained from the output head down to the input embeddings, ensuring robust gradient flow without numerical decay.")

    add_p(doc, "2. Attention Logit Growth and Softmax Saturation: In standard scaled dot-product attention, query-key dot products are divided only by sqrt(d_k). During mixed-precision FP16 training on Turing-architecture GPUs, as weight matrices specialize, the norms of Q and K vectors can grow substantially. This inflates the attention logits, causing the softmax distribution to become extremely peaked (approaching a one-hot distribution). In this saturated regime, softmax gradients vanish, stalling optimization or producing sudden NaN loss spikes. By introducing per-head QK-Norm (applying RMSNorm to Q and K prior to the dot product), query-key inner products are mathematically bounded by the head geometry, completely eliminating attention logit explosions.")

    add_p(doc, "3. Positional Extrapolation for Cross-Lingual Word Reordering: English exhibits SVO word order, whereas Hindi, Tamil, and Telugu strictly follow SOV word order. Consequently, an English verb appearing early in the sentence must be mapped to an Indic verb appearing at the very end of the translated clause. Fixed sinusoidal absolute positional encodings assign absolute position indices that fail to generalize when translating variable-length sequences. In contrast, Rotary Position Embeddings (RoPE) encode relative distance directly by rotating query and key vectors in 2D planes, ensuring that attention scores depend strictly on relative token displacements (m - n).")

    add_section_heading(doc, "2.3", "Compute Volatility and Fault Tolerance on Preemptible Cloud GPUs")
    add_p(doc, "Scaling a modern 113.29M-parameter Transformer across millions of parallel sentence pairs requires significant compute budgets. For academic researchers without multi-million-dollar compute clusters, free and low-cost preemptible GPU environments—specifically Kaggle Dual NVIDIA Tesla T4 instances—are essential. However, these environments enforce three rigid operational constraints:")

    add_bullet(doc, "Every interactive or batch session is forcefully terminated after 9 to 12 hours of continuous execution.", bold_prefix="Hard Wall-Clock Limits: ")
    add_bullet(doc, "The persistent working directory (/kaggle/working) enforces a strict 19.5 GB disk limit. Storing uncompressed parquet shards or accumulating multiple full checkpoints quickly triggers out-of-disk crashes.", bold_prefix="Strict Working Disk Quotas: ")
    add_bullet(doc, "Sessions may be preempted at any moment due to infrastructure maintenance or spot reclamation.", bold_prefix="Preemption Without Warning: ")

    add_p(doc, "Standard deep learning training scripts fail under these conditions. Writing multi-hundred-megabyte checkpoints directly to a single file path risks leaving a truncated, unreadable file if interrupted mid-write. Furthermore, resuming training from the beginning of an interrupted epoch duplicates previously processed data batches, biasing optimizer moments and corrupting cosine learning rate decay schedules. To solve this, TranslateMe incorporates BulletproofTrainer and train_from_github.py, featuring atomic temporary-file replacement (.tmp -> os.replace), touch-file pause.flag monitoring, SIGINT/SIGTERM OS signal trapping, automatic 11h 20m safety pauses, and complete optimizer/scaler/RNG state restoration.")

    add_section_heading(doc, "2.4", "Scientific Integrity, Zero Data Leakage, and Rigorous Evaluation")
    add_p(doc, "A critical issue in machine translation literature is data contamination, where sentences from evaluation sets inadvertently appear in the training split. In multilingual translation, this issue is exacerbated by multi-way parallel corpora: if an English-Hindi sentence pair appears in the training set, evaluating the model on the corresponding Hindi-Tamil pair constitutes hidden data leakage. In Phase 0 of this project, an initial audit discovered that legacy prototype scripts evaluated models on sentences sampled directly from the training set, publishing misleading 100.0 BLEU scores. TranslateMe establishes a zero-tolerance policy for data contamination: all parallel corpora are partitioned at the multi-sentence cluster level prior to generating directional pairs, and cryptographic hash audits verify 0.00% exact, fuzzy, and cross-direction leakage.")

    add_section_heading(doc, "2.5", "Practical Impact Across Full-Stack Engineering Workflows")
    add_p(doc, "Developing a state-of-the-art translation model in isolation provides limited real-world utility unless coupled with a robust, interactive deployment platform. Researchers, language learners, and end users require immediate access to model inferences, document translation pipelines, and visual diagnostic tools. In TranslateMe, the modeling innovations are seamlessly exposed through a production-grade FastAPI backend, SQLite persistent history, and an interactive React 18 + TypeScript single-page application. Most importantly, the Deep Learning Laboratory dynamically extracts multi-head cross-attention matrices from the model during decoding, rendering live heatmaps that visualize how the network handles complex SVO-to-SOV word reordering in real time.")


# ---------------------------------------------------------------------------
# CHAPTER 3: LITERATURE SURVEY
# ---------------------------------------------------------------------------

def build_chapter_3(doc):
    """Chapter 3: Literature Survey and Research Gaps (~4-5 pages)."""
    add_chapter_title(doc, 3, "Literature Survey")

    add_section_heading(doc, "3.1", "Statistical MT to Sequence-to-Sequence Neural Machine Translation")
    add_p(doc, "The evolution of machine translation over the past several decades reflects a continuous pursuit of representations that balance lexical accuracy, structural reordering, and computational tractability. Early Statistical Machine Translation (SMT) systems formulated translation through the noisy-channel model, decomposing the posterior probability P(T|S) into a translation model P(S|T) and a target language model P(T). Phrase-based SMT improved upon word-based models by collecting phrase pairs from bilingual corpora using heuristic symmetrized word alignments (e.g., GIZA++). However, SMT models suffered from severe sparsity on morphologically rich languages and could not capture long-range syntactic shifts without complex, hand-engineered distortion penalties.")

    add_p(doc, "The advent of deep neural networks revolutionized the field. Sutskever et al. (2014) and Cho et al. (2014) introduced the Sequence-to-Sequence (Seq2Seq) paradigm, employing multilayered Long Short-Term Memory (LSTM) and Gated Recurrent Unit (GRU) networks to map variable-length source sequences into fixed-dimensional vector representations before generating target sequences autoregressively. While elegant, compressing an entire sentence of arbitrary length and syntactic complexity into a single fixed-size context vector created an information bottleneck that degraded performance on sentences longer than 20 words.")

    add_p(doc, "To resolve this bottleneck, Bahdanau et al. (2015) and Luong et al. (2015) introduced soft attention mechanisms. Instead of encoding the source into a single static vector, the attention mechanism allows the decoder at each generation step to compute a dynamic, content-based alignment over all encoder hidden states. This breakthrough enabled neural translation systems to surpass phrase-based SMT across major European language benchmarks.")

    add_p(doc, "In 2017, Vaswani et al. published 'Attention Is All You Need', introducing the Transformer architecture. By discarding recurrent layers in favor of Multi-Head Self-Attention and Cross-Attention blocks, the Transformer enabled massively parallel training across GPUs and established the standard backbone for modern NMT. Nevertheless, the original 2017 Transformer incorporated several design choices—namely Post-Layer Normalization, absolute sinusoidal positional encodings, ReLU feed-forward networks, and unconstrained attention logit dot products—that subsequent deep learning research has fundamentally overhauled.")

    add_section_heading(doc, "3.2", "Multilingual NMT and Language Control Tokens (<2xx>)")
    add_p(doc, "Training individual bilingual NMT models for K distinct languages requires K(K - 1) separate models (12 models for 4 languages), resulting in fragmented parameter storage and preventing cross-lingual knowledge transfer. Johnson et al. (2017) introduced Google's Multilingual NMT architecture, demonstrating that a single shared encoder-decoder Transformer can handle many-to-many multilingual translation—including zero-shot translation between language pairs never seen together during training—by prepending an artificial target-language control token (e.g., <2hi>, <2ta>) to the input stream. This approach forces the shared encoder to construct an interlingua representation space while conditioning the decoder on the desired target language grammar and vocabulary.")

    add_p(doc, "Subsequent foundation model initiatives expanded this concept to massive scales. Liu et al. (2020) developed mBART, demonstrating the effectiveness of sequence-to-sequence multilingual denoising pretraining across 25 languages. Costa-jussa et al. (2022) scaled this methodology to 200 languages in Meta AI's No Language Left Behind (NLLB-200), introducing the FLORES-200 benchmark and employing mixture-of-experts architectures. For Indic languages specifically, Gowda et al. (2022) curated AI4Bharat Samanantar, releasing the largest publicly available parallel corpus spanning 11 Indic languages (including 10.2M en-hi, 5.3M en-ta, and 4.8M en-te sentence pairs). While foundation models like NLLB-200 provide broad language coverage, their closed weights and massive parameter footprints (600M to 54B parameters) make them unfeasible for transparent academic research, custom low-latency edge deployment, or direct architectural ablation.")

    add_section_heading(doc, "3.3", "Modern Transformer Primitives")
    add_p(doc, "Between 2019 and 2024, deep learning research introduced several critical architectural primitives that overcome the numerical and optimization bottlenecks of the original 2017 Transformer:")

    add_bullet(doc, "Xiong et al. (2020) conducted mathematical analyses of gradient flow in Transformers, proving that Pre-Layer Normalization (applying normalization to sublayer inputs rather than residual outputs) maintains well-behaved gradient norms throughout backpropagation, eliminating the strict reliance on delicate learning rate warmup schedules. Zhang and Sennrich (2019) proposed Root Mean Square Normalization (RMSNorm), demonstrating that enforcing scaling invariance by dividing by the root-mean-square of inputs achieves equal or superior training stability compared to standard LayerNorm while eliminating mean-centering calculations and reducing computational overhead.", bold_prefix="Pre-LN and RMSNorm: ")
    add_bullet(doc, "Su et al. (2021) introduced Rotary Position Embeddings (RoPE), which encode absolute sequence positions through complex rotation matrices applied to 2D sub-vectors of queries and keys. Because the inner product between rotated query and key vectors depends strictly on their relative displacement (m - n), RoPE naturally incorporates relative positional awareness while preserving vector norms and facilitating sequence length extrapolation.", bold_prefix="Rotary Position Embeddings (RoPE): ")
    add_bullet(doc, "Shazeer (2020) proposed Gated Linear Unit variants for Transformer feed-forward networks, proving that the SwiGLU activation function—combining the Swish/SiLU activation with bilinear element-wise gating—achieves 20% to 30% faster convergence per FLOP compared to standard ReLU or GELU MLPs. SwiGLU has become the standard feed-forward block in modern open foundation models including LLaMA, PaLM, and Gemma.", bold_prefix="SwiGLU Gated Feed-Forward Networks: ")
    add_bullet(doc, "Dehghani et al. (2023) demonstrated that normalizing query and key projections with LayerNorm or RMSNorm prior to attention dot-product computation (QK-Norm) prevents logit growth and eliminates training divergence at large scales. Touvron et al. (2021) introduced LayerScale, adding learnable per-channel diagonal scaling factors (gamma ~ 0.1) to residual branches to stabilize deep vision and language models. The Gemma Team (2024) introduced logit soft-capping, applying smooth hyperbolic tangent capping (c * tanh(logits / c)) to prevent unbounded logit divergence in attention and output projections.", bold_prefix="QK-Norm, LayerScale, and Soft-Capping: ")
    add_bullet(doc, "Dao et al. (2022) formulated FlashAttention, an IO-aware exact attention algorithm that tiles computation across GPU SRAM to prevent materializing massive O(N^2) attention matrices in high-bandwidth memory (HBM). PyTorch 2.0+ integrates these optimizations natively via F.scaled_dot_product_attention (SDPA). Furthermore, Kasai et al. (2021) demonstrated that 'Deep Encoder, Shallow Decoder' asymmetric architectures match or exceed balanced models in translation quality while significantly reducing autoregressive generation latency.", bold_prefix="Fused FlashAttention and Asymmetric Design: ")

    add_section_heading(doc, "3.4", "Multilingual Subword Tokenization and Unicode Normalization")
    add_p(doc, "Sennrich et al. (2016) pioneered subword tokenization in NMT using Byte-Pair Encoding (BPE), iteratively merging frequent character pairs to balance vocabulary size against out-of-vocabulary rates. Wang et al. (2020) advanced this to Byte-Level BPE, operating directly over raw UTF-8 bytes to guarantee that any valid Unicode string can be segmented without generating unknown token (<unk>) symbols. In multilingual settings involving Indic languages, Davis and Duerst (2001) emphasized the necessity of Unicode Normalization Form C (NFC) to compose combining diacritics into canonical code points, preventing artificial vocabulary inflation across abugida scripts.")

    add_section_heading(doc, "3.5", "Checkpointing and Fault Tolerance on Ephemeral Cloud Accelerators")
    add_p(doc, "Training deep networks on time-limited or preemptible cloud accelerators requires robust checkpointing. Standard frameworks (such as Hugging Face Trainer or PyTorch Lightning) often save checkpoints only at epoch boundaries and write files directly to target destinations. In preemptible cloud settings, an interruption during a write operation leaves a corrupted, unrecoverable file. Micikevicius et al. (2018) highlighted the necessity of saving optimizer momentum buffers and GradScaler scaling factors alongside model parameters to ensure deterministic resumption in mixed-precision training regimes.")

    add_section_heading(doc, "3.6", "Summary of Research Gaps")
    add_p(doc, "Table 3.1 synthesizes the methodological landscape, contrasting classical baselines, modern foundation models, and standard training scripts against the architectural and systems solutions implemented in TranslateMe.")

    # Table 3.1
    add_table_caption(doc, "Table 3.1: Comparative synthesis of literature baselines vs. TranslateMe.")
    t31 = doc.add_table(rows=7, cols=4)
    format_table_general(t31, [Inches(1.5), Inches(1.3), Inches(1.7), Inches(1.75)])

    headers = ["Approach / Work", "Paradigm", "Key Limitation / Gap", "TranslateMe Resolution"]
    for i, h in enumerate(headers):
        t31.cell(0, i).paragraphs[0].text = h
        t31.cell(0, i).paragraphs[0].runs[0].font.bold = True

    data_t31 = [
        ("Vaswani et al. (2017)", "Classical Post-LN Transformer", "Post-LN gradient attenuation; unbounded QK logits; ReLU FFN; absolute sinusoidal PE.", "Pre-LN RMSNorm, QK-Norm, SwiGLU FFN, RoPE, LayerScale, Soft-Cap, fused SDPA."),
        ("Johnson et al. (2017)", "Multilingual Control Tags", "Symmetric 6E/6D stack slows Indic generation; lacks target script vocabulary guards.", "Asymmetric 8E/4D stack + <2lang> prefix + target script masking to stop script bleeding."),
        ("Sennrich et al. (2016)", "Character-Level BPE", "Unseen Unicode diacritics and conjuncts trigger <unk> tokens across Indic scripts.", "Unicode NFC normalization + ByteLevel BPE (V=24,576) with lossless byte fallback."),
        ("NLLB-200 / mBART (2020-22)", "Pretrained Foundation Models", "Opaque black-box weights (600M+); hides training dynamics; heavy memory footprint.", "100% from-scratch PyTorch training verified by automated repository purity tests."),
        ("Standard Training Scripts", "Epoch-Only Checkpointing", "Preemptible cloud timeouts lose mid-epoch compute or corrupt non-atomic files.", "Atomic .tmp -> os.replace, pause.flag, SIGINT traps, full RNG/optimizer state resume."),
        ("Offline Research Repos", "CLI / Static Notebooks", "No interactive serving, live cross-attention inspection, or document translation pipeline.", "FastAPI + SQLite + PyMuPDF + React 18 UI with live 12-head cross-attention heatmaps."),
    ]

    for row_idx, row_data in enumerate(data_t31, start=1):
        for col_idx, text in enumerate(row_data):
            cell = t31.cell(row_idx, col_idx)
            cell.paragraphs[0].text = text
            cell.paragraphs[0].paragraph_format.line_spacing = 1.2
            cell.paragraphs[0].paragraph_format.space_after = Pt(2)
            cell.paragraphs[0].runs[0].font.size = Pt(9.5)


from report_builders import (
    build_chapter_4,
    build_chapter_5,
    build_chapter_6,
    build_chapter_7,
    build_chapter_8,
    build_references,
)


def main():
    print("Initializing Word document...")
    doc = docx.Document()
    setup_document_styles(doc)

    helpers = {
        "add_chapter_title": add_chapter_title,
        "add_section_heading": add_section_heading,
        "add_subsection_heading": add_subsection_heading,
        "add_p": add_p,
        "add_bullet": add_bullet,
        "add_equation": add_equation,
        "add_figure_image": add_figure_image,
        "add_table_caption": add_table_caption,
        "add_algorithm_box": add_algorithm_box,
        "format_table_general": format_table_general,
    }

    print("Building Front Matter Section 1 (Title, Declaration, Certificate)...")
    build_front_matter_section1(doc)

    print("Building Front Matter Section 2 (Ack, Abstract, TOC, LOT, LOF)...")
    build_front_matter_section2(doc)

    print("Creating Section 3 for Main Chapters (Arabic numerals starting at 1)...")
    sec3 = doc.add_section(WD_SECTION.NEW_PAGE)
    sec3.footer.is_linked_to_previous = False
    add_page_number_to_section(sec3, fmt="decimal", start_num=1)

    print("Building Chapter 1: Introduction to the Project...")
    build_chapter_1(doc)
    doc.add_page_break()

    print("Building Chapter 2: Motivation and Significance...")
    build_chapter_2(doc)
    doc.add_page_break()

    print("Building Chapter 3: Literature Survey...")
    build_chapter_3(doc)
    doc.add_page_break()

    print("Building Chapter 4: Design and Methodology...")
    build_chapter_4(doc, helpers)
    doc.add_page_break()

    print("Building Chapter 5: Implementation Details...")
    build_chapter_5(doc, helpers)
    doc.add_page_break()

    print("Building Chapter 6: Hardware and Software Tools Used...")
    build_chapter_6(doc, helpers)
    doc.add_page_break()

    print("Building Chapter 7: Results and Discussion...")
    build_chapter_7(doc, helpers)
    doc.add_page_break()

    print("Building Chapter 8: Conclusion and Future Scope...")
    build_chapter_8(doc, helpers)
    doc.add_page_break()

    print("Building References...")
    build_references(doc, helpers)

    print(f"Saving report to {DOCX_OUT}...")
    doc.save(DOCX_OUT)
    print(f"Successfully generated {DOCX_OUT} ({DOCX_OUT.stat().st_size:,} bytes)!")


if __name__ == "__main__":
    main()
