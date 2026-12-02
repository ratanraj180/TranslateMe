import os
import sys
from pathlib import Path
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn

DOCX_OUT = Path("report/TranslateMe_Project_Report.docx")
FIG_DIR = Path("report/figures")

# Academic Color Palette
COLOR_TEXT_MAIN = RGBColor(15, 23, 42)      # Deep slate #0F172A
COLOR_TEXT_MUTED = RGBColor(71, 85, 105)   # Muted slate #475569
COLOR_PRIMARY = RGBColor(30, 58, 138)      # Deep Navy #1E3A8A
COLOR_ACCENT = RGBColor(37, 99, 235)       # Royal Blue #2563EB
COLOR_BORDER = "CBD5E1"                    # Light border
COLOR_HEADER_BG = "F1F5F9"                 # Header fill
COLOR_ROW_ALT = "F8FAFC"                   # Alternating row fill
COLOR_BOX_BG = "F8FAFC"                    # Callout background


def set_cell_margins(cell, top=120, bottom=120, left=180, right=180):
    """Set inner padding for table cells in dxa (1 pt = 20 dxa)."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>\n'
        f'  <w:top w:w="{top}" w:type="dxa"/>\n'
        f'  <w:bottom w:w="{bottom}" w:type="dxa"/>\n'
        f'  <w:left w:w="{left}" w:type="dxa"/>\n'
        f'  <w:right w:w="{right}" w:type="dxa"/>\n'
        f'</w:tcMar>'
    )
    tcPr.append(tcMar)


def set_cell_shading(cell, color_hex):
    """Apply background shading to a cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    tcPr.append(shd)


def set_cell_border(cell, **kwargs):
    """Set cell borders: top, bottom, left, right."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(f'<w:tcBorders {nsdecls("w")}/>')
    for edge in ('top', 'left', 'bottom', 'right'):
        edge_data = kwargs.get(edge)
        if edge_data:
            tag = f'<w:{edge} {nsdecls("w")} w:val="{edge_data.get("val", "single")}" w:sz="{edge_data.get("sz", 4)}" w:space="0" w:color="{edge_data.get("color", "CBD5E1")}"/>'
        else:
            tag = f'<w:{edge} {nsdecls("w")} w:val="none"/>'
        tcBorders.append(parse_xml(tag))
    tcPr.append(tcBorders)


def add_page_number_to_section(section):
    """Add centered page number to footer."""
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    run.font.name = "Times New Roman"
    run.font.size = Pt(10)
    run.font.color.rgb = COLOR_TEXT_MUTED
    
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def setup_document():
    doc = docx.Document()
    for sec in doc.sections:
        sec.top_margin = Inches(1.0)
        sec.bottom_margin = Inches(1.0)
        sec.left_margin = Inches(1.0)
        sec.right_margin = Inches(1.0)
        add_page_number_to_section(sec)
        
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Times New Roman'
    font.size = Pt(12)
    font.color.rgb = COLOR_TEXT_MAIN
    style.paragraph_format.line_spacing = 1.35
    style.paragraph_format.space_after = Pt(6)
    style.paragraph_format.space_before = Pt(0)
    return doc


def add_p(doc, text, bold_prefix=None, space_after=6, space_before=0, align=WD_ALIGN_PARAGRAPH.LEFT, italic=False, bold=False):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.line_spacing = 1.35
    
    if bold_prefix:
        r_pre = p.add_run(bold_prefix)
        r_pre.font.name = "Times New Roman"
        r_pre.font.size = Pt(12)
        r_pre.font.bold = True
        r_pre.font.color.rgb = COLOR_TEXT_MAIN
        
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(12)
    r.font.italic = italic
    r.font.bold = bold
    r.font.color.rgb = COLOR_TEXT_MAIN
    return p


def add_bullet(doc, text, bold_prefix=None, space_after=4):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.line_spacing = 1.30
    
    if bold_prefix:
        r_pre = p.add_run(bold_prefix)
        r_pre.font.name = "Times New Roman"
        r_pre.font.size = Pt(12)
        r_pre.font.bold = True
        r_pre.font.color.rgb = COLOR_TEXT_MAIN
        
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(12)
    r.font.color.rgb = COLOR_TEXT_MAIN
    return p


def add_heading_1(doc, title, page_break=True):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after = Pt(12)
    p.paragraph_format.keep_with_next = True
    
    run = p.add_run(title)
    run.font.name = "Times New Roman"
    run.font.size = Pt(18)
    run.font.bold = True
    run.font.color.rgb = COLOR_PRIMARY
    return p


def add_heading_2(doc, title):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    
    run = p.add_run(title)
    run.font.name = "Times New Roman"
    run.font.size = Pt(14)
    run.font.bold = True
    run.font.color.rgb = COLOR_PRIMARY
    return p


def add_heading_3(doc, title):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    
    run = p.add_run(title)
    run.font.name = "Times New Roman"
    run.font.size = Pt(12.5)
    run.font.bold = True
    run.font.color.rgb = COLOR_TEXT_MAIN
    return p


def add_figure(doc, img_name, caption_text, width_inches=6.2):
    img_path = FIG_DIR / img_name
    if not img_path.exists():
        print(f"Warning: {img_path} does not exist!")
        return
        
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(10)
    p_img.paragraph_format.space_after = Pt(4)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(img_path), width=Inches(width_inches))
    
    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(2)
    p_cap.paragraph_format.space_after = Pt(12)
    
    parts = caption_text.split(":", 1)
    if len(parts) == 2:
        r1 = p_cap.add_run(parts[0] + ":")
        r1.font.name = "Times New Roman"
        r1.font.size = Pt(10)
        r1.font.bold = True
        r1.font.color.rgb = COLOR_TEXT_MAIN
        
        r2 = p_cap.add_run(parts[1])
        r2.font.name = "Times New Roman"
        r2.font.size = Pt(10)
        r2.font.italic = True
        r2.font.color.rgb = COLOR_TEXT_MUTED
    else:
        r = p_cap.add_run(caption_text)
        r.font.name = "Times New Roman"
        r.font.size = Pt(10)
        r.font.bold = True


def add_equation_box(doc, eq_text, eq_num):
    table = doc.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    
    cell_eq, cell_num = table.cell(0, 0), table.cell(0, 1)
    cell_eq.width = Inches(5.6)
    cell_num.width = Inches(0.9)
    
    set_cell_margins(cell_eq, top=80, bottom=80, left=120, right=120)
    set_cell_margins(cell_num, top=80, bottom=80, left=60, right=60)
    set_cell_shading(cell_eq, "F8FAFC")
    set_cell_shading(cell_num, "F8FAFC")
    set_cell_border(cell_eq, left=dict(sz=6, val="single", color="2563EB"))
    set_cell_border(cell_num)
    
    p1 = cell_eq.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_before = Pt(2)
    p1.paragraph_format.space_after = Pt(2)
    r1 = p1.add_run(eq_text)
    r1.font.name = "Cambria Math"
    r1.font.size = Pt(11)
    r1.font.italic = True
    r1.font.color.rgb = COLOR_PRIMARY
    
    p2 = cell_num.paragraphs[0]
    p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p2.paragraph_format.space_before = Pt(2)
    p2.paragraph_format.space_after = Pt(2)
    r2 = p2.add_run(f"({eq_num})")
    r2.font.name = "Times New Roman"
    r2.font.size = Pt(11)
    r2.font.bold = True
    r2.font.color.rgb = COLOR_TEXT_MUTED
    
    p_spacer = doc.add_paragraph()
    p_spacer.paragraph_format.space_before = Pt(2)
    p_spacer.paragraph_format.space_after = Pt(4)


def add_table_custom(doc, caption, headers, rows, col_widths, alignments=None):
    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_cap.paragraph_format.space_before = Pt(12)
    p_cap.paragraph_format.space_after = Pt(4)
    p_cap.paragraph_format.keep_with_next = True
    
    parts = caption.split(":", 1)
    if len(parts) == 2:
        r1 = p_cap.add_run(parts[0] + ":")
        r1.font.name = "Times New Roman"
        r1.font.size = Pt(10.5)
        r1.font.bold = True
        r1.font.color.rgb = COLOR_TEXT_MAIN
        
        r2 = p_cap.add_run(parts[1])
        r2.font.name = "Times New Roman"
        r2.font.size = Pt(10.5)
        r2.font.italic = True
        r2.font.color.rgb = COLOR_TEXT_MAIN
    else:
        r = p_cap.add_run(caption)
        r.font.name = "Times New Roman"
        r.font.size = Pt(10.5)
        r.font.bold = True
        
    num_rows = len(rows) + 1
    num_cols = len(headers)
    table = doc.add_table(rows=num_rows, cols=num_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    
    hdr_cells = table.rows[0].cells
    for i, h_text in enumerate(headers):
        cell = hdr_cells[i]
        cell.width = Inches(col_widths[i])
        set_cell_margins(cell, top=100, bottom=100, left=120, right=120)
        set_cell_shading(cell, COLOR_HEADER_BG)
        set_cell_border(cell, top=dict(sz=12, val="single", color="1E3A8A"),
                              bottom=dict(sz=10, val="single", color="1E3A8A"))
        p = cell.paragraphs[0]
        align = alignments[i] if alignments else WD_ALIGN_PARAGRAPH.LEFT
        p.alignment = align
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h_text)
        r.font.name = "Times New Roman"
        r.font.size = Pt(10)
        r.font.bold = True
        r.font.color.rgb = COLOR_PRIMARY
        
    for r_idx, row_data in enumerate(rows):
        row_cells = table.rows[r_idx + 1].cells
        bg_col = COLOR_ROW_ALT if (r_idx % 2 == 1) else "FFFFFF"
        is_last = (r_idx == len(rows) - 1)
        
        for c_idx, val in enumerate(row_data):
            cell = row_cells[c_idx]
            cell.width = Inches(col_widths[c_idx])
            set_cell_margins(cell, top=80, bottom=80, left=120, right=120)
            if bg_col != "FFFFFF":
                set_cell_shading(cell, bg_col)
                
            bottom_border = dict(sz=12, val="single", color="1E3A8A") if is_last else dict(sz=4, val="single", color="E2E8F0")
            set_cell_border(cell, bottom=bottom_border)
            
            p = cell.paragraphs[0]
            align = alignments[c_idx] if alignments else WD_ALIGN_PARAGRAPH.LEFT
            p.alignment = align
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Times New Roman"
            r.font.size = Pt(9.5)
            r.font.color.rgb = COLOR_TEXT_MAIN
            if is_last and "Mean" in str(row_data[0]):
                r.font.bold = True
                
    p_post = doc.add_paragraph()
    p_post.paragraph_format.space_before = Pt(2)
    p_post.paragraph_format.space_after = Pt(8)


def add_algorithm_box(doc, algo_num, title, require_text, steps):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    
    cell = table.cell(0, 0)
    cell.width = Inches(6.5)
    set_cell_margins(cell, top=140, bottom=140, left=180, right=180)
    set_cell_shading(cell, "F8FAFC")
    set_cell_border(cell,
                    top=dict(sz=12, val="single", color="1E3A8A"),
                    bottom=dict(sz=12, val="single", color="1E3A8A"),
                    left=dict(sz=6, val="single", color="2563EB"))
    
    p_title = cell.paragraphs[0]
    p_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_title.paragraph_format.space_before = Pt(2)
    p_title.paragraph_format.space_after = Pt(4)
    r_t1 = p_title.add_run(f"Algorithm {algo_num}: ")
    r_t1.font.name = "Times New Roman"
    r_t1.font.size = Pt(11)
    r_t1.font.bold = True
    r_t1.font.color.rgb = COLOR_PRIMARY
    
    r_t2 = p_title.add_run(title)
    r_t2.font.name = "Times New Roman"
    r_t2.font.size = Pt(11)
    r_t2.font.bold = True
    r_t2.font.color.rgb = COLOR_TEXT_MAIN
    
    p_req = cell.add_paragraph()
    p_req.paragraph_format.space_before = Pt(2)
    p_req.paragraph_format.space_after = Pt(6)
    r_r1 = p_req.add_run("Require: ")
    r_r1.font.name = "Times New Roman"
    r_r1.font.size = Pt(10)
    r_r1.font.bold = True
    r_r1.font.color.rgb = COLOR_TEXT_MAIN
    r_r2 = p_req.add_run(require_text)
    r_r2.font.name = "Times New Roman"
    r_r2.font.size = Pt(10)
    r_r2.font.italic = True
    r_r2.font.color.rgb = COLOR_TEXT_MUTED
    
    for s_idx, step_text in enumerate(steps, 1):
        p_s = cell.add_paragraph()
        p_s.paragraph_format.space_before = Pt(1)
        p_s.paragraph_format.space_after = Pt(1)
        p_s.paragraph_format.left_indent = Inches(0.2)
        
        r_num = p_s.add_run(f"{s_idx:2d}: ")
        r_num.font.name = "Consolas"
        r_num.font.size = Pt(9.5)
        r_num.font.bold = True
        r_num.font.color.rgb = COLOR_ACCENT
        
        r_st = p_s.add_run(step_text)
        r_st.font.name = "Times New Roman"
        r_st.font.size = Pt(10)
        r_st.font.color.rgb = COLOR_TEXT_MAIN
        
    p_post = doc.add_paragraph()
    p_post.paragraph_format.space_before = Pt(2)
    p_post.paragraph_format.space_after = Pt(8)


# ---------------------------------------------------------------------------
# BUILD COMPLETE DOCUMENT
# ---------------------------------------------------------------------------
def build_report():
    print("Building TranslateMe Word Report...")
    doc = setup_document()
    
    # =======================================================================
    # COVER / TITLE PAGE
    # =======================================================================
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(24)
    p.paragraph_format.space_after = Pt(16)
    r = p.add_run("TRANSLATEME: A PURE-PYTORCH MULTILINGUAL NEURAL MACHINE TRANSLATION SYSTEM WITH MODERN TRANSFORMER PRIMITIVES AND DETERMINISTIC RESUMABLE TRAINING")
    r.font.name = "Times New Roman"
    r.font.size = Pt(17)
    r.font.bold = True
    r.font.color.rgb = COLOR_PRIMARY
    
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run("Project Report Submitted to the\nSRM University-AP, Andhra Pradesh\nfor the partial fulfillment of the requirements to award the degree of")
    r.font.size = Pt(12)
    r.font.color.rgb = COLOR_TEXT_MUTED
    
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run("Bachelor of Technology\nin\nComputer Science & Engineering\nSchool of Engineering & Sciences")
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = COLOR_TEXT_MAIN
    
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run("submitted by")
    r.font.size = Pt(11)
    r.font.italic = True
    r.font.color.rgb = COLOR_TEXT_MUTED
    
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(16)
    r = p.add_run("Ratan Raj (AP23110010515)\nHarsh Kumar")
    r.font.size = Pt(13)
    r.font.bold = True
    r.font.color.rgb = COLOR_TEXT_MAIN
    
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run("Under the Guidance of\n")
    r.font.size = Pt(11)
    r.font.italic = True
    r.font.color.rgb = COLOR_TEXT_MUTED
    r2 = p.add_run("[Project Guide Name]\n")
    r2.font.size = Pt(12.5)
    r2.font.bold = True
    r2.font.color.rgb = COLOR_TEXT_MAIN
    r3 = p.add_run("Assistant Professor")
    r3.font.size = Pt(11)
    r3.font.color.rgb = COLOR_TEXT_MUTED
    
    # Crest Box
    t_box = doc.add_table(rows=1, cols=1)
    t_box.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_box = t_box.cell(0, 0)
    c_box.width = Inches(4.5)
    set_cell_margins(c_box, top=140, bottom=140, left=180, right=180)
    set_cell_shading(c_box, "F8FAFC")
    set_cell_border(c_box, top=dict(sz=8, val="single", color="1E3A8A"),
                           bottom=dict(sz=8, val="single", color="1E3A8A"),
                           left=dict(sz=8, val="single", color="1E3A8A"),
                           right=dict(sz=8, val="single", color="1E3A8A"))
    p_box = c_box.paragraphs[0]
    p_box.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_box.paragraph_format.space_before = Pt(2)
    p_box.paragraph_format.space_after = Pt(2)
    r_b1 = p_box.add_run("SRM UNIVERSITY-AP\n")
    r_b1.font.bold = True
    r_b1.font.size = Pt(11.5)
    r_b1.font.color.rgb = COLOR_PRIMARY
    r_b2 = p_box.add_run("Department of Computer Science & Engineering")
    r_b2.font.size = Pt(10)
    r_b2.font.color.rgb = COLOR_TEXT_MAIN
    
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run("Department of Computer Science & Engineering\nSRM University-AP\nNeerukonda, Mangalagiri, Guntur\nAmaravati, Andhra Pradesh - 522 240\nNovember 2026")
    r.font.size = Pt(11)
    r.font.bold = True
    r.font.color.rgb = COLOR_TEXT_MAIN
    
    # =======================================================================
    # DECLARATION
    # =======================================================================
    add_heading_1(doc, "DECLARATION", page_break=True)
    add_p(doc, "I/We undersigned hereby declare that the project report TranslateMe: A Pure-PyTorch Multilingual Neural Machine Translation System with Modern Transformer Primitives and Deterministic Resumable Training submitted for partial fulfillment of the requirements for the award of the degree of Bachelor of Technology in the Department of Computer Science & Engineering, SRM University-AP, is a bonafide work done by us under the supervision of [Project Guide Name]. This submission represents our ideas in our own words and where ideas or words of others have been included, we have adequately and accurately cited and referenced the original sources. We also declare that we have adhered to ethics of academic honesty and integrity and have not misrepresented or fabricated any data or idea or fact or source in our submission. I/We understand that any violation of the above will be a cause for disciplinary action by the institute and/or the University and can also evoke penal action from the sources which have thus not been properly cited or from whom proper permission has not been obtained. This report has not previously formed the basis for the award of any degree of any other University or Institute.")
    
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(24)
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run("Place : Amaravati\t\t\t\tDate : November 2026")
    r.font.size = Pt(11.5)
    r.font.bold = True
    
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run("Name of student : Ratan Raj\t\t\tSignature : ....................................")
    r.font.size = Pt(11.5)
    
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run("Name of student : Harsh Kumar\t\t\tSignature : ....................................")
    r.font.size = Pt(11.5)

    # =======================================================================
    # BONAFIDE CERTIFICATE
    # =======================================================================
    add_heading_1(doc, "BONAFIDE CERTIFICATE", page_break=True)
    add_p(doc, "DEPARTMENT OF COMPUTER SCIENCE & ENGINEERING\nSRM University-AP\nNeerukonda, Mangalagiri, Guntur\nAmaravati, Andhra Pradesh - 522 240", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=14)
    
    add_p(doc, "This is to certify that the report entitled TranslateMe: A Pure-PyTorch Multilingual Neural Machine Translation System with Modern Transformer Primitives and Deterministic Resumable Training submitted by Ratan Raj (AP23110010515) and Harsh Kumar to SRM University-AP in partial fulfillment of the requirements for the award of the Degree of Bachelor of Technology in the Department of Computer Science & Engineering is a bonafide record of the project work carried out under my guidance and supervision. This report in any form has not been submitted to any other University or Institute for any purpose.")
    
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(36)
    p.paragraph_format.space_after = Pt(4)
    r1 = p.add_run("Project Guide / Supervisor\t\t\t\tHead of the Department\n\n")
    r1.font.bold = True
    r2 = p.add_run("Name: [Project Guide Name]\t\t\t\tName: [Head of Department Name]\n\n")
    r3 = p.add_run("Signature: ..............................\t\t\tSignature: ..............................\n\n")
    r4 = p.add_run("Assistant Professor\t\t\t\t\tAssociate Professor & HoD\nDept. of Computer Science & Engineering\t\tDept. of Computer Science & Engineering\nSRM University-AP\t\t\t\t\tSRM University-AP")
    r1.font.size = r2.font.size = r3.font.size = r4.font.size = Pt(11)

    # =======================================================================
    # ACKNOWLEDGMENT
    # =======================================================================
    add_heading_1(doc, "ACKNOWLEDGMENT", page_break=True)
    add_p(doc, "We express our sincere gratitude to everyone who supported the completion of our project on TranslateMe: A Pure-PyTorch Multilingual Neural Machine Translation System with Modern Transformer Primitives and Deterministic Resumable Training in the Department of Computer Science & Engineering at SRM University-AP.")
    add_p(doc, "Our deepest appreciation goes to our project guide, [Project Guide Name], Assistant Professor in the Department of Computer Science & Engineering, SRM University-AP, whose continuous technical feedback, critical review of our mathematical formulations, and insistence on rigorous zero-leakage empirical evaluation kept the research honest and reproducible from first principles.")
    add_p(doc, "We also thank [Head of Department Name], Associate Professor & HoD, Department of Computer Science & Engineering, and the School of Engineering & Sciences, SRM University-AP, for providing the academic environment, computing infrastructure, and scholarly framework required to investigate deep sequence-to-sequence modeling and full-stack deployment.")
    add_p(doc, "Finally, we are grateful to our peers, friends, and families for their encouragement and patience throughout the iterations of model scaling, cloud GPU checkpoint debugging, automated test engineering, and manuscript preparation.")
    
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(24)
    p.paragraph_format.space_after = Pt(0)
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p.add_run("Ratan Raj (Reg. No. AP23110010515)\nHarsh Kumar\nDepartment of Computer Science & Engineering\nSRM University-AP, Amaravati")
    r.font.bold = True
    r.font.size = Pt(11)

    # =======================================================================
    # ABSTRACT
    # =======================================================================
    add_heading_1(doc, "ABSTRACT", page_break=True)
    add_p(doc, "Contemporary multilingual Neural Machine Translation (NMT) applications frequently wrap opaque, externally pretrained foundation checkpoints such as NLLB-200 or mBART, obscuring architectural ownership, training dynamics, and script-level tokenization behavior. This project presents TranslateMe, an end-to-end Multilingual NMT system implemented and trained completely from random parameter initialization in pure PyTorch across all 12 translation directions connecting English (en), Hindi (hi), Tamil (ta), and Telugu (te), without any pretrained weights or Hugging Face model classes.")
    add_p(doc, "To resolve gradient degradation, attention logit spikes, and subword fragmentation across Indo-Aryan (Devanagari) and Dravidian (Tamil, Telugu) scripts, TranslateMe progresses from a classical 27.97M-parameter Post-LN Transformer baseline (Seq2SeqTransformer, reaching 2.2957 validation loss on 183,314 pairs) to a modern 100M+-scale architecture (ModernSeq2SeqTransformer). The modern design integrates Pre-LN Root Mean Square Normalization (RMSNorm), Rotary Position Embeddings (RoPE), SwiGLU bilinear gated feed-forward networks, per-head QK-Norm, residual LayerScale (γ = 0.1), Gemma-2 logit soft-capping (±30.0), PyTorch fused Scaled Dot-Product Attention (SDPA), O(L) KV-cached decoding, and three-way tied embeddings. We specify both a balanced 111.72M (6E/6D, V = 16,384) TranslateMe-V2 variant and an asymmetric 113.29M (8E/4D, V = 24,576, d_model = 768, 12 heads) production model trained on cluster-isolated AI4Bharat Samanantar and OPUS Tatoeba corpora using a ByteLevel BPE tokenizer with canonical Unicode NFC normalization and <2lang> control tags.")
    add_p(doc, "For preemptible Kaggle Dual Tesla T4 GPUs, we engineer a deterministic resumable Distributed Data Parallel (DDP) trainer (resumable_trainer.py and train_from_github.py) featuring pause.flag touch-file interruption, SIGINT/SIGTERM traps, atomic checkpointing, full optimizer/scaler/RNG restoration, and length-bucketed batching. Across 5 epochs (137,500 optimizer steps), the 113.29M model achieves a validation cross-entropy loss of 1.0593 and attains a held-out mean chrF++ of 43.71 (up to 65.19 on hi→en) and mean SacreBLEU of 10.26 (up to 34.22 on hi→en) with 0.0% empty or repetitive outputs. The trained model is deployed via a containerized FastAPI, SQLite, PyMuPDF, and React 18 + TypeScript web platform exposing live cross-attention heatmaps, verified by 50/50 passing automated tests.")

    # =======================================================================
    # TABLE OF CONTENTS / LIST OF TABLES / LIST OF FIGURES
    # =======================================================================
    add_heading_1(doc, "TABLE OF CONTENTS", page_break=True)
    toc_items = [
        ("1  Introduction to the Project", "1"),
        ("    1.1  Background and Research Context", "1"),
        ("    1.2  Problem Statement", "2"),
        ("    1.3  Project Objectives", "2"),
        ("    1.4  Scope and Report Organization", "3"),
        ("2  Motivation and Significance", "4"),
        ("    2.1  Script Heterogeneity and Subword Fertility Across Indic Languages", "4"),
        ("    2.2  Gradient Degradation and Attention Logit Explosion in Post-LN Transformers", "5"),
        ("    2.3  Fault Tolerance in Preemptible Cloud GPU Pipelines", "5"),
        ("    2.4  Interpretability and Full-Stack Deployment Accessibility", "6"),
        ("3  Literature Survey", "7"),
        ("    3.1  Statistical MT to Sequence-to-Sequence Neural Machine Translation", "7"),
        ("    3.2  Multilingual NMT and Language Control Tokens", "7"),
        ("    3.3  Modern Architectural Primitives", "8"),
        ("    3.4  Subword Tokenization, Weight Tying, and Evaluation Standards", "9"),
        ("    3.5  Summary of Research Gaps", "9"),
        ("4  Design and Methodology", "10"),
        ("    4.1  Unified Multilingual Sequence-to-Sequence Formulation", "10"),
        ("    4.2  ByteLevel Multilingual Subword Tokenizer", "10"),
        ("    4.3  Classical 27.97M Baseline Architecture", "11"),
        ("    4.4  Modern 100M+ Transformer Architecture", "12"),
        ("    4.5  Deterministic Resumable Training Engine", "15"),
        ("    4.6  Autoregressive Beam Search Decoding and Cross-Attention Extraction", "15"),
        ("5  Implementation Details", "17"),
        ("    5.1  Software Architecture and Repository Layout", "17"),
        ("    5.2  Step-by-Step Training and Inference Algorithms", "18"),
        ("    5.3  Architectural and Hyperparameter Specifications", "18"),
        ("    5.4  Full-Stack Web Application and Containerization", "18"),
        ("6  Hardware and Software Tools Used", "22"),
        ("    6.1  Training and Inference Compute Environments", "22"),
        ("    6.2  Software Ecosystem and Core Libraries", "22"),
        ("    6.3  Verification and Reproducibility Framework", "22"),
        ("7  Results and Discussion", "24"),
        ("    7.1  Experimental Protocol and Dataset Partitioning", "24"),
        ("    7.2  Model Scaling and Convergence Analysis", "24"),
        ("    7.3  Multilingual Translation Quality and Subword Fertility Analysis", "25"),
        ("    7.4  Ablation and Architectural Efficiency Analysis", "28"),
        ("    7.5  Software Verification and Test Suite Audit", "28"),
        ("8  Conclusion and Future Scope", "30"),
        ("    8.1  Summary of Project Outcomes", "30"),
        ("    8.2  Practical Engineering Applications", "30"),
        ("    8.3  Current Limitations and Future Scope", "31"),
        ("REFERENCES", "32"),
    ]
    for item, pg in toc_items:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2)
        r1 = p.add_run(item)
        r1.font.name = "Times New Roman"
        r1.font.size = Pt(11)
        if item.startswith(("1", "2", "3", "4", "5", "6", "7", "8", "REF")):
            r1.font.bold = True
        dots = " ." * int((70 - len(item)) / 2)
        r2 = p.add_run(f"{dots}  {pg}")
        r2.font.name = "Times New Roman"
        r2.font.size = Pt(11)
        r2.font.color.rgb = COLOR_TEXT_MUTED
        
    add_heading_2(doc, "LIST OF TABLES")
    lot_items = [
        ("Table 3.1: Comparative synthesis of existing NMT approaches and TranslateMe resolutions", "9"),
        ("Table 5.1: Verified architectural, physical, and training specifications extracted from source modules", "20"),
        ("Table 6.1: Software ecosystem, library versions, and module responsibilities", "23"),
        ("Table 7.1: Held-out 12-direction evaluation metrics for the active 113.29M Asymmetric model", "26"),
        ("Table 7.2: Complete audit of all 50 automated unit, architectural, purity, and API tests in tests/", "29"),
    ]
    for item, pg in lot_items:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(f"{item} .................................... {pg}")
        r.font.size = Pt(10.5)

    add_heading_2(doc, "LIST OF FIGURES")
    lof_items = [
        ("Figure 4.1: Side-by-side comparison of classical 27.97M Post-LN baseline and modern 100M+ Pre-LN model", "12"),
        ("Figure 4.2: Exact trainable parameter allocation across embedding, encoder, and decoder stacks", "14"),
        ("Figure 5.1: End-to-end TranslateMe architecture spanning corpus, tokenizer, model, and web serving", "17"),
        ("Figure 7.1: Empirical convergence across 137,500 optimizer steps and best val loss across generations", "25"),
        ("Figure 7.2: SacreBLEU and chrF++ scores across all 12 translation directions on zero-overlap test set", "26"),
        ("Figure 7.3: Empirical ByteLevel BPE subword fertility and cross-attention SVO-to-SOV alignment heatmap", "27"),
        ("Figure 7.4: Per-direction inference latency vs. chrF++ on Apple MPS and beam search latency trade-off", "28"),
    ]
    for item, pg in lof_items:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(f"{item} .................................... {pg}")
        r.font.size = Pt(10.5)

    # =======================================================================
    # CHAPTER 1: INTRODUCTION TO THE PROJECT
    # =======================================================================
    add_heading_1(doc, "Chapter 1: INTRODUCTION TO THE PROJECT", page_break=True)
    add_heading_2(doc, "1.1 Background and Research Context")
    add_p(doc, "Machine Translation (MT) aims to automatically convert text from a source natural language into a semantically equivalent, grammatically fluent sequence in a target language. Over the past three decades, the field has undergone three foundational paradigm shifts. Early Statistical Machine Translation (SMT) systems decomposed translation into phrase-level translation tables and n-gram language models, requiring extensive feature engineering and explicit word-alignment heuristics. The introduction of encoder-decoder Recurrent Neural Networks (RNNs) with additive and multiplicative attention mechanisms replaced discrete phrase tables with continuous distributed representations, allowing end-to-end gradient optimization. Subsequently, Vaswani et al. introduced the Transformer architecture, discarding sequential recurrence in favor of parallelizable multi-head self-attention and cross-attention, establishing the foundation of modern Neural Machine Translation (NMT).")
    add_p(doc, "Despite the maturity of English-European translation pipelines, South Asian multilingual NMT poses distinct linguistic and systems engineering challenges. India is home to major languages spanning distinct language families and writing systems. In this project, we target four linguistically diverse languages covering all twelve ordered translation directions (en <-> hi <-> ta <-> te):")
    add_bullet(doc, "Analytical Subject-Verb-Object (SVO) syntax written in the Latin alphabet (U+0020 - U+007E).", bold_prefix="English (en): ")
    add_bullet(doc, "An Indo-Aryan language following Subject-Object-Verb (SOV) word order, written in the abugida Devanagari script (U+0900 - U+097F) with complex consonant conjuncts and combining vowel diacritics (matras).", bold_prefix="Hindi (hi): ")
    add_bullet(doc, "A classical Dravidian language with agglutinative morphology and SOV word order, written in the Tamil script (U+0B80 - U+0BFF).", bold_prefix="Tamil (ta): ")
    add_bullet(doc, "A Dravidian language with rich agglutinative suffixation and SOV syntax, written in the Telugu script (U+0C00 - U+0C7F).", bold_prefix="Telugu (te): ")
    add_p(doc, "In contemporary applied NLP projects, developers frequently wrap large pretrained multilingual checkpoints such as Meta AI's NLLB-200 (600M–54B parameters) or mBART via high-level library wrappers (from_pretrained). While convenient for turnkey inference, treating translation as an opaque third-party API prevents genuine mastery of deep sequence modeling, obscures the mechanics of subword vocabulary construction across non-Latin scripts, and prevents controlled architectural ablation. TranslateMe was conceived to reject black-box pretrained wrappers entirely: every tensor operation, normalization layer, positional rotation, subword merge table, resumable distributed training engine, and decoding safeguard is built and trained from random weight initialization in pure PyTorch.")

    add_heading_2(doc, "1.2 Problem Statement")
    add_p(doc, "Constructing a production-capable, from-scratch multilingual NMT engine spanning Latin, Devanagari, Tamil, and Telugu scripts requires solving four interconnected technical problems:")
    add_bullet(doc, "Disjoint scripts share zero surface characters with Latin. Naive whitespace tokenization causes catastrophic out-of-vocabulary (OOV) failures, while overly small Byte-Pair Encoding (BPE) vocabularies fragment everyday Indic and English words into disconnected byte pieces, inflating sequence lengths and causing severe semantic hallucinations.", bold_prefix="1. Cross-Script Divergence and Subword Fertility Imbalance: ")
    add_bullet(doc, "The original 2017 Post-LN Transformer places normalization directly on the residual highway, leading to gradient attenuation across deep encoder-decoder stacks. Furthermore, unbounded dot-product attention scores suffer from logit magnitude growth and softmax saturation during mixed-precision FP16 training, while absolute sinusoidal positional encodings struggle to capture long-range SVO-to-SOV syntactic reordering.", bold_prefix="2. Training Instability in Classical Post-LN Transformers: ")
    add_bullet(doc, "Scaling from a 27.97M baseline to a 113.29M-parameter model trained across millions of parallel sentence pairs exceeds single-session compute budgets on accessible academic hardware such as Kaggle Dual NVIDIA Tesla T4 GPUs (which enforce strict 9–12 hour session timeouts and 19.5 GB disk quotas). Without atomic mid-epoch checkpointing, deterministic sampler resumption, and full optimizer/RNG restoration, interruptions discard hours of gradient progress or silently duplicate training batches.", bold_prefix="3. Compute Volatility on Preemptible Cloud GPUs: ")
    add_bullet(doc, "Evaluating models on sentences leaked from training corpora or using single-script pipelines hides true generalization behavior. Moreover, end users and researchers require interactive access to translation decoding, document parsing, and live decoder cross-attention matrices rather than static offline metrics.", bold_prefix="4. Scientific Honesty and Full-Stack Interpretability: ")

    add_heading_2(doc, "1.3 Project Objectives")
    add_p(doc, "To address the problem statement systematically, TranslateMe establishes five concrete research and engineering objectives:")
    add_bullet(doc, "Design and implement both a classical Post-LN baseline (Seq2SeqTransformer in ml_lab/custom_transformer/transformer.py) and a modern 100M+-scale architecture (ModernSeq2SeqTransformer in modern_transformer.py) incorporating Pre-LN RMSNorm, Rotary Position Embeddings (RoPE), SwiGLU gated feed-forward units, QK-Norm, residual LayerScale, Gemma-2 logit soft-capping, PyTorch fused SDPA, KV-caching, and 3-way tied embeddings without using torch.nn.Transformer or pretrained weights.", bold_prefix="1. Pure-PyTorch Modern Transformer Implementation: ")
    add_bullet(doc, "Train a shared ByteLevel BPE tokenizer (ml_lab/tokenizer/) strictly on isolated training partitions with canonical Unicode NFC normalization, byte-level fallback, and explicit target language control tokens (<2en>, <2hi>, <2ta>, <2te>).", bold_prefix="2. From-Scratch Multilingual Subword Tokenization: ")
    add_bullet(doc, "Build a multi-way corpus ingestion and deduplication pipeline (build_100m_dataset.py) over AI4Bharat Samanantar and OPUS Tatoeba with strict cluster-level train/validation/test isolation, paired with a deterministic resumable DDP training engine (resumable_trainer.py and train_from_github.py) supporting pause.flag touch-file pauses and SIGINT/SIGTERM traps.", bold_prefix="3. Cluster-Isolated Data Engineering and Fault-Tolerant Training: ")
    add_bullet(doc, "Evaluate all 12 translation directions using SacreBLEU, chrF++, latency, throughput, empty rate, and repetition rate on zero-overlap held-out records, backed by an automated pytest suite of 50 unit and integration tests covering mathematical correctness, causality, purity, and API contracts.", bold_prefix="4. Rigorous Held-Out Benchmarking and Verification: ")
    add_bullet(doc, "Deliver an interactive web application (backend/app/ and frontend/) powered by FastAPI, SQLAlchemy/SQLite, PyMuPDF document extraction, and React 18 + TypeScript + Vite, complete with live cross-attention heatmap visualization and Docker containerization.", bold_prefix="5. Production Full-Stack Deployment: ")

    add_heading_2(doc, "1.4 Scope and Report Organization")
    add_p(doc, "The scope of this project covers multilingual NMT across English, Hindi, Tamil, and Telugu (12 ordered pairs): parallel corpus curation and zero-leakage splitting, ByteLevel BPE tokenization, classical and modern Transformer modeling, multi-GPU mixed-precision training, constrained beam search decoding, and containerized web serving across CUDA, Apple MPS, and CPU. Chapter 2 examines the linguistic, numerical, and systems motivations. Chapter 3 surveys SMT, Transformer NMT, modern LLM primitives, and research gaps. Chapter 4 presents the mathematical design of the tokenizer, 27.97M baseline, 113.29M/111.72M modern architectures, resumable trainer, and beam decoding. Chapter 5 details repository structure, formal algorithms, hyperparameters, and the FastAPI/React stack. Chapter 6 documents hardware, software, and reproducibility verification. Chapter 7 analyzes convergence, 12-direction held-out results, fertility, ablations, and the 50-test audit. Chapter 8 concludes with outcomes, applications, limitations, and future scaling.")

    # =======================================================================
    # CHAPTER 2: MOTIVATION AND SIGNIFICANCE
    # =======================================================================
    add_heading_1(doc, "Chapter 2: MOTIVATION AND SIGNIFICANCE", page_break=True)
    add_heading_2(doc, "2.1 Script Heterogeneity and Subword Fertility Across Indic Languages")
    add_p(doc, "A central challenge in multilingual NMT across English, Hindi, Tamil, and Telugu is the extreme heterogeneity of their writing systems and morphological structures. Unlike European language pairs (such as English-French or English-German) that share the Latin script and large cognate subword inventories, our four target languages span four disjoint Unicode code-point blocks: Basic Latin (U+0020 - U+007E), Devanagari (U+0900 - U+097F), Tamil (U+0B80 - U+0BFF), and Telugu (U+0C00 - U+0C7F).")
    add_p(doc, "In Indic abugida scripts, consonants carry an inherent vowel sound modified by combining vowel signs (matras), virama/halant conjunct joiners, and nasalization marks. If raw corpus text mixes Canonically Composed (NFC) and Canonically Decomposed (NFD) Unicode representations, identical surface words map to completely distinct byte sequences, fragmenting parameter updates across redundant subword entries. Furthermore, Tamil and Telugu are heavily agglutinative languages in which case markers, tense suffixes, postpositions, and aspectual auxiliaries attach directly to root stems, yielding long compound words with high surface-form sparsity.")
    add_p(doc, "To quantify this phenomenon directly in TranslateMe, we measured subword fertility (average BPE tokens per whitespace word) across the 40-record 4-way parallel benchmark (ml_lab/datasets/curated_corpus.py) using our trained 24,576-vocabulary ByteLevel BPE tokenizer (ml_lab/tokenizer/multilingual_tokenizer.json). English averages 1.482 subwords/word (5.109 characters/subword), whereas Hindi requires 4.035 subwords/word (1.470 chars/subword), Telugu requires 6.897 subwords/word (1.306 chars/subword), and Tamil requires 7.475 subwords/word (1.329 chars/subword). This 5.0x fertility gap between Tamil and English has profound computational significance:")
    add_bullet(doc, "When decoding into an Indic language, an autoregressive decoder must execute roughly 4x to 5x more sequential forward steps than when decoding into English.")
    add_bullet(doc, "Under a symmetric 6-encoder / 6-decoder stack, deep per-step decoder passes become the dominant latency bottleneck during interactive serving.")
    add_bullet(doc, "Expanding the shared vocabulary from the initial 2,000 and 8,192 prototypes to 16,384 (TranslateMe-V2) and 24,576 (production) subwords reduces fragmentation on common roots and everyday nouns, while an asymmetric 8-Encoder / 4-Decoder topology dedicates greater representational depth to encoding long Indic source sequences and trims per-token autoregressive decoding cost by one third.")

    add_heading_2(doc, "2.2 Gradient Degradation and Attention Logit Explosion in Post-LN Transformers")
    add_p(doc, "Our early experimental iterations trained classical Post-LN Vaswani Transformers (transformer.py): first a 6.04M-parameter research prototype (3E/3D, d_model = 256) reaching a validation loss of 4.6013, followed by a 27.97M-parameter baseline (6E/6D, d_model = 384, V = 8,192) trained across 10 epochs on 183,314 parallel pairs and reaching a validation loss of 2.2957. Scaling classical Post-LN Transformers to deeper stacks and larger corpora exposes severe numerical and optimization bottlenecks:")
    add_bullet(doc, "In Post-LN blocks, y = LayerNorm(x + Sublayer(x)) forces every residual skip connection through a normalization Jacobian at every layer. During early training without aggressive learning-rate warmup, gradients near the input embeddings shrink or oscillate, destabilizing deeper 8-layer encoders. Moving to Pre-LN RMSNorm creates an unimpeded identity gradient highway from the output head back to the shared embedding matrix while eliminating mean-centering overhead.", bold_prefix="1. Residual Gradient Attenuation: ")
    add_bullet(doc, "Under mixed-precision FP16 training on Tesla T4 GPUs, unbounded dot-product logits QK^T / sqrt(d_k) can grow in norm as weights specialize, pushing softmax attention distributions toward one-hot saturation and triggering NaN/Inf loss spikes. Applying QK-Norm bounds query-key inner products strictly by head dimension geometry, while Gemma-2 style logit soft-capping (30 * tanh(z / 30)) prevents uncalibrated output logits from diverging.", bold_prefix="2. Attention Logit Explosion: ")
    add_bullet(doc, "English follows SVO order whereas Hindi, Tamil, and Telugu follow SOV order, frequently placing the main English verb several clauses before its corresponding Indic finite verb at sentence end. Absolute sinusoidal embeddings encode fixed index offsets that degrade across variable-length sequences, whereas Rotary Position Embeddings (RoPE) inject exact relative token displacements directly into the attention inner product.", bold_prefix="3. Positional Extrapolation for Word Reordering: ")

    add_heading_2(doc, "2.3 Fault Tolerance in Preemptible Cloud GPU Pipelines")
    add_p(doc, "Training a 113.29M-parameter Seq2Seq Transformer across millions of multilingual pairs requires tens of hours of multi-GPU compute. Academic practitioners commonly rely on preemptible cloud environments such as Kaggle Dual NVIDIA Tesla T4 instances, which impose a hard 9–12 hour wall-clock execution limit and a 19.5 GB persistent working disk quota. Standard PyTorch training scripts suffer from three critical failure modes under such constraints:")
    add_bullet(doc, "Writing multi-hundred-megabyte checkpoints directly to checkpoint_latest.pt risks truncating the file if a preemption signal arrives mid-write, destroying the entire run.", bold_prefix="Non-Atomic Checkpoint Corruption: ")
    add_bullet(doc, "Resuming only at epoch boundaries wastes up to 100% of an interrupted epoch's compute, while naively restarting an epoch without saving the exact sampler batch offset (epoch_batch_idx) and deterministic RNG states (torch, cuda, python, numpy) over-samples early batches and skews cosine learning-rate decay.", bold_prefix="Mid-Epoch Sample Duplication or Drift: ")
    add_bullet(doc, "Retaining raw downloaded Parquet shards and all historical epoch snapshots inside /kaggle/working rapidly breaches the 19.5 GB limit.", bold_prefix="Disk Quota Exhaustion: ")
    add_p(doc, "TranslateMe addresses these constraints directly through BulletproofTrainer (resumable_trainer.py) and train_from_github.py, providing atomic .tmp -> os.replace writes, touch-file pause.flag monitoring, SIGINT/SIGTERM signal trapping across DDP worker ranks, automatic 11h 20m safety pauses, ephemeral /tmp shard caching, and sliding pruning of older epoch snapshots.")

    add_heading_2(doc, "2.4 Interpretability and Full-Stack Deployment Accessibility")
    add_p(doc, "An NMT model built solely as a terminal script has limited diagnostic value for researchers or end users. Many academic prototypes display static placeholder charts rather than inspecting real learned representations. In TranslateMe, the motivation extended from mathematical correctness through to an end-to-end interactive research laboratory:")
    add_bullet(doc, "Rather than hardcoding attention arrays, ModernSeq2SeqTransformer.greedy_decode(..., return_attention=True) and routes.py dynamically extract last-layer decoder cross-attention tensors, average across all 12 heads, and stream aligned source/target subword tokens to DeepLearningLabPage.tsx for interactive inspection.", bold_prefix="Live Cross-Attention Inspection: ")
    add_bullet(doc, "Through PyMuPDF (document_service.py), SQLAlchemy/SQLite persistence (translateme.db), FastAPI REST endpoints, and a compiled React 18 + TypeScript + Vite SPA bundled directly inside a Docker container, the system bridges low-level PyTorch research with practical multilingual translation workflows.", bold_prefix="Document & Multi-Modal Serving: ")

    # =======================================================================
    # CHAPTER 3: LITERATURE SURVEY
    # =======================================================================
    add_heading_1(doc, "Chapter 3: LITERATURE SURVEY", page_break=True)
    add_heading_2(doc, "3.1 Statistical MT to Sequence-to-Sequence Neural Machine Translation")
    add_p(doc, "Early data-driven translation systems relied on phrase-based Statistical Machine Translation (SMT), combining noisy-channel translation models with n-gram target language models and minimum error-rate training. While effective for local lexical reordering, SMT struggled with long-distance syntactic dependencies between typologically distant families such as SVO English and SOV Indic languages.")
    add_p(doc, "Sutskever et al. and Cho et al. introduced Sequence-to-Sequence (Seq2Seq) neural networks, encoding a variable-length source sequence into a fixed-dimensional hidden vector using Long Short-Term Memory (LSTM) or Gated Recurrent Unit (GRU) cells before decoding the target string autoregressively. Because compressing an entire sentence into a single fixed vector created an information bottleneck on longer inputs, Bahdanau et al. and Luong et al. formulated soft attention mechanisms, enabling the decoder at each step t to dynamically compute a weighted context vector over all encoder hidden states.")
    add_p(doc, "Vaswani et al. eliminated recurrence altogether in Attention Is All You Need, demonstrating that stacked Multi-Head Self-Attention and Cross-Attention blocks equipped with sinusoidal positional encodings and Post-LN residual connections outperform recurrent models in both translation quality and training parallelism. However, the original 2017 formulation relies on Post-LN LayerNorm, unbounded dot-product scoring, ReLU feed-forward layers, and absolute positional embeddings—design choices that subsequent large-scale Transformer research has substantially modernized.")

    add_heading_2(doc, "3.2 Multilingual NMT and Language Control Tokens")
    add_p(doc, "Training separate pairwise models for K languages requires K(K - 1) independent networks (12 models for 4 languages), precluding cross-lingual parameter sharing. Johnson et al. demonstrated that a single shared Encoder-Decoder Transformer can perform many-to-many multilingual translation—including zero-shot directions—simply by prepending an artificial target-language control token (e.g., <2hi>, <2ta>) to the input stream. This paradigm allows shared encoder representations across diverse scripts while conditioning decoder generation on the target control tag.")
    add_p(doc, "Large-scale multilingual foundation models subsequently expanded this paradigm. Liu et al. introduced mBART using multilingual denoising autoencoding over 25 languages, and Costa-jussa et al. scaled mixture-of-experts multilingual NMT to 200 languages in NLLB-200 alongside the FLORES-200 evaluation suite. On the data side for South Asian languages, Tiedemann curated the OPUS parallel repository (including Tatoeba and TED2020), while Gowda et al. released AI4Bharat Samanantar, the largest publicly available parallel corpus across 11 Indic languages (including 10.2M en-hi, 5.3M en-ta, and 4.8M en-te pairs). Unlike NLLB-200 or mBART, which require downloading gigabytes of opaque pretrained weights, TranslateMe utilizes Samanantar and OPUS solely as raw parallel text to train an independent 113.29M Transformer from random initialization.")

    add_heading_2(doc, "3.3 Modern Architectural Primitives")
    add_p(doc, "Recent advances in large-scale Transformer engineering (2019–2024) identified key replacements for the 2017 Vaswani sublayers that directly improve deep-network gradient flow, convergence per FLOP, and numerical stability:")
    add_bullet(doc, "Xiong et al. analyzed Pre-LN versus Post-LN optimization, proving that moving normalization before the sublayer preserves bounded gradient norms without requiring delicate warmup tuning. Zhang and Sennrich proposed Root Mean Square Layer Normalization (RMSNorm), removing the mean-centering subtraction and bias shift of standard LayerNorm under the re-scaling invariance hypothesis, cutting normalization overhead while preserving stabilization.", bold_prefix="Pre-LN and RMSNorm: ")
    add_bullet(doc, "Su et al. introduced RoPE, encoding token positions by rotating 2D sub-planes of query and key vectors by position-dependent angles m * theta_i. Because <R_m q, R_n k> depends strictly on relative displacement (m - n), RoPE naturally captures relative distance without trainable position tables and extrapolates gracefully across sequence lengths.", bold_prefix="Rotary Position Embeddings (RoPE): ")
    add_bullet(doc, "Shazeer evaluated Gated Linear Unit variants in Transformers, showing that SwiGLU ((SiLU(x W_gate) * (x W_up)) W_down) consistently outperforms standard ReLU and GELU FFNs per parameter budget when hidden dimension d_ff is scaled by 2/3 * 4d_model.", bold_prefix="SwiGLU Gated Feed-Forward Networks: ")
    add_bullet(doc, "Dehghani et al. showed that normalizing queries and keys with LayerNorm/RMSNorm prior to dot-product scoring (QK-Norm) prevents attention entropy collapse and training divergence at scale. Touvron et al. introduced LayerScale (learnable per-channel diagonal scaling gamma ~ 0.1 on residual branches) to stabilize deep Transformer stacks, while Gemma-2 applied smooth hyperbolic tangent soft-capping (c * tanh(z / c)) to bound logit magnitudes.", bold_prefix="QK-Norm, LayerScale, and Logit Soft-Capping: ")
    add_bullet(doc, "Dao et al. demonstrated IO-aware exact attention tiling (FlashAttention), avoiding materialization of O(N^2) attention matrices in GPU HBM—integrated natively in PyTorch 2.x via F.scaled_dot_product_attention. Furthermore, Kasai et al. established that Deep Encoder, Shallow Decoder asymmetric NMT architectures match or exceed balanced stacks in BLEU while substantially accelerating autoregressive decoding, directly motivating TranslateMe's 8-Encoder / 4-Decoder production design.", bold_prefix="Fused FlashAttention / SDPA and Asymmetric Stacks: ")

    add_heading_2(doc, "3.4 Subword Tokenization, Weight Tying, and Evaluation Standards")
    add_p(doc, "Open-vocabulary NMT relies on subword segmentation to balance vocabulary size against OOV coverage. Sennrich et al. adapted Byte-Pair Encoding (BPE) to iteratively merge frequent character/subword pairs, while Wang et al. introduced Byte-Level BPE (BBPE), operating over UTF-8 byte alphabets so that any Unicode character in Latin, Devanagari, Tamil, or Telugu is guaranteed lossless representation with zero <unk> failures when paired with canonical Unicode NFC normalization.")
    add_p(doc, "Press and Wolf proved that tying input token embeddings with the output softmax projection matrix improves language modeling perplexity while cutting vocabulary parameter overhead by 50% (or 66.7% in three-way encoder/decoder/output tying). For decoding, Wu et al. formulated length-normalized beam search scoring with LP(L) = ((5 + L) / 6)^alpha (alpha = 0.6) to eliminate short-sequence bias. For rigorous evaluation, Post standardized SacreBLEU to prevent inconsistent tokenization artifacts across BLEU reports, while Popovic introduced chrF and chrF++, combining character n-grams (n = 1..6) with word unigrams/bigrams to accurately measure morphological and stem fidelity in agglutinative languages such as Tamil and Telugu.")

    add_heading_2(doc, "3.5 Summary of Research Gaps")
    add_p(doc, "Table 3.1 synthesizes the methodological landscape across classical NMT baselines, modern pretrained multilingual models, and the specific architectural and engineering resolutions implemented in TranslateMe.")
    
    t3_1_headers = ["Approach / Work", "Paradigm", "Key Limitation / Gap", "TranslateMe Resolution"]
    t3_1_rows = [
        ["Vaswani et al. [1]", "Classical Post-LN Transformer", "Post-LN gradient attenuation; unbounded QK^T logits; ReLU FFN; absolute sinusoidal PE.", "Pre-LN RMSNorm, QK-Norm, SwiGLU, RoPE, LayerScale, Soft-Cap, fused SDPA."],
        ["Johnson et al. [8]", "Multilingual Tagging", "Symmetric encoder/decoder slows Indic generation; lacks foreign-script decoding guard.", "Asymmetric 8E/4D stack + <2lang> prefix + target script vocabulary mask."],
        ["Sennrich et al. [6]", "Character-Level BPE", "Unseen Unicode diacritics/conjuncts trigger <unk> tokens across Indic scripts.", "Unicode NFC normalization + ByteLevel BPE (V = 24,576) with lossless byte fallback."],
        ["NLLB-200 / mBART [27, 26]", "Pretrained Foundation Models", "Black-box weights (600M+); hides training dynamics; prevents architectural ownership.", "100% from-scratch PyTorch training verified by automated repository purity tests."],
        ["Standard Training Scripts", "Epoch-Only Checkpointing", "Preemptible cloud GPU timeouts lose mid-epoch compute or corrupt non-atomic checkpoints.", "Atomic .tmp -> os.replace, pause.flag, SIGINT traps, full RNG/optimizer resume."],
        ["Offline Research Repos", "CLI / Static Notebooks", "No interactive serving, live attention inspection, or document translation pipeline.", "FastAPI + SQLite + PyMuPDF + React 18 UI with live 12-head cross-attention heatmaps."]
    ]
    add_table_custom(doc, "Table 3.1: Comparative synthesis of existing NMT approaches and TranslateMe's architectural resolutions.",
                     t3_1_headers, t3_1_rows, [1.3, 1.3, 1.9, 2.0])

    # =======================================================================
    # CHAPTER 4: DESIGN AND METHODOLOGY
    # =======================================================================
    add_heading_1(doc, "Chapter 4: DESIGN AND METHODOLOGY", page_break=True)
    add_heading_2(doc, "4.1 Unified Multilingual Sequence-to-Sequence Formulation")
    add_p(doc, "TranslateMe models any-to-any multilingual translation across the language set L = {en, hi, ta, te} (|L|(|L| - 1) = 12 ordered translation directions) within a single shared parameter vector theta. Given a source subword sequence x = (x_1, x_2, ..., x_S) in V^S and a target language control tag c_tgt in {<2en>, <2hi>, <2ta>, <2te>}, the conditional probability of target sequence y = (y_1, y_2, ..., y_T) in V^T is factorized autoregressively via the chain rule:")
    
    add_equation_box(doc, "P(y | x, c_tgt; θ) = ∏_{t=1}^T P(y_t | y_{<t}, c_tgt, x; θ)", "4.1")
    
    add_p(doc, "In the classical Seq2SeqTransformer baseline (ml_lab/custom_transformer/transformer.py), the direction tag c_tgt is prepended to the encoder source sequence as [<bos>, c_tgt, x_1, ..., x_S, <eos>], whereas in the modern ModernSeq2SeqTransformer (modern_transformer.py) and production pipeline (custom_multilingual_service.py), the encoder ingests pure source tokens x_enc = [<bos>, x_1, ..., x_S, <eos>] and target language steering is applied directly as the decoder prefix [<bos>, c_tgt]. Placing c_tgt on the decoder prefix allows the deep 8-layer encoder to build language-universal contextual representations of the source sentence independent of the target language, while conditioning every causal decoder step on the target script and grammar.")
    add_p(doc, "During teacher-forced training, given target tensor y = [<bos>, c_tgt, y_1, ..., y_L, <eos>], the decoder receives shifted inputs y_in = y_{1:L+2} and predicts shifted targets y_out = y_{2:L+3}.")

    add_heading_2(doc, "4.2 ByteLevel Multilingual Subword Tokenizer")
    add_p(doc, "The tokenization subsystem (ml_lab/tokenizer/language_registry.py and multilingual_tokenizer.py) converts raw Unicode strings across Latin, Devanagari, Tamil, and Telugu into compact integer sequences without pretrained tokenizers.")
    
    add_heading_3(doc, "4.2.1 Unicode NFC Normalization and ByteLevel Pre-Tokenization")
    add_p(doc, "Indic abugida scripts allow equivalent visual graphemes to be encoded either as single composed code points or decomposed base-plus-combining sequences. Prior to BPE segmentation, the pipeline applies canonical Unicode Normalization Form C (normalizers.NFC()):")
    
    add_equation_box(doc, "s̃ = NFC(strip(s))", "4.2")
    
    add_p(doc, "Followed by pre_tokenizers.ByteLevel(add_prefix_space=False) and decoders.ByteLevel(). Operating BPE over the 256-byte alphabet guarantees zero out-of-vocabulary (<unk>) failures for rare Indic conjuncts, numerals, or punctuation across any script.")

    add_heading_3(doc, "4.2.2 Vocabulary Scaling and Special Token Registry")
    add_p(doc, "Across project iterations, the shared multilingual vocabulary evolved through four empirical stages—2,000 (research prototype), 8,192 (27.97M Kaggle baseline), 16,384 (TranslateMe-V2 blueprint), and 24,576 (active production ml_lab/tokenizer/multilingual_tokenizer.json)—trained strictly on isolated training splits with SPECIAL_TOKENS:")
    
    add_equation_box(doc, "S = { <pad>:0, <unk>:1, <bos>:2, <eos>:3, <2en>:4, <2hi>:5, <2ta>:6, <2te>:7 }", "4.3")
    
    add_p(doc, "Both Seq2SeqTransformer and ModernSeq2SeqTransformer enforce three-way weight tying, sharing a single embedding matrix E in R^{|V| x d_model} across the encoder input, decoder input, and output linear projection head (W_lm_head = E). For V = 24,576 and d_model = 768, three-way tying saves 2 x 18,874,368 = 37,748,736 redundant parameters while aligning cross-lingual subword geometry between encoding and generation.")

    add_heading_3(doc, "4.2.3 Target Script Vocabulary Masking")
    add_p(doc, "To prevent cross-script contamination during early or ambiguous decoding steps (e.g., Devanagari characters leaking into Tamil outputs), get_script_mask (custom_multilingual_service.py and evaluate.py) constructs a cached boolean mask m_script in {0, 1}^{|V|} over all non-special subwords: tokens whose decoded UTF-8 characters fall inside Unicode blocks U+0900 - U+097F (Devanagari), U+0B80 - U+0BFF (Tamil), or U+0C00 - U+0C7F (Telugu) are masked to -infinity (-10^4 in FP16) whenever the target language uses a different script.")

    add_heading_2(doc, "4.3 Classical 27.97M Baseline Architecture")
    add_p(doc, "Our classical baseline (ml_lab/custom_transformer/transformer.py, attention.py, embeddings.py, sublayers.py, encoder.py, decoder.py, feed_forward.py) implements the standard Vaswani et al. Post-LN architecture from scratch. Token embeddings are scaled by sqrt(d_model) and summed with fixed sinusoidal positional encodings:")
    
    add_equation_box(doc, "PE(pos, 2i) = sin(pos / 10000^{2i/d_model}),   PE(pos, 2i+1) = cos(pos / 10000^{2i/d_model})", "4.4")
    
    add_p(doc, "Each encoder and decoder block wraps Multi-Head Attention and a two-matrix ReLU FFN (FFN(x) = max(0, x W_1 + b_1) W_2 + b_2) inside Post-LN residual connections:")
    
    add_equation_box(doc, "x_out = LayerNorm(x + Dropout(Sublayer(x))),   LayerNorm(z) = (z - μ) / sqrt(σ^2 + ε) ⊙ γ + β", "4.5")
    
    add_p(doc, "Instantiated with N_enc = N_dec = 6, d_model = 384, h = 6 heads (d_k = 64), d_ff = 1,536, and V = 8,192 in translateme_kaggle_trainer.py, this classical baseline totals 27,974,144 (27.97M) trainable parameters. While it reduced validation loss from 4.6013 (6.04M prototype) down to 2.2957 over 10 epochs on 183,314 pairs, its Post-LN gradient path, small 8k vocabulary, and unbounded attention logits motivated our transition to ModernSeq2SeqTransformer.")

    add_heading_2(doc, "4.4 Modern 100M+ Transformer Architecture")
    add_p(doc, "The modern architecture in ml_lab/custom_transformer/modern_transformer.py replaces every classical Vaswani sublayer with modern LLM primitives verified across rms_norm.py, rope.py, swiglu.py, modern_attention.py, and modern_layers.py. Figure 4.1 contrasts the two generations side by side.")
    
    add_figure(doc, "fig2_architecture_comparison.png", "Figure 4.1: Side-by-side comparison of the classical 27.97M Post-LN Vaswani baseline (transformer.py) and the modern 100M+ Pre-LN ModernSeq2SeqTransformer (modern_transformer.py).", width_inches=6.4)

    add_heading_3(doc, "4.4.1 Pre-LN Root Mean Square Normalization (RMSNorm)")
    add_p(doc, "Implemented in rms_norm.py, RMSNorm removes mean-centering and bias shifts from normalization, performing the root-mean-square reduction in FP32 for mixed-precision numerical stability before casting back to the activation dtype:")
    
    add_equation_box(doc, "RMSNorm(x) = (x / RMS(x)) ⊙ γ,   RMS(x) = sqrt((1/d) ∑_{j=1}^d x_j^2 + ε),   ε = 10^{-6}", "4.6")
    
    add_p(doc, "Placed in Pre-LN order before every self-attention, cross-attention, and feed-forward block—plus final encoder and decoder norms (encoder_final_norm, decoder_final_norm)—RMSNorm preserves an unattenuated residual gradient highway across deep 8-layer stacks.")

    add_heading_3(doc, "4.4.2 Rotary Position Embeddings (RoPE)")
    add_p(doc, "Implemented in rope.py, RotaryEmbedding replaces additive absolute positional vectors with multiplicative 2D orthogonal rotations applied directly to per-head queries and keys (q, k in R^{B x h x L x d_k}). For head dimension d_k = 64, base frequency theta = 10,000.0, and pair index i in {0, 1, ..., d_k/2 - 1}, angular frequencies are omega_i = theta^{-2i/d_k}. At sequence offset m (supporting cached decode offsets m = past_len), each adjacent coordinate pair (x_{2i}, x_{2i+1}) undergoes a 2D rotation:")
    
    add_equation_box(doc, "[x'_{2i}, x'_{2i+1}]^T = [[cos(m ω_i), -sin(m ω_i)], [sin(m ω_i), cos(m ω_i)]] · [x_{2i}, x_{2i+1}]^T", "4.7")
    
    add_p(doc, "Because rotation matrices satisfy R_m^T R_n = R_{n-m}, the dot product <R_m q, R_n k> = q^T R_{n-m} k depends strictly on relative token separation n - m, preserving vector norm (||R_m q||_2 = ||q||_2) and enabling dynamic buffer expansion if sequences exceed rope_max_seq_len=4096. Consistent with modern_layers.py, RoPE is applied to encoder and decoder self-attention (use_rope=True) and disabled on cross-attention (use_rope=False), where source and target indices inhabit distinct syntactic coordinate spaces.")

    add_heading_3(doc, "4.4.3 QK-Norm and PyTorch Fused SDPA with KV-Caching")
    add_p(doc, "In modern_attention.py, queries and keys are projected without bias (W_q, W_k, W_v, W_o in R^{d_model x d_model}), reshaped into h = 12 heads (d_k = 64), and normalized per head via RMSNorm (q_norm, k_norm) before RoPE and dot-product scoring:")
    
    add_equation_box(doc, "Q̃ = RoPE(RMSNorm_Q(X W_q)),   K̃ = RoPE(RMSNorm_K(X W_k))", "4.8")
    
    add_p(doc, "Normalizing Q and K bounds logit variance prior to softmax, preventing attention logit explosion in FP16 training. During training and uninspected inference (return_attn=False), ModernMultiHeadAttention dispatches directly to PyTorch's fused F.scaled_dot_product_attention (FlashAttention / Memory-Efficient kernel). When return_attn=True is requested by the Deep Learning Lab, the layer computes explicit FP32 attention probabilities to preserve exact head-level heatmaps.")
    add_p(doc, "For autoregressive generation, decode_step_cached caches both growing decoder self-attention (K_self, V_self) (concatenated after RoPE at exact step offset) and static encoder cross-attention (K_cross, V_cross), reducing per-token decoding complexity from O(L^2) recomputation to O(L).")

    add_heading_3(doc, "4.4.4 SwiGLU Gated Feed-Forward, LayerScale, and Logit Soft-Capping")
    add_p(doc, "Implemented in swiglu.py, SwiGLU replaces the classical two-matrix ReLU FFN with a three-matrix bias-free bilinear gated projection (d_model = 768, d_ff = 2,048):")
    
    add_equation_box(doc, "SwiGLU(x) = (SiLU(x W_{gate}) ⊙ (x W_{up})) W_{down},   SiLU(z) = z · σ(z) = z / (1 + e^{-z})", "4.9")
    
    add_p(doc, "In modern_layers.py, each residual branch is scaled by a learnable diagonal LayerScale vector gamma_r in R^{d_model} initialized to 0.1, and output projections (W_o, W_down) receive GPT-2/LLaMA-style depth-scaled initialization 1 / sqrt(2(N_enc + N_dec)). Finally, output logits pass through Gemma-2 soft-capping (soft_cap = 30.0):")
    
    add_equation_box(doc, "ẑ = 30.0 · tanh(z / 30.0) ∈ (-30.0, +30.0)", "4.10")

    add_heading_3(doc, "4.4.5 Asymmetric 8E/4D (113.29M) vs. Balanced 6E/6D (111.72M) Parameter Accounting")
    add_p(doc, "To verify exact parameter counts directly against modern_transformer.py, we account for every tensor in the production 113.29M Asymmetric (modern_asymmetric_100m) and balanced 111.72M TranslateMe-V2 (modern_100m) configurations:")
    add_bullet(doc, "V x d_model = 24,576 x 768 = 18,874,368 (for V = 16,384: 12,582,912).", bold_prefix="Shared 3-Way Embedding: ")
    add_bullet(doc, "Self-attention 4 x 768^2 = 2,359,296 + SwiGLU 3 x 768 x 2,048 = 4,718,592 + 2 pre-norms (2 x 768 = 1,536) + QK-Norm (2 x 64 = 128) + LayerScale γ1, γ2 (2 x 768 = 1,536) = 7,081,088 parameters. Across 8 encoder layers: 8 x 7,081,088 = 56,648,704 (+768 final norm).", bold_prefix="Per ModernEncoderLayer: ")
    add_bullet(doc, "Self-attention (2,359,296) + Cross-attention (2,359,296) + SwiGLU (4,718,592) + 3 pre-norms (2,304) + 4 QK-Norms (256) + 3 LayerScales (2,304) = 9,442,048 parameters. Across 4 decoder layers: 4 x 9,442,048 = 37,768,192 (+768 final norm).", bold_prefix="Per ModernDecoderLayer: ")
    add_bullet(doc, "Production 8E/4D (V = 24,576) = 113,292,800 (113.29M); Balanced 6E/6D (V = 16,384) = 111,723,264 (111.72M); Deep 8E/6D (V = 16,384) = 125,885,440 (125.89M). Figure 4.2 visualizes this allocation across all six variants implemented in the codebase.", bold_prefix="Exact Totals: ")
    
    add_figure(doc, "fig7_parameter_breakdown.png", "Figure 4.2: Exact trainable parameter allocation across embedding, encoder, and decoder stacks for all six TranslateMe configurations verified directly via PyTorch.", width_inches=6.2)

    add_heading_2(doc, "4.5 Deterministic Resumable Training Engine")
    add_p(doc, "The training subsystem (ml_lab/training/resumable_trainer.py and ml_lab/kaggle/train_from_github.py) guarantees zero lost compute on preemptible Dual Tesla T4 GPUs through five coordinated mechanisms:")
    add_bullet(doc, "Before every batch (or gradient-accumulation boundary in DDP), PauseMonitor / check_pause_flag() checks for pause.flag and OS signals (SIGINT, SIGTERM), as well as a wall-clock safety limit (max_run_minutes 680, i.e., 11h 20m prior to Kaggle's 12h kill). Under multi-GPU DDP, rank 0 broadcasts the pause flag via dist.broadcast so all ranks exit without NCCL deadlocks.", bold_prefix="1. Graceful Pause and Signal Traps: ")
    add_bullet(doc, "Checkpoints are written to checkpoint_latest.pt.tmp and promoted via POSIX atomic os.replace. Each full checkpoint persists epoch, epoch_batch_idx, global_step, best_val_loss, model_state_dict, optimizer_state_dict, scheduler_state_dict, scaler_state_dict, train_loss_history, val_loss_history, and complete rng_state (torch.get_rng_state(), CUDA RNG, Python random, NumPy). Best validation checkpoints simultaneously export a lightweight inference-only checkpoint_best.pt omitting optimizer moments.", bold_prefix="2. Atomic Checkpointing and Complete State Restoration: ")
    add_bullet(doc, "LengthBucketBatchSampler and DistributedBucketBatchSampler sort mega-batches of 4,096 samples by total sequence length using deterministic seed (seed + epoch) and pack micro-batches up to max_tokens=3600 per T4 GPU (max_batch_size=128), cutting padding waste from ~65% to <10% while allowing exact mid-epoch fast-forwarding to epoch_batch_idx.", bold_prefix="3. Deterministic Length-Bucketed Batching: ")
    add_bullet(doc, "Micro-batch losses normalize by actual non-padding target tokens N_valid = ∑ I(y_t != pad) and divide by actual_chunk_size = min(G, N_batches - chunk_start) so partial trailing accumulation windows remain unbiased. Training uses label-smoothed cross-entropy (ε_ls = 0.1) with optional Z-loss in BulletproofTrainer, while evaluate() computes exact un-smoothed token-weighted cross-entropy across all ranks via dist.all_reduce.", bold_prefix="4. Exact Gradient Accumulation and Token-Weighted Loss: ")
    add_bullet(doc, "configure_adamw_optimizer exempts all 1D parameters (RMSNorm weights, LayerScale γ, biases) from weight decay (0.01 applied only to 2D matrices), enables CUDA fused AdamW kernels, and steps CosineWarmupScheduler (linear warmup over 2,000 steps to η_peak = 5 x 10^{-4}, cosine decay to 0.05 η_peak).", bold_prefix="5. Smart AdamW Weight Decay and Cosine Warmup: ")

    add_heading_2(doc, "4.6 Autoregressive Beam Search Decoding and Cross-Attention Extraction")
    add_p(doc, "During inference (modern_transformer.py and custom_multilingual_service.py), generate, beam_search_decode, and greedy_decode combine KV-cached step generation with four decoding safeguards:")
    add_bullet(doc, "Active hypotheses are ranked by Wu et al. length-normalized log-probability Score(Y) = (∑ log P(y_i | y_{<i}, x)) / ((5 + |Y|) / 6)^{0.6}, with KV-cache tensors reordered via _select_past_kvs as beams branch and prune.", bold_prefix="Length-Normalized Beam Search (DEFAULT_BEAMS=2): ")
    add_bullet(doc, "_apply_decoding_constraints enforces repetition penalty γ = 1.15, 3-gram cycle blocking (no_repeat_ngram_size=3), and foreign-script masking (disallowed_mask).", bold_prefix="Anti-Repetition and Script Constraints: ")
    add_bullet(doc, "In batched greedy decoding, finished sequences are masked with pad_idx using torch.where(finished.unsqueeze(1), pad_idx, next_tokens) and cleanly truncated at the first <eos>, preventing post-<eos> token bleeding across variable-length batch items.", bold_prefix="Three-Way Batch EOS Clamping: ")
    add_bullet(doc, "When return_attention=True, greedy_decode performs a teacher-forced pass over the generated sequence with return_cross_attn=True and returns the last decoder layer's (B, h, T, S) cross-attention matrix, which custom_multilingual_service.py averages across all h = 12 heads for interactive heatmap rendering.", bold_prefix="Live Cross-Attention Extraction: ")

    # =======================================================================
    # CHAPTER 5: IMPLEMENTATION DETAILS
    # =======================================================================
    add_heading_1(doc, "Chapter 5: IMPLEMENTATION DETAILS", page_break=True)
    add_heading_2(doc, "5.1 Software Architecture and Repository Layout")
    add_p(doc, "TranslateMe is structured into four modular subsystems—Deep Learning Research Lab (ml_lab/), FastAPI Serving Layer (backend/), React 18 Frontend (frontend/), and Automated Verification (tests/)—alongside architectural and audit documentation (docs/). Figure 5.1 illustrates the complete end-to-end data, training, and serving pipeline.")
    
    add_figure(doc, "fig1_system_pipeline.png", "Figure 5.1: End-to-end TranslateMe architecture spanning parallel corpus curation, ByteLevel BPE tokenization, 113.29M asymmetric Transformer training, deterministic DDP checkpointing, and FastAPI + React/Vite serving.", width_inches=6.4)
    
    add_bullet(doc, "Pure-PyTorch sequence-to-sequence models. Contains the modern primitives (rms_norm.py, rope.py, swiglu.py, modern_attention.py, modern_layers.py, modern_transformer.py) and classical Vaswani baseline modules (attention.py, embeddings.py, sublayers.py, encoder.py, decoder.py, feed_forward.py, transformer.py).", bold_prefix="ml_lab/custom_transformer/: ")
    add_bullet(doc, "language_registry.py defines LanguageMeta and SPECIAL_TOKENS for en, hi, ta, and te; multilingual_tokenizer.py wraps Hugging Face Rust tokenizers.models.BPE with NFC normalization and ByteLevel encoding/decoding, persisting multilingual_tokenizer.json (V = 24,576).", bold_prefix="ml_lab/tokenizer/: ")
    add_bullet(doc, "data_pipeline.py implements Unicode NFC cleaning, length-ratio filtering, and deduplication; curated_corpus.py defines the 40-record 4-way benchmark (32 train, 4 val, 4 held-out test); build_100m_dataset.py streams AI4Bharat Samanantar Parquet shards and OPUS Tatoeba archives with English-pivot clustering and strict cluster-level 94/3/3 splits for all 12 directions.", bold_prefix="ml_lab/datasets/: ")
    add_bullet(doc, "resumable_trainer.py provides BulletproofTrainer, CosineWarmupScheduler, and LengthBucketBatchSampler; train_from_github.py and translateme_100m_kaggle_trainer.py implement multi-GPU DDP and DataParallel Kaggle training pipelines, while translateme_kaggle_trainer.py houses the 27.97M classical Kaggle trainer.", bold_prefix="ml_lab/training/ & ml_lab/kaggle/: ")
    add_bullet(doc, "metrics.py computes SacreBLEU, chrF++, latency, and character throughput; leakage_audit.py verifies 0.00% exact, fuzzy, cross-direction, and tokenizer overlap; evaluate.py runs the 12-direction held-out benchmark and writes JSON, CSV, Markdown, JSONL, and PNG reports under ml_lab/evaluation/results/.", bold_prefix="ml_lab/evaluation/: ")
    add_bullet(doc, "FastAPI lifecycle (main.py), REST endpoints (api/routes.py), inference service (custom_multilingual_service.py), PyMuPDF parser (document_service.py), script detector (language_detector.py), SQLite ORM (models/history.py), and React 18 + TypeScript pages (TranslatorPage.tsx, DeepLearningLabPage.tsx, ModelInfoPage.tsx, DocumentTranslatorPage.tsx, HistoryPage.tsx, AnalyticsPage.tsx, VoiceTranslatorPage.tsx).", bold_prefix="backend/app/ & frontend/src/: ")

    add_heading_2(doc, "5.2 Step-by-Step Training and Inference Algorithms")
    add_p(doc, "Algorithms 1 and 2 formalize the two core computational routines verified from ml_lab/kaggle/train_from_github.py, ml_lab/training/resumable_trainer.py, and ml_lab/custom_transformer/modern_transformer.py.")
    
    algo1_steps = [
        "Initialize DistributedBucketBatchSampler (max_tokens = 3600, seed = 42), configure_adamw_optimizer (2D weight decay 0.01, 1D norm/gamma/bias exempt), CosineWarmupScheduler, and AMP GradScaler.",
        "if checkpoint_latest.pt exists then restore θ, optimizer moments, scheduler step, scaler, RNG states, epoch, epoch_batch_idx, and global_step.",
        "for epoch = start_epoch to E - 1 do: train_sampler.set_epoch(epoch); determine skip_until <- epoch_batch_idx.",
        "for each (batch_idx, B) in train_loader do: if batch_idx < skip_until then continue.",
        "if batch_idx mod G == 0 then Rank 0 checks pause.flag, SIGINT/SIGTERM, and elapsed >= T_max; broadcasts flag via dist.broadcast.",
        "if pause requested then Rank 0 atomically saves checkpoint_latest.pt.tmp -> checkpoint_latest.pt; return.",
        "Compute N_valid <- ∑ I(y_out != pad_idx) and chunk <- min(G, N_batches - ⌊batch_idx/G⌋*G).",
        "Enable model_engine.no_sync() unless at step boundary ((batch_idx + 1) mod G == 0 or last batch).",
        "Under autocast(FP16/BF16), evaluate z = M_θ(x, y_in) (with soft-cap 30.0) and sum CE loss L_sum strictly over non-padding tokens.",
        "Backpropagate scaled loss L_step = (L_sum / max(N_valid, 1)) / chunk.",
        "if at step boundary then: unscale gradients, clip ||∇_θ L||_2 <= 1.0, step AdamW and scheduler, increment global_step.",
        "if global_step mod eval_every == 0 then run evaluate_distributed (reduced via dist.all_reduce); update checkpoint_best.pt if improved."
    ]
    add_algorithm_box(doc, 1, "Deterministic Resumable DDP Training Loop (train_from_github.py)",
                      "Pre-tokenized caches (D_train, D_val), tokenizer (V = 24,576), model M_θ, epochs E = 5, gradient accumulation G = 2, max run minutes T_max = 680.",
                      algo1_steps)

    algo2_steps = [
        "Encode source once: M <- Encoder(x, m_src).",
        "Prefill decoder cache via decode_step_cached([<bos>, c_tgt], M, past_kvs = None).",
        "Apply repetition penalty (γ = 1.15), 3-gram block, and m_script to last-step logits; select top-2k initial beams and expand past_kvs.",
        "for t = 1 to L_max - 1 do: run single-token decode_step_cached for all active beams using cached self-attention and static cross-attention K/V tensors.",
        "Apply _apply_decoding_constraints to logits; compute logsoftmax and top-2k extensions per beam.",
        "Move extensions ending in <eos> to completed; retain remaining in candidates.",
        "Rank hypotheses by Score(Y) = raw_log_prob(Y) / ((5 + |Y|) / 6)^α.",
        "if |completed| >= k and worst_top_completed >= best_active then break.",
        "Select top-k active beams and reorder KV cache via _select_past_kvs.",
        "return highest-scoring hypothesis from completed (or active pool if empty)."
    ]
    add_algorithm_box(doc, 2, "KV-Cached Batched Beam Search with Script Masking (modern_transformer.py)",
                      "Source token tensor x in N^{1 x S}, beam width k = 2, max length L_max = 96, prefix [<bos>, c_tgt], repetition penalty γ = 1.15, n-gram size n = 3, length penalty α = 0.6, foreign script mask m_script.",
                      algo2_steps)

    add_heading_2(doc, "5.3 Architectural and Hyperparameter Specifications")
    add_p(doc, "Table 5.1 consolidates the verified architectural, tokenization, optimization, and inference hyperparameters across all three major model checkpoints documented in the repository.")
    
    t5_1_headers = ["Category", "Parameter", "27.97M Baseline", "111.72M V2", "113.29M Production"]
    t5_1_rows = [
        ["Architecture", "Module Class", "Seq2SeqTransformer", "ModernSeq2Seq", "ModernSeq2Seq"],
        ["Architecture", "Enc / Dec Layers", "6 Enc / 6 Dec", "6 Enc / 6 Dec", "8 Enc / 4 Dec"],
        ["Architecture", "Hidden (d_model)", "384", "768", "768"],
        ["Architecture", "Heads (h, d_k)", "6 (d_k = 64)", "12 (d_k = 64)", "12 (d_k = 64)"],
        ["Architecture", "FFN (d_ff)", "1,536 (ReLU)", "2,048 (SwiGLU)", "2,048 (SwiGLU)"],
        ["Architecture", "Norm / Position", "Post-LN / Sinusoidal", "Pre-LN RMSNorm / RoPE", "Pre-LN RMSNorm / RoPE"],
        ["Architecture", "Stability / Tying", "Xavier / 3-way tied", "QK-Norm, LS=0.1, Cap=30", "QK-Norm, LS=0.1, Cap=30"],
        ["Tokenizer", "Type / Norm", "ByteLevel BPE + NFC", "ByteLevel BPE + NFC", "ByteLevel BPE + NFC"],
        ["Tokenizer", "Vocab Size (|V|)", "8,192", "16,384", "24,576"],
        ["Tokenizer", "Trainable Params", "27,974,144", "111,723,264", "113,292,800"],
        ["Training", "Optimizer", "AdamW (β = 0.9, 0.98)", "Fused AdamW (1D exempt)", "Fused AdamW (1D exempt)"],
        ["Training", "Peak LR / Warmup", "5 x 10^{-4} / <= 2,000", "5 x 10^{-4} / 2,000", "5 x 10^{-4} / 2,000"],
        ["Training", "LR Schedule", "Linear + Cosine", "CosineWarmup (x0.05)", "CosineWarmup (x0.05)"],
        ["Training", "Loss / Smooth", "NLLLoss (ε = 0.0)", "Token-CE (ε = 0.1)", "Token-CE (ε = 0.1)"],
        ["Training", "Precision / Batch", "AMP FP16 / bs=128", "AMP FP16/BF16 / Bucket", "2x T4 DDP / 3,600 tok"],
        ["Training", "Progress / Best Val", "10 epochs / 2.2957", "Blueprint Spec", "5 ep (137.5k) / 1.0593"],
        ["Inference", "Decoding Defaults", "Beam k = 2, α = 0.6", "Beam k = 2, α = 0.6", "Beam k = 2, α = 0.6"],
        ["Inference", "Safeguards", "Script mask, 2-gram", "Script mask, 3-gram", "Script mask, 3-gram, rep=1.15"]
    ]
    add_table_custom(doc, "Table 5.1: Verified architectural, physical, and training specifications extracted from source modules.",
                     t5_1_headers, t5_1_rows, [1.1, 1.3, 1.4, 1.35, 1.35])

    add_heading_2(doc, "5.4 Full-Stack Web Application and Containerization")
    add_heading_3(doc, "5.4.1 FastAPI Backend and Persistence Layer")
    add_p(doc, "The serving entrypoint (backend/app/main.py) initializes SQLite tables via SQLAlchemy (translateme.db), loads the active checkpoint through CustomMultilingualEngine.load_model() (which auto-detects modern vs. classical checkpoints via use_rope or key inspection), mounts the compiled React SPA from frontend/dist/, and registers REST endpoints in backend/app/api/routes.py:")
    add_bullet(doc, "Reports hardware accelerator (cuda, mps, or cpu) and validates supported language control tokens against the loaded tokenizer.", bold_prefix="GET /api/health & /languages: ")
    add_bullet(doc, "Identifies script via Unicode regex frequency analysis (language_detector.py) across Devanagari, Tamil, Telugu, and Latin.", bold_prefix="POST /api/detect-language: ")
    add_bullet(doc, "Executes beam search (DEFAULT_BEAMS=2) or greedy decoding, logs source/target text, latency, and model identifier into the translation_history table, and returns optional alternative beams.", bold_prefix="POST /api/translate: ")
    add_bullet(doc, "Extracts head-averaged decoder cross-attention matrices alongside downsampled training/validation loss curves (_downsample_loss_curve) and held-out benchmark JSON metrics.", bold_prefix="POST /api/lab/attention & GET /api/lab/info: ")
    add_bullet(doc, "Exposes live parameter count, layer configuration, weight dtype, checkpoint size (432.3 MB FP32), and optimization metadata.", bold_prefix="GET /api/model/info: ")
    add_bullet(doc, "Enforces a 10 MB upload limit, extracts ordered text blocks from .pdf (via PyMuPDF sorted by vertical y0 coordinates) or .txt files, and translates up to 50 paragraphs sequentially.", bold_prefix="POST /api/document/translate: ")
    add_bullet(doc, "Serves paginated translation logs and SQL-aggregated language-pair usage statistics.", bold_prefix="GET/DELETE /api/history & /analytics: ")

    add_heading_3(doc, "5.4.2 React 18 Frontend and Container Deployment")
    add_p(doc, "The frontend (frontend/src/) is built with React 18.3.1, TypeScript 5.6.2, Tailwind CSS 3.4.15, Lucide icons, and Recharts 2.13.3 compiled by Vite 5.4.11:")
    add_bullet(doc, "Dual-pane studio with auto-detection, language swap, Web Speech API text-to-speech, preset multilingual examples, and latency badges.", bold_prefix="TranslatorPage.tsx: ")
    add_bullet(doc, "Four-tab research dashboard displaying live architecture equations, interactive cross-attention heatmaps, Recharts training/validation loss curves, and 12-direction held-out benchmark bars and sample predictions.", bold_prefix="DeepLearningLabPage.tsx: ")
    add_bullet(doc, "Live model specification cards querying /api/model/info.", bold_prefix="ModelInfoPage.tsx: ")
    add_p(doc, "For reproducible deployment, Dockerfile builds on python:3.12-slim, installs dependencies from backend/requirements.txt, exposes port 8000, and launches backend/app/main.py, while docker-compose.yml persists ./translateme.db and mounts ./ml_lab/checkpoints (tracked via Git LFS in .gitattributes).")

    # =======================================================================
    # CHAPTER 6: HARDWARE AND SOFTWARE TOOLS USED
    # =======================================================================
    add_heading_1(doc, "Chapter 6: HARDWARE AND SOFTWARE TOOLS USED", page_break=True)
    add_heading_2(doc, "6.1 Training and Inference Compute Environments")
    add_p(doc, "Because TranslateMe decouples large-scale cloud training from local interactive serving and verification, the project utilizes three distinct compute tiers verified in backend/app/core/device.py and ml_lab/kaggle/:")
    add_bullet(doc, "Both the 27.97M classical baseline (translateme_kaggle_trainer.py) and the 113.29M asymmetric production model (train_from_github.py) were trained on Kaggle Dual Tesla T4 accelerators (2 x 16 GB GDDR6 VRAM, Turing SM 7.5). Under get_preferred_amp_dtype, Turing GPUs select torch.float16 paired with GradScaler, TF32 matrix allowances where supported, NCCL Distributed Data Parallel (world_size=2), and an automatic VRAM-fitting token budget of 3,600 tokens per GPU.", bold_prefix="1. Cloud Training Cluster (Kaggle Dual NVIDIA Tesla T4 GPUs): ")
    add_bullet(doc, "Held-out 12-direction scientific evaluation (ml_lab/evaluation/evaluate.py) and local prototype training (6.04M model) executed on macOS Apple Silicon GPUs via PyTorch Metal Performance Shaders (torch.backends.mps).", bold_prefix="2. Apple Silicon Local Research Accelerator (mps): ")
    add_bullet(doc, "Unit tests (tests/), tokenizer training verification, and containerized Docker deployments automatically fall back to vectorized multi-threaded CPU execution when CUDA and MPS accelerators are absent.", bold_prefix="3. Portable x86_64 / ARM64 CPU Fallback: ")

    add_heading_2(doc, "6.2 Software Ecosystem and Core Libraries")
    add_p(doc, "Table 6.1 summarizes the exact software versions and library responsibilities verified from backend/requirements.txt, frontend/package.json, Dockerfile, and docs/TRAINING_EXPERIMENTS.md.")
    
    t6_1_headers = ["Layer", "Tool / Package", "Version", "Role in TranslateMe"]
    t6_1_rows = [
        ["Runtime", "Python", "3.12", "Core ML, training, evaluation, and backend runtime (python:3.12-slim in Docker)."],
        ["Deep Learning", "torch (PyTorch)", ">= 2.2.0 (2.6.0)", "Pure-PyTorch Transformer modules, SDPA, AMP, GradScaler, and DDP."],
        ["Tokenization", "tokenizers", ">= 0.19.0 (0.21.0)", "Rust-backed ByteLevel BPE trainer and batch encoder (NFC normalizer)."],
        ["Data I/O", "pyarrow, pyyaml", ">= 6.0", "Streaming AI4Bharat Samanantar Parquet shards and YAML configs."],
        ["Evaluation", "sacrebleu, matplotlib", ">= 2.4.0 (2.6.0), >= 3.8", "Standardized SacreBLEU, chrF++ (w = 2), and evaluation plots."],
        ["Backend API", "fastapi, uvicorn, pydantic", ">= 0.110, >= 0.28, >= 2.6", "Async REST API, schema validation, OpenAPI docs, static SPA hosting."],
        ["Database", "sqlalchemy + SQLite", ">= 2.0.0", "Persistent translation_history ORM and analytics aggregation."],
        ["Documents", "PyMuPDF (pymupdf)", ">= 1.23.0", "Reading-order PDF block extraction and TXT paragraph chunking."],
        ["Frontend", "React, TypeScript, Vite", "18.3.1, 5.6.2, 5.4.11", "Interactive translator UI, Recharts loss plots, attention heatmaps."],
        ["Styling", "Tailwind CSS, Lucide", "3.4.15, 1.16.0", "Responsive dark/light theme components and UI iconography."],
        ["Testing", "pytest, httpx", ">= 8.0.0, >= 0.27.0", "50 automated unit, purity, leakage, overfitting, and API tests."],
        ["DevOps", "Docker, Git LFS", "Compose v3.8", "Containerized deployment and 432.3 MB checkpoint versioning."]
    ]
    add_table_custom(doc, "Table 6.1: Software ecosystem, library versions, and module responsibilities.",
                     t6_1_headers, t6_1_rows, [1.1, 1.4, 1.3, 2.7])

    add_heading_2(doc, "6.3 Verification and Reproducibility Framework")
    add_p(doc, "Scientific reproducibility across all experiments is enforced through three safeguards:")
    add_bullet(doc, "All dataset partitioning (seed=42), sampler shuffling (seed + epoch), and training initialization fix Python, NumPy, and PyTorch RNGs, with exact RNG state snapshots stored inside resumable checkpoints.", bold_prefix="1. Deterministic Seeding: ")
    add_bullet(doc, "ml_lab/evaluation/leakage_audit.py normalizes all text via canonical_fingerprint and asserts zero intersection across train, validation, and held-out test partitions—including cross-direction reversal checks and tokenizer training corpus checks.", bold_prefix="2. Zero-Leakage Cryptographic Auditing: ")
    add_bullet(doc, "tests/test_repository_purity.py statically scans all Python files in backend/app/ and ml_lab/ to verify zero occurrences of prohibited pretrained identifiers (from_pretrained, AutoModelForSeq2SeqLM, AutoTokenizer, facebook/nllb, mbart, indictrans, googletrans), guaranteeing 100% authentic from-scratch ownership.", bold_prefix="3. Repository Purity Enforcement: ")

    # =======================================================================
    # CHAPTER 7: RESULTS AND DISCUSSION
    # =======================================================================
    add_heading_1(doc, "Chapter 7: RESULTS AND DISCUSSION", page_break=True)
    add_heading_2(doc, "7.1 Experimental Protocol and Dataset Partitioning")
    add_p(doc, "Evaluating a multilingual NMT model honestly requires strict isolation between parameter optimization splits and benchmark evaluation splits. Across TranslateMe's development lifecycle, three dataset tiers were constructed:")
    add_bullet(doc, "Consists of 40 aligned 4-way tuples (s_en, s_hi, s_ta, s_te) partitioned at the record level prior to directional expansion: 32 training records (80%), 4 validation records (10%), and 4 strictly held-out test records (10% -> 48 directional evaluations across all 12 directions). Running leakage_audit.py verifies 0.00% exact sentence overlap, 0.00% fuzzy normalized overlap, 0.00% cross-direction leakage, and 0.00% tokenizer leakage.", bold_prefix="1. Curated 4-Way Parallel Benchmark (ml_lab/datasets/curated_corpus.py): ")
    add_bullet(doc, "Trained on 183,314 parallel pairs across 10 epochs on Kaggle Dual Tesla T4 GPUs (96% train / 4% validation split in translateme_kaggle_trainer.py).", bold_prefix="2. 27.97M Baseline Corpus: ")
    add_bullet(doc, "Ingests AI4Bharat Samanantar Parquet shards and OPUS Tatoeba conversational pairs, enforces Unicode NFC normalization, length bounds (2–100 words, 4–300 chars, word ratio in [0.33, 3.0]), and >= 40% target Unicode script purity (has_dominant_script). Multi-way English-pivot clustering mines direct Indic<->Indic pairs (hi<->ta, hi<->te, ta<->te) and partitions clusters into 94% Train, 3% Validation, and 3% Test before expanding all 12 directions.", bold_prefix="3. 113.29M 12-Direction Production Corpus (build_100m_dataset.py): ")

    add_heading_2(doc, "7.2 Model Scaling and Convergence Analysis")
    add_p(doc, "Figure 7.1 plots the complete empirical training trajectory extracted from ml_lab/evaluation/results/custom_multilingual_training_history.json for the active 113.29M asymmetric ModernSeq2SeqTransformer alongside the validation loss progression across all three model generations.")
    
    add_figure(doc, "fig3_training_loss_curves.png", "Figure 7.1: Empirical convergence of the 113.29M asymmetric model across 137,500 optimizer steps (5 epochs, 5,499 training points and 59 validation evaluations) alongside best validation loss across model generations.", width_inches=6.4)
    
    add_p(doc, "Across 137,500 optimizer steps (5 epochs), the 113.29M model exhibits monotonic, spike-free convergence:")
    add_bullet(doc, "Starts at 9.8735 nats/token (matching theoretical random entropy ln(24,576) ~ 10.11), drops rapidly below 4.0 within the first 60 logged intervals, reaches a minimum logged window loss of 2.3110, and finishes at 2.3595.", bold_prefix="Training Loss Progression: ")
    add_bullet(doc, "Evaluated via exact un-smoothed token-weighted cross-entropy across 59 mid-epoch and end-of-epoch checkpoints, validation loss drops smoothly from 2.2884 down to 1.0593 (perplexity ~ 2.88) with zero divergence or loss spikes—confirming the stabilizing synergy of Pre-LN RMSNorm, QK-Norm, and Gemma-2 logit soft-capping (±30.0).", bold_prefix="Validation Loss Progression: ")
    add_bullet(doc, "Note that the training loss (2.3595) sits above the validation loss (1.0593) by ~1.30 nats because train_from_github.py optimizes cross-entropy with label smoothing ε_ls = 0.1, which imposes an irreducible target-distribution entropy floor of H(q') ~ 1.29 nats over V = 24,576 classes, whereas evaluate_distributed disables label smoothing to measure true token perplexity.", bold_prefix="Mathematical Explanation of Train vs. Validation Loss Offset: ")
    add_bullet(doc, "Best validation loss improved by 50.1% from the 6.04M prototype (4.6013) to the 27.97M classical baseline (2.2957), and by an additional 53.9% from the 27.97M baseline to the 113.29M modern asymmetric model (1.0593).", bold_prefix="Generational Scaling Gain: ")

    add_heading_2(doc, "7.3 Multilingual Translation Quality and Subword Fertility Analysis")
    add_heading_3(doc, "7.3.1 Quantitative 12-Direction Held-Out Benchmark")
    add_p(doc, "Table 7.1 and Figure 7.2 report the complete unvarnished held-out evaluation results generated by ml_lab/evaluation/evaluate.py on Apple Silicon mps using Beam Search (k = 2, length penalty α = 0.6, repetition penalty 1.15, 3-gram blocking, and target script masking) across all 12 directions (48 evaluations, 0% training overlap).")
    
    t7_1_headers = ["Direction", "SacreBLEU ↑", "chrF++ ↑", "Latency (s) ↓", "Thruput (c/s) ↑", "Empty", "Rep."]
    t7_1_rows = [
        ["en -> hi", "11.17", "47.08", "1.399", "47.9", "0.0%", "0.0%"],
        ["en -> ta", "4.91", "39.74", "1.994", "33.6", "0.0%", "0.0%"],
        ["en -> te", "4.71", "40.31", "1.926", "34.8", "0.0%", "0.0%"],
        ["hi -> en", "34.22", "65.19", "0.261", "264.2", "0.0%", "0.0%"],
        ["hi -> ta", "8.20", "45.02", "1.946", "35.5", "0.0%", "0.0%"],
        ["hi -> te", "4.60", "36.33", "1.862", "37.1", "0.0%", "0.0%"],
        ["ta -> en", "18.47", "58.29", "0.269", "286.4", "0.0%", "0.0%"],
        ["ta -> hi", "4.45", "30.71", "1.601", "48.1", "0.0%", "0.0%"],
        ["ta -> te", "3.61", "31.31", "1.634", "47.1", "0.0%", "0.0%"],
        ["te -> en", "14.49", "49.61", "0.290", "259.9", "0.0%", "0.0%"],
        ["te -> hi", "9.79", "40.07", "1.641", "46.0", "0.0%", "0.0%"],
        ["te -> ta", "4.49", "40.86", "1.939", "38.9", "0.0%", "0.0%"],
        ["Mean (12 Dirs)", "10.26", "43.71", "1.397", "98.3", "0.0%", "0.0%"]
    ]
    aligns_7_1 = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER]
    add_table_custom(doc, "Table 7.1: Held-out 12-direction evaluation metrics for the active 113.29M Asymmetric ModernSeq2SeqTransformer (Beam Search k = 2, mps).",
                     t7_1_headers, t7_1_rows, [1.1, 0.9, 0.9, 1.0, 1.1, 0.7, 0.7], aligns_7_1)
    
    add_figure(doc, "fig4_bleu_chrf_12dir.png", "Figure 7.2: SacreBLEU and chrF++ scores across all 12 translation directions on the zero-overlap held-out test set.", width_inches=6.2)
    
    add_p(doc, "Three critical empirical patterns emerge from Table 7.1:")
    add_bullet(doc, "Translating into English yields 34.22 SacreBLEU / 65.19 chrF++ on hi->en, 18.47 / 58.29 on ta->en, and 14.49 / 49.61 on te->en, benefiting from lower English subword fertility and rich English target fluency.", bold_prefix="1. Strong Indic-to-English Generalization: ")
    add_bullet(doc, "On en->ta and en->te, exact word-level SacreBLEU reads 4.91 and 4.71 whereas character/stem-sensitive chrF++ reaches 39.74 and 40.31. This confirms Popovic's observation that single-reference BLEU severely penalizes valid synonymous case suffixes in Tamil and Telugu, while chrF++ captures genuine semantic and morphological alignment.", bold_prefix="2. SacreBLEU vs. chrF++ Gap on Agglutinative Targets: ")
    add_bullet(doc, "Direct non-English directions achieve competitive chrF++ (hi->ta: 45.02, te->ta: 40.86, te->hi: 40.07) in a single forward pass, with 0.0% empty outputs and 0.0% consecutive repetitions across all 48 tests.", bold_prefix="3. Direct Indic<->Indic Translation Without English Pivoting: ")

    add_heading_3(doc, "7.3.2 Subword Fertility and Qualitative Translation Analysis")
    add_p(doc, "Figure 7.3(a) quantifies exact ByteLevel BPE fertility (V = 24,576) measured across the 40-record parallel corpus, while Figure 7.3(b) illustrates cross-attention SVO->SOV alignment for the held-out test sentence 'Natural language processing analyzes syntax and semantics of text.'")
    
    add_figure(doc, "fig5_fertility_and_alignment.png", "Figure 7.3: (a) Empirical ByteLevel BPE subword fertility measured directly from multilingual_tokenizer.json (V = 24,576); (b) Illustrative cross-attention SVO-to-SOV reordering alignment over held-out test tokens.", width_inches=6.4)
    
    add_p(doc, "Examining representative held-out predictions from custom_multilingual_evaluation_report.json reveals both strengths and failure modes:")
    add_bullet(doc, "For te->en, the Telugu sentence meaning 'Deep learning has revolutionized image recognition and speech processing' is decoded accurately as 'Deep Learning Image Recognition and Speech Processing have brought revolutionary changes.' Similarly, hi->en renders 'Deep Learning has revolutionized image identity and speech processing,' and en->hi preserves domain terminology.", bold_prefix="Fluent Semantic Transfer (te->en, hi->en, en->hi): ")
    add_bullet(doc, "On low-frequency abstract nouns such as 'Curiosity', the model occasionally substitutes semantically adjacent high-frequency lemmas (e.g., 'Wisdom' in hi->en, 'Interest' in ta->en, or 'Knowledge' in te->en, and occasionally conflates krodh/kopam in en->te/en->ta). On en->ta for 'Practice and discipline are necessary to master any skill', the 96-token budget combined with 3-gram blocking occasionally yields a truncated clause ending before the final finite verb—directly pointing to vocabulary allocation skew in shared ByteLevel BPE where Tamil requires 7.48 subwords per word.", bold_prefix="Morphological and Lexical Drift Error Analysis: ")

    add_heading_2(doc, "7.4 Ablation and Architectural Efficiency Analysis")
    add_p(doc, "Figure 7.4 examines the empirical relationship between target subword fertility, per-direction latency, and beam-search decoding width.")
    
    add_figure(doc, "fig6_latency_and_scaling.png", "Figure 7.4: (a) Per-direction inference latency vs. chrF++ on Apple MPS (113.29M, k = 2); (b) Latency vs. quality trade-off across Greedy (k = 1) and Beam Search (k = 2, 4) ablations from docs/EXPERIMENTS.md.", width_inches=6.4)
    
    add_bullet(doc, "Decoding into English (hi/ta/te->en) takes only 0.261s–0.290s per sentence (259.9–286.4 chars/s), whereas decoding into Indic scripts takes 1.399s–1.994s. Because each decoder pass runs only 4 layers (vs. 6 in TranslateMe-V2), per-step autoregressive cost drops by 33%, while the 8-layer encoder absorbs source complexity in a single parallel forward pass.", bold_prefix="Asymmetric 8E/4D Latency Advantage: ")
    add_bullet(doc, "In the decoding ablation logged in docs/EXPERIMENTS.md, increasing beam width from Greedy (k = 1: 0.42s, 4.85 chrF++) to k = 2 (0.85s, 5.32 chrF++) and k = 4 (1.45s, 5.82 chrF++) monotonically improves quality at roughly linear latency cost. Consequently, DEFAULT_BEAMS=2 provides the optimal interactive Pareto balance for production FastAPI serving.", bold_prefix="Beam Width Trade-Off: ")
    add_bullet(doc, "Three-way weight tying saves 37.75M parameters in the 113.29M production configuration (2 x 18.87M) and 1.02M in the 6.04M prototype, accelerating convergence by unifying encoder and decoder subword spaces.", bold_prefix="Embedding Sharing Ablation: ")

    add_heading_2(doc, "7.5 Software Verification and Test Suite Audit")
    add_p(doc, "The entire repository is verified by a comprehensive automated pytest suite comprising 50 tests across 9 test modules, summarized in Table 7.2.")
    
    t7_2_headers = ["Test Module", "Count", "Verified Behaviors & Invariants"]
    t7_2_rows = [
        ["test_modern_transformer.py", "14", "RMSNorm invariance & grad; RoPE norm preservation; SwiGLU tensor shapes; QK-Norm + SDPA; 111.72M & 113.29M parameter bounds; pause.flag & deterministic resume; ETA/JSON progress; Gemma-2 soft-cap (±30) & 3-gram blocking; KV-cache vs. uncached parity; polymorphic decode contracts; Kaggle state_dict strict=True parity; 12-dir script purity; DDP train_from_github pause/resume & token-budget batching."],
        ["test_api.py", "11", "/api/health, /api/languages (4 codes), /api/detect-language, /api/translate (auto-detect, beam=2, Tamil/Telugu/Indic<->Indic), 400 validation errors, /api/lab/attention matrix shape, /api/lab/info, /api/model/info, /api/document/translate, /api/history & /api/analytics with isolated temp SQLite."],
        ["test_custom_transformer.py", "9", "Scaled embeddings + sinusoidal PE; SDPA softmax row-sums; MHA shapes; causal mask lower-triangularity; Seq2Seq forward; zero future token leakage; beam search; 3-way tied weights; cross-attention shape extraction."],
        ["test_overfitting.py", "4", "Tiny corpus memorization (< 0.05 loss, 100% exact greedy & beam match); finished-sequence EOS clamping; 3-way simultaneous batch EOS edge cases (step-1 EOS, mid-step EOS, max-len termination)."],
        ["test_data_pipeline.py", "4", "Unicode NFC normalization & zero-width strip; length/ratio filtering & deduplication; 80/10/10 zero-overlap split; 4-way curated corpus pairs."],
        ["test_document_translation.py", "3", "TXT paragraph extraction & translation; in-memory PyMuPDF PDF extraction & translation; empty file HTTP 400 rejection."],
        ["test_multilingual_tokenizer.py", "2", "Language registry & <2xx> tags; BPE training, special IDs (0/1/2/3), lossless 4-script encode/decode roundtrips, save/load."],
        ["test_repository_purity.py", "2", "Static regex audit confirming zero prohibited pretrained imports (from_pretrained, NLLB, mBART, etc.) and engine type verification."],
        ["test_leakage.py", "1", "run_comprehensive_leakage_audit(): 0.00% exact, fuzzy, cross-direction, and tokenizer test leakage."],
        ["Total Automated Tests", "50", "All 50 unit, architecture, purity, leakage, and API tests verified."]
    ]
    aligns_7_2 = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT]
    add_table_custom(doc, "Table 7.2: Complete audit of all 50 automated unit, architectural, purity, and API tests in tests/.",
                     t7_2_headers, t7_2_rows, [1.8, 0.6, 4.1], aligns_7_2)

    # =======================================================================
    # CHAPTER 8: CONCLUSION AND FUTURE SCOPE
    # =======================================================================
    add_heading_1(doc, "Chapter 8: CONCLUSION AND FUTURE SCOPE", page_break=True)
    add_heading_2(doc, "8.1 Summary of Project Outcomes")
    add_p(doc, "This project designed, implemented, trained, evaluated, and deployed TranslateMe, a completely from-scratch Multilingual Neural Machine Translation system spanning all 12 ordered directions across English, Hindi, Tamil, and Telugu without relying on any pretrained foundation checkpoints. Starting from a classical 6.04M prototype (validation loss 4.6013) and a 27.97M Post-LN Vaswani baseline (validation loss 2.2957), we engineered a modern 100M+-scale architecture (ModernSeq2SeqTransformer) combining Pre-LN RMSNorm, 2D complex-plane RoPE, SwiGLU gated feed-forward networks, per-head QK-Norm, residual LayerScale, Gemma-2 logit soft-capping, PyTorch fused SDPA, O(L) KV-caching, and 3-way tied embeddings.")
    add_p(doc, "On preemptible Kaggle Dual Tesla T4 GPUs, our deterministic resumable DDP trainer (train_from_github.py and resumable_trainer.py) trained the 113.29M Asymmetric (8-Encoder / 4-Decoder, V = 24,576 ByteLevel BPE) production model across 137,500 optimizer steps (5 epochs), lowering un-smoothed validation cross-entropy loss to 1.0593 with smooth, spike-free convergence. On independent zero-overlap held-out records using Beam Search (k = 2), the model achieved a mean chrF++ of 43.71 (peaking at 65.19 on hi->en) and mean SacreBLEU of 10.26 (peaking at 34.22 on hi->en), with 0.0% empty generations and 0.0% repetition loops. Finally, the system was packaged into a containerized FastAPI + SQLite + PyMuPDF + React 18 full-stack web application backed by 50 automated unit, purity, leakage, and API tests.")

    add_heading_2(doc, "8.2 Practical Engineering Applications")
    add_p(doc, "Beyond demonstrating first-principles mastery of modern Transformer engineering, TranslateMe directly supports practical deployment scenarios:")
    add_bullet(doc, "Through FastAPI and PyMuPDF, users can translate conversational text, upload multi-page .pdf and .txt documents preserving paragraph structure, and review persisted history and usage analytics in an offline-capable Docker container.", bold_prefix="Interactive Indic-English Web Translation and Document Processing: ")
    add_bullet(doc, "The Deep Learning Laboratory (DeepLearningLabPage.tsx) exposes real 12-head cross-attention alignments and empirical loss trajectories, serving as a transparent pedagogical workbench for studying SVO-to-SOV reordering and Indic subword segmentation.", bold_prefix="Educational and Research Interpretability: ")
    add_bullet(doc, "The atomic checkpointing, pause.flag interruption, DistributedBucketBatchSampler, and exact RNG/optimizer restoration framework in resumable_trainer.py can be transferred directly to any PyTorch sequence modeling workload on time-limited academic GPUs.", bold_prefix="Reusable Preemptible Cloud Training Infrastructure: ")

    add_heading_2(doc, "8.3 Current Limitations and Future Scope")
    add_p(doc, "Honest scientific assessment highlights four concrete limitations and corresponding avenues for future work:")
    add_bullet(doc, "Our empirical fertility analysis revealed that Tamil (7.48 subwords/word) and Telugu (6.90 subwords/word) fragment roughly 5x more heavily than English (1.48 subwords/word) under the shared 24,576-token ByteLevel BPE vocabulary, inflating Indic generation latency (1.40s–1.99s vs. 0.26s–0.29s into English) and occasionally truncating long suffixes at max_len=96. Future iterations should construct temperature-balanced (T = 5) SentencePiece/BPE vocabularies of 32,768–49,152 tokens to allocate equitable merge capacity to Tamil and Telugu agglutinative morphemes.", bold_prefix="1. Dravidian Subword Fertility and Vocabulary Allocation: ")
    add_bullet(doc, "The current checkpoint completed 5 epochs (137,500 steps); extending training across the full 5M+ Samanantar/IIT-Bombay/PMIndia mixture with cosine annealing and evaluating against the full 1,012-sentence FLORES-200 devtest benchmark will broaden lexical recall on rare everyday nouns and domain-specific idioms.", bold_prefix="2. Extended Multi-Epoch Corpus Scaling and FLORES-200 Benchmarking: ")
    add_bullet(doc, "Exporting weights to INT8/INT4 weight-only quantization (or TorchCompile / custom FlashAttention-2 kernels) alongside speculative draft decoding can substantially compress the 432.3 MB FP32 footprint and reduce Indic target latency on edge CPUs and Apple MPS.", bold_prefix="3. Quantization and Speculative Decoding: ")
    add_bullet(doc, "Because the <2lang> control-token architecture and script-masking framework are fully modular (language_registry.py), the model can be expanded cleanly to additional Indo-Aryan and Dravidian languages (e.g., Bengali, Marathi, Kannada, Malayalam, Gujarati) using the same Samanantar multi-way clustering pipeline.", bold_prefix="4. Scaling to All 22 Scheduled Indian Languages: ")

    # =======================================================================
    # REFERENCES
    # =======================================================================
    add_heading_1(doc, "REFERENCES", page_break=True)
    references = [
        "[1] A. Vaswani, N. Shazeer, N. Parmar, J. Uszkoreit, L. Jones, A. N. Gomez, Ł. Kaiser, and I. Polosukhin, 'Attention is all you need,' in Advances in Neural Information Processing Systems (NeurIPS), vol. 30, pp. 5998–6008, 2017.",
        "[2] D. Bahdanau, K. Cho, and Y. Bengio, 'Neural machine translation by jointly learning to align and translate,' in International Conference on Learning Representations (ICLR), 2015.",
        "[3] M.-T. Luong, H. Pham, and C. D. Manning, 'Effective approaches to attention-based neural machine translation,' in Proceedings of the Conference on Empirical Methods in Natural Language Processing (EMNLP), pp. 1412–1421, 2015.",
        "[4] I. Sutskever, O. Vinyals, and Q. V. Le, 'Sequence to sequence learning with neural networks,' in Advances in Neural Information Processing Systems (NeurIPS), vol. 27, pp. 3104–3112, 2014.",
        "[5] K. Cho, B. van Merriënboer, C. Gulcehre, D. Bahdanau, F. Bougares, H. Schwenk, and Y. Bengio, 'Learning phrase representations using RNN encoder–decoder for statistical machine translation,' in EMNLP, pp. 1724–1734, 2014.",
        "[6] R. Sennrich, B. Haddow, and A. Birch, 'Neural machine translation of rare words with subword units,' in Proceedings of the 54th Annual Meeting of the Association for Computational Linguistics (ACL), pp. 1715–1725, 2016.",
        "[7] C. Wang, K. Cho, and J. Gu, 'Neural machine translation with byte-level subwords,' in Proceedings of the AAAI Conference on Artificial Intelligence, vol. 34, no. 5, pp. 9154–9160, 2020.",
        "[8] M. Johnson, M. Schuster, Q. V. Le, M. Krikun, Y. Wu, Z. Chen, N. Thorat, F. Viégas, M. Wattenberg, G. Corrado, M. Hughes, and J. Dean, 'Google’s multilingual neural machine translation system: Enabling zero-shot translation,' Transactions of the Association for Computational Linguistics (TACL), vol. 5, pp. 339–351, 2017.",
        "[9] O. Press and L. Wolf, 'Using the output embedding to improve language models,' in Proceedings of the 15th Conference of the European Chapter of the ACL (EACL), vol. 2, pp. 157–163, 2017.",
        "[10] B. Zhang and R. Sennrich, 'Root mean square layer normalization,' in Advances in Neural Information Processing Systems (NeurIPS), vol. 32, pp. 12381–12392, 2019.",
        "[11] R. Xiong, Y. Yang, D. He, K. Zheng, S. Zheng, C. Xing, H. Zhang, Y. Lan, L. Wang, and T.-Y. Liu, 'On layer normalization in the transformer architecture,' in International Conference on Machine Learning (ICML), pp. 10524–10533, 2020.",
        "[12] J. Su, Y. Lu, S. Pan, A. Murtadha, B. Wen, and Y. Liu, 'RoFormer: Enhanced transformer with rotary position embedding,' Neurocomputing, vol. 568, art. 127063, 2024 (arXiv:2104.09864, 2021).",
        "[13] N. Shazeer, 'GLU variants improve transformer,' arXiv preprint arXiv:2002.05202, 2020.",
        "[14] M. Dehghani, J. Djolonga, B. Mustafa, P. Padlewski, J. Heek, J. Gilmer, A. Steiner, M. Caron, R. Geirhos, I. Alabdulmohsin, et al., 'Scaling vision transformers to 22 billion parameters,' in International Conference on Machine Learning (ICML), pp. 7480–7512, 2023.",
        "[15] H. Touvron, M. Cord, A. Sablayrolles, G. Synnaeve, and H. Jégou, 'Going deeper with image transformers,' in IEEE/CVF International Conference on Computer Vision (ICCV), pp. 32–42, 2021.",
        "[16] Gemma Team, M. Riviere, S. Pathak, P. G. Sessa, C. Hardin, S. Bhupatiraju, L. Hussenot, et al., 'Gemma 2: Improving open language models at a practical size,' arXiv preprint arXiv:2408.00118, 2024.",
        "[17] T. Dao, D. Y. Fu, S. Ermon, A. Rudra, and C. Ré, 'FlashAttention: Fast and memory-efficient exact attention with IO-awareness,' in Advances in Neural Information Processing Systems (NeurIPS), vol. 35, pp. 16344–16359, 2022.",
        "[18] J. Kasai, N. Pappas, H. Peng, J. Cross, and N. A. Smith, 'Deep encoder, shallow decoder: Reevaluating non-autoregressive machine translation,' in International Conference on Learning Representations (ICLR), 2021.",
        "[19] Y. Wu, M. Schuster, Z. Chen, Q. V. Le, M. Norouzi, W. Macherey, M. Krikun, Y. Cao, Q. Gao, K. Macherey, et al., 'Google’s neural machine translation system: Bridging the gap between human and machine translation,' arXiv preprint arXiv:1609.08144, 2016.",
        "[20] K. Papineni, S. Roukos, T. Ward, and W.-J. Zhu, 'BLEU: A method for automatic evaluation of machine translation,' in Proceedings of the 40th Annual Meeting of the ACL, pp. 311–318, 2002.",
        "[21] M. Post, 'A call for clarity in reporting BLEU scores,' in Proceedings of the Third Conference on Machine Translation (WMT), pp. 186–191, 2018.",
        "[22] M. Popović, 'chrF: Character n-gram F-score for automatic MT evaluation,' in Proceedings of the Tenth Workshop on Statistical Machine Translation, pp. 392–395, 2015.",
        "[23] M. Popović, 'chrF++: Words helping character n-grams,' in Proceedings of the Second Conference on Machine Translation (WMT), pp. 612–618, 2017.",
        "[24] G. Ramesh, S. Doddapaneni, A. Bheemaraj, M. Jois, R. AK, A. S. Saini, S. Kumar, et al., 'Samanantar: The largest publicly available parallel corpora collection for 11 Indic languages,' Transactions of the Association for Computational Linguistics (TACL), vol. 10, pp. 145–162, 2022.",
        "[25] J. Tiedemann, 'Parallel data, tools and interfaces in OPUS,' in Proceedings of the 8th International Conference on Language Resources and Evaluation (LREC), pp. 2214–2218, 2012.",
        "[26] Y. Liu, J. Gu, N. Goyal, X. Li, S. Edunov, M. Ghazvininejad, M. Lewis, and L. Zettlemoyer, 'Multilingual denoising pre-training for neural machine translation,' Transactions of the Association for Computational Linguistics (TACL), vol. 8, pp. 726–742, 2020.",
        "[27] NLLB Team, M. R. Costa-jussà, J. Cross, O. Çelebi, M. Elbayad, K. Heafield, K. Heffernan, et al., 'No language left behind: Scaling human-centered machine translation,' arXiv preprint arXiv:2207.04672, 2022."
    ]
    for ref in references:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.left_indent = Inches(0.3)
        p.paragraph_format.first_line_indent = Inches(-0.3)
        r = p.add_run(ref)
        r.font.name = "Times New Roman"
        r.font.size = Pt(10)

    # Save document
    doc.save(DOCX_OUT)
    print(f"Successfully generated: {DOCX_OUT} ({DOCX_OUT.stat().st_size} bytes)")


if __name__ == "__main__":
    build_report()
