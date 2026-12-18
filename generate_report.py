"""
Academic AAT Report Generator (.docx)
=====================================
Generates `F1_Strategy_Simulator_AAT_Report.docx` for the Python OOP
mini-project "Formula 1 Pre-Race Strategy Simulator Using Object-Oriented Python",
strictly implementing all university formatting, section isolation, Roman/Arabic
page numbering, typography, diagram embedding, and complete source code rules.
"""

import os
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls


# ==============================================================================
# PROJECT METADATA (Edit these constants to customize personal details)
# ==============================================================================

PROJECT_TITLE = "Formula 1 Pre-Race Strategy Simulator Using Object-Oriented Python"
STUDENT_NAMES_USNS = "[Name 1 - USN 1], [Name 2 - USN 2]"
SEMESTER = "[3rd / 4th Semester]"
DEPARTMENT = "Department of Computer Science and Engineering"
COLLEGE_NAME = "[Your College Name]"
GUIDE_NAME = "[Professor Name]"
ACADEMIC_YEAR = "2026-2027"

SOURCE_FILE = "f1_strategy_simulator.py"
OUTPUT_DOCX = "F1_Strategy_Simulator_AAT_Report.docx"

ASSET_FLOWCHART = os.path.join("assets", "flowchart.png")
ASSET_TERMINAL = os.path.join("assets", "output_terminal.png")
ASSET_CHART = os.path.join("assets", "output_chart.png")

BODY_FONT = "Times New Roman"
CODE_FONT = "Courier New"

BOOKMARK_COUNTER = 1


# ==============================================================================
# LOW-LEVEL XML & TYPOGRAPHY HELPERS
# ==============================================================================

def set_run_font(run, font_name=BODY_FONT, size_pt=12, bold=False, italic=False, color_rgb=None):
    """Apply font family, size, style, and explicit Word XML rFonts to a run."""
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    if color_rgb is not None:
        run.font.color.rgb = RGBColor(*color_rgb)
    else:
        run.font.color.rgb = RGBColor(0, 0, 0)

    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)


def configure_paragraph_format(paragraph, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing=1.15):
    """Apply strict 0pt before/after spacing and 1.15 line spacing."""
    pf = paragraph.paragraph_format
    pf.alignment = alignment
    pf.line_spacing = line_spacing
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)


def add_blank_line(container, size_pt=12, line_spacing=1.15):
    """Add a clean empty structural paragraph with 0pt before/after spacing."""
    p = container.add_paragraph()
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=line_spacing)
    r = p.add_run("")
    set_run_font(r, BODY_FONT, size_pt=size_pt)
    return p


def add_body_para(container, text, bold_prefix=None, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, italic=False):
    """Add a Times New Roman 12pt body paragraph with 1.15 line spacing and 0pt margins."""
    p = container.add_paragraph()
    configure_paragraph_format(p, alignment=alignment, line_spacing=1.15)
    if bold_prefix:
        r_pre = p.add_run(bold_prefix)
        set_run_font(r_pre, BODY_FONT, size_pt=12, bold=True)
    r = p.add_run(text)
    set_run_font(r, BODY_FONT, size_pt=12, bold=False, italic=italic)
    return p


def add_bullet_para(container, bold_prefix, text):
    """Add a justified 12pt bullet item with clean hanging indent and 0pt spacing."""
    p = container.add_paragraph()
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing=1.15)
    p.paragraph_format.left_indent = Inches(0.35)
    p.paragraph_format.first_line_indent = Inches(-0.18)
    r_dot = p.add_run("•  ")
    set_run_font(r_dot, BODY_FONT, size_pt=12, bold=True)
    if bold_prefix:
        r_pre = p.add_run(bold_prefix)
        set_run_font(r_pre, BODY_FONT, size_pt=12, bold=True)
    r_txt = p.add_run(text)
    set_run_font(r_txt, BODY_FONT, size_pt=12, bold=False)
    return p


def add_bookmark(paragraph, name):
    """Attach a Word bookmark to a paragraph for dynamic PAGEREF TOC entries."""
    global BOOKMARK_COUNTER
    bm_id = str(BOOKMARK_COUNTER)
    BOOKMARK_COUNTER += 1
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), bm_id)
    start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), bm_id)
    paragraph._p.insert(0, start)
    paragraph._p.append(end)


def add_chapter_heading(doc, title, bookmark_name=None, page_break_before=True):
    """Add a 16pt Bold Times New Roman Chapter Heading."""
    if page_break_before:
        doc.add_page_break()
    p = doc.add_paragraph()
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.15)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    set_run_font(r, BODY_FONT, size_pt=16, bold=True)
    if bookmark_name:
        add_bookmark(p, bookmark_name)
    # Subtle accent underline rule below chapter heading
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="4" w:color="1B263B"/></w:pBdr>')
    pPr.append(pBdr)
    add_blank_line(doc, size_pt=8)
    return p


def add_subheading(doc, title):
    """Add a 14pt Bold Times New Roman Subheading."""
    add_blank_line(doc, size_pt=8)
    p = doc.add_paragraph()
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.15)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    set_run_font(r, BODY_FONT, size_pt=14, bold=True)
    add_blank_line(doc, size_pt=4)
    return p


def add_chapter_objective(doc, objective_text):
    """Add the mandatory distinct Chapter Objective callout at the start of each chapter."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.5)

    # Light tint shading + solid left accent bar
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="F1F5F9"/>'))
    tcPr.append(parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'<w:left w:val="single" w:sz="18" w:space="0" w:color="1B263B"/>'
        f'</w:tcBorders>'
    ))
    set_cell_margins(cell, top=110, bottom=110, left=180, right=160)

    p = cell.paragraphs[0]
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing=1.15)
    r_lbl = p.add_run("Chapter Objective: ")
    set_run_font(r_lbl, BODY_FONT, size_pt=12, bold=True, italic=True, color_rgb=(27, 38, 59))
    r_txt = p.add_run(objective_text)
    set_run_font(r_txt, BODY_FONT, size_pt=12, bold=False, italic=True)

    add_blank_line(doc, size_pt=8)


def set_cell_margins(cell, top=100, bottom=100, left=140, right=140):
    """Set cell margins in twips (1/20 pt)."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = tcPr.find(qn("w:tcMar"))
    if tcMar is not None:
        tcPr.remove(tcMar)
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    tcPr.append(tcMar)


def set_table_borders(table, color="94A3B8", sz="6", val="single"):
    """Apply clean grid borders to a data table."""
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def remove_table_borders(table):
    """Make a layout table completely borderless."""
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_styled_table(doc, headers, rows, col_widths_inches, col_alignments=None):
    """Build a crisp academic table with shaded header row and Times New Roman text."""
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl, color="64748B", sz="6", val="single")

    # Repeat header row on page break
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))

    for c_idx, h_text in enumerate(headers):
        cell = tbl.rows[0].cells[c_idx]
        cell.width = Inches(col_widths_inches[c_idx])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="1B263B"/>'))
        set_cell_margins(cell, top=90, bottom=90, left=110, right=110)
        p = cell.paragraphs[0]
        configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.15)
        r = p.add_run(h_text)
        set_run_font(r, BODY_FONT, size_pt=11, bold=True, color_rgb=(255, 255, 255))

    for r_idx, row_vals in enumerate(rows):
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, val in enumerate(row_vals):
            cell = tbl.rows[r_idx + 1].cells[c_idx]
            cell.width = Inches(col_widths_inches[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg}"/>'))
            set_cell_margins(cell, top=80, bottom=80, left=110, right=110)
            p = cell.paragraphs[0]
            align = WD_ALIGN_PARAGRAPH.LEFT
            if col_alignments and c_idx < len(col_alignments):
                align = col_alignments[c_idx]
            configure_paragraph_format(p, alignment=align, line_spacing=1.15)
            r = p.add_run(str(val))
            set_run_font(r, BODY_FONT, size_pt=11, bold=(r_idx == 0 and headers[0] == "Pos" and val == "P1"))

    add_blank_line(doc, size_pt=8)
    return tbl


def set_section_margins(section, top=1.0, bottom=1.0, left=1.0, right=1.0):
    """Apply uniform 1-inch margins and standard Letter page size (8.5 x 11 in)."""
    section.page_width = Inches(8.5)
    section.page_height = Inches(11.0)
    section.top_margin = Inches(top)
    section.bottom_margin = Inches(bottom)
    section.left_margin = Inches(left)
    section.right_margin = Inches(right)
    section.header_distance = Inches(0.45)
    section.footer_distance = Inches(0.45)


def set_section_page_numbering(section, fmt="decimal", start=1):
    """Insert <w:pgNumType w:fmt="..." w:start="..."/> into section properties."""
    sectPr = section._sectPr
    existing = sectPr.find(qn("w:pgNumType"))
    if existing is not None:
        sectPr.remove(existing)
    pgNumType = OxmlElement("w:pgNumType")
    pgNumType.set(qn("w:fmt"), fmt)
    if start is not None:
        pgNumType.set(qn("w:start"), str(start))
    sectPr.append(pgNumType)


def add_field(paragraph, instruction, fallback_text="1", size_pt=11, bold=False):
    """Insert a proper Word complex field (PAGE or PAGEREF) with Times New Roman styling."""
    r_begin = paragraph.add_run()
    set_run_font(r_begin, BODY_FONT, size_pt=size_pt, bold=bold)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    r_begin._r.append(fld_begin)

    r_instr = paragraph.add_run()
    set_run_font(r_instr, BODY_FONT, size_pt=size_pt, bold=bold)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {instruction} "
    r_instr._r.append(instr)

    r_sep = paragraph.add_run()
    set_run_font(r_sep, BODY_FONT, size_pt=size_pt, bold=bold)
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r_sep._r.append(fld_sep)

    r_val = paragraph.add_run(fallback_text)
    set_run_font(r_val, BODY_FONT, size_pt=size_pt, bold=bold)

    r_end = paragraph.add_run()
    set_run_font(r_end, BODY_FONT, size_pt=size_pt, bold=bold)
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r_end._r.append(fld_end)


def enable_update_fields_on_open(doc):
    """Set w:updateFields so Word automatically refreshes PAGEREF/PAGE fields on open."""
    settings_el = doc.settings.element
    if settings_el.find(qn("w:updateFields")) is None:
        upd = OxmlElement("w:updateFields")
        upd.set(qn("w:val"), "true")
        settings_el.append(upd)


def configure_global_styles(doc):
    """Set global Normal, Heading 1, Heading 2 styles to Times New Roman, 1.15 spacing, 0pt margins."""
    normal = doc.styles["Normal"]
    normal.font.name = BODY_FONT
    normal.font.size = Pt(12)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    normal.paragraph_format.line_spacing = 1.15
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), BODY_FONT)

    for style_name, sz in [("Heading 1", 16), ("Heading 2", 14)]:
        st = doc.styles[style_name]
        st.font.name = BODY_FONT
        st.font.size = Pt(sz)
        st.font.bold = True
        st.font.color.rgb = RGBColor(0, 0, 0)
        st.paragraph_format.line_spacing = 1.15
        st.paragraph_format.space_before = Pt(0)
        st.paragraph_format.space_after = Pt(0)


# ==============================================================================
# SECTION BUILDERS
# ==============================================================================

def build_preliminary_pages(doc):
    """
    Section 0: Cover Page, Boxed Certificate, and Acknowledgement.
    STRICT RULE: NO header, NO footer, NO page numbers.
    """
    sec0 = doc.sections[0]
    set_section_margins(sec0)
    sec0.header.is_linked_to_previous = False
    sec0.footer.is_linked_to_previous = False
    # Explicitly clear header and footer paragraphs
    sec0.header.paragraphs[0].text = ""
    sec0.footer.paragraphs[0].text = ""

    # -------------------- 1. COVER PAGE --------------------
    add_blank_line(doc, size_pt=14)
    p = doc.add_paragraph()
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p.add_run(COLLEGE_NAME.upper()), BODY_FONT, size_pt=16, bold=True)

    p = doc.add_paragraph()
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p.add_run(DEPARTMENT.upper()), BODY_FONT, size_pt=13, bold=True)

    add_blank_line(doc, size_pt=18)

    p = doc.add_paragraph()
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p.add_run("ALTERNATIVE ASSESSMENT TOOL (AAT) MINI-PROJECT REPORT"), BODY_FONT, size_pt=12, bold=True)

    p = doc.add_paragraph()
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p.add_run("on"), BODY_FONT, size_pt=12, italic=True)

    add_blank_line(doc, size_pt=10)

    # Framed title highlight block on cover page
    title_tbl = doc.add_table(rows=1, cols=1)
    title_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    title_tbl.autofit = False
    tc = title_tbl.cell(0, 0)
    tc.width = Inches(6.0)
    tc._tc.get_or_add_tcPr().append(parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="12" w:space="0" w:color="1B263B"/>'
        f'<w:bottom w:val="single" w:sz="12" w:space="0" w:color="1B263B"/>'
        f'<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'</w:tcBorders>'
    ))
    set_cell_margins(tc, top=180, bottom=180, left=140, right=140)
    tp = tc.paragraphs[0]
    configure_paragraph_format(tp, alignment=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.15)
    set_run_font(tp.add_run(PROJECT_TITLE.upper()), BODY_FONT, size_pt=16, bold=True, color_rgb=(27, 38, 59))

    add_blank_line(doc, size_pt=20)

    p = doc.add_paragraph()
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p.add_run("Submitted in partial fulfillment of the requirements for the course"), BODY_FONT, size_pt=12)

    p = doc.add_paragraph()
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p.add_run("Object-Oriented Programming with Python"), BODY_FONT, size_pt=13, bold=True)

    p = doc.add_paragraph()
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p.add_run(f"Semester: {SEMESTER}"), BODY_FONT, size_pt=12, bold=True)

    add_blank_line(doc, size_pt=22)

    p = doc.add_paragraph()
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p.add_run("Submitted by"), BODY_FONT, size_pt=12, italic=True)

    add_blank_line(doc, size_pt=6)

    p = doc.add_paragraph()
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p.add_run(STUDENT_NAMES_USNS), BODY_FONT, size_pt=13, bold=True)

    add_blank_line(doc, size_pt=22)

    p = doc.add_paragraph()
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p.add_run("Under the Guidance of"), BODY_FONT, size_pt=12, italic=True)

    add_blank_line(doc, size_pt=6)

    p = doc.add_paragraph()
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p.add_run(GUIDE_NAME), BODY_FONT, size_pt=13, bold=True)

    p = doc.add_paragraph()
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p.add_run(DEPARTMENT), BODY_FONT, size_pt=12)

    add_blank_line(doc, size_pt=32)

    p = doc.add_paragraph()
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p.add_run(DEPARTMENT), BODY_FONT, size_pt=12, bold=True)

    p = doc.add_paragraph()
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p.add_run(COLLEGE_NAME), BODY_FONT, size_pt=12, bold=True)

    p = doc.add_paragraph()
    configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p.add_run(f"Academic Year: {ACADEMIC_YEAR}"), BODY_FONT, size_pt=12, bold=True)

    # -------------------- 2. CERTIFICATE (BOXED) --------------------
    doc.add_page_break()
    add_blank_line(doc, size_pt=12)

    cert_tbl = doc.add_table(rows=1, cols=1)
    cert_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cert_tbl.autofit = False
    c_cell = cert_tbl.cell(0, 0)
    c_cell.width = Inches(6.4)

    # Crisp double-line visible box border with generous padding
    c_cell._tc.get_or_add_tcPr().append(parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="double" w:sz="18" w:space="0" w:color="1B263B"/>'
        f'<w:bottom w:val="double" w:sz="18" w:space="0" w:color="1B263B"/>'
        f'<w:left w:val="double" w:sz="18" w:space="0" w:color="1B263B"/>'
        f'<w:right w:val="double" w:sz="18" w:space="0" w:color="1B263B"/>'
        f'</w:tcBorders>'
    ))
    set_cell_margins(c_cell, top=340, bottom=340, left=380, right=380)

    p0 = c_cell.paragraphs[0]
    configure_paragraph_format(p0, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p0.add_run(COLLEGE_NAME.upper()), BODY_FONT, size_pt=14, bold=True)

    p1 = c_cell.add_paragraph()
    configure_paragraph_format(p1, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p1.add_run(DEPARTMENT.upper()), BODY_FONT, size_pt=12, bold=True)

    add_blank_line(c_cell, size_pt=14)

    p2 = c_cell.add_paragraph()
    configure_paragraph_format(p2, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    r_cert = p2.add_run("CERTIFICATE")
    set_run_font(r_cert, BODY_FONT, size_pt=16, bold=True, color_rgb=(27, 38, 59))
    r_cert.underline = True

    add_blank_line(c_cell, size_pt=14)

    cert_p = c_cell.add_paragraph()
    configure_paragraph_format(cert_p, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing=1.15)
    parts = [
        ("This is to certify that the Alternative Assessment Tool (AAT) mini-project entitled ", False),
        (f"\"{PROJECT_TITLE}\"", True),
        (" has been carried out by ", False),
        (STUDENT_NAMES_USNS, True),
        (", bonafide students of ", False),
        (SEMESTER, True),
        (", ", False),
        (DEPARTMENT, True),
        (", ", False),
        (COLLEGE_NAME, True),
        (", in partial fulfillment of the academic requirements for the course ", False),
        ("Object-Oriented Programming with Python", True),
        (" during the academic year ", False),
        (ACADEMIC_YEAR, True),
        (".", False),
    ]
    for txt, is_bold in parts:
        set_run_font(cert_p.add_run(txt), BODY_FONT, size_pt=12, bold=is_bold)

    add_blank_line(c_cell, size_pt=10)

    cert_p2 = c_cell.add_paragraph()
    configure_paragraph_format(cert_p2, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing=1.15)
    set_run_font(
        cert_p2.add_run(
            f"The mini-project work has been executed under the supervision and guidance of {GUIDE_NAME} "
            "and is approved as a satisfactory fulfillment of the prescribed academic standards."
        ),
        BODY_FONT, size_pt=12
    )

    add_blank_line(c_cell, size_pt=36)

    # Signature grid inside the certificate box
    sig_tbl = c_cell.add_table(rows=2, cols=2)
    sig_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    sig_tbl.autofit = False
    remove_table_borders(sig_tbl)

    sig_data = [
        (f"_______________________\n{GUIDE_NAME}\nProject Guide",
         f"_______________________\nHead of Department\n{DEPARTMENT}"),
        ("\n\n_______________________\nExternal Examiner 1",
         "\n\n_______________________\nExternal Examiner 2"),
    ]
    for r_i, row_pair in enumerate(sig_data):
        for c_i, cell_txt in enumerate(row_pair):
            sc = sig_tbl.rows[r_i].cells[c_i]
            sc.width = Inches(2.8)
            sp = sc.paragraphs[0]
            configure_paragraph_format(sp, alignment=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.15)
            set_run_font(sp.add_run(cell_txt), BODY_FONT, size_pt=11, bold=True)

    add_blank_line(c_cell, size_pt=10)

    # -------------------- 3. ACKNOWLEDGEMENT --------------------
    doc.add_page_break()

    p_ack = doc.add_paragraph()
    configure_paragraph_format(p_ack, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p_ack.add_run("ACKNOWLEDGEMENT"), BODY_FONT, size_pt=16, bold=True)
    add_blank_line(doc, size_pt=14)

    add_body_para(
        doc,
        f"The successful completion of any technical mini-project depends on the guidance, encouragement, "
        f"and support of many individuals. We express our sincere gratitude to the Management and the Principal "
        f"of {COLLEGE_NAME} for providing a stimulating academic environment and modern computing infrastructure "
        f"that enabled us to build and verify this work."
    )
    add_blank_line(doc, size_pt=10)

    add_body_para(
        doc,
        f"We extend our heartfelt thanks to the Head of the {DEPARTMENT} for continuous encouragement, "
        f"constructive suggestions, and institutional support throughout the {SEMESTER} term."
    )
    add_blank_line(doc, size_pt=10)

    add_body_para(
        doc,
        f"We are deeply indebted to our project guide, {GUIDE_NAME}, {DEPARTMENT}, for invaluable mentorship, "
        f"clear technical feedback on object-oriented design principles, and patient review of both our Python "
        f"implementation and this academic report."
    )
    add_blank_line(doc, size_pt=10)

    add_body_para(
        doc,
        "We also thank all faculty members and laboratory staff of the department for their timely assistance, "
        "as well as our classmates, friends, and families for their unwavering motivation and support."
    )

    add_blank_line(doc, size_pt=28)

    p_sig = doc.add_paragraph()
    configure_paragraph_format(p_sig, alignment=WD_ALIGN_PARAGRAPH.RIGHT)
    set_run_font(p_sig.add_run(STUDENT_NAMES_USNS), BODY_FONT, size_pt=12, bold=True)

    p_sem = doc.add_paragraph()
    configure_paragraph_format(p_sem, alignment=WD_ALIGN_PARAGRAPH.RIGHT)
    set_run_font(p_sem.add_run(f"{SEMESTER}, {DEPARTMENT}"), BODY_FONT, size_pt=12)


def build_toc_section(doc):
    """
    Section 1: Table of Contents.
    STRICT RULE:
      - NO header text, NO footer text.
      - Roman numeral page numbering (i, ii, iii...) at BOTTOM CENTRE, starting at i.
    """
    toc_sec = doc.add_section(WD_SECTION.NEW_PAGE)
    set_section_margins(toc_sec)

    toc_sec.header.is_linked_to_previous = False
    toc_sec.footer.is_linked_to_previous = False

    # Empty header (no header text)
    toc_sec.header.paragraphs[0].text = ""

    # Footer: ONLY bottom-centered Roman PAGE field (NO footer text)
    f_para = toc_sec.footer.paragraphs[0]
    f_para.text = ""
    configure_paragraph_format(f_para, alignment=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.15)
    add_field(f_para, "PAGE", fallback_text="i", size_pt=11, bold=False)

    # Enforce Roman numerals starting at i
    set_section_page_numbering(toc_sec, fmt="lowerRoman", start=1)

    # Heading
    p_toc = doc.add_paragraph()
    configure_paragraph_format(p_toc, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    set_run_font(p_toc.add_run("TABLE OF CONTENTS"), BODY_FONT, size_pt=16, bold=True)
    add_blank_line(doc, size_pt=12)

    # Structured TOC entries (with dynamic PAGEREF fields + realistic fallback numbers)
    toc_entries = [
        ("Certificate", None, "—", False),
        ("Acknowledgement", None, "—", False),
        ("Table of Contents", None, "i", False),
        ("Chapter 1: Introduction", "bm_ch1", "1", True),
        ("Chapter 2: Literature Survey", "bm_ch2", "3", True),
        ("Chapter 3: Problem Statement", "bm_ch3", "5", True),
        ("Chapter 4: Objectives", "bm_ch4", "6", True),
        ("Chapter 5: Software and Hardware Requirements", "bm_ch5", "7", True),
        ("Chapter 6: System Design / Flowchart", "bm_ch6", "8", True),
        ("Chapter 7: Implementation", "bm_ch7", "10", True),
        ("Chapter 8: Source Code", "bm_ch8", "13", True),
        ("Chapter 9: Output Screenshots", "bm_ch9", "21", True),
        ("Chapter 10: Results and Discussion", "bm_ch10", "23", True),
        ("Chapter 11: Conclusion", "bm_ch11", "25", True),
        ("Chapter 12: Future Enhancements", "bm_ch12", "26", True),
        ("References", "bm_refs", "27", True),
    ]

    tbl = doc.add_table(rows=1 + len(toc_entries), cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl, color="CBD5E1", sz="4", val="single")

    # Header row
    hdr_titles = ["Section / Chapter", "Page No."]
    hdr_widths = [5.4, 1.1]
    for i, title in enumerate(hdr_titles):
        cell = tbl.rows[0].cells[i]
        cell.width = Inches(hdr_widths[i])
        cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="1B263B"/>'))
        set_cell_margins(cell, top=90, bottom=90, left=120, right=120)
        p = cell.paragraphs[0]
        align = WD_ALIGN_PARAGRAPH.LEFT if i == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        configure_paragraph_format(p, alignment=align, line_spacing=1.15)
        set_run_font(p.add_run(title), BODY_FONT, size_pt=12, bold=True, color_rgb=(255, 255, 255))

    for r_idx, (label, bm_name, fallback, is_bold) in enumerate(toc_entries):
        row = tbl.rows[r_idx + 1]
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"

        c0 = row.cells[0]
        c0.width = Inches(5.4)
        c0._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg}"/>'))
        set_cell_margins(c0, top=75, bottom=75, left=120, right=120)
        p0 = c0.paragraphs[0]
        configure_paragraph_format(p0, alignment=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.15)
        set_run_font(p0.add_run(label), BODY_FONT, size_pt=12, bold=is_bold)

        c1 = row.cells[1]
        c1.width = Inches(1.1)
        c1._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg}"/>'))
        set_cell_margins(c1, top=75, bottom=75, left=120, right=120)
        p1 = c1.paragraphs[0]
        configure_paragraph_format(p1, alignment=WD_ALIGN_PARAGRAPH.RIGHT, line_spacing=1.15)
        if bm_name:
            add_field(p1, f"PAGEREF {bm_name} \\h", fallback_text=fallback, size_pt=12, bold=is_bold)
        else:
            set_run_font(p1.add_run(fallback), BODY_FONT, size_pt=12, bold=is_bold)


def setup_main_report_section(doc):
    """
    Section 2: Chapter 1 (Introduction) through References.
    STRICT RULE:
      - Header: Project Name aligned TOP RIGHT.
      - Footer: Department Name aligned BOTTOM LEFT, Arabic Page Number BOTTOM RIGHT.
      - Page Numbering: Arabic numerals explicitly restarted at 1.
    """
    main_sec = doc.add_section(WD_SECTION.NEW_PAGE)
    set_section_margins(main_sec)

    main_sec.header.is_linked_to_previous = False
    main_sec.footer.is_linked_to_previous = False

    # Header: Project Name aligned top-right
    h_para = main_sec.header.paragraphs[0]
    h_para.text = ""
    configure_paragraph_format(h_para, alignment=WD_ALIGN_PARAGRAPH.RIGHT, line_spacing=1.15)
    set_run_font(h_para.add_run(PROJECT_TITLE), BODY_FONT, size_pt=10.5, italic=True, color_rgb=(51, 65, 85))
    h_pPr = h_para._p.get_or_add_pPr()
    h_pPr.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="4" w:space="3" w:color="94A3B8"/></w:pBdr>'))

    # Footer: Borderless 1-row, 2-column table (left = Department Name, right = Arabic Page Number)
    footer = main_sec.footer
    # Remove default text from initial paragraph and shrink it minimally above table
    f_init = footer.paragraphs[0]
    f_init.text = ""
    configure_paragraph_format(f_init, alignment=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.0)
    set_run_font(f_init.add_run(""), BODY_FONT, size_pt=2)

    ftbl = footer.add_table(rows=1, cols=2, width=Inches(6.5))
    ftbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    ftbl.autofit = False
    remove_table_borders(ftbl)

    # Subtle top rule across footer table for neat academic separation
    ftbl._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>'
        f'<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'</w:tblBorders>'
    ))

    left_cell = ftbl.rows[0].cells[0]
    left_cell.width = Inches(5.3)
    set_cell_margins(left_cell, top=50, bottom=0, left=0, right=40)
    lp = left_cell.paragraphs[0]
    configure_paragraph_format(lp, alignment=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.15)
    set_run_font(lp.add_run(DEPARTMENT), BODY_FONT, size_pt=10.5, color_rgb=(51, 65, 85))

    right_cell = ftbl.rows[0].cells[1]
    right_cell.width = Inches(1.2)
    set_cell_margins(right_cell, top=50, bottom=0, left=40, right=0)
    rp = right_cell.paragraphs[0]
    configure_paragraph_format(rp, alignment=WD_ALIGN_PARAGRAPH.RIGHT, line_spacing=1.15)
    add_field(rp, "PAGE", fallback_text="1", size_pt=10.5, bold=False)

    # Restart page numbering at Arabic 1
    set_section_page_numbering(main_sec, fmt="decimal", start=1)
    return main_sec


# ==============================================================================
# MAIN REPORT CHAPTERS (CHAPTERS 1 TO 12 + REFERENCES)
# ==============================================================================

def build_main_chapters(doc):
    """Populate Chapters 1 through 12 and IEEE References."""

    # ==================== CHAPTER 1: INTRODUCTION ====================
    add_chapter_heading(doc, "Chapter 1: Introduction", bookmark_name="bm_ch1", page_break_before=False)
    add_chapter_objective(
        doc,
        "To introduce the role of pre-race strategy in Formula 1 motorsport, establish the motivation for "
        "computational race modeling, and explain how Object-Oriented Programming (OOP) in Python provides "
        "a clean, modular foundation for discrete lap-by-lap simulation."
    )

    add_subheading(doc, "1.1 Background of Formula 1 Race Strategy")
    add_body_para(
        doc,
        "Formula 1 (F1) is the pinnacle of single-seater circuit motorsport, where races are routinely won or "
        "lost not only by raw aerodynamic speed and driver skill, but by pre-race and real-time pit-wall "
        "strategy. Over a Grand Prix distance of roughly 305 kilometers (typically 52 to 78 laps depending on "
        "circuit length), teams must choose a starting tyre compound, decide how many pit stops to perform, and "
        "identify the exact lap windows in which to switch tyres. Every pit stop incurs a substantial stationary "
        "and pit-lane transit time penalty—commonly 20 to 24 seconds—meaning an extra stop pays off only if "
        "fresher, grippier tyres recover more than the pit-stop loss over the remaining laps."
    )
    add_blank_line(doc, size_pt=8)
    add_body_para(
        doc,
        "Modern dry-weather Formula 1 racing revolves around three distinct Pirelli tyre compounds: Soft, Medium, "
        "and Hard. Soft tyres deliver the highest peak mechanical grip and fastest initial lap times, yet suffer "
        "steep thermal and abrasive degradation followed by a sharp drop-off in pace known as the 'tyre cliff'. "
        "Hard tyres trade away initial grip in exchange for long stint durability, while Medium tyres balance speed "
        "and longevity. At the same time, burning fuel lightens the car over the race, progressively improving lap "
        "times. Balancing these opposing physical effects makes pre-race strategy a classic engineering optimization problem."
    )

    add_subheading(doc, "1.2 Motivation")
    add_body_para(
        doc,
        "While professional Formula 1 teams deploy proprietary Monte Carlo engines backed by millions of live "
        "telemetry readings, undergraduate students learning software design rarely have access to transparent, "
        "beginner-friendly simulators that connect real-world engineering tradeoffs with foundational programming "
        "principles. Modeling an F1 Grand Prix provides an intuitive, engaging domain where abstract OOP concepts—"
        "such as abstract base classes, method overriding, data hiding, and object composition—map naturally to "
        "tangible entities like tyres, pit strategies, circuits, and race cars."
    )

    add_subheading(doc, "1.3 Overview of Object-Oriented Modeling")
    add_body_para(
        doc,
        "This project implements the 'Formula 1 Pre-Race Strategy Simulator Using Object-Oriented Python', a "
        "self-contained Python application compatible with standard terminal execution, Jupyter Notebook, and "
        "Google Colab. Rather than writing procedural scripts filled with nested conditionals and global arrays, "
        "the simulator decomposes the racing domain into cooperating classes: an abstract Tyre base class with "
        "polymorphic SoftTyre, MediumTyre, and HardTyre subclasses; an encapsulated RaceCar class safeguarding "
        "telemetry state; and composite PitStrategy, Track, and RaceSimulator classes that drive lap-by-lap "
        "execution and Matplotlib visualization."
    )

    # ==================== CHAPTER 2: LITERATURE SURVEY ====================
    add_chapter_heading(doc, "Chapter 2: Literature Survey", bookmark_name="bm_ch2", page_break_before=True)
    add_chapter_objective(
        doc,
        "To review established academic literature on motorsport race strategy modeling, tyre degradation "
        "mechanics, and object-oriented discrete-event simulation, and to identify key pedagogical and "
        "usability gaps addressed by this mini-project."
    )

    add_body_para(
        doc,
        "Computational modeling of circuit motorsport strategy spans operational research, vehicle dynamics, and "
        "discrete-event software simulation. Five foundational published works were surveyed to inform the design "
        "of our simulator's mathematical structure and software architecture:"
    )
    add_blank_line(doc, size_pt=8)

    add_bullet_para(
        doc,
        "Discrete-Event Formula 1 Strategy Planning (Bekker and Lotz, 2009) [1]: ",
        "Bekker and Lotz developed one of the earliest structured discrete-event simulation frameworks dedicated "
        "to Formula 1 race strategy. Their model represented a Grand Prix as sequential lap evaluations incorporating "
        "fuel load reduction, pit-stop time penalties, and tyre wear profiles, demonstrating that systematic lap-by-lap "
        "simulation outperforms intuitive guesswork when scheduling pit windows."
    )
    add_bullet_para(
        doc,
        "Circuit Motorsport Race Simulation Framework (Heilmeier, Graf, and Lienkamp, 2018) [2]: ",
        "Presented at IEEE ITSC 2018, Heilmeier et al. formalized a deterministic lap-time summation model for "
        "circuit racing where each lap's duration combines circuit base pace, fuel mass effect, tyre compound "
        "degradation, and pit-lane losses. Their modular separation of track parameters, car state, and tyre "
        "degradation curves directly motivates the clean mathematical lap-time formulation adopted in our work."
    )
    add_bullet_para(
        doc,
        "Probabilistic & Monte Carlo Race Strategy Analysis (Heilmeier et al., 2020) [3]: ",
        "Extending their earlier deterministic simulator, Heilmeier, Graf, Betz, and Lienkamp introduced stochastic "
        "Monte Carlo simulations to evaluate Full Course Yellows, Safety Cars, and variable pit-stop durations. "
        "While highly accurate for professional motorsport engineering, the resulting software relies on extensive "
        "historical telemetry calibration and heavy computational budgets, limiting accessibility for beginners."
    )
    add_bullet_para(
        doc,
        "Tyre Mechanics and Nonlinear Degradation Modeling (Pacejka, 2012) [4]: ",
        "Pacejka's authoritative treatise on tire and vehicle dynamics establishes the physical mechanisms governing "
        "rubber compound grip, slip energy, thermal wear, and nonlinear grip decay under sustained lateral loads. "
        "In pre-race strategy abstraction, these mechanics justify distinguishing high-grip/high-wear compounds from "
        "durable compounds using both linear degradation slopes and post-cliff nonlinear penalties."
    )
    add_bullet_para(
        doc,
        "Object-Oriented Discrete-Event Simulation Foundations (Zeigler, Muzy, and Kofman, 2018) [5]: ",
        "Zeigler et al. present the theoretical and software engineering principles of modular discrete-event "
        "systems (DEVS), emphasizing encapsulation of internal component state, well-defined transition interfaces, "
        "and hierarchical composition. Applying these principles in Python ensures that simulation entities remain "
        "maintainable, testable, and extensible."
    )

    add_blank_line(doc, size_pt=8)
    add_subheading(doc, "2.1 Comparative Summary and Identified Gaps")

    lit_headers = ["Reference", "Primary Focus", "Strengths", "Gap Addressed by Project"]
    lit_rows = [
        ["Bekker & Lotz (2009) [1]", "F1 Discrete-Event Strategy", "Proven lap-by-lap fuel & pit model", "Built in specialized OR tools; not beginner Python OOP"],
        ["Heilmeier et al. (2018) [2]", "Deterministic Race Simulator", "Clean additive lap-time formulation", "Requires external race datasets & complex calibration"],
        ["Heilmeier et al. (2020) [3]", "Monte Carlo Motorsport Sim", "Captures probabilistic race events", "High complexity; steep learning curve for students"],
        ["Pacejka (2012) [4]", "Tyre & Vehicle Dynamics", "Physically grounded grip/wear theory", "Continuous differential equations too heavy for pre-race AAT"],
        ["Zeigler et al. (2018) [5]", "OO Simulation Architecture", "Strong encapsulation & composition", "Domain-agnostic theory needing concrete Python example"],
    ]
    add_styled_table(doc, lit_headers, lit_rows, [1.45, 1.45, 1.75, 1.85])

    add_body_para(
        doc,
        "Gap Synthesis: Existing academic simulators either require proprietary telemetry datasets and heavy "
        "probabilistic toolchains [2], [3], or remain at a theoretical level without clean introductory Python "
        "implementations [4], [5]. Consequently, there is a clear opportunity to build a zero-dependency (standard "
        "library + Matplotlib), self-contained, interactive Object-Oriented Python simulator that captures authentic "
        "F1 tyre cliff physics, pit-stop trade-offs, and lap-by-lap lead tracking while serving as a crystal-clear "
        "pedagogical model of OOP architecture."
    )

    # ==================== CHAPTER 3: PROBLEM STATEMENT ====================
    add_chapter_heading(doc, "Chapter 3: Problem Statement", bookmark_name="bm_ch3", page_break_before=True)
    add_chapter_objective(
        doc,
        "To formally define the engineering and software design problem solved by the Formula 1 Pre-Race "
        "Strategy Simulator."
    )

    add_body_para(
        doc,
        "Selecting a winning Formula 1 pre-race strategy requires deciding three tightly coupled variables before "
        "lights out: (1) the starting tyre compound, (2) the number of pit stops (1-stop versus 2-stop), and "
        "(3) the exact pit-stop lap number(s) and replacement compound(s). Making this decision purely by intuition "
        "is error-prone because Soft, Medium, and Hard tyres exhibit nonlinear wear cliffs that interact differently "
        "with each circuit's lap count, pit-lane time penalty, and tyre wear severity."
    )
    add_blank_line(doc, size_pt=10)
    add_body_para(
        doc,
        "From a software engineering perspective, modeling multi-car Grand Prix progression in procedural code "
        "quickly produces rigid, repetitive logic whenever new tyre compounds, circuits, or AI rival strategies "
        "are introduced. Therefore, the problem addressed by this project is:"
    )
    add_blank_line(doc, size_pt=8)
    add_body_para(
        doc,
        "\"To design, implement, and validate a readable, interactive, Object-Oriented Python mini-project that "
        "simulates a Formula 1 Grand Prix lap-by-lap using hardcoded circuit, rival, and tyre compound models, "
        "computes realistic lap times incorporating nonlinear tyre degradation, fuel burn, and pit-stop losses, "
        "tracks race leaders and lead changes on every lap, determines the final race standings and winner, and "
        "visualizes race progression cleanly in both standard Python and Jupyter/Google Colab environments.\"",
        italic=True
    )

    # ==================== CHAPTER 4: OBJECTIVES ====================
    add_chapter_heading(doc, "Chapter 4: Objectives", bookmark_name="bm_ch4", page_break_before=True)
    add_chapter_objective(
        doc,
        "To state measurable technical and educational objectives aligned directly with the literature gaps "
        "identified in Chapter 2 and the problem statement in Chapter 3."
    )

    add_body_para(
        doc,
        "In direct response to the gaps uncovered during the literature survey, the primary objectives of this "
        "mini-project are:"
    )
    add_blank_line(doc, size_pt=8)

    objectives = [
        ("Objective 1 — Apply Core OOP Principles Cleanly: ",
         "Architect the simulator using Abstraction and Inheritance (abstract base class Tyre with SoftTyre, "
         "MediumTyre, and HardTyre subclasses), Polymorphism (overridden get_lap_time_delta() methods), "
         "Encapsulation (protected telemetry inside RaceCar), and Composition (PitStrategy, Track, and RaceSimulator)."),
        ("Objective 2 — Model Realistic Tyre Degradation and Fuel Effects Without External APIs: ",
         "Encode static, realistic parameters for three iconic circuits (Monza, Silverstone, Monaco), four preset "
         "AI rivals (Verstappen, Hamilton, Leclerc, Norris), and three tyre compounds exhibiting distinct initial "
         "grip, linear wear rates, and quadratic post-cliff degradation penalties."),
        ("Objective 3 — Deliver Interactive Input Validation & Automated Demo Verification: ",
         "Allow users to select a circuit, customize their driver/team, choose a starting tyre and 1- or 2-stop "
         "pit schedule with strict input validation, while also offering a non-interactive automated test function "
         "(run_demo_simulation()) for reproducible verification."),
        ("Objective 4 — Track Lap-by-Lap Race Dynamics and Visualize Progression: ",
         "Compute cumulative race times lap-by-lap, display race leaders, gap to second place, pit-stop alerts, "
         "lead changes, and final classification standings, and generate a crisp two-panel Matplotlib visualization "
         "of cumulative gap to leader and race position progression."),
        ("Objective 5 — Ensure Seamless Jupyter Notebook & Google Colab Compatibility: ",
         "Maintain synchronized .py and .ipynb implementations using only Python's standard library and Matplotlib "
         "so the simulator executes cleanly with zero external dataset downloads or complex installations."),
    ]
    for pref, body in objectives:
        add_bullet_para(doc, pref, body)
        add_blank_line(doc, size_pt=4)

    # ==================== CHAPTER 5: SOFTWARE AND HARDWARE REQUIREMENTS ====================
    add_chapter_heading(doc, "Chapter 5: Software and Hardware Requirements", bookmark_name="bm_ch5", page_break_before=True)
    add_chapter_objective(
        doc,
        "To specify the minimal software stack, libraries, and hardware environment required to develop, "
        "execute, and visualize the Formula 1 Pre-Race Strategy Simulator."
    )

    add_subheading(doc, "5.1 Software Requirements")
    sw_headers = ["Component", "Specification / Version", "Purpose in Project"]
    sw_rows = [
        ["Programming Language", "Python 3.10 or higher (verified on 3.14)", "Core OOP implementation and execution runtime"],
        ["Standard Library Modules", "abc (ABC, abstractmethod), sys", "Abstract base classes, CLI argument handling"],
        ["Visualization Library", "Matplotlib 3.7+ (pre-installed in Colab)", "Lap-by-lap gap & position progression plotting"],
        ["Interactive Environment", "Jupyter Notebook / Google Colab", "Cell-by-cell interactive notebook execution"],
        ["Code Editor / IDE", "VS Code / PyCharm / IDLE", "Script authoring, debugging, and terminal runs"],
        ["Operating System", "Windows 10/11, macOS, or Linux", "Cross-platform Python execution support"],
    ]
    add_styled_table(doc, sw_headers, sw_rows, [1.65, 2.05, 2.80])

    add_subheading(doc, "5.2 Hardware Requirements")
    hw_headers = ["Hardware Resource", "Minimum Specification", "Recommended Specification"]
    hw_rows = [
        ["Processor (CPU)", "Dual-Core 1.6 GHz (x86_64 or ARM64)", "Quad-Core 2.4 GHz+ (Intel i5 / Apple M-series)"],
        ["Memory (RAM)", "4 GB RAM", "8 GB RAM or higher"],
        ["Storage Space", "200 MB free disk space", "1 GB free SSD space (for Python & Jupyter)"],
        ["Display Resolution", "1280 x 720 pixels", "1920 x 1080 pixels (Full HD for clear charts)"],
        ["Internet Access", "Not required for local execution", "Required only when running on Google Colab"],
    ]
    add_styled_table(doc, hw_headers, hw_rows, [1.80, 2.35, 2.35])

    # ==================== CHAPTER 6: SYSTEM DESIGN / FLOWCHART ====================
    add_chapter_heading(doc, "Chapter 6: System Design / Flowchart", bookmark_name="bm_ch6", page_break_before=True)
    add_chapter_objective(
        doc,
        "To present the end-to-end execution workflow, mathematical lap-time formulation, and Object-Oriented "
        "class hierarchy governing the simulator's architecture."
    )

    add_subheading(doc, "6.1 Architectural Overview")
    add_body_para(
        doc,
        "The simulator follows a clean four-stage execution pipeline paired with a decoupled Object-Oriented class "
        "design. First, the user (or automated demo harness) supplies pre-race parameters: circuit selection, "
        "driver/team identity, starting tyre compound, number of pit stops, and pit-lap replacement schedule. "
        "Second, the system validates these inputs and instantiates a Track object, PitStrategy objects, a user "
        "RaceCar, four AI rival RaceCar objects, and the orchestrating RaceSimulator engine. Third, the simulator "
        "iterates from Lap 1 through total_laps, invoking each car's run_lap() method, handling pit stops, sorting "
        "cars by cumulative race time, and logging lead changes. Finally, the simulator prints the full race "
        "classification table, announces the winner, and plots the Matplotlib race progression figure."
    )

    add_subheading(doc, "6.2 Mathematical Lap-Time Formulation")
    add_body_para(
        doc,
        "On every lap L, each RaceCar computes its individual lap duration (in seconds) using an additive physical "
        "approximation inspired by Heilmeier et al. [2]:"
    )
    add_blank_line(doc, size_pt=6)

    eq_p = doc.add_paragraph()
    configure_paragraph_format(eq_p, alignment=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.15)
    set_run_font(
        eq_p.add_run(
            "LapTime(L) = BaseLapTime + DriverPace + TyreDelta(age, wear) - FuelBurnBonus(L) + PitLoss(L)"
        ),
        BODY_FONT, size_pt=11.5, bold=True, color_rgb=(27, 38, 59)
    )
    add_blank_line(doc, size_pt=6)

    add_body_para(
        doc,
        "Here, TyreDelta(age, wear) is computed polymorphically by the active Tyre subclass using effective tyre "
        "age (age * track.wear_factor), combining initial grip offset, linear wear per lap, and a quadratic cliff "
        "penalty once effective age exceeds the compound's cliff threshold. FuelBurnBonus(L) linearly reduces lap "
        "time by up to 1.50 seconds by the final lap as fuel mass decreases, while PitLoss(L) adds the circuit's "
        "pit-stop time penalty only on scheduled pit laps."
    )

    add_subheading(doc, "6.3 System Flowchart and Class Hierarchy Diagram")
    add_body_para(
        doc,
        "Figure 6.1 illustrates both the sequential execution flowchart (Panel A) and the UML-style Object-Oriented "
        "class architecture highlighting inheritance, polymorphism, encapsulation, and composition relationships (Panel B)."
    )
    add_blank_line(doc, size_pt=6)

    img_p = doc.add_paragraph()
    configure_paragraph_format(img_p, alignment=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.15)
    img_p.add_run().add_picture(ASSET_FLOWCHART, width=Inches(6.4))

    cap_p = doc.add_paragraph()
    configure_paragraph_format(cap_p, alignment=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.15)
    set_run_font(
        cap_p.add_run("Figure 6.1: System Execution Flowchart (Left) and OOP Class Architecture (Right)."),
        BODY_FONT, size_pt=11, bold=True, italic=True
    )

    # ==================== CHAPTER 7: IMPLEMENTATION ====================
    add_chapter_heading(doc, "Chapter 7: Implementation", bookmark_name="bm_ch7", page_break_before=True)
    add_chapter_objective(
        doc,
        "To explain in detail how each core Object-Oriented Programming pillar—Classes, Objects, Abstraction, "
        "Inheritance, Polymorphism, Encapsulation, and Composition—is implemented in f1_strategy_simulator.py."
    )

    add_subheading(doc, "7.1 Classes and Objects")
    add_body_para(
        doc,
        "The application is organized around six domain classes: Tyre (abstract), SoftTyre, MediumTyre, HardTyre, "
        "PitStrategy, Track, RaceCar, and RaceSimulator. At runtime, concrete objects are created for the chosen "
        "circuit (e.g., Silverstone), five RaceCar instances (one user-configured car and four AI rival cars), "
        "their respective PitStrategy objects, and dynamically instantiated Tyre objects whenever cars start the "
        "race or perform pit stops via the create_tyre() factory helper."
    )

    add_subheading(doc, "7.2 Abstraction and Inheritance (Tyre Hierarchy)")
    add_body_para(
        doc,
        "Using Python's built-in abc module, Tyre inherits from ABC and declares get_lap_time_delta(self, tyre_age, "
        "wear_factor=1.0) with the @abstractmethod decorator. This enforces an architectural contract: no generic "
        "'Tyre' object can be instantiated directly, and every concrete compound subclass must implement its own "
        "degradation curve. Common attributes (name, color, base_grip_delta, wear_rate, cliff_lap) and shared "
        "utility methods (get_info(), __str__()) are defined once in Tyre and inherited by SoftTyre, MediumTyre, "
        "and HardTyre via super().__init__()."
    )

    add_subheading(doc, "7.3 Polymorphism (Compound-Specific Degradation)")
    add_body_para(
        doc,
        "Polymorphism allows RaceCar.run_lap() to invoke self._current_tyre.get_lap_time_delta(self._tyre_age, "
        "track.wear_factor) identically regardless of whether the car is currently fitted with Soft, Medium, or "
        "Hard rubber. Each subclass overrides this method with compound-specific physics summarized in Table 7.1."
    )
    add_blank_line(doc, size_pt=6)

    tyre_headers = ["Tyre Subclass", "Initial Pace Delta", "Linear Wear Rate", "Cliff Threshold (Eff. Laps)", "Post-Cliff Penalty Formula"]
    tyre_rows = [
        ["SoftTyre", "-0.95 s/lap", "0.095 s/lap", "14 laps", "+0.16 * (excess^2) s"],
        ["MediumTyre", "-0.35 s/lap", "0.052 s/lap", "26 laps", "+0.09 * (excess^2) s"],
        ["HardTyre", "+0.25 s/lap", "0.026 s/lap", "40 laps", "+0.05 * (excess^2) s"],
    ]
    add_styled_table(
        doc, tyre_headers, tyre_rows, [1.15, 1.25, 1.25, 1.35, 1.50],
        col_alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER,
                        WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER]
    )

    add_subheading(doc, "7.4 Encapsulation (RaceCar Telemetry Protection)")
    add_body_para(
        doc,
        "The RaceCar class encapsulates mutable race telemetry inside protected attributes prefixed with an "
        "underscore: _current_tyre, _tyre_age, _total_time, _lap_times, _cumulative_times, and _pit_laps_taken. "
        "External classes never mutate these variables directly. Instead, state transitions occur exclusively "
        "through validated methods: reset() initializes a clean race start, run_lap(lap_number, track) advances "
        "one lap and updates cumulative timing, and pit_stop(new_compound_name, lap_number) swaps the tyre object "
        "and resets _tyre_age to zero. Read-only accessor methods (get_total_time(), get_current_tyre(), "
        "get_lap_times(), get_cumulative_times(), get_pit_laps_taken()) return values or defensive list copies so "
        "external plotting code cannot corrupt internal car state."
    )

    add_subheading(doc, "7.5 Composition (PitStrategy, Track, and RaceSimulator)")
    add_body_para(
        doc,
        "Rather than forcing artificial inheritance hierarchies between unrelated concepts, the simulator relies "
        "heavily on 'has-a' composition:"
    )
    add_blank_line(doc, size_pt=4)
    add_bullet_para(
        doc, "RaceCar has a PitStrategy and a Tyre: ",
        "PitStrategy stores starting_tyre and a sorted dictionary of {pit_lap: next_tyre}, providing validate(), "
        "get_pit_compound(), and get_summary()."
    )
    add_bullet_para(
        doc, "RaceSimulator has a Track and a list of RaceCar objects: ",
        "Track encapsulates circuit length, base lap time, pit-stop time loss, wear multiplier, and "
        "get_fuel_burn_bonus(lap_number). RaceSimulator coordinates all cars across laps 1..N, records "
        "lap_leaders, lead_changes, position_history, and gap_to_leader_history, prints final standings, "
        "and renders the two-panel Matplotlib visualization."
    )

    add_subheading(doc, "7.6 Input Validation and Dual Execution Modes")
    add_body_para(
        doc,
        "Interactive setup is guarded by dedicated helper functions—ask_tyre_choice() and ask_int_in_range()—that "
        "reject misspelled compounds, non-numeric text, and out-of-range pit laps (enforcing 2 <= pit_lap < total_laps "
        "and strictly increasing lap numbers for 2-stop strategies). Additionally, run_demo_simulation() provides a "
        "deterministic, non-interactive entry point invoked via 'python3 f1_strategy_simulator.py --demo' or directly "
        "in Jupyter/Google Colab for effortless testing and reproducible screenshot generation."
    )

    # ==================== CHAPTER 8: SOURCE CODE ====================
    add_chapter_heading(doc, "Chapter 8: Source Code", bookmark_name="bm_ch8", page_break_before=True)
    add_chapter_objective(
        doc,
        "To present the complete, executable, and cleanly documented Python source code of "
        "f1_strategy_simulator.py synchronized with the accompanying Jupyter Notebook."
    )

    add_body_para(
        doc,
        "The full source code of f1_strategy_simulator.py is reproduced below in monospace Courier New font for "
        "complete transparency and viva verification."
    )
    add_blank_line(doc, size_pt=6)

    with open(SOURCE_FILE, "r", encoding="utf-8") as f:
        code_lines = f.read().splitlines()

    # Clean shaded monospace code block (single-cell table split into readable chunks so Word paginates cleanly)
    chunk_size = 45
    for start_idx in range(0, len(code_lines), chunk_size):
        chunk = code_lines[start_idx:start_idx + chunk_size]
        ctbl = doc.add_table(rows=1, cols=1)
        ctbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        ctbl.autofit = False
        ccell = ctbl.cell(0, 0)
        ccell.width = Inches(6.5)
        tcPr = ccell._tc.get_or_add_tcPr()
        tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="F8FAFC"/>'))
        tcPr.append(parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
            f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
            f'<w:left w:val="single" w:sz="10" w:space="0" w:color="475569"/>'
            f'<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
            f'</w:tcBorders>'
        ))
        set_cell_margins(ccell, top=70, bottom=70, left=120, right=100)

        for l_i, line in enumerate(chunk):
            cp = ccell.paragraphs[0] if l_i == 0 else ccell.add_paragraph()
            configure_paragraph_format(cp, alignment=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.15)
            line_num = f"{start_idx + l_i + 1:3d} | "
            r_num = cp.add_run(line_num)
            set_run_font(r_num, CODE_FONT, size_pt=9.5, bold=False, color_rgb=(100, 116, 139))
            r_code = cp.add_run(line)
            set_run_font(r_code, CODE_FONT, size_pt=9.5, bold=False, color_rgb=(15, 23, 42))

    # ==================== CHAPTER 9: OUTPUT SCREENSHOTS ====================
    add_chapter_heading(doc, "Chapter 9: Output Screenshots", bookmark_name="bm_ch9", page_break_before=True)
    add_chapter_objective(
        doc,
        "To present actual verified console output and graphical race progression charts captured from "
        "executing the simulator on the Silverstone Grand Prix scenario."
    )

    add_subheading(doc, "9.1 Console Output: Lap-by-Lap Leader Tracking and Final Standings")
    add_body_para(
        doc,
        "Figure 9.1 displays the live terminal output produced by executing 'python3 f1_strategy_simulator.py --demo' "
        "for the 52-lap Silverstone Grand Prix (Wear Factor: 1.20x, Pit Stop Loss: 21.0s). The output logs every "
        "lead change, pit-stop event, gap to second place, final classification table, and overall race winner."
    )
    add_blank_line(doc, size_pt=6)

    p_term = doc.add_paragraph()
    configure_paragraph_format(p_term, alignment=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.15)
    p_term.add_run().add_picture(ASSET_TERMINAL, width=Inches(6.45))

    p_tcap = doc.add_paragraph()
    configure_paragraph_format(p_tcap, alignment=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.15)
    set_run_font(
        p_tcap.add_run("Figure 9.1: Verified Terminal Output Showing Lap-by-Lap Leaders, Pit Events, and Final Winner."),
        BODY_FONT, size_pt=11, bold=True, italic=True
    )

    doc.add_page_break()
    add_subheading(doc, "9.2 Visual Race Progression Chart")
    add_body_para(
        doc,
        "Figure 9.2 shows the two-panel Matplotlib visualization generated by RaceSimulator.plot_race_progression(). "
        "The top panel traces each driver's cumulative time gap to the race leader (with leader at 0.0 seconds on top "
        "and circular markers denoting pit stops), while the bottom panel tracks lap-by-lap race positions from P1 to P5."
    )
    add_blank_line(doc, size_pt=6)

    p_ch = doc.add_paragraph()
    configure_paragraph_format(p_ch, alignment=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.15)
    p_ch.add_run().add_picture(ASSET_CHART, width=Inches(6.45))

    p_ccap = doc.add_paragraph()
    configure_paragraph_format(p_ccap, alignment=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.15)
    set_run_font(
        p_ccap.add_run("Figure 9.2: Cumulative Gap to Race Leader (Top) and Race Position Progression (Bottom) at Silverstone."),
        BODY_FONT, size_pt=11, bold=True, italic=True
    )

    # ==================== CHAPTER 10: RESULTS AND DISCUSSION ====================
    add_chapter_heading(doc, "Chapter 10: Results and Discussion", bookmark_name="bm_ch10", page_break_before=True)
    add_chapter_objective(
        doc,
        "To quantitatively analyze the simulated Silverstone Grand Prix standings and explain why the winning "
        "Medium-to-Hard one-stop strategy outperformed alternative one-stop and two-stop rival strategies."
    )

    add_subheading(doc, "10.1 Simulated Race Standings Summary")
    add_body_para(
        doc,
        "Table 10.1 summarizes the exact classification produced during the 52-lap Silverstone Grand Prix demo run "
        "(Base Lap Time: 89.0s, Pit Loss: 21.0s, High Tyre Wear Factor: 1.20x), featuring 7 lead changes across five "
        "distinct strategies."
    )
    add_blank_line(doc, size_pt=6)

    res_headers = ["Pos", "Driver (Team)", "Strategy", "Total Time", "Gap to Winner"]
    res_rows = [
        ["P1", "Alex Mercer * (Apex GP)", "Medium -> Hard (L21)", "1:17:09.692", "WINNER"],
        ["P2", "Max Verstappen (Red Bull)", "Soft -> Hard (L14)", "1:17:11.295", "+1.603s"],
        ["P3", "Lando Norris (McLaren)", "Hard -> Soft (L37)", "1:17:12.383", "+2.691s"],
        ["P4", "Charles Leclerc (Ferrari)", "Medium -> Hard (L28)", "1:17:19.629", "+9.937s"],
        ["P5", "Lewis Hamilton (Ferrari)", "Soft -> Med (L14) -> Soft (L33)", "1:17:32.105", "+22.413s"],
    ]
    add_styled_table(
        doc, res_headers, res_rows, [0.55, 1.85, 1.95, 1.10, 1.05],
        col_alignments=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT,
                        WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT]
    )

    add_subheading(doc, "10.2 Stint-by-Stint Strategic Analysis")
    add_body_para(
        doc,
        "At Silverstone, the elevated circuit wear multiplier (1.20x) compresses each compound's real-lap cliff "
        "window: Soft tyres hit their cliff after approximately 11.7 real laps (14 / 1.20), Medium tyres after "
        "21.7 laps (26 / 1.20), and Hard tyres after 33.3 laps (40 / 1.20). Analyzing each competitor's stints "
        "explains the exact finishing order:"
    )
    add_blank_line(doc, size_pt=6)

    add_bullet_para(
        doc, "Why Alex Mercer Won (Medium -> Hard on Lap 21): ",
        "Alex Mercer executed the mathematically balanced one-stop window. Running 21 laps on Mediums maximized "
        "stint length immediately prior to the 21.7-lap Medium cliff, avoiding any quadratic degradation penalty. "
        "Switching to Hard tyres on Lap 21 left a 31-lap closing stint—comfortably inside the 33.3-lap Hard cliff. "
        "Despite dropping temporarily to P5 right after pitting, Mercer maintained steady low-wear lap times as "
        "rivals' tyres faded, overtaking Max Verstappen on Lap 51 to win by 1.603 seconds."
    )
    add_bullet_para(
        doc, "Why Max Verstappen Finished P2 (+1.603s, Soft -> Hard on Lap 14): ",
        "Verstappen enjoyed faster base pace (-0.18s/lap vs. Mercer's -0.16s/lap) and led Laps 1–13 on Softs as "
        "well as Laps 37–50 on Hards. However, pitting on Lap 14 forced a 38-lap Hard stint—exceeding the 33.3-lap "
        "Hard cliff across Laps 48–52. Those final five degraded laps surrendered his lead to Mercer on Lap 51."
    )
    add_bullet_para(
        doc, "Why Lando Norris Finished P3 (+2.691s, Hard -> Soft on Lap 37): ",
        "Norris's reverse overcut strategy vaulted him to P1 during mid-race pit cycles (Laps 28–30 and 33–36), "
        "and his final Soft stint closed rapidly on the leaders. Yet stretching his opening Hard stint to 37 laps "
        "and his closing Soft stint to 15 laps triggered cliff penalties at the tail end of both stints."
    )
    add_bullet_para(
        doc, "Why Pit-Window Timing Cost Charles Leclerc P4 (+9.937s, Medium -> Hard on Lap 28): ",
        "Notably, Leclerc used the exact same Medium -> Hard compound sequence as the winner, proving that pit-lap "
        "timing is just as decisive as compound selection. Staying out until Lap 28 pushed his Medium tyres 6.3 laps "
        "past Silverstone's cliff, incurring severe quadratic time loss on Laps 22–28."
    )
    add_bullet_para(
        doc, "Why Lewis Hamilton's Two-Stop Finished P5 (+22.413s, Soft -> Medium -> Soft): ",
        "Hamilton avoided major early degradation and briefly took the lead on Lap 31, but incurring a second "
        "21.0-second pit-lane penalty on Lap 33 plus running 19 laps on his final Soft set (well past the 11.7-lap "
        "Soft cliff, clearly visible in Figure 9.2 on Laps 48–52) left him 22.413 seconds behind the winner."
    )

    # ==================== CHAPTER 11: CONCLUSION ====================
    add_chapter_heading(doc, "Chapter 11: Conclusion", bookmark_name="bm_ch11", page_break_before=True)
    add_chapter_objective(
        doc,
        "To summarize the project's technical accomplishments, verification outcomes, and software engineering "
        "learning takeaways."
    )

    add_body_para(
        doc,
        "The 'Formula 1 Pre-Race Strategy Simulator Using Object-Oriented Python' successfully demonstrates how "
        "fundamental Object-Oriented Programming principles can be applied to construct a realistic, interactive, "
        "and visually informative motorsport simulation using clean, beginner-accessible Python code. All mandatory "
        "OOP pillars—Abstraction and Inheritance through the Tyre(ABC) class hierarchy, Polymorphism through "
        "compound-specific get_lap_time_delta() overrides, Encapsulation inside RaceCar, and Composition uniting "
        "PitStrategy, Track, and RaceSimulator—operate seamlessly together."
    )
    add_blank_line(doc, size_pt=10)
    add_body_para(
        doc,
        "Both synchronized deliverables (f1_strategy_simulator.py and f1_strategy_simulator.ipynb) executed cleanly "
        "with zero runtime errors across automated demo testing and interactive CLI input verification. The "
        "Silverstone Grand Prix evaluation confirmed that the simulator reproduces authentic F1 strategic trade-offs: "
        "balancing compound grip, circuit wear severity, quadratic tyre cliffs, fuel burn progression, and pit-lane "
        "time loss to distinguish optimal strategies from suboptimal pit timing."
    )

    # ==================== CHAPTER 12: FUTURE ENHANCEMENTS ====================
    add_chapter_heading(doc, "Chapter 12: Future Enhancements", bookmark_name="bm_ch12", page_break_before=True)
    add_chapter_objective(
        doc,
        "To outline practical engineering extensions that can elevate this foundational OOP simulator into a "
        "stochastic, multi-variable motorsport strategy workbench."
    )

    add_body_para(
        doc,
        "Because the simulator is structured around decoupled classes and polymorphic interfaces, several advanced "
        "features can be added cleanly without rewriting core simulation logic:"
    )
    add_blank_line(doc, size_pt=8)

    enhancements = [
        ("Stochastic Safety Car and Virtual Safety Car (VSC) Events: ",
         "Introduce probabilistic yellow-flag windows using Python's random module that reduce pit-stop time loss "
         "by 35–45%, enabling opportunistic 'free pit stop' decisions similar to Heilmeier et al. [3]."),
        ("Dynamic Weather and Wet-Weather Tyre Subclasses: ",
         "Extend the abstract Tyre hierarchy with IntermediateTyre and FullWetTyre subclasses triggered by simulated "
         "track wetness profiles, showcasing the Open-Closed Principle of OOP."),
        ("Traffic, Dirty Air, and Undercut/Overcut Overtaking Physics: ",
         "Model aerodynamic wake penalties when a faster car trails within 1.0 second of a slower rival, along with "
         "circuit-specific overtaking difficulty thresholds (e.g., high difficulty at Monaco vs. low at Monza)."),
        ("Automated Strategy Optimizer: ",
         "Add a grid-search or heuristic optimizer that evaluates candidate 1-stop and 2-stop lap windows before "
         "the race and recommends the mathematically fastest pre-race strategy for any chosen circuit."),
        ("Interactive Web Dashboard / GUI: ",
         "Wrap the existing RaceSimulator engine inside a lightweight Streamlit or Flask web interface with sliders "
         "for pit laps and live animated lap-by-lap telemetry replay."),
    ]
    for pref, body in enhancements:
        add_bullet_para(doc, pref, body)
        add_blank_line(doc, size_pt=4)

    # ==================== REFERENCES ====================
    add_chapter_heading(doc, "References", bookmark_name="bm_refs", page_break_before=True)

    refs = [
        '[1] J. Bekker and W. Lotz, "Planning Formula One race strategies using discrete-event simulation," Journal of the Operational Research Society, vol. 60, no. 7, pp. 952–961, Jul. 2009.',
        '[2] A. Heilmeier, M. Graf, and M. Lienkamp, "A Race Simulation for Race Strategy Decisions in Circuit Motorsports," in Proc. 21st IEEE International Conference on Intelligent Transportation Systems (ITSC), Maui, HI, USA, Nov. 2018, pp. 2986–2993.',
        '[3] A. Heilmeier, M. Graf, J. Betz, and M. Lienkamp, "Application of Monte Carlo Methods to Consider Probabilistic Effects in a Race Simulation for Circuit Motorsport," Applied Sciences, vol. 10, no. 12, Art. no. 4229, Jun. 2020.',
        '[4] H. B. Pacejka, Tire and Vehicle Dynamics, 3rd ed. Oxford, U.K.: Butterworth-Heinemann, 2012.',
        '[5] B. P. Zeigler, A. Muzy, and E. Kofman, Theory of Modeling and Simulation: Discrete Event and Iterative System Computational Foundations, 3rd ed. London, U.K.: Academic Press, 2018.',
    ]
    for ref in refs:
        p = doc.add_paragraph()
        configure_paragraph_format(p, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing=1.15)
        p.paragraph_format.left_indent = Inches(0.35)
        p.paragraph_format.first_line_indent = Inches(-0.35)
        set_run_font(p.add_run(ref), BODY_FONT, size_pt=12, bold=False)
        add_blank_line(doc, size_pt=6)


# ==============================================================================
# MAIN BUILD ENTRYPOINT
# ==============================================================================

def generate_report():
    """Verify assets and build the complete submission-ready .docx AAT report."""
    for path in (SOURCE_FILE, ASSET_FLOWCHART, ASSET_TERMINAL, ASSET_CHART):
        if not os.path.exists(path):
            raise FileNotFoundError(f"Required input asset not found: {path}")

    doc = Document()
    configure_global_styles(doc)
    enable_update_fields_on_open(doc)

    # Section 0: Cover Page, Boxed Certificate, Acknowledgement (No header/footer/page numbers)
    build_preliminary_pages(doc)

    # Section 1: Table of Contents (No header/footer text; bottom-center Roman i, ii, ...)
    build_toc_section(doc)

    # Section 2: Main Chapters 1..12 + References (Top-right project name, bottom-left dept, bottom-right Arabic 1..)
    setup_main_report_section(doc)
    build_main_chapters(doc)

    doc.save(OUTPUT_DOCX)
    print(f"Successfully generated: {OUTPUT_DOCX} ({os.path.getsize(OUTPUT_DOCX):,} bytes)")


if __name__ == "__main__":
    generate_report()

