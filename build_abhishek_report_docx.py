import os
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

SITE = os.path.abspath("abhishek_resume_website")
SHOTS = os.path.join(SITE, "screenshots")
OUT_DOCX = os.path.abspath("Abhishek_Nagoor_Web_Technologies_Report.docx")

NAVY = RGBColor(20, 33, 61)
BLUE = RGBColor(30, 58, 138)
MAROON = RGBColor(153, 27, 27)
DARK = RGBColor(30, 41, 59)
MUTED = RGBColor(100, 116, 139)


def shade(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_fill}"/>'))


def cell_margins(cell, top=80, bottom=80, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    ))


def table_borders(table, color="CBD5E1", sz="6", val="single"):
    tblPr = table._tbl.tblPr
    tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    ))


def cell_border_dashed(cell, color="94A3B8", sz="8"):
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="dashed" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="dashed" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="dashed" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="dashed" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tcBorders>'
    ))


def add_page_number_field(paragraph):
    run = paragraph.add_run("Page ")
    run.font.name = "Arial"
    run.font.size = Pt(8)
    run.font.color.rgb = MUTED
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r = paragraph.add_run()
    r.font.name = "Arial"
    r.font.size = Pt(8)
    r.font.bold = True
    r.font.color.rgb = NAVY
    r._r.append(fld_begin)
    r._r.append(instr)
    r._r.append(fld_sep)
    r._r.append(fld_end)


def add_para(doc, text="", size=10.5, bold=False, italic=False, color=DARK,
             align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=4, line_spacing=1.18, font="Arial"):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line_spacing
    if text:
        r = p.add_run(text)
        r.font.name = font
        r.font.size = Pt(size)
        r.bold = bold
        r.italic = italic
        r.font.color.rgb = color
    return p


def add_heading_bar(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pPr.append(parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="12" w:space="3" w:color="14213D"/>'
        f'</w:pBdr>'
    ))
    r = p.add_run(text)
    r.font.name = "Arial"
    r.font.size = Pt(13)
    r.bold = True
    r.font.color.rgb = NAVY
    return p


def add_subhead(doc, text):
    return add_para(doc, text, size=11, bold=True, color=BLUE, before=8, after=3)


def add_bullet(doc, text):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(2.5)
    p.paragraph_format.line_spacing = 1.15
    r = p.add_run(text)
    r.font.name = "Arial"
    r.font.size = Pt(10)
    r.font.color.rgb = DARK
    return p


def add_code_block(doc, code_text, title=None):
    if title:
        p = add_para(doc, title, size=10.5, bold=True, color=BLUE, before=8, after=3)
        p.paragraph_format.keep_with_next = True
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(6.9)
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.9)
    shade(cell, "F8FAFC")
    cell_margins(cell, top=90, bottom=90, left=130, right=130)
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'<w:left w:val="single" w:sz="18" w:space="0" w:color="14213D"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'</w:tcBorders>'
    ))
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.05
    r = p.add_run(code_text.rstrip())
    r.font.name = "Consolas"
    r.font.size = Pt(7.5)
    r.font.color.rgb = RGBColor(15, 23, 42)
    add_para(doc, "", size=4, before=0, after=3)


def add_placeholder_slot(doc, heading, instructions, height_inches=1.9, width_inches=6.6):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(width_inches)
    c = tbl.cell(0, 0)
    c.width = Inches(width_inches)
    c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    shade(c, "F8FAFC")
    cell_border_dashed(c, color="64748B", sz="8")
    cell_margins(c, top=120, bottom=120, left=180, right=180)
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:trHeight {nsdecls("w")} w:val="{int(height_inches * 1440)}" w:hRule="atLeast"/>'))
    p = c.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = p.add_run(heading + "\n")
    r1.font.name = "Arial"
    r1.font.size = Pt(10)
    r1.bold = True
    r1.font.color.rgb = BLUE
    r2 = p.add_run(instructions)
    r2.font.name = "Arial"
    r2.font.size = Pt(8.5)
    r2.italic = True
    r2.font.color.rgb = MUTED


def add_framed_screenshot(doc, img_name, width_in=6.5, caption=""):
    path = os.path.join(SHOTS, img_name)
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(width_in + 0.16)
    c = tbl.cell(0, 0)
    c.width = Inches(width_in + 0.16)
    shade(c, "FFFFFF")
    cell_margins(c, top=45, bottom=45, left=45, right=45)
    table_borders(tbl, color="94A3B8", sz="6")
    p = c.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.add_run().add_picture(path, width=Inches(width_in))
    if caption:
        add_para(doc, caption, size=9, italic=True, color=MUTED,
                 align=WD_ALIGN_PARAGRAPH.CENTER, before=3, after=8)


def build():
    doc = Document()

    sec = doc.sections[0]
    sec.page_width = Inches(8.27)
    sec.page_height = Inches(11.69)
    sec.top_margin = Inches(0.68)
    sec.bottom_margin = Inches(0.68)
    sec.left_margin = Inches(0.68)
    sec.right_margin = Inches(0.68)
    sec.different_first_page_header_footer = True

    hp = sec.header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hp._p.get_or_add_pPr().append(parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="3" w:color="14213D"/></w:pBdr>'
    ))
    hr = hp.add_run("WEB TECHNOLOGIES ASSIGNMENT REPORT  |  ABHISHEK NAGOOR (2AV25CS400)")
    hr.font.name = "Arial"
    hr.font.size = Pt(8)
    hr.font.bold = True
    hr.font.color.rgb = NAVY

    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fp._p.get_or_add_pPr().append(parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:top w:val="single" w:sz="4" w:space="3" w:color="CBD5E1"/></w:pBdr>'
    ))
    fr = fp.add_run("Dept. of CSE, AGMRCET – Varur   |   ")
    fr.font.name = "Arial"
    fr.font.size = Pt(8)
    fr.font.color.rgb = MUTED
    add_page_number_field(fp)

    # =========================================================================
    # PAGE 1: COVER PAGE
    # =========================================================================
    add_para(doc, "VISVESVARAYA TECHNOLOGICAL UNIVERSITY", size=15, bold=True, color=NAVY,
             align=WD_ALIGN_PARAGRAPH.CENTER, before=12, after=2)
    add_para(doc, "BELAGAVI – 590018", size=12, bold=True, color=BLUE,
             align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=12)

    add_placeholder_slot(doc, "[Insert VTU Belagavi Emblem PNG Here]",
                         "In Word: delete this box and paste the official VTU logo (approx. 1.2\" × 1.2\").",
                         height_inches=1.1, width_inches=2.6)

    add_para(doc, "A.G.M RURAL COLLEGE OF ENGINEERING AND TECHNOLOGY", size=13, bold=True, color=MAROON,
             align=WD_ALIGN_PARAGRAPH.CENTER, before=16, after=2)
    add_para(doc, "VARUR (HUBBALLI) – 581207", size=10.5, bold=True, color=DARK,
             align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=2)
    add_para(doc, "(Approved by AICTE, New Delhi, affiliated to VTU Belagavi & Accredited by NAAC with “B++” Grade)",
             size=8.8, italic=True, color=MUTED, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=12)

    add_placeholder_slot(doc, "[Insert AGMRCET College Logo PNG Here]",
                         "In Word: delete this box and paste the official AGMRCET gear emblem (approx. 1.2\" × 1.2\").",
                         height_inches=1.1, width_inches=2.8)

    add_para(doc, "BACHELOR OF ENGINEERING IN", size=11.5, bold=True, color=DARK,
             align=WD_ALIGN_PARAGRAPH.CENTER, before=16, after=2)
    add_para(doc, "COMPUTER SCIENCE AND ENGINEERING", size=13, bold=True, color=NAVY,
             align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=16)

    tbox = doc.add_table(rows=2, cols=1)
    tbox.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbox.autofit = False
    tbox.columns[0].width = Inches(6.2)
    c0, c1 = tbox.cell(0, 0), tbox.cell(1, 0)
    c0.width = c1.width = Inches(6.2)
    shade(c0, "14213D")
    shade(c1, "F8FAFC")
    cell_margins(c0, top=110, bottom=90, left=150, right=150)
    cell_margins(c1, top=110, bottom=110, left=150, right=150)
    table_borders(tbox, color="14213D", sz="12")
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r0 = p0.add_run("PROGRAMMING ASSIGNMENT REPORT ON")
    r0.font.name = "Arial"; r0.font.size = Pt(11.5); r0.bold = True; r0.font.color.rgb = RGBColor(252, 163, 17)
    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = p1.add_run("WEB TECHNOLOGIES\n")
    r1.font.name = "Arial"; r1.font.size = Pt(20); r1.bold = True; r1.font.color.rgb = NAVY
    r1b = p1.add_run("Design and Development of a Personal Resume and Bio-data Website")
    r1b.font.name = "Arial"; r1b.font.size = Pt(10); r1b.italic = True; r1b.font.color.rgb = MUTED

    add_para(doc, "Submitted by", size=11, bold=True, color=DARK,
             align=WD_ALIGN_PARAGRAPH.CENTER, before=18, after=6)

    stu_tbl = doc.add_table(rows=2, cols=2)
    stu_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    stu_tbl.autofit = False
    stu_tbl.columns[0].width = Inches(3.1)
    stu_tbl.columns[1].width = Inches(3.1)
    table_borders(stu_tbl, color="14213D", sz="8")
    for ri, (left_txt, right_txt) in enumerate([
        ("NAME: ABHISHEK NAGOOR", "USN: 2AV25CS400"),
        ("Email: abhisheknagoor@gmail.com", "GitHub: abhisheknagoor-cyber"),
    ]):
        for ci, txt in enumerate([left_txt, right_txt]):
            cell = stu_tbl.cell(ri, ci)
            cell.width = Inches(3.1)
            shade(cell, "F1F5F9" if ri == 0 else "FFFFFF")
            cell_margins(cell, top=80, bottom=80, left=110, right=110)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(txt)
            r.font.name = "Arial"
            r.font.size = Pt(10.5 if ri == 0 else 9.5)
            r.bold = (ri == 0)
            r.font.color.rgb = NAVY if ri == 0 else DARK

    add_para(doc, "Under the guidance of", size=10.5, italic=True, color=MUTED,
             align=WD_ALIGN_PARAGRAPH.CENTER, before=20, after=2)
    add_para(doc, "Mrs. Jyothi Jawai, Industry Expert", size=11.5, bold=True, color=NAVY,
             align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=22)

    add_para(doc, "DEPARTMENT OF COMPUTER SCIENCE AND ENGINEERING", size=11, bold=True, color=MAROON,
             align=WD_ALIGN_PARAGRAPH.CENTER, before=6, after=3)
    add_para(doc, "Academic Year 2026–2027", size=11, bold=True, color=DARK,
             align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=0)

    doc.add_page_break()

    # =========================================================================
    # PAGE 2: DECLARATION
    # =========================================================================
    add_para(doc, "DECLARATION", size=16, bold=True, color=NAVY,
             align=WD_ALIGN_PARAGRAPH.CENTER, before=40, after=18)
    add_para(
        doc,
        "I hereby declare that this programming assignment entitled "
        "\"Design and Development of a Personal Resume and Bio-data Website Using HTML, CSS, JavaScript and jQuery\" "
        "is completed by me as part of my academic programming assignment.",
        size=11.5, color=DARK, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=10, after=12, line_spacing=1.5
    )
    add_para(
        doc,
        "I further declare that the information and work presented in this report are true to the best of my knowledge.",
        size=11.5, color=DARK, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=40, line_spacing=1.5
    )

    dec_tbl = doc.add_table(rows=4, cols=2)
    dec_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dec_tbl.autofit = False
    dec_tbl.columns[0].width = Inches(1.8)
    dec_tbl.columns[1].width = Inches(3.8)
    table_borders(dec_tbl, color="CBD5E1", sz="6")
    for ri, (k, v) in enumerate([
        ("Student Name", "Abhishek Nagoor"),
        ("USN", "2AV25CS400"),
        ("Date", "___________________________"),
        ("Signature", "___________________________"),
    ]):
        c0, c1 = dec_tbl.cell(ri, 0), dec_tbl.cell(ri, 1)
        c0.width, c1.width = Inches(1.8), Inches(3.8)
        shade(c0, "F1F5F9")
        cell_margins(c0, 100, 100, 140, 140)
        cell_margins(c1, 100, 100, 140, 140)
        r0 = c0.paragraphs[0].add_run(k)
        r0.font.name = "Arial"; r0.font.size = Pt(11); r0.bold = True; r0.font.color.rgb = NAVY
        r1 = c1.paragraphs[0].add_run(v)
        r1.font.name = "Arial"; r1.font.size = Pt(11); r1.font.color.rgb = DARK

    doc.add_page_break()

    # =========================================================================
    # PAGE 3: CONTENTS
    # =========================================================================
    add_para(doc, "CONTENTS", size=16, bold=True, color=NAVY,
             align=WD_ALIGN_PARAGRAPH.CENTER, before=18, after=14)

    toc_tbl = doc.add_table(rows=11, cols=3)
    toc_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    toc_tbl.autofit = False
    widths = [0.9, 4.7, 1.1]
    for i, w in enumerate(widths):
        toc_tbl.columns[i].width = Inches(w)
    table_borders(toc_tbl, color="CBD5E1", sz="6")
    for ci, h in enumerate(["SL. NO", "TOPICS", "SECTION / PAGE"]):
        cell = toc_tbl.cell(0, ci)
        cell.width = Inches(widths[ci])
        shade(cell, "14213D")
        cell_margins(cell, 90, 90, 110, 110)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci != 1 else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(h)
        r.font.name = "Arial"; r.font.size = Pt(10); r.bold = True; r.font.color.rgb = RGBColor(255, 255, 255)
    for ri, (sn, topic, pg) in enumerate([
        ("1", "Aim", "Sec. 1"),
        ("2", "Objectives of the Assignment", "Sec. 2"),
        ("3", "Software Requirements", "Sec. 3"),
        ("4", "Introduction", "Sec. 4"),
        ("5", "Procedure", "Sec. 5"),
        ("6", "Source Code (HTML, CSS, JavaScript & jQuery)", "Sec. 6"),
        ("7", "Output Screenshots", "Sec. 7"),
        ("8", "Cloud Hosting Details (GitHub Pages)", "Sec. 8"),
        ("9", "Result", "Sec. 9"),
        ("10", "Conclusion", "Sec. 10"),
    ], start=1):
        for ci, val in enumerate([sn, topic, pg]):
            cell = toc_tbl.cell(ri, ci)
            cell.width = Inches(widths[ci])
            shade(cell, "F8FAFC" if ri % 2 == 0 else "FFFFFF")
            cell_margins(cell, 80, 80, 110, 110)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci != 1 else WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(val)
            r.font.name = "Arial"; r.font.size = Pt(10); r.bold = (ci == 0); r.font.color.rgb = DARK

    add_para(
        doc,
        "Note: Section labels remain accurate even after inserting logos, remaining academic details, and live GitHub "
        "screenshots in Word. You may update the right column to exact page numbers right before printing.",
        size=8.8, italic=True, color=MUTED, align=WD_ALIGN_PARAGRAPH.LEFT, before=10, after=4
    )

    doc.add_page_break()

    # =========================================================================
    # SECTIONS 1–5
    # =========================================================================
    add_heading_bar(doc, "1. AIM")
    add_para(
        doc,
        "To design and develop a multi-page personal website containing Resume and Bio-data details using appropriate "
        "HTML elements and attractive CSS styling, along with JavaScript and jQuery for interactivity, and to host "
        "the completed website on a cloud platform using GitHub Pages.",
        size=10.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, after=8
    )

    add_heading_bar(doc, "2. OBJECTIVES OF THE ASSIGNMENT")
    add_para(doc, "The main objectives of this programming assignment are:", size=10.5, after=3)
    for obj in [
        "To understand the fundamentals of HTML5 and web page development.",
        "To design and structure a clean multi-page personal website.",
        "To create a Resume page displaying educational qualifications, technical skills, projects, and career objectives.",
        "To present personal/bio-data and contact information clearly.",
        "To apply CSS3 for attractive presentation, print formatting, and responsive web design.",
        "To implement JavaScript and jQuery for interactive functionality (including Resume printing).",
        "To establish seamless navigation across multiple web pages.",
        "To host the completed website on a cloud platform using GitHub Pages.",
    ]:
        add_bullet(doc, obj)

    add_heading_bar(doc, "3. SOFTWARE REQUIREMENTS")
    sw_tbl = doc.add_table(rows=9, cols=2)
    sw_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    sw_tbl.autofit = False
    sw_tbl.columns[0].width = Inches(2.4)
    sw_tbl.columns[1].width = Inches(4.4)
    table_borders(sw_tbl, color="CBD5E1", sz="6")
    for ci, h in enumerate(["Software / Technology", "Purpose"]):
        cell = sw_tbl.cell(0, ci)
        cell.width = Inches(2.4 if ci == 0 else 4.4)
        shade(cell, "14213D")
        cell_margins(cell, 70, 70, 110, 110)
        r = cell.paragraphs[0].add_run(h)
        r.font.name = "Arial"; r.font.size = Pt(10); r.bold = True; r.font.color.rgb = RGBColor(255, 255, 255)
    for ri, (sw, purp) in enumerate([
        ("HTML5", "Structure and semantic layout of web pages"),
        ("CSS3", "Styling, responsive layout, and print formatting"),
        ("JavaScript", "Client-side interactivity (Resume print function)"),
        ("jQuery", "Simplified DOM operations and document-ready handling"),
        ("Visual Studio Code", "Writing and editing source code files"),
        ("Google Chrome", "Testing and previewing the website"),
        ("GitHub / GitHub Pages", "Version control and cloud hosting platform"),
        ("Internet Connection", "Accessing jQuery CDN and deploying to GitHub Pages"),
    ], start=1):
        for ci, val in enumerate([sw, purp]):
            cell = sw_tbl.cell(ri, ci)
            cell.width = Inches(2.4 if ci == 0 else 4.4)
            shade(cell, "F8FAFC" if ri % 2 == 0 else "FFFFFF")
            cell_margins(cell, 60, 60, 110, 110)
            r = cell.paragraphs[0].add_run(val)
            r.font.name = "Arial"; r.font.size = Pt(9.8); r.bold = (ci == 0); r.font.color.rgb = DARK

    add_subhead(doc, "Hardware Requirements")
    for hw in ["Computer or Laptop", "Minimum 4 GB RAM", "Internet connectivity", "Keyboard and mouse"]:
        add_bullet(doc, hw)

    doc.add_page_break()

    add_heading_bar(doc, "4. INTRODUCTION")
    add_para(
        doc,
        "A personal website is an online platform used to present an individual's personal details, educational qualifications, "
        "technical skills, projects, and professional information. In this project, a multi-page personal portfolio and resume "
        "website is developed using HTML5, CSS3, JavaScript, and jQuery.",
        size=10.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, after=6
    )
    add_para(doc, "The website consists of three main interconnected pages:", size=10.5, after=3)
    add_bullet(doc, "Home Page (index.html) – Welcome banner, personal introduction, and quick navigation buttons.")
    add_bullet(doc, "Resume Page (resume.html) – Personal profile, career objective, educational qualifications table, technical skills, academic projects, personal strengths, declaration, and Print Resume button.")
    add_bullet(doc, "Contact Page (contact.html) – Contact details card displaying email, phone, location, and clickable GitHub profile link.")
    add_para(
        doc,
        "HTML5 defines the structure of each page. CSS3 provides attractive colors, responsive layouts, typography, card shadows, "
        "and dedicated A4 print styling. JavaScript and jQuery add client-side interactivity. Finally, the project is prepared for "
        "deployment on GitHub Pages so users can access it online through a public URL.",
        size=10.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=4, after=8
    )

    add_heading_bar(doc, "5. PROCEDURE")
    add_para(doc, "The following steps are followed to develop and host the website:", size=10.5, after=4)

    add_subhead(doc, "Step 1: Create Project Folder Structure")
    add_para(doc, "Create a folder named Resume-Website with the following files and subdirectories:", size=10, after=3)
    add_code_block(doc, (
        "Resume-Website/\n"
        "├── index.html\n"
        "├── resume.html\n"
        "├── contact.html\n"
        "├── css/\n"
        "│   └── style.css\n"
        "└── js/\n"
        "    └── script.js"
    ))

    for st_title, st_body in [
        ("Step 2: Develop the Home Page",
         "Create index.html using HTML5 semantic elements. Add the website logo, navigation menu (Home, Resume, Contact), personal introduction hero section, and action buttons linking to the Resume and Contact pages."),
        ("Step 3: Develop the Resume Page",
         "Create resume.html containing the personal header, career objective, educational qualifications table, technical skills, academic projects, personal strengths, declaration, and a Print Resume button."),
        ("Step 4: Develop the Contact Page",
         "Create contact.html with a clean card displaying email (abhisheknagoor@gmail.com), phone (7975631811), location (Hubballi, Karnataka), and a clickable link to the GitHub profile (https://github.com/abhisheknagoor-cyber)."),
        ("Step 5: Apply CSS Styling",
         "Create css/style.css. Apply colors, typography, margins, padding, borders, card shadows, table formatting, hover effects, responsive media queries, and @media print rules for clean A4 resume printing."),
        ("Step 6: Implement JavaScript and jQuery",
         "Create js/script.js. Implement the printResume() function using window.print() and initialize the page with jQuery $(document).ready()."),
        ("Step 7: Test the Website",
         "Open index.html in Google Chrome. Verify navigation links, layout responsiveness across screen sizes, the Print Resume button, and the external GitHub profile link."),
        ("Step 8: Host the Website on GitHub Pages",
         "Sign in to GitHub (https://github.com/abhisheknagoor-cyber), create a new public repository named resume-biodata, upload all HTML/CSS/JS files, open Settings → Pages, choose Deploy from a branch (main, /(root)), click Save, and open the published URL."),
    ]:
        add_subhead(doc, st_title)
        add_para(doc, st_body, size=10, align=WD_ALIGN_PARAGRAPH.JUSTIFY, after=3)

    doc.add_page_break()

    # =========================================================================
    # SECTION 6: SOURCE CODE
    # =========================================================================
    add_heading_bar(doc, "6. SOURCE CODE")
    for title, rel_path in [
        ("6.1 Home Page – index.html", "index.html"),
        ("6.2 Resume Page – resume.html", "resume.html"),
        ("6.3 Contact Page – contact.html", "contact.html"),
        ("6.4 CSS Styling – css/style.css", os.path.join("css", "style.css")),
        ("6.5 JavaScript and jQuery – js/script.js", os.path.join("js", "script.js")),
    ]:
        with open(os.path.join(SITE, rel_path), "r", encoding="utf-8") as f:
            code = f.read()
        add_code_block(doc, code, title=title)

    doc.add_page_break()

    # =========================================================================
    # SECTION 7: OUTPUT SCREENSHOTS
    # =========================================================================
    add_heading_bar(doc, "7. OUTPUT SCREENSHOTS")
    add_para(
        doc,
        "The following outputs were generated directly by rendering Abhishek Nagoor's website files "
        "(abhishek_resume_website/) in Google Chrome.",
        size=10, after=8
    )

    add_subhead(doc, "7.1 Home Page Output (index.html)")
    add_framed_screenshot(
        doc, "01_home.png", width_in=6.5,
        caption="Fig 7.1: Home page displaying navigation bar, introduction for Abhishek Nagoor, and action buttons."
    )

    add_subhead(doc, "7.2 Resume Page Output – Header & Education (resume.html)")
    add_framed_screenshot(
        doc, "02_resume_top.png", width_in=6.5,
        caption="Fig 7.2(a): Top section of the Resume page showing personal header, career objective, and education table."
    )

    doc.add_page_break()

    add_subhead(doc, "7.2 (contd.) Complete Resume Page Output (resume.html)")
    add_framed_screenshot(
        doc, "02_resume_full.png", width_in=5.35,
        caption="Fig 7.2(b): Full-page view of the Resume page including Diploma (Polytechnic, Bengaluru – 2024, 75%), skills, projects, strengths, declaration, and Print Resume button."
    )

    doc.add_page_break()

    add_subhead(doc, "7.3 Contact Page Output (contact.html)")
    add_framed_screenshot(
        doc, "03_contact.png", width_in=6.5,
        caption="Fig 7.3: Contact page displaying abhisheknagoor@gmail.com, phone 7975631811, Hubballi, and clickable GitHub Profile link (https://github.com/abhisheknagoor-cyber)."
    )

    add_subhead(doc, "7.4 GitHub Profile Open Output")
    add_placeholder_slot(
        doc,
        "[Paste Screenshot: Contact Page + Open GitHub Profile Side-by-Side]",
        "After opening contact.html in Chrome and clicking 'GitHub Profile', capture a screenshot showing\n"
        "https://github.com/abhisheknagoor-cyber open in the browser and replace this box.",
        height_inches=1.85, width_inches=6.6
    )

    add_para(doc, "", size=4, after=6)
    add_subhead(doc, "7.5 Hosted Website Output (GitHub Pages)")
    add_placeholder_slot(
        doc,
        "[Paste Screenshot: GitHub Pages Deployment Settings]",
        "After pushing files to github.com/abhisheknagoor-cyber/resume-biodata and enabling Pages\n"
        "(Branch: main, Folder: /(root)), capture the 'Your site is live at ...' Settings screen and replace this box.",
        height_inches=1.85, width_inches=6.6
    )

    doc.add_page_break()

    # =========================================================================
    # SECTIONS 8, 9, 10
    # =========================================================================
    add_heading_bar(doc, "8. CLOUD HOSTING DETAILS")
    add_para(doc, "The developed website is configured to be hosted using GitHub Pages:", size=10.5, after=6)

    host_tbl = doc.add_table(rows=4, cols=2)
    host_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    host_tbl.autofit = False
    host_tbl.columns[0].width = Inches(2.2)
    host_tbl.columns[1].width = Inches(4.6)
    table_borders(host_tbl, color="CBD5E1", sz="6")
    for ri, (k, v) in enumerate([
        ("Hosting Platform", "GitHub Pages"),
        ("GitHub Profile", "https://github.com/abhisheknagoor-cyber"),
        ("Repository Name", "resume-biodata"),
        ("Expected Website URL*", "https://abhisheknagoor-cyber.github.io/resume-biodata/"),
    ]):
        c0, c1 = host_tbl.cell(ri, 0), host_tbl.cell(ri, 1)
        c0.width, c1.width = Inches(2.2), Inches(4.6)
        shade(c0, "F1F5F9")
        cell_margins(c0, 75, 75, 110, 110)
        cell_margins(c1, 75, 75, 110, 110)
        rk = c0.paragraphs[0].add_run(k)
        rk.font.name = "Arial"; rk.font.size = Pt(10); rk.bold = True; rk.font.color.rgb = NAVY
        rv = c1.paragraphs[0].add_run(v)
        rv.font.name = "Arial"; rv.font.size = Pt(10); rv.font.color.rgb = DARK

    add_para(
        doc,
        "*Verify and update this URL after publishing your repository under GitHub Pages Settings.",
        size=8.8, italic=True, color=MUTED, before=4, after=8
    )

    add_subhead(doc, "Deployment Procedure")
    for step in [
        "Sign in to GitHub using the account abhisheknagoor-cyber.",
        "Create a new public repository named resume-biodata.",
        "Upload index.html, resume.html, contact.html, css/style.css, and js/script.js.",
        "Open repository Settings and select Pages from the left sidebar.",
        "Under Build and deployment, choose Deploy from a branch, select main and /(root), then click Save.",
        "Wait 1–2 minutes and open the published website using the generated URL.",
    ]:
        add_bullet(doc, step)

    add_heading_bar(doc, "9. RESULT")
    add_para(
        doc,
        "The multi-page personal Resume and Bio-data website for Abhishek Nagoor (USN: 2AV25CS400) was successfully "
        "designed and developed using HTML5, CSS3, JavaScript, and jQuery. The website includes Home, Resume, and "
        "Contact pages with clean navigation, responsive styling, print-ready resume formatting, and a working link "
        "to the GitHub profile (https://github.com/abhisheknagoor-cyber). The project files are ready for deployment "
        "on GitHub Pages for public online access.",
        size=10.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, after=8
    )

    add_heading_bar(doc, "10. CONCLUSION")
    add_para(
        doc,
        "This programming assignment provided practical experience in front-end web development technologies including "
        "HTML5, CSS3, JavaScript, and jQuery. The project demonstrates how to build a structured multi-page personal "
        "portfolio and resume website with responsive layouts, print media stylesheets, and clean navigation. "
        "Preparing the project for hosting on GitHub Pages reinforces real-world cloud deployment workflows. "
        "Thus, the objective of designing, developing, and preparing a personal Resume and Bio-data website for "
        "online hosting was successfully achieved.",
        size=10.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, after=8
    )

    doc.save(OUT_DOCX)
    print(f"Saved {OUT_DOCX} ({os.path.getsize(OUT_DOCX)} bytes)")


if __name__ == "__main__":
    build()
