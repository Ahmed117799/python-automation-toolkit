import docx
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

def set_bottom_border(paragraph, color="1B365D", sz="8"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="{sz}" w:space="2" w:color="{color}"/></w:pBdr>')
    pPr.append(pBdr)

def set_cell_margins(cell, top=0, bottom=0, left=0, right=0):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)

def add_right_aligned_row(doc, left_text, right_text, left_bold=True, right_bold=False, left_size=10.5, right_size=9.5, left_color=(25, 25, 25), right_color=(90, 95, 105), space_before=4, space_after=1):
    table = doc.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    remove_table_borders(table)
    
    # Total width = 8.5 - 1.1 = 7.4 inches
    table.columns[0].width = Inches(5.4)
    table.columns[1].width = Inches(2.0)
    
    c0, c1 = table.rows[0].cells[0], table.rows[0].cells[1]
    set_cell_margins(c0, top=0, bottom=0, left=0, right=0)
    set_cell_margins(c1, top=0, bottom=0, left=0, right=0)
    
    p0 = c0.paragraphs[0]
    p0.paragraph_format.space_before = Pt(space_before)
    p0.paragraph_format.space_after = Pt(space_after)
    p0.paragraph_format.keep_with_next = True
    r0 = p0.add_run(left_text)
    r0.bold = left_bold
    r0.font.name = "Calibri"
    r0.font.size = Pt(left_size)
    r0.font.color.rgb = RGBColor(*left_color)
    
    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_before = Pt(space_before)
    p1.paragraph_format.space_after = Pt(space_after)
    p1.paragraph_format.keep_with_next = True
    r1 = p1.add_run(right_text)
    r1.bold = right_bold
    r1.font.name = "Calibri"
    r1.font.size = Pt(right_size)
    r1.font.color.rgb = RGBColor(*right_color)

def add_section_heading(doc, title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title.upper())
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(11)
    r.font.color.rgb = RGBColor(27, 54, 93)  # #1B365D Navy
    set_bottom_border(p, color="1B365D", sz="8")
    return p

def add_bullet(doc, lead_in, text):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_before = Pt(0.5)
    p.paragraph_format.space_after = Pt(1.5)
    p.paragraph_format.line_spacing = 1.12
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    if lead_in:
        r_lead = p.add_run(lead_in)
        r_lead.bold = True
        r_lead.font.name = "Calibri"
        r_lead.font.size = Pt(9.8)
        r_lead.font.color.rgb = RGBColor(30, 30, 30)
    r_txt = p.add_run(text)
    r_txt.font.name = "Calibri"
    r_txt.font.size = Pt(9.8)
    r_txt.font.color.rgb = RGBColor(40, 40, 40)
    return p

def add_bullet_T(doc, text, bold_prefix=None):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.12
    if bold_prefix:
        r_pre = p.add_run(bold_prefix)
        r_pre.font.name = "Calibri"
        r_pre.font.size = Pt(10)
        r_pre.font.bold = True
        r_pre.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10)
    r.font.color.rgb = RGBColor(0x2B, 0x2B, 0x2B)
    return p

def build_cv(filename, variant="var"):
    doc = docx.Document()
    
    # Page margins: 0.55 in left/right, 0.48 in top/bottom for crisp 1-page ATS fit
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.top_margin = Inches(0.45)
        section.bottom_margin = Inches(0.45)
        section.left_margin = Inches(0.55)
        section.right_margin = Inches(0.55)
        
    # Normal style defaults
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(10)
    style.font.color.rgb = RGBColor(35, 35, 35)
    
    # HEADER
    p_name = doc.add_paragraph()
    p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_name.paragraph_format.space_before = Pt(0)
    p_name.paragraph_format.space_after = Pt(1)
    r_name = p_name.add_run("Name")
    r_name.bold = True
    r_name.font.name = "Calibri"
    r_name.font.size = Pt(19)
    r_name.font.color.rgb = RGBColor(27, 54, 93)
    
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(2)
    subtitle_text = (
        "Title" 
        if variant == "var" else
        "Another Title"
    )
    r_title = p_title.add_run(subtitle_text)
    r_title.bold = True
    r_title.font.name = "Calibri"
    r_title.font.size = Pt(10.5)
    r_title.font.color.rgb = RGBColor(70, 80, 95)
    
    p_contact = doc.add_paragraph()
    p_contact.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_contact.paragraph_format.space_before = Pt(0)
    p_contact.paragraph_format.space_after = Pt(4)
    r_contact = p_contact.add_run(
        "address  | email | phone number | "
        "LinkedIn | GitHub "
    )
    r_contact.font.name = "Calibri"
    r_contact.font.size = Pt(9.2)
    r_contact.font.color.rgb = RGBColor(80, 85, 95)
    
    # SUMMARY
    add_section_heading(doc, "Summary")
    p_sum = doc.add_paragraph()
    p_sum.paragraph_format.space_before = Pt(1)
    p_sum.paragraph_format.space_after = Pt(2)
    p_sum.paragraph_format.line_spacing = 1.13
    if variant == "var":
        summary_body = (
            "Summary"
        )
    
    else:
        summary_body = (
            "Another Summary"
        )
    r_sum = p_sum.add_run(summary_body)
    r_sum.font.size = Pt(9.8)
    
    # TECHNICAL SKILLS
    add_section_heading(doc, "Technical Skills")
    if variant == "var":
        skills_rows = [
            ("Languages: ", ""),
            ("Backend & Databases: ", ""),
            ("Frontend & Localization: ", ""),
            ("Core Engineering: ", ""),
            ("Tools & Workflow: ", ""),
        ]
    else:
        skills_rows = [
            ("Languages: ", ""),
            ("Backend & Web: ", ""),
            ("Databases & Cloud: ", ""),
            ("Architecture & Practices: ", ""),
            ("Tools & Platforms: ", "")
        ]
    for label, vals in skills_rows:
        p_sk = doc.add_paragraph()
        p_sk.paragraph_format.space_before = Pt(0.5)
        p_sk.paragraph_format.space_after = Pt(1.2)
        p_sk.paragraph_format.line_spacing = 1.1
        rl = p_sk.add_run(label)
        rl.bold = True
        rl.font.size = Pt(9.6)
        rl.font.color.rgb = RGBColor(27, 54, 93)
        rv = p_sk.add_run(vals)
        rv.font.size = Pt(9.6)
        
    # ENGINEERING PROJECTS
    add_section_heading(doc, "Projects")
    
    def add_first_project():
        add_right_aligned_row(
            doc,
            "Name",
            "tools",
            left_bold=True, right_bold=True, left_size=10.2, right_size=9.2,
            right_color=(27, 54, 93), space_before=3, space_after=0.5
        )
        p_sub = doc.add_paragraph()
        p_sub.paragraph_format.space_before = Pt(0)
        p_sub.paragraph_format.space_after = Pt(1.5)
        p_sub.paragraph_format.keep_with_next = True
        r_sub = p_sub.add_run("title | links")
        r_sub.italic = True
        r_sub.font.size = Pt(9.1)
        r_sub.font.color.rgb = RGBColor(95, 100, 110)
      
        add_bullet(doc, "component ",
                "explanation")
        
    def add_second_project():
        add_right_aligned_row(
            doc,
            "Name",
            "tools",
            left_bold=True, right_bold=True, left_size=10.2, right_size=9.2,
            right_color=(27, 54, 93), space_before=3, space_after=0.5
        )
        p_sub = doc.add_paragraph()
        p_sub.paragraph_format.space_before = Pt(0)
        p_sub.paragraph_format.space_after = Pt(1.5)
        p_sub.paragraph_format.keep_with_next = True
        r_sub = p_sub.add_run("title | links")
        r_sub.italic = True
        r_sub.font.size = Pt(9.1)
        r_sub.font.color.rgb = RGBColor(95, 100, 110)
              
        add_bullet(doc, "component ",
                "explanation")
    if variant == "var":
        add_first_project()
        add_second_project()
    else:
        add_second_project()
        add_first_project()
        
    # EXPERIENCE / SERVICE
    add_section_heading(doc, "Experience")
    p_exp = doc.add_paragraph()
    p_exp.paragraph_format.space_before = Pt(2)
    p_exp.paragraph_format.space_after = Pt(1)
    r_et = p_exp.add_run("Title")
    r_et.font.name = "Calibri"
    r_et.font.size = Pt(10.5)
    r_et.font.bold = True
    r_et.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)
    r_eo = p_exp.add_run("  —  Company")
    r_eo.font.name = "Calibri"
    r_eo.font.size = Pt(10)
    r_eo.font.color.rgb = RGBColor(0x4A, 0x55, 0x68)
    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(1.5)
    p_sub.paragraph_format.keep_with_next = True
    r_sub = p_sub.add_run("interval")
    r_sub.italic = True
    r_sub.font.size = Pt(9.1)
    r_sub.font.color.rgb = RGBColor(95, 100, 110)
    
    add_bullet(doc, "role ",
               "explanation")

    # EDUCATION & CERTIFICATIONS
    add_section_heading(doc, "Education & Certifications")
    p_edu = doc.add_paragraph()
    p_edu.paragraph_format.space_before = Pt(2)
    p_edu.paragraph_format.space_after = Pt(1)
    r_ed = p_edu.add_run("Education")
    r_ed.font.name = "Calibri"
    r_ed.font.size = Pt(10.5)
    r_ed.font.bold = True
    r_ed.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)
    r_eu = p_edu.add_run("  |  University")
    r_eu.font.name = "Calibri"
    r_eu.font.size = Pt(10)
    r_eu.font.color.rgb = RGBColor(0x4A, 0x55, 0x68)
    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(1.5)
    p_sub.paragraph_format.keep_with_next = True
    r_sub = p_sub.add_run("interval")
    r_sub.italic = True
    r_sub.font.size = Pt(9.1)
    r_sub.font.color.rgb = RGBColor(95, 100, 110)

    p_cw = doc.add_paragraph()
    p_cw.paragraph_format.space_before = Pt(0)
    p_cw.paragraph_format.space_after = Pt(2)
    r_cw_b = p_cw.add_run("Relevant Coursework: ")
    r_cw_b.bold = True
    r_cw_b.font.size = Pt(9.5)
    r_cw = p_cw.add_run("courses")
    r_cw.font.size = Pt(9.5)
    
    add_bullet(doc, "Certificate: ", "place — details")
    
    # Languages
    add_section_heading(doc, "Languages")
    p_lang = doc.add_paragraph()
    p_lang.paragraph_format.space_before = Pt(2)
    p_lang.paragraph_format.space_after = Pt(2)
    r_l1 = p_lang.add_run("Language: ")
    r_l1.font.name = "Calibri"
    r_l1.font.size = Pt(10)
    r_l1.font.bold = True
    r_l1v = p_lang.add_run("Level    |    ")
    r_l1v.font.name = "Calibri"
    r_l1v.font.size = Pt(10)
    
    
    doc.save(filename)
    print(f"Saved {filename}")

build_cv("name_CV.docx", variant="var")

