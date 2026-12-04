# -*- coding: utf-8 -*-
"""
Generate comprehensive, academically styled DOCX monograph for Cinnamomum verum in Urdu.
Unitb.com
"""

import os
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

BASE_DIR = r"C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\Mufradat\Cinnamomum verum\261103"
DOCX_OUT = os.path.join(BASE_DIR, "Cinnamomum_verum_Urdu_Monograph.docx")

doc = docx.Document()

# Page Margins
for section in doc.sections:
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)
    
    # Header & Footer
    footer = section.footer
    f_p = footer.paragraphs[0]
    f_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    f_p.paragraph_format.bidi = True
    f_run = f_p.add_run("Unitb.com | دارچینی (Cinnamomum verum) — جامع تحقیقی و طبی مونوگراف")
    f_run.font.name = "Jameel Noori Nastaleeq"
    f_run.font.size = Pt(9.5)
    f_run.font.color.rgb = RGBColor(128, 128, 128)

def format_rtl_run(run, font_name="Jameel Noori Nastaleeq", size_pt=12, bold=False, italic=False, color_rgb=(0,0,0)):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = RGBColor(*color_rgb)
    
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    rFonts.set(qn('w:cs'), font_name)
    rFonts.set(qn('w:ascii'), font_name)
    rFonts.set(qn('w:hAnsi'), font_name)
    
    cs = OxmlElement('w:cs')
    rPr.append(cs)

def add_rtl_p(doc, text="", align=WD_ALIGN_PARAGRAPH.RIGHT, space_after=6, space_before=0, line_spacing=1.3):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.bidi = True
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.line_spacing = line_spacing
    if text:
        r = p.add_run(text)
        format_rtl_run(r, size_pt=12)
    return p

def add_rtl_heading(doc, text, level=2):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.bidi = True
    
    if level == 1:
        p.paragraph_format.space_before = Pt(16)
        p.paragraph_format.space_after = Pt(8)
        r = p.add_run(text)
        format_rtl_run(r, size_pt=18, bold=True, color_rgb=(27, 94, 32))
    elif level == 2:
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(6)
        r = p.add_run(text)
        format_rtl_run(r, size_pt=15, bold=True, color_rgb=(46, 125, 50))
    else:
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(text)
        format_rtl_run(r, size_pt=13, bold=True, color_rgb=(21, 67, 96))
    return p

def add_rtl_table(doc, headers, data):
    table = doc.add_table(rows=len(data) + 1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    
    # Set Table RTL
    tblPr = table._tbl.tblPr
    bidiVisual = parse_xml(r'<w:bidiVisual %s/>' % nsdecls('w'))
    tblPr.append(bidiVisual)
    
    # Header Row
    hdr_cells = table.rows[0].cells
    for i, h_text in enumerate(headers):
        hdr_cells[i].text = ""
        p = hdr_cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.bidi = True
        r = p.add_run(h_text)
        format_rtl_run(r, size_pt=11, bold=True, color_rgb=(255, 255, 255))
        shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="2E7D32"/>')
        hdr_cells[i]._tc.get_or_add_tcPr().append(shd)
        
    # Data Rows
    for row_idx, row_data in enumerate(data):
        row_cells = table.rows[row_idx + 1].cells
        bg_color = "F9FBF9" if row_idx % 2 == 1 else "FFFFFF"
        for col_idx, cell_value in enumerate(row_data):
            row_cells[col_idx].text = ""
            p = row_cells[col_idx].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.bidi = True
            r = p.add_run(str(cell_value))
            format_rtl_run(r, size_pt=10.5, color_rgb=(33, 33, 33))
            if bg_color != "FFFFFF":
                shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg_color}"/>')
                row_cells[col_idx]._tc.get_or_add_tcPr().append(shd)
                
    doc.add_paragraph().paragraph_format.space_after = Pt(6)

print("Helper functions defined successfully!")
