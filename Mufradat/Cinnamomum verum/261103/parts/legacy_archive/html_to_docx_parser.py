# -*- coding: utf-8 -*-
"""
Generate exact 1:1 DOCX from Cinnamomum_verum_Urdu_Monograph.html
Using Calibri font, specified sizes, RTL bidi, tables, images, and Botanical Green styling.
"""

import os
import re
from bs4 import BeautifulSoup, NavigableString, Tag
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

BASE_DIR = r"C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\Mufradat\Cinnamomum verum\261103"
HTML_PATH = os.path.join(BASE_DIR, "Cinnamomum_verum_Urdu_Monograph.html")
DOCX_OUT = os.path.join(BASE_DIR, "Cinnamomum_verum_Urdu_Monograph.docx")

doc = docx.Document()

# Page Margins
for section in doc.sections:
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)
    
    # Header
    header = section.header
    h_p = header.paragraphs[0]
    h_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    h_p.paragraph_format.bidi = True
    h_run = h_p.add_run("Unitb.com | Cinnamomum verum (دارچینی) — تحقیقی مونوگراف")
    h_run.font.name = "Calibri"
    h_run.font.size = Pt(9)
    h_run.font.color.rgb = RGBColor(120, 120, 120)
    
    # Footer
    footer = section.footer
    f_p = footer.paragraphs[0]
    f_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    f_run = f_p.add_run("Unitb.com — Herbal Monograph Research Series")
    f_run.font.name = "Calibri"
    f_run.font.size = Pt(9)
    f_run.font.color.rgb = RGBColor(140, 140, 140)

def set_run_font(run, font_name="Calibri", size_pt=11, bold=False, italic=False, color_rgb=(0,0,0)):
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

def add_styled_paragraph(doc, align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=0, space_after=5, line_spacing=1.0):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.bidi = True
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    return p

def process_element_inline(p, elem, default_size=11, default_color=(33, 33, 33), is_bold=False, is_italic=False):
    for child in elem.children:
        if isinstance(child, NavigableString):
            text = str(child)
            if text:
                # clean up line breaks
                text = text.replace('\n', ' ')
                text = re.sub(r'\s+', ' ', text)
                if text:
                    r = p.add_run(text)
                    set_run_font(r, font_name="Calibri", size_pt=default_size, bold=is_bold, italic=is_italic, color_rgb=default_color)
        elif isinstance(child, Tag):
            tag_name = child.name.lower()
            child_bold = is_bold or tag_name in ['strong', 'b']
            child_italic = is_italic or tag_name in ['em', 'i']
            child_size = default_size
            child_color = default_color
            
            if tag_name == 'small':
                child_size = default_size - 1.5
                child_color = (100, 100, 100)
            elif tag_name == 'a':
                child_color = (21, 67, 96)
                child_italic = True
                
            process_element_inline(p, child, default_size=child_size, default_color=child_color, is_bold=child_bold, is_italic=child_italic)

print("Helper definitions complete.")
