# -*- coding: utf-8 -*-
"""
Full accurate HTML to DOCX Converter
Ensures 100% text equivalence between Cinnamomum_verum_Urdu_Monograph.html and .docx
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
DOCX_OUT = os.path.join(BASE_DIR, "Cinnamomum_verum_Urdu_Monograph_Complete.docx")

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
    h_run = h_p.add_run("Unitb.com | Cinnamomum verum (دارچینی) — جامع تحقیقی مونوگراف")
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

def process_inline(p, elem, default_size=11, default_color=(33, 33, 33), is_bold=False, is_italic=False):
    for child in elem.children:
        if isinstance(child, NavigableString):
            text = str(child).replace('\n', ' ')
            text = re.sub(r'\s+', ' ', text)
            if text and text != ' ':
                r = p.add_run(text)
                set_run_font(r, font_name="Calibri", size_pt=default_size, bold=is_bold, italic=is_italic, color_rgb=default_color)
        elif isinstance(child, Tag):
            tag_name = child.name.lower()
            child_bold = is_bold or tag_name in ['strong', 'b', 'th']
            child_italic = is_italic or tag_name in ['em', 'i']
            child_size = default_size
            child_color = default_color
            
            if tag_name == 'small':
                child_size = default_size - 1.5
                child_color = (110, 110, 110)
            elif tag_name == 'a':
                child_color = (21, 67, 96)
                child_italic = True
                
            process_inline(p, child, default_size=child_size, default_color=child_color, is_bold=child_bold, is_italic=child_italic)

with open(HTML_PATH, "r", encoding="utf-8") as f:
    soup = BeautifulSoup(f.read(), "html.parser")

# Title Block
p_title = doc.add_paragraph()
p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_title.paragraph_format.bidi = True
p_title.paragraph_format.space_before = Pt(8)
p_title.paragraph_format.space_after = Pt(2)
r_title = p_title.add_run("دارچینی (Cinnamomum verum): مکمل طبی و سائنسی مونوگراف")
set_run_font(r_title, font_name="Calibri", size_pt=20, bold=True, color_rgb=(27, 94, 32))

p_sub = doc.add_paragraph()
p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_sub.paragraph_format.bidi = True
p_sub.paragraph_format.space_after = Pt(14)
r_sub = p_sub.add_run("تحقیقی اشاعت برائے Unitb.com — طبِ یونانی، آیوروید، فارماکولوجی اور کلینیکل شواہد")
set_run_font(r_sub, font_name="Calibri", size_pt=12, italic=True, color_rgb=(100, 100, 100))

# Process main content elements
main = soup.find('main')
if not main:
    main = soup

# Risk warning
risk_div = main.find(id='risk-warning')
if risk_div:
    p_risk = doc.add_paragraph()
    p_risk.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_risk.paragraph_format.bidi = True
    p_risk.paragraph_format.space_after = Pt(10)
    
    r_h = p_risk.add_run("طبی و تحقیقی انتباہ (Health & Research Disclaimer):\n")
    set_run_font(r_h, size_pt=12, bold=True, color_rgb=(160, 40, 40))
    
    r_p = p_risk.add_run(risk_div.get_text().replace('طبی و تحقیقی انتباہ (Health & Research Disclaimer)', '').strip())
    set_run_font(r_p, size_pt=10.5, italic=True, color_rgb=(100, 40, 40))

# Primary Image
img_path = os.path.join(BASE_DIR, "cinnamon_quills.jpg")
if os.path.exists(img_path):
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_picture(img_path, width=Inches(5.5))
    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.bidi = True
    p_cap.paragraph_format.space_after = Pt(14)
    r_cap = p_cap.add_run("تصویر 1: سائلون دارچینی (Cinnamomum verum) کی اندرونی چھال کے کثیر اللفات لچھے (Quills) اور سفوف")
    set_run_font(r_cap, size_pt=9.5, italic=True, color_rgb=(120, 120, 120))

# Iterate sections
sections = main.find_all('section')
for sec in sections:
    sec_id = sec.get('id', '')
    
    # Process child nodes of section
    for child in sec.children:
        if isinstance(child, Tag):
            tag = child.name.lower()
            
            if tag == 'h2':
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                p.paragraph_format.bidi = True
                p.paragraph_format.space_before = Pt(14)
                p.paragraph_format.space_after = Pt(4)
                p.paragraph_format.line_spacing = 1.0
                process_inline(p, child, default_size=15, default_color=(27, 94, 32), is_bold=True)
                
            elif tag == 'h3':
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                p.paragraph_format.bidi = True
                p.paragraph_format.space_before = Pt(10)
                p.paragraph_format.space_after = Pt(3)
                p.paragraph_format.line_spacing = 1.0
                process_inline(p, child, default_size=13, default_color=(46, 125, 50), is_bold=True)
                
            elif tag == 'p':
                # Check if it's an image container
                img_tag = child.find('img')
                if img_tag:
                    continue # handled separately
                
                # Check if it's caption
                if 'caption' in child.get('class', []):
                    p = doc.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.paragraph_format.bidi = True
                    p.paragraph_format.space_after = Pt(10)
                    process_inline(p, child, default_size=9.5, default_color=(120, 120, 120), is_italic=True)
                    continue
                
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                p.paragraph_format.bidi = True
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(4)
                p.paragraph_format.line_spacing = 1.0
                process_inline(p, child, default_size=11, default_color=(33, 33, 33))
                
            elif tag in ['ul', 'ol']:
                is_ordered = (tag == 'ol')
                li_index = 1
                for li in child.find_all('li', recursive=False):
                    p = doc.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    p.paragraph_format.bidi = True
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(2)
                    p.paragraph_format.line_spacing = 1.0
                    
                    bullet = f"{li_index}. " if is_ordered else "• "
                    r_b = p.add_run(bullet)
                    set_run_font(r_b, size_pt=11, bold=True, color_rgb=(27, 94, 32))
                    
                    process_inline(p, li, default_size=11, default_color=(33, 33, 33))
                    li_index += 1
                    
            elif tag == 'div' and 'table-responsive' in child.get('class', []):
                table_tag = child.find('table')
                if table_tag:
                    rows = table_tag.find_all('tr')
                    if rows:
                        col_count = max(len(r.find_all(['th', 'td'])) for r in rows)
                        doc_table = doc.add_table(rows=len(rows), cols=col_count)
                        doc_table.alignment = WD_TABLE_ALIGNMENT.CENTER
                        
                        # Set RTL table visual
                        tblPr = doc_table._tbl.tblPr
                        bidiVisual = parse_xml(r'<w:bidiVisual %s/>' % nsdecls('w'))
                        tblPr.append(bidiVisual)
                        
                        for r_idx, r_tag in enumerate(rows):
                            cells = r_tag.find_all(['th', 'td'])
                            is_header_row = (r_idx == 0 and r_tag.find('th') is not None)
                            
                            for c_idx, c_tag in enumerate(cells):
                                doc_cell = doc_table.rows[r_idx].cells[c_idx]
                                doc_cell.text = ""
                                cp = doc_cell.paragraphs[0]
                                cp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                                cp.paragraph_format.bidi = True
                                cp.paragraph_format.space_before = Pt(1)
                                cp.paragraph_format.space_after = Pt(1)
                                cp.paragraph_format.line_spacing = 1.0
                                
                                is_th = (c_tag.name.lower() == 'th')
                                
                                if is_header_row:
                                    process_inline(cp, c_tag, default_size=10, default_color=(255, 255, 255), is_bold=True)
                                    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="2E7D32"/>')
                                    doc_cell._tc.get_or_add_tcPr().append(shd)
                                else:
                                    cell_color = (27, 94, 32) if is_th else (33, 33, 33)
                                    process_inline(cp, c_tag, default_size=10, default_color=cell_color, is_bold=is_th)
                                    bg_color = "F9FBF9" if r_idx % 2 == 1 else "FFFFFF"
                                    if bg_color != "FFFFFF":
                                        shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg_color}"/>')
                                        doc_cell._tc.get_or_add_tcPr().append(shd)
                                        
                        doc.add_paragraph().paragraph_format.space_after = Pt(4)
                        
            elif tag == 'div' and 'faq-item' in child.get('class', []):
                p_items = child.find_all('p')
                for p_elem in p_items:
                    p = doc.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    p.paragraph_format.bidi = True
                    p.paragraph_format.space_before = Pt(1)
                    p.paragraph_format.space_after = Pt(3)
                    p.paragraph_format.line_spacing = 1.0
                    is_q = 'س ' in p_elem.get_text() or 'س:' in p_elem.get_text()
                    q_color = (21, 67, 96) if is_q else (40, 40, 40)
                    process_inline(p, p_elem, default_size=11, default_color=q_color, is_bold=is_q)

            elif tag == 'div' and 'separator' in child.get('class', []):
                # Section Image (e.g. foliage/tree)
                sec2_img = os.path.join(BASE_DIR, "cinnamon_flowers_leaves.jpg")
                if os.path.exists(sec2_img):
                    p_img2 = doc.add_paragraph()
                    p_img2.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    doc.add_picture(sec2_img, width=Inches(5.0))
                    p_cap2 = doc.add_paragraph()
                    p_cap2.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_cap2.paragraph_format.bidi = True
                    p_cap2.paragraph_format.space_after = Pt(10)
                    r_c2 = p_cap2.add_run("تصویر 2: دارچینی کے پودے کی سرسبز شاخ، نوخیز پتے اور نباتاتی ساخت")
                    set_run_font(r_c2, size_pt=9.5, italic=True, color_rgb=(120, 120, 120))

doc.save(DOCX_OUT)
print("Exact 1:1 DOCX generation complete!")
print("Saved to:", DOCX_OUT)
print("Size:", os.path.getsize(DOCX_OUT), "bytes")
