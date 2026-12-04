# -*- coding: utf-8 -*-
"""
UniTib Master Monograph Compiler (Dynamic Content-Driven Engine)
===============================================================
Architecture: Fully decoupled from Python code.
Driven dynamically by content files (sections/*.html, sections/*.md),
metadata (meta_info.txt), and prompt specifications.

Features:
1. Dynamic Section Discovery: Loads any number of sections in natural alphanumeric order.
2. Template Parity: Conforms strictly to UniTib Blogger & DOCX publishing standards.
3. DOCX Typography: A4 (8.27 x 11.69 in), 0.8 in margins, SECTION BIDI = TRUE (Full RTL).
   Fonts: Jameel Noori Nastaleeq for Urdu, Calibri for English/Scientific names.
   Strict line spacing, emerald green heading hierarchy (H2, H3, H4), custom tables.
4. Future Resilience: Add, remove, or alter sections in text/HTML without touching Python code.
"""

import os
import sys
import re
from bs4 import BeautifulSoup, NavigableString, Tag
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

def get_base_dir():
    if len(sys.argv) > 1 and os.path.isdir(sys.argv[1]):
        return os.path.abspath(sys.argv[1])
    return os.path.dirname(os.path.abspath(__file__))

def load_meta_info(base_dir):
    meta = {
        "title": "دارچینی (Cinnamomum verum): مکمل طبی و سائنسی مونوگراف",
        "short_desc": "سیلون دارچینی (Cinnamomum verum) کے نباتاتی اعضاء، کیمیائی اجزاء، یونانی و آیورویدک مزاج، کلینیکل ریسرچ، فوائد، خوراک اور احتیاطی تدابیر پر جامع تحقیقی مونوگراف۔",
        "herb_urdu": "دارچینی",
        "herb_latin": "Cinnamomum verum",
        "english_subtitle": "True Ceylon Cinnamon — Comprehensive Research Monograph",
        "labels": "دارچینی, Cinnamomum verum, طب یونانی, مفردات, آیوروید, Ceylon Cinnamon",
        "slug": "cinnamomum-verum-ceylon-cinnamon-urdu-monograph"
    }
    meta_path = os.path.join(base_dir, "meta_info.txt")
    if os.path.exists(meta_path):
        with open(meta_path, "r", encoding="utf-8") as f:
            for line in f:
                line_str = line.strip()
                if line_str.startswith("TITLE:"):
                    meta["title"] = line_str.replace("TITLE:", "").strip()
                elif line_str.startswith("SHORT_DESCRIPTION:"):
                    meta["short_desc"] = line_str.replace("SHORT_DESCRIPTION:", "").strip()
                elif line_str.startswith("LABELS:"):
                    meta["labels"] = line_str.replace("LABELS:", "").strip()
                elif line_str.startswith("SLUG:"):
                    meta["slug"] = line_str.replace("SLUG:", "").strip()

    # Try extracting herb urdu & latin from title
    m = re.search(r'^(.*?)\s*\((.*?)\)', meta["title"])
    if m:
        meta["herb_urdu"] = m.group(1).strip()
        meta["herb_latin"] = m.group(2).strip()
    return meta

def discover_and_load_sections(base_dir):
    """
    Dynamically loads all section content files (*.html or *.md) from 'sections/' directory.
    Falls back to 'parts/' if 'sections/' is not found.
    Zero dependency on hardcoded Python section scripts.
    """
    sections_dir = os.path.join(base_dir, "sections")
    if not os.path.exists(sections_dir):
        sections_dir = os.path.join(base_dir, "parts")

    if not os.path.exists(sections_dir):
        raise FileNotFoundError(f"Neither 'sections/' nor 'parts/' found in {base_dir}")

    section_files = sorted([
        f for f in os.listdir(sections_dir)
        if f.endswith(('.html', '.md', '.txt')) and not f.startswith(('__', 'test', 'meta'))
    ])

    if not section_files:
        raise ValueError(f"No content files found in {sections_dir}")

    print(f"[Dynamic Engine] Discovered {len(section_files)} content sections in: {sections_dir}")
    combined_sections = []
    for fname in section_files:
        fpath = os.path.join(sections_dir, fname)
        with open(fpath, "r", encoding="utf-8") as f:
            content = f.read().strip()
            combined_sections.append(content)
            print(f"  -> Loaded '{fname}' ({len(content):,} chars)")

    return "\n\n".join(combined_sections)

def generate_master_html(base_dir, meta):
    body_content = discover_and_load_sections(base_dir)

    html_header = f"""<!--
BLOGGER POST TITLE:
{meta['title']}

BLOGGER SEARCH DESCRIPTION:
{meta['short_desc']}
-->

<main>
  <style>
    .monograph-body, .article-body, p {{
      text-align: justify;
      text-justify: inter-word;
      line-height: 1.5;
      direction: rtl;
      margin-bottom: 10px;
    }}
    h2.sec-heading {{
      text-align: right;
      color: #1b5e20;
      margin-top: 28px;
      margin-bottom: 12px;
    }}
    h3 {{
      text-align: right;
      color: #2e7d32;
      margin-top: 22px;
      margin-bottom: 10px;
    }}
    h4 {{
      text-align: right;
      color: #2e7d32;
      margin-top: 18px;
      margin-bottom: 8px;
    }}
    blockquote {{
      border-right: 4px solid #1b5e20;
      background-color: #f4f9f4;
      padding: 12px 18px;
      margin: 15px 0;
      border-radius: 4px;
      text-align: justify;
    }}
  </style>

  <div id="risk-warning" dir="rtl" lang="ur" style="background-color: #fff3cd; color: #856404; border-right: 5px solid #ffeeba; padding: 18px 22px; margin-bottom: 25px; border-radius: 6px; box-shadow: 0 2px 8px rgba(0,0,0,0.05); font-family: 'Jameel Noori Nastaleeq', 'Noto Nastaliq Urdu', serif; text-align: justify; line-height: 2.0;">
    <h2 style="margin-top: 0; color: #856404; font-size: 1.35rem; text-align: right;">طبی و تحقیقی انتباہ (Health &amp; Research Disclaimer)</h2>
    <p style="font-size: 1.15rem; line-height: 2.0; margin-bottom: 0;">یہ مونوگراف طبِ یونانی، آیوروید، جدید فارماکولوجی اور پیئر ریویوڈ کلینیکل ٹرائلز کے عمیق جائزے کی روشنی میں محض تعلیمی، تدریسی اور تحقیقی مقاصد کے لیے تیار کیا گیا ہے۔ دارچینی ایک طاقتور فعال حیاتیاتی دوا و غذا ہے۔ ذیابیطس ٹائپ-2 یا بلڈ پریشر کی ایلوپیتھک ادویات استعمال کرنے والے افراد، حاملہ خواتین اور جگر یا معدے کے امراض میں مبتلا مریض دارچینی کو بطور معالجہ استعمال کرنے سے قبل مستند حکیم، ماہر آیوروید یا رجسٹرڈ معالج سے انفرادی مشاورت لازمی حاصل کریں۔ بغیر تصدیق کے سستی چینی کیسیا (Cassia) کا طویل المدتی استعمال کیومارین کی زہریلی مقدار کے باعث جگر کے لیے نقصان دہ ہو سکتا ہے۔</p>
  </div>

  <article>
    <section dir="rtl" lang="ur" class="article-body" style="font-family: 'Jameel Noori Nastaleeq', 'Noto Nastaliq Urdu', serif;">
      <header class="article-meta" style="border-bottom: 1px solid #e9ecef; padding-bottom: 12px; margin-bottom: 20px;">
        <p style="color: #6c757d; font-size: 1.05rem; margin-bottom: 0; text-align: right;"><strong>آخری تحقیقی و علمی جائزہ:</strong> <time datetime="2026-11-03">3 نومبر 2026</time> | <strong>تحقیقی ٹیم:</strong> شعبہ نباتیات و مفردات، UniTib Foundation | <strong>ویب سائٹ:</strong> UniTib.Com</p>
      </header>

{body_content}

    </section>
  </article>
</main>
"""
    html_out = os.path.join(base_dir, "Cinnamomum_verum_Urdu_Monograph.html")
    with open(html_out, "w", encoding="utf-8") as f:
        f.write(html_header)
    print(f"\n[HTML Output] Successfully compiled master HTML: {html_out} ({os.path.getsize(html_out):,} bytes)")
    return html_out

def set_cell_border(cell, **kwargs):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(f'''
        <w:tcBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="4" w:space="0" w:color="{kwargs.get("top", "C8E6C9")}"/>
            <w:left w:val="single" w:sz="4" w:space="0" w:color="{kwargs.get("left", "C8E6C9")}"/>
            <w:bottom w:val="single" w:sz="4" w:space="0" w:color="{kwargs.get("bottom", "C8E6C9")}"/>
            <w:right w:val="single" w:sz="4" w:space="0" w:color="{kwargs.get("right", "C8E6C9")}"/>
        </w:tcBorders>
    ''')
    tcPr.append(tcBorders)

def set_cell_shading(cell, color_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=120, bottom=120, left=140, right=140):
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

def apply_paragraph_formatting(p, alignment="justify", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=4, keep_with_next=False):
    pPr = p._p.get_or_add_pPr()
    for child in list(pPr):
        tag = child.tag.split('}')[-1]
        if tag in ['bidi', 'jc', 'spacing', 'keepNext']:
            pPr.remove(child)
            
    if keep_with_next:
        pPr.append(parse_xml(f'<w:keepNext {nsdecls("w")}/>'))
        
    if is_rtl:
        pPr.append(parse_xml(f'<w:bidi {nsdecls("w")}/>'))
        
    jc_val = "both" if alignment == "justify" else alignment
    pPr.append(parse_xml(f'<w:jc {nsdecls("w")} w:val="{jc_val}"/>'))
    
    sb_dxa = int(space_before_pt * 20)
    sa_dxa = int(space_after_pt * 20)
    pPr.append(parse_xml(f'<w:spacing {nsdecls("w")} w:before="{sb_dxa}" w:after="{sa_dxa}" w:line="{line_spacing_dxa}" w:lineRule="auto"/>'))

def set_run_font(run, font_name="Jameel Noori Nastaleeq", size_pt=15, bold=False, italic=False, color_rgb=(33,33,33), is_complex=True):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor(*color_rgb)

    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    rFonts.set(qn('w:ascii'), font_name)
    rFonts.set(qn('w:hAnsi'), font_name)
    rFonts.set(qn('w:cs'), font_name)

    szCs = rPr.find(qn('w:szCs'))
    if szCs is None:
        szCs = OxmlElement('w:szCs')
        rPr.append(szCs)
    szCs.set(qn('w:val'), str(int(size_pt * 2)))

    if is_complex:
        rtl = rPr.find(qn('w:rtl'))
        if rtl is None:
            rtl = OxmlElement('w:rtl')
            rPr.append(rtl)
        rtl.set(qn('w:val'), '1')

def is_predominantly_english(text):
    clean = re.sub(r'[\s\d\W_]+', '', text)
    if not clean:
        return False
    english_chars = len(re.findall(r'[a-zA-Z]', clean))
    return (english_chars / len(clean)) > 0.65

def process_inline(p, elem, default_size=15, default_color=(33,33,33), is_bold=False, is_italic=False, default_font="Jameel Noori Nastaleeq"):
    for child in elem.children:
        if isinstance(child, NavigableString):
            text = str(child).replace('\n', ' ')
            text = re.sub(r'\s+', ' ', text)
            if text and text != ' ':
                pure_en = is_predominantly_english(text)
                font_to_use = "Calibri" if pure_en else default_font
                r = p.add_run(text)
                set_run_font(r, font_name=font_to_use, size_pt=default_size, bold=is_bold, italic=is_italic, 
                             color_rgb=default_color, is_complex=not pure_en)
        elif isinstance(child, Tag):
            tag_name = child.name.lower()
            child_bold = is_bold or tag_name in ['strong', 'b', 'th']
            child_italic = is_italic or tag_name in ['em', 'i']
            child_size = default_size
            child_color = default_color
            
            dir_attr = child.get('dir', '').lower()
            tag_font = "Calibri" if dir_attr == 'ltr' else default_font
            
            if tag_name == 'small':
                child_size = default_size - 2
                child_color = (100, 100, 100)
            elif tag_name == 'a':
                child_color = (21, 67, 96)
                child_italic = True
                
            process_inline(p, child, default_size=child_size, default_color=child_color, 
                            is_bold=child_bold, is_italic=child_italic, default_font=tag_font)

def convert_html_to_docx(base_dir, html_path, meta):
    doc = docx.Document()
    
    # 1. Page setup: A4, 0.8 in margins, SECTION BIDI = TRUE (Whole Page Right-to-Left)
    sec = doc.sections[0]
    sec.page_width = Inches(8.27)
    sec.page_height = Inches(11.69)
    sec.top_margin = Inches(0.8)
    sec.bottom_margin = Inches(0.8)
    sec.left_margin = Inches(0.8)
    sec.right_margin = Inches(0.8)
    sec.header_distance = Inches(0.4)
    sec.footer_distance = Inches(0.4)
    sec.different_first_page_header_footer = True

    sectPr = sec._sectPr
    sectBidi = parse_xml(f'<w:bidi {nsdecls("w")}/>')
    sectPr.append(sectBidi)

    # 2. First page header/footer strictly empty
    sec.first_page_header.paragraphs[0].text = ""
    sec.first_page_footer.paragraphs[0].text = ""

    # 3. Normal Header (Pages 2+)
    header = sec.header
    tbl_h = header.add_table(rows=1, cols=2, width=Inches(6.67))
    tbl_h.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_h_pr = tbl_h._tbl.tblPr
    tbl_h_bdr = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="none"/>
            <w:left w:val="none"/>
            <w:bottom w:val="single" w:sz="6" w:space="3" w:color="2E7D32"/>
            <w:right w:val="none"/>
            <w:insideH w:val="none"/>
            <w:insideV w:val="none"/>
        </w:tblBorders>
    ''')
    tbl_h_pr.append(tbl_h_bdr)

    c_hl = tbl_h.cell(0, 0)
    c_hl.width = Inches(3.33)
    p_hl = c_hl.paragraphs[0]
    apply_paragraph_formatting(p_hl, alignment="left", is_rtl=False, line_spacing_dxa=240, space_before_pt=0, space_after_pt=0)
    r_hl = p_hl.add_run("UniTib.Com")
    set_run_font(r_hl, font_name="Jameel Noori Nastaleeq", size_pt=12, bold=True, color_rgb=(46, 125, 50), is_complex=False)

    c_hr = tbl_h.cell(0, 1)
    c_hr.width = Inches(3.34)
    p_hr = c_hr.paragraphs[0]
    apply_paragraph_formatting(p_hr, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=0)
    r_hr = p_hr.add_run(f"{meta['herb_urdu']} ({meta['herb_latin']})")
    set_run_font(r_hr, font_name="Jameel Noori Nastaleeq", size_pt=12.5, bold=True, color_rgb=(27, 94, 32), is_complex=True)

    # 4. Normal Footer (Pages 2+)
    footer = sec.footer
    tbl_f = footer.add_table(rows=1, cols=2, width=Inches(6.67))
    tbl_f.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_f_pr = tbl_f._tbl.tblPr
    tbl_f_bdr = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="4" w:space="3" w:color="D5D8DC"/>
            <w:left w:val="none"/>
            <w:bottom w:val="none"/>
            <w:right w:val="none"/>
            <w:insideH w:val="none"/>
            <w:insideV w:val="none"/>
        </w:tblBorders>
    ''')
    tbl_f_pr.append(tbl_f_bdr)

    c_fl = tbl_f.cell(0, 0)
    c_fl.width = Inches(3.33)
    p_fl = c_fl.paragraphs[0]
    apply_paragraph_formatting(p_fl, alignment="left", is_rtl=False, line_spacing_dxa=240, space_before_pt=0, space_after_pt=0)
    r_fl = p_fl.add_run("UniTib Foundation")
    set_run_font(r_fl, font_name="Jameel Noori Nastaleeq", size_pt=11, color_rgb=(100, 110, 120), is_complex=False)

    c_fr = tbl_f.cell(0, 1)
    c_fr.width = Inches(3.34)
    p_fr = c_fr.paragraphs[0]
    apply_paragraph_formatting(p_fr, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=0)
    r_fr_text = p_fr.add_run("صفحہ ")
    set_run_font(r_fr_text, font_name="Jameel Noori Nastaleeq", size_pt=11, color_rgb=(100, 110, 120), is_complex=True)
    fldSimple = parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="PAGE"/>')
    p_fr._p.append(fldSimple)

    with open(html_path, "r", encoding="utf-8") as f:
        soup = BeautifulSoup(f.read(), "html.parser")

    # =========================================================================
    # TITLE PAGE (Page 1)
    # =========================================================================
    p_inst = doc.add_paragraph()
    apply_paragraph_formatting(p_inst, alignment="center", is_rtl=True, line_spacing_dxa=300, space_before_pt=10, space_after_pt=4)
    r_inst = p_inst.add_run("UniTib.Com — مفردات و جڑی بوٹیوں کی جامع انسائیکلوپیڈیا")
    set_run_font(r_inst, font_name="Jameel Noori Nastaleeq", size_pt=13, color_rgb=(46, 125, 50))

    p_t = doc.add_paragraph()
    apply_paragraph_formatting(p_t, alignment="center", is_rtl=True, line_spacing_dxa=420, space_before_pt=8, space_after_pt=2)
    r_t = p_t.add_run(f"{meta['herb_urdu']} ({meta['herb_latin']})")
    set_run_font(r_t, font_name="Jameel Noori Nastaleeq", size_pt=26, bold=True, color_rgb=(27, 94, 32))

    p_ts = doc.add_paragraph()
    apply_paragraph_formatting(p_ts, alignment="center", is_rtl=False, line_spacing_dxa=260, space_before_pt=0, space_after_pt=12)
    r_ts = p_ts.add_run(meta["english_subtitle"])
    set_run_font(r_ts, font_name="Calibri", size_pt=13, italic=True, color_rgb=(46, 125, 50), is_complex=False)

    hero_img = os.path.join(base_dir, "cinnamon_quills.jpg")
    if os.path.exists(hero_img):
        p_hero = doc.add_paragraph()
        apply_paragraph_formatting(p_hero, alignment="center", is_rtl=False, line_spacing_dxa=240, space_before_pt=0, space_after_pt=14)
        run_hero = p_hero.add_run()
        run_hero.add_picture(hero_img, width=Inches(5.0))

    p_desc = doc.add_paragraph()
    apply_paragraph_formatting(p_desc, alignment="justify", is_rtl=True, line_spacing_dxa=240, space_before_pt=6, space_after_pt=10)
    
    pPr = p_desc._p.get_or_add_pPr()
    pBdr = parse_xml(f'''
        <w:pBdr {nsdecls("w")}>
            <w:right w:val="single" w:sz="24" w:space="12" w:color="1B5E20"/>
            <w:left w:val="single" w:sz="6" w:space="12" w:color="C8E6C9"/>
            <w:top w:val="single" w:sz="6" w:space="8" w:color="C8E6C9"/>
            <w:bottom w:val="single" w:sz="6" w:space="8" w:color="C8E6C9"/>
        </w:pBdr>
    ''')
    pPr.append(pBdr)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F4F9F4"/>')
    pPr.append(shd)
    
    r_dh = p_desc.add_run("خلاصۂ مونوگراف (Executive Summary):\n")
    set_run_font(r_dh, font_name="Jameel Noori Nastaleeq", size_pt=15, bold=True, color_rgb=(27, 94, 32))
    r_db = p_desc.add_run(meta["short_desc"])
    set_run_font(r_db, font_name="Jameel Noori Nastaleeq", size_pt=14, color_rgb=(40, 50, 40))

    p_meta = doc.add_paragraph()
    apply_paragraph_formatting(p_meta, alignment="center", is_rtl=True, line_spacing_dxa=240, space_before_pt=8, space_after_pt=8)
    r_w = p_meta.add_run("تحقیق و تدوین: شعبہ نباتیات و مفردات، یونٹ بی فاؤنڈیشن (UniTib Foundation)\n")
    set_run_font(r_w, font_name="Jameel Noori Nastaleeq", size_pt=13.5, bold=True, color_rgb=(27, 94, 32))
    r_web = p_meta.add_run("ویب پورٹل: www.unitib.com  |  اشاعت و علمی نظرثانی: نومبر 2026ء")
    set_run_font(r_web, font_name="Jameel Noori Nastaleeq", size_pt=12.5, color_rgb=(100, 110, 120))

    doc.add_page_break()

    # =========================================================================
    # Process Risk Warning (Page 2)
    # =========================================================================
    rw = soup.find(id="risk-warning")
    if rw:
        p_box = doc.add_paragraph()
        apply_paragraph_formatting(p_box, alignment="justify", is_rtl=True, line_spacing_dxa=240, space_before_pt=4, space_after_pt=8)
        
        pPr = p_box._p.get_or_add_pPr()
        pBdr = parse_xml(f'''
            <w:pBdr {nsdecls("w")}>
                <w:right w:val="single" w:sz="24" w:space="12" w:color="D4AC0D"/>
            </w:pBdr>
        ''')
        pPr.append(pBdr)
        shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="FEF9E7"/>')
        pPr.append(shd)
        
        rw_h2 = rw.find("h2")
        if rw_h2:
            r_h = p_box.add_run(rw_h2.get_text().strip() + "\n")
            set_run_font(r_h, font_name="Jameel Noori Nastaleeq", size_pt=15.5, bold=True, color_rgb=(183, 149, 11))
        rw_p = rw.find("p")
        if rw_p:
            process_inline(p_box, rw_p, default_size=14, default_color=(120, 90, 0))

    # =========================================================================
    # Process All Sections Dynamically
    # =========================================================================
    sections = soup.find_all("section", class_="monograph-section")
    print(f"[DOCX Builder] Processing {len(sections)} sections into Word document...")
    
    for sec_idx, s in enumerate(sections):
        # Insert Botanical Images at their specific anchors
        if s.get("id") == "sec-3":
            # Map of part images
            pass

        for elem in s.children:
            if not isinstance(elem, Tag):
                continue
            tname = elem.name.lower()
            
            if tname == "h2":
                p = doc.add_paragraph()
                apply_paragraph_formatting(p, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=14, space_after_pt=4, keep_with_next=True)
                process_inline(p, elem, default_size=18, default_color=(27, 94, 32), is_bold=True)
                
            elif tname == "h3":
                p = doc.add_paragraph()
                apply_paragraph_formatting(p, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=10, space_after_pt=3, keep_with_next=True)
                process_inline(p, elem, default_size=16.5, default_color=(46, 125, 50), is_bold=True)

            elif tname == "h4":
                p = doc.add_paragraph()
                apply_paragraph_formatting(p, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=8, space_after_pt=2, keep_with_next=True)
                process_inline(p, elem, default_size=15.5, default_color=(46, 125, 50), is_bold=True)

            elif tname == "p":
                p = doc.add_paragraph()
                apply_paragraph_formatting(p, alignment="justify", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=4)
                process_inline(p, elem, default_size=15, default_color=(33, 33, 33))

            elif tname == "blockquote":
                p = doc.add_paragraph()
                apply_paragraph_formatting(p, alignment="justify", is_rtl=True, line_spacing_dxa=240, space_before_pt=3, space_after_pt=4)
                pPr = p._p.get_or_add_pPr()
                pBdr = parse_xml(f'''
                    <w:pBdr {nsdecls("w")}>
                        <w:right w:val="single" w:sz="18" w:space="10" w:color="2E7D32"/>
                    </w:pBdr>
                ''')
                pPr.append(pBdr)
                shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F4F9F4"/>')
                pPr.append(shd)
                process_inline(p, elem, default_size=14.5, default_color=(20, 60, 20), is_italic=True)

            elif tname in ["ul", "ol"]:
                is_ordered = (tname == "ol")
                for li_idx, li in enumerate(elem.find_all("li", recursive=False)):
                    p = doc.add_paragraph()
                    apply_paragraph_formatting(p, alignment="justify", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=2)
                    bullet_prefix = f"{li_idx+1}. " if is_ordered else "•  "
                    r_pre = p.add_run(bullet_prefix)
                    set_run_font(r_pre, font_name="Calibri" if is_ordered else "Jameel Noori Nastaleeq", size_pt=14, bold=True, color_rgb=(46, 125, 50), is_complex=False)
                    process_inline(p, li, default_size=14.5, default_color=(33, 33, 33))

            elif tname == "div" and "table-responsive" in elem.get("class", []):
                table_tag = elem.find("table")
                if not table_tag:
                    continue
                rows = table_tag.find_all("tr")
                if not rows:
                    continue
                
                num_cols = max(len(r.find_all(["th", "td"])) for r in rows)
                t = doc.add_table(rows=len(rows), cols=num_cols)
                t.alignment = WD_TABLE_ALIGNMENT.CENTER
                
                tblPr = t._tbl.tblPr
                tblBorders = parse_xml(f'''
                    <w:tblBorders {nsdecls("w")}>
                        <w:top w:val="single" w:sz="6" w:space="0" w:color="2E7D32"/>
                        <w:left w:val="single" w:sz="4" w:space="0" w:color="C8E6C9"/>
                        <w:bottom w:val="single" w:sz="6" w:space="0" w:color="2E7D32"/>
                        <w:right w:val="single" w:sz="4" w:space="0" w:color="C8E6C9"/>
                        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="E0E0E0"/>
                        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="E0E0E0"/>
                    </w:tblBorders>
                ''')
                tblPr.append(tblBorders)

                for r_idx, row in enumerate(rows):
                    is_header_row = (r_idx == 0 and row.find("th") is not None)
                    cells = row.find_all(["th", "td"])
                    for c_idx, cell in enumerate(cells):
                        if c_idx >= num_cols:
                            continue
                        doc_cell = t.cell(r_idx, c_idx)
                        set_cell_margins(doc_cell, top=140, bottom=140, left=160, right=160)
                        
                        if is_header_row:
                            set_cell_shading(doc_cell, "1B5E20")
                        elif r_idx % 2 == 1:
                            set_cell_shading(doc_cell, "F9FBF9")
                        else:
                            set_cell_shading(doc_cell, "FFFFFF")
                            
                        cp = doc_cell.paragraphs[0]
                        apply_paragraph_formatting(cp, alignment="center" if is_header_row else "right", 
                                                   is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=0)
                        
                        font_color = (255, 255, 255) if is_header_row else (33, 33, 33)
                        font_size = 14 if is_header_row else 13.5
                        process_inline(cp, cell, default_size=font_size, default_color=font_color, is_bold=is_header_row)

                # Spacing paragraph after table
                p_sp = doc.add_paragraph()
                apply_paragraph_formatting(p_sp, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=6)

        # Dynamic Image Injections based on Section ID
        if s.get("id") == "sec-1":
            tree_img = os.path.join(base_dir, "cinnamon_tree_foliage.jpg")
            if os.path.exists(tree_img):
                p_img = doc.add_paragraph()
                apply_paragraph_formatting(p_img, alignment="center", is_rtl=False, line_spacing_dxa=240, space_before_pt=4, space_after_pt=2)
                p_img.add_run().add_picture(tree_img, width=Inches(5.0))
                p_cap = doc.add_paragraph()
                apply_paragraph_formatting(p_cap, alignment="center", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=8)
                r_c = p_cap.add_run("تصویر 1: دارچینی کا درخت، قدرتی مسکن اور نمو کی ہیئت (Cinnamomum verum Tree)")
                set_run_font(r_c, font_name="Jameel Noori Nastaleeq", size_pt=12, italic=True, color_rgb=(80, 80, 80))

        elif s.get("id") == "sec-3":
            leaf_img = os.path.join(base_dir, "cinnamon_leaves.jpg")
            if os.path.exists(leaf_img):
                p_img = doc.add_paragraph()
                apply_paragraph_formatting(p_img, alignment="center", is_rtl=False, line_spacing_dxa=240, space_before_pt=4, space_after_pt=2)
                p_img.add_run().add_picture(leaf_img, width=Inches(5.0))
                p_cap = doc.add_paragraph()
                apply_paragraph_formatting(p_cap, alignment="center", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=8)
                r_c = p_cap.add_run("تصویر 2: دارچینی کے پتے، رگوں کا نمایاں سہ شاخہ جال (Three-veined Leaf Venation)")
                set_run_font(r_c, font_name="Jameel Noori Nastaleeq", size_pt=12, italic=True, color_rgb=(80, 80, 80))

            fl_img = os.path.join(base_dir, "cinnamon_flowers_leaves.jpg")
            if os.path.exists(fl_img):
                p_img = doc.add_paragraph()
                apply_paragraph_formatting(p_img, alignment="center", is_rtl=False, line_spacing_dxa=240, space_before_pt=4, space_after_pt=2)
                p_img.add_run().add_picture(fl_img, width=Inches(5.0))
                p_cap = doc.add_paragraph()
                apply_paragraph_formatting(p_cap, alignment="center", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=8)
                r_c = p_cap.add_run("تصویر 3: دارچینی کے شگوفے، گچھے دار پھول اور نئی کونپلیں (Inflorescence & Foliage)")
                set_run_font(r_c, font_name="Jameel Noori Nastaleeq", size_pt=12, italic=True, color_rgb=(80, 80, 80))

        elif s.get("id") == "sec-6":
            map_img = os.path.join(base_dir, "ceylon_cinnamon_global_map.png")
            if os.path.exists(map_img):
                p_img = doc.add_paragraph()
                apply_paragraph_formatting(p_img, alignment="center", is_rtl=False, line_spacing_dxa=240, space_before_pt=6, space_after_pt=2)
                p_img.add_run().add_picture(map_img, width=Inches(5.8))
                p_cap = doc.add_paragraph()
                apply_paragraph_formatting(p_cap, alignment="center", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=8)
                r_c = p_cap.add_run("نقشہ 1: سیلون دارچینی کی عالمی پیداوار، تجارتی مراکز اور چینی کیسیا کے مابین جغرافیائی تقابل")
                set_run_font(r_c, font_name="Jameel Noori Nastaleeq", size_pt=12, italic=True, color_rgb=(80, 80, 80))

    out_std = os.path.join(base_dir, "Cinnamomum_verum_Urdu_Monograph.docx")
    out_complete = os.path.join(base_dir, "Cinnamomum_verum_Urdu_Monograph_Complete.docx")
    
    saved_path = None
    try:
        doc.save(out_std)
        print(f"[DOCX Output] Saved standard DOCX: {out_std} ({os.path.getsize(out_std):,} bytes)")
        saved_path = out_std
    except Exception as e:
        print(f"[Notice] {out_std} is locked: {e}")

    try:
        doc.save(out_complete)
        print(f"[DOCX Output] Saved complete DOCX: {out_complete} ({os.path.getsize(out_complete):,} bytes)")
        saved_path = out_complete
    except Exception as e:
        print(f"[Notice] {out_complete} is locked: {e}")

    if not saved_path:
        out_alt = os.path.join(base_dir, "Cinnamomum_verum_Urdu_Monograph_SingleSpaced.docx")
        doc.save(out_alt)
        print(f"[DOCX Output] Saved alternative DOCX: {out_alt} ({os.path.getsize(out_alt):,} bytes)")
        saved_path = out_alt
        
    return saved_path

def audit_word_count(html_path, docx_path):
    with open(html_path, "r", encoding="utf-8") as f:
        soup = BeautifulSoup(f.read(), "html.parser")
    html_text = soup.get_text()
    html_words = len(re.findall(r'\S+', html_text))

    doc = docx.Document(docx_path)
    docx_text = []
    for p in doc.paragraphs:
        docx_text.append(p.text)
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                docx_text.append(cell.text)
    full_docx_text = " ".join(docx_text)
    docx_words = len(re.findall(r'\S+', full_docx_text))

    print("\n" + "="*58)
    print("WORD COUNT AND CONTENT PARITY AUDIT:")
    print(f"HTML Word Count : {html_words:,} words")
    print(f"DOCX Word Count : {docx_words:,} words")
    parity = (docx_words / html_words) * 100 if html_words else 0
    print(f"Text Equivalence: {parity:.2f}% (Target: 99.0%+)")
    print("="*58)

if __name__ == "__main__":
    base_dir = get_base_dir()
    print(f"Starting UniTib Monograph Compiler Engine in: {base_dir}")
    meta = load_meta_info(base_dir)
    html_file = generate_master_html(base_dir, meta)
    docx_file = convert_html_to_docx(base_dir, html_file, meta)
    audit_word_count(html_file, docx_file)
