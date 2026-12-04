# -*- coding: utf-8 -*-
"""
UniTib Monograph Compiler Engine for Ferula assa-foetida
Strict Single Spacing, RTL Bidi, Far-Right Header/Footer, Centered Title, Right Headings, Justified Paragraphs/Lists
"""
import os
import re
import sys
from bs4 import BeautifulSoup, Tag, NavigableString
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn

sys.stdout.reconfigure(encoding='utf-8')

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SECTIONS_DIR = os.path.join(BASE_DIR, "sections")
MEDIA_DIR = os.path.join(BASE_DIR, "media")
META_PATH = os.path.join(BASE_DIR, "meta_info.txt")

def read_meta_info(path):
    meta = {
        "title": "ایرانی ھینگ (Ferula assa-foetida): خواص، تحقیق و معالجات",
        "short_desc": "ایرانی ھینگ (Ferula assa-foetida) پر سائنسی و طبی تحقیق: طبِ یونانی، آیوروید، سلفر بائیو ایکٹیو اجزاء، معدہ، اعصاب اور تنفس میں کلینیکل افادیت کا جائزہ۔",
        "labels": "ایرانی ھینگ, Ferula assa-foetida, طب یونانی, آیوروید, انجدان, Asafoetida, مفردات نباتیہ",
        "slug": "ferula-assa-foetida-hing-irani-research-monograph",
        "herb_urdu": "ایرانی ھینگ",
        "herb_latin": "Ferula assa-foetida L.",
        "english_subtitle": "Iranian Asafoetida / Hing — Comprehensive Academic & Pharmacognostical Monograph",
        "html_paragraphs": ""
    }
    if not os.path.exists(path):
        return meta
    
    with open(path, "r", encoding="utf-8") as f:
        text = f.read()

    m_t = re.search(r"^TITLE:\s*(.+)$", text, re.M)
    if m_t: meta["title"] = m_t.group(1).strip()
    m_sd = re.search(r"^SHORT_DESCRIPTION:\s*(.+)$", text, re.M)
    if m_sd: meta["short_desc"] = m_sd.group(1).strip()
    m_lb = re.search(r"^LABELS:\s*(.+)$", text, re.M)
    if m_lb: meta["labels"] = m_lb.group(1).strip()
    m_sl = re.search(r"^SLUG:\s*(.+)$", text, re.M)
    if m_sl: meta["slug"] = m_sl.group(1).strip()

    p_match = re.search(r"HTML_PARAGRAPHS:\s*(.*)", text, re.DOTALL)
    if p_match:
        meta["html_paragraphs"] = p_match.group(1).strip()

    return meta

def build_master_html(base_dir, sections_dir, meta):
    files = sorted([f for f in os.listdir(sections_dir) if f.endswith(".html")])
    print(f"[Dynamic Engine] Discovered {len(files)} content sections in: {sections_dir}")
    
    sections_content = []
    for fn in files:
        fp = os.path.join(sections_dir, fn)
        with open(fp, "r", encoding="utf-8") as f:
            c = f.read().strip()
            sections_content.append(c)
            print(f"  -> Loaded '{fn}' ({len(c):,} chars)")

    body_content = "\n\n".join(sections_content)

    html_header = f"""<!--
BLOGGER POST TITLE:
{meta['title']}

BLOGGER SEARCH DESCRIPTION:
{meta['short_desc']}

BLOGGER LABELS / TAGS:
{meta['labels']}

SLUG:
{meta['slug']}
-->

<main>
  <style>
    .monograph-body, .article-body, p {{
      text-align: justify;
      text-justify: inter-word;
      line-height: 1.5;
      margin-top: 0;
      margin-bottom: 10px;
      direction: rtl;
    }}
    li {{
      text-align: justify;
      line-height: 1.5;
      margin-bottom: 4px;
    }}
    h2.sec-heading {{
      text-align: right;
      color: #1b5e20;
      margin-top: 22px;
      margin-bottom: 8px;
    }}
    h3 {{
      text-align: right;
      color: #2e7d32;
      margin-top: 16px;
      margin-bottom: 6px;
    }}
    h4 {{
      text-align: right;
      color: #2e7d32;
      margin-top: 12px;
      margin-bottom: 4px;
    }}
    blockquote {{
      border-right: 4px solid #1b5e20;
      background-color: #f4f9f4;
      padding: 10px 16px;
      margin: 10px 0;
      border-radius: 4px;
      text-align: justify;
      line-height: 1.5;
    }}
    .botanical-figure {{
      text-align: center;
      margin: 20px 0;
    }}
    .botanical-figure img {{
      max-width: 85%;
      height: auto;
      border-radius: 8px;
      box-shadow: 0 4px 12px rgba(0,0,0,0.15);
    }}
    .botanical-figure figcaption {{
      font-size: 0.95rem;
      color: #1b5e20;
      margin-top: 8px;
      font-weight: bold;
      text-align: center;
    }}
  </style>

  <div id="risk-warning" dir="rtl" lang="ur" style="background-color: #fff3cd; color: #856404; border-right: 5px solid #ffeeba; padding: 18px 22px; margin-bottom: 25px; border-radius: 6px; box-shadow: 0 2px 8px rgba(0,0,0,0.05); font-family: 'Jameel Noori Nastaleeq', 'Noto Nastaliq Urdu', serif; text-align: justify; line-height: 1.5;">
    <h2 style="margin-top: 0; color: #856404; font-size: 1.35rem; text-align: right;">طبی و تحقیقی انتباہ (Health &amp; Research Disclaimer)</h2>
    <p style="font-size: 1.15rem; line-height: 1.5; margin-bottom: 0;">یہ مونوگراف طبِ یونانی، آیوروید، جدید فارماکولوجی اور پیئر ریویوڈ کلینیکل ٹرائلز کے عمیق جائزے کی روشنی میں محض تعلیمی، تدریسی اور تحقیقی مقاصد کے لیے تیار کیا گیا ہے۔ ایرانی ھینگ (Ferula assa-foetida) ایک چوتھے درجے کی انتہائی قوی اور گرم ادویاتی رال ہے۔ خام (Unpurified) ہینگ کا زیادہ مقدار میں استعمال منہ کے چھالے، معدے کی سوزش اور بلڈ پریشر میں تلاطم پیدا کر سکتا ہے۔ حاملہ خواتین اور شیر خوار بچوں کے لیے ہینگ کا استعمال قطعی طور پر ممنوع ہے۔ کسی بھی قسم کے معالجاتی استعمال سے قبل اسے دیسی گھی میں بریاں (مدبر) کرنا اور مستند حکیم یا رجسٹرڈ معالج سے انفرادی مشاورت حاصل کرنا لازمی ہے۔</p>
  </div>

  <article>
    <section dir="rtl" lang="ur" class="article-body" style="font-family: 'Jameel Noori Nastaleeq', 'Noto Nastaliq Urdu', serif;">
      <header class="article-meta" style="border-bottom: 1px solid #e9ecef; padding-bottom: 12px; margin-bottom: 20px;">
        <p style="color: #6c757d; font-size: 1.05rem; margin-bottom: 0; text-align: right;"><strong>آخری تحقیقی و علمی جائزہ:</strong> <time datetime="2026-11-04">4 نومبر 2026ء</time> | <strong>تحقیقی ٹیم:</strong> شعبہ نباتیات و مفردات، UniTib Foundation | <strong>ویب سائٹ:</strong> UniTib.Com</p>
      </header>

{body_content}

    </section>
  </article>
</main>
"""
    out_html = os.path.join(base_dir, "Ferula_assa_foetida_Urdu_Monograph.html")
    with open(out_html, "w", encoding="utf-8") as f:
        f.write(html_header)
    print(f"\n[HTML Output] Successfully compiled master HTML: {out_html} ({os.path.getsize(out_html):,} bytes)")
    return out_html

def set_cell_shading(cell, color_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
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
    
    # Page setup: A4, 0.8 in margins, SECTION BIDI = TRUE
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

    # First Page Header & Footer (Blank)
    _ = sec.first_page_header.paragraphs[0]
    _ = sec.first_page_footer.paragraphs[0]

    # Running Header (Pages 2+): Herb title on the FAR RIGHT margin
    header = sec.header
    p_h = header.paragraphs[0]
    apply_paragraph_formatting(p_h, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=0)
    r_h = p_h.add_run(f"{meta['herb_urdu']} ({meta['herb_latin']})")
    set_run_font(r_h, font_name="Jameel Noori Nastaleeq", size_pt=12.5, bold=True, color_rgb=(27, 94, 32), is_complex=True)
    pPr_h = p_h._p.get_or_add_pPr()
    pBdr_h = parse_xml(f'''
        <w:pBdr {nsdecls("w")}>
            <w:bottom w:val="single" w:sz="6" w:space="4" w:color="2E7D32"/>
        </w:pBdr>
    ''')
    pPr_h.append(pBdr_h)

    # Running Footer (Pages 2+): Page number on the FAR RIGHT margin
    footer = sec.footer
    p_f = footer.paragraphs[0]
    apply_paragraph_formatting(p_f, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=0)
    r_f_txt = p_f.add_run("صفحہ ")
    set_run_font(r_f_txt, font_name="Jameel Noori Nastaleeq", size_pt=11, color_rgb=(100, 110, 120), is_complex=True)
    fldSimple = parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="PAGE"/>')
    p_f._p.append(fldSimple)
    pPr_f = p_f._p.get_or_add_pPr()
    pBdr_f = parse_xml(f'''
        <w:pBdr {nsdecls("w")}>
            <w:top w:val="single" w:sz="4" w:space="3" w:color="D5D8DC"/>
        </w:pBdr>
    ''')
    pPr_f.append(pBdr_f)

    with open(html_path, "r", encoding="utf-8") as f:
        soup = BeautifulSoup(f.read(), "html.parser")

    # Title Page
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

    hero_img = os.path.join(base_dir, "media", "ferula_assa_foetida_resin.jpg")
    if os.path.exists(hero_img):
        p_hero = doc.add_paragraph()
        apply_paragraph_formatting(p_hero, alignment="center", is_rtl=False, line_spacing_dxa=240, space_before_pt=2, space_after_pt=10)
        p_hero.add_run().add_picture(hero_img, width=Inches(4.8))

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

    # Risk Warning Box (Page 2)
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

    # Process Sections
    sections = soup.find_all("section", class_="monograph-section")
    print(f"[DOCX Builder] Processing {len(sections)} sections into Word document...")
    
    for sec_idx, s in enumerate(sections):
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
                        cell_text = cell.get_text()
                        is_eng_cell = is_predominantly_english(cell_text)
                        cell_alignment = "center" if is_header_row else ("left" if is_eng_cell else "right")
                        
                        apply_paragraph_formatting(cp, alignment=cell_alignment, 
                                                   is_rtl=not is_eng_cell, line_spacing_dxa=240, space_before_pt=0, space_after_pt=0)
                        
                        font_color = (255, 255, 255) if is_header_row else (33, 33, 33)
                        font_size = 14 if is_header_row else 13.5
                        process_inline(cp, cell, default_size=font_size, default_color=font_color, is_bold=is_header_row)

                p_sp = doc.add_paragraph()
                apply_paragraph_formatting(p_sp, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=6)

            elif tname == "figure":
                img_tag = elem.find("img")
                cap_tag = elem.find("figcaption")
                if img_tag and img_tag.get("src"):
                    rel_src = img_tag["src"].replace("/", os.sep).replace("\\", os.sep)
                    full_img_path = os.path.join(base_dir, rel_src)
                    if os.path.exists(full_img_path):
                        p_img = doc.add_paragraph()
                        apply_paragraph_formatting(p_img, alignment="center", is_rtl=False, line_spacing_dxa=240, space_before_pt=8, space_after_pt=3)
                        p_img.add_run().add_picture(full_img_path, width=Inches(4.8))
                        
                        if cap_tag:
                            p_cap = doc.add_paragraph()
                            apply_paragraph_formatting(p_cap, alignment="center", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=8)
                            r_c = p_cap.add_run(cap_tag.get_text().strip())
                            set_run_font(r_c, font_name="Jameel Noori Nastaleeq", size_pt=12, italic=True, color_rgb=(27, 94, 32))

    out_std = os.path.join(base_dir, "Ferula_assa_foetida_Urdu_Monograph.docx")
    try:
        doc.save(out_std)
        print(f"[DOCX Output] Saved standard DOCX: {out_std} ({os.path.getsize(out_std):,} bytes)")
    except Exception as e:
        print(f"[Notice] {out_std} save error: {e}")

    return out_std

def audit_word_count(html_path, docx_path):
    with open(html_path, "r", encoding="utf-8") as f:
        soup = BeautifulSoup(f.read(), "html.parser")
        h_text = soup.get_text()
        h_words = len(re.findall(r'\b\w+\b', h_text))

    d_words = 0
    if os.path.exists(docx_path):
        doc = docx.Document(docx_path)
        full_text = []
        for p in doc.paragraphs:
            full_text.append(p.text)
        for t in doc.tables:
            for row in t.rows:
                for c in row.cells:
                    full_text.append(c.text)
        d_words = len(re.findall(r'\b\w+\b', " ".join(full_text)))

    ratio = (d_words / h_words * 100) if h_words > 0 else 0
    print("\n" + "="*58)
    print("WORD COUNT AND CONTENT PARITY AUDIT:")
    print(f"HTML Word Count : {h_words:,} words")
    print(f"DOCX Word Count : {d_words:,} words")
    print(f"Text Equivalence: {ratio:.2f}% (Target: 99.0%+)")
    print("="*58)

if __name__ == "__main__":
    print(f"Starting UniTib Monograph Compiler Engine for Ferula assa-foetida in: {BASE_DIR}")
    meta = read_meta_info(META_PATH)
    html_file = build_master_html(BASE_DIR, SECTIONS_DIR, meta)
    docx_file = convert_html_to_docx(BASE_DIR, html_file, meta)
    audit_word_count(html_file, docx_file)
