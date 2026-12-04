# -*- coding: utf-8 -*-
"""
UniTib Monograph Compiler Engine for Ferula assa-foetida L. (ایرانی ھینگ)
Strict Single Spacing, RTL Bidi, Two-Sided Header (UniTib.Com Left, Herb Right),
Right-Anchored Footer, Centered Title, Right Headings & FAQs, Justified Paragraphs/Lists,
and Microsoft Uighur font for Arabic & Persian passages.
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
        "english_subtitle": "Iranian Asafoetida (Ferula assa-foetida L.) — Comprehensive Academic Research Monograph",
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

    disclaimer_text = (
        "یہ مونوگراف طبِ یونانی، آیوروید، جدید فارماکولوجی اور ہم عصر سائنسی تحقیقات کی روشنی میں محض تدریسی اور تحقیقی مقاصد کے لیے تحریر کیا گیا ہے۔ "
        "ایرانی ھینگ (Ferula assa-foetida L.) چوتھے درجے کی انتہائی گرم اور خشک ادویاتی رال (Oleo-gum-resin) ہے۔ اپنی شدید گرمی اور حرافت کے باعث "
        "یہ قوی مدرِ حیض اور مسقطِ حمل (Abortifacient) ہے۔ لہٰذا دورانِ حمل اس کا اندرونی استعمال سخت ممنوع ہے۔ شیر خوار بچوں میں میتھیموگلوبینیمیا کے خطرے "
        "اور خون پتلا کرنے والی ادویات کے ساتھ اس کے باقاعدہ معالجاتی استعمال سے قبل مستند معالج یا رجسٹرڈ طبیب سے انفرادی مشورہ ناگزیر ہے۔"
    )

    # Strictly following UNITIB_TEMPLATE/Post_Template_URDU.html and Page_Template_URDU_Ihsan.html
    # ZERO injected <style> block - untib.xml provides all native CSS styling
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
  <aside id="risk-warning" dir="rtl" lang="ur" role="note" aria-label="طبی انتباہ">
    <h2>طبی و تحقیقی انتباہ (Health &amp; Research Disclaimer)</h2>
    <p>{disclaimer_text}</p>
  </aside>

  <article>
    <section class="monograph-intro" dir="rtl" lang="ur">
      <header class="article-meta">
        <p><strong>آخری تحقیقی و طبی جائزہ:</strong> <time datetime="2026-11-14">14 نومبر 2026</time> | <strong>تحقیق و تدوین:</strong> شعبہ نباتیات و مفردات، یونٹ بی فاؤنڈیشن (UniTib Foundation) | <strong>ویب سائٹ:</strong> UniTib.Com</p>
      </header>

      <div class="separator" style="clear: both; text-align: center; margin: 20px 0;">
        <img alt="ایرانی ھینگ (Ferula assa-foetida L.) — مستند رال اور نباتاتی ساخت" 
             fetchpriority="high" 
             height="540" 
             loading="eager" 
             src="media/ferula_assa_foetida_resin.jpg" 
             title="ایرانی ھینگ (Ferula assa-foetida)" 
             width="960" 
             style="display: block; max-width: 100%; height: auto; margin: 0 auto; border-radius: 8px; box-shadow: 0 4px 12px rgba(0,0,0,0.1);" />
      </div>

      <h2>خلاصۂ مونوگراف (Executive Summary)</h2>
      <p>{meta['short_desc']}</p>
    </section>

{body_content}
  </article>

  <aside id="about-author" dir="rtl" lang="ur">
    <img alt="حکیم محمد احسان قادر" loading="lazy" src="https://blogger.googleusercontent.com/img/a/AVvXsEgX41xI76UxvzAyG1v3OGKVXgoQZQKPbhpQ9kiesNUi0-iIrqiSd_QqGxnw60XUQlygX236WdWbyq5fJzH04Frqg9xipGc5Bb02FIMl29VlrhX0E3zEfj2DNSnHLAMU8NnChO8DOblPFunuuAJib8jwFHlf7LHXoIzRMHdBT9m6uVfaJ_wC58dAKrXXwiU=rw" />
    <div>
      <p><strong>مصنف کے بارے میں</strong></p>
      <h3><a href="https://www.unitib.com/p/hakeem-ihsan-qadir.html" rel="author">حکیم محمد احسان قادر</a></h3>
      <p>حکیم محمد احسان قادر طبِ یونانی کے معالج، ماہرِ حجامہ اور روایتی طب کے معلم ہیں۔ انہوں نے فاضل طب و جراحت (FTJ) کی تعلیم حاصل کی، جبکہ حجامہ اور آیورویدک ادویاتی نباتات کے حوالے سے بھی خصوصی تربیت حاصل کی۔ وہ یونٹ بی (UniTib) کے شریک بانی اور مصنف ہیں، جن کی تحقیق کا مقصد مفرداتِ نباتیہ کے کلاسیکی یونانی و آیورویدک اصولوں کو ہم عصر سائنسی اور فارماکولوجیکل شواہد کے ساتھ عام فہم علمی انداز میں پیش کرنا ہے۔</p>
    </div>
  </aside>
</main>

<script type="application/ld+json">
{{
  "@context": "https://schema.org",
  "@graph": [
    {{
      "@type": "WebPage",
      "@id": "https://www.unitib.com/{meta['slug']}.html#webpage",
      "url": "https://www.unitib.com/{meta['slug']}.html",
      "name": "{meta['title']}",
      "description": "{meta['short_desc']}",
      "inLanguage": "ur",
      "datePublished": "2026-11-14T00:00:00+05:00",
      "dateModified": "2026-11-14T00:00:00+05:00",
      "lastReviewed": "2026-11-14",
      "isPartOf": {{
        "@id": "https://www.unitib.com/#website"
      }},
      "publisher": {{
        "@id": "https://www.unitib.com/#organization"
      }},
      "author": {{
        "@id": "https://www.unitib.com/p/gm-latifzadeh.html#person"
      }},
      "mainEntity": {{
        "@id": "https://www.unitib.com/{meta['slug']}.html#article"
      }}
    }},
    {{
      "@type": "Article",
      "@id": "https://www.unitib.com/{meta['slug']}.html#article",
      "mainEntityOfPage": {{
        "@id": "https://www.unitib.com/{meta['slug']}.html#webpage"
      }},
      "headline": "{meta['title']}",
      "alternativeHeadline": "{meta['english_subtitle']}",
      "description": "{meta['short_desc']}",
      "inLanguage": "ur",
      "keywords": [
        "ایرانی ھینگ",
        "Ferula assa-foetida",
        "Asafoetida",
        "طب یونانی",
        "آیوروید",
        "انجدان",
        "مفردات نباتیہ"
      ],
      "author": {{
        "@id": "https://www.unitib.com/p/gm-latifzadeh.html#person"
      }},
      "publisher": {{
        "@id": "https://www.unitib.com/#organization"
      }}
    }},
    {{
      "@type": "Person",
      "@id": "https://www.unitib.com/p/gm-latifzadeh.html#person",
      "name": "حکیم محمد احسان قادر",
      "alternateName": "Hakeem Ihsan Qadir",
      "url": "https://www.unitib.com/p/hakeem-ihsan-qadir.html",
      "image": "https://blogger.googleusercontent.com/img/a/AVvXsEgX41xI76UxvzAyG1v3OGKVXgoQZQKPbhpQ9kiesNUi0-iIrqiSd_QqGxnw60XUQlygX236WdWbyq5fJzH04Frqg9xipGc5Bb02FIMl29VlrhX0E3zEfj2DNSnHLAMU8NnChO8DOblPFunuuAJib8jwFHlf7LHXoIzRMHdBT9m6uVfaJ_wC58dAKrXXwiU=rw",
      "jobTitle": "UniTib Co-founder and Natural Health Author"
    }},
    {{
      "@type": "Organization",
      "@id": "https://www.unitib.com/#organization",
      "name": "UniTib",
      "url": "https://www.unitib.com/",
      "logo": {{
        "@type": "ImageObject",
        "url": "https://blogger.googleusercontent.com/img/a/AVvXsEhjrkL2ICh8SfYiueB9KRaNBYYh8231Hy6Fx_bqiN4GPLTDVpzJf0gnKWxTwJB2uRe42eI5ukciQoqO4MmVMBsCC2FC67vTSYb7rFuaoSB4yuprmYvMyIxAlqkP4oCL7Wc2xNmo4fs0BWw_S6rJ4un0aXBCyJMB08L9P2T-dTLxrWIlHEIEUFzX0tNnl6E=s150"
      }}
    }}
  ]
}}
</script>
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
    p.paragraph_format.keep_with_next = keep_with_next
    p.paragraph_format.space_before = Pt(space_before_pt)
    p.paragraph_format.space_after = Pt(space_after_pt)
    p.paragraph_format.line_spacing = Pt(line_spacing_dxa / 20.0)
    
    if alignment == "right":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif alignment == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif alignment == "left":
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

def add_heading_with_bilingual_runs(p, elem, default_size=16.5, default_color=(46, 125, 50)):
    raw_text = elem.get_text()
    text = re.sub(r'\s+', ' ', raw_text).strip().lstrip('\u200f').lstrip('\u200e')
    m = re.match(r'^(.*?)\s*(\([A-Za-z0-9\s,&/\-—\.:\?\'\"]+\))\s*$', text)
    if m:
        urdu_part = m.group(1).strip()
        english_part = m.group(2).strip()
        
        r_ur = p.add_run(urdu_part)
        set_run_font(r_ur, font_name="Jameel Noori Nastaleeq", size_pt=default_size, bold=True, color_rgb=default_color, is_complex=True)
        
        r_en = p.add_run(" " + english_part)
        set_run_font(r_en, font_name="Calibri", size_pt=max(12, default_size - 1.5), bold=True, color_rgb=default_color, is_complex=False)
    else:
        r = p.add_run(text)
        set_run_font(r, font_name="Jameel Noori Nastaleeq", size_pt=default_size, bold=True, color_rgb=default_color, is_complex=True)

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
                size_to_use = default_size
                if font_to_use == "Microsoft Uighur":
                    size_to_use = default_size + 3.5  # Slightly larger for Microsoft Uighur readability
                r = p.add_run(text)
                set_run_font(r, font_name=font_to_use, size_pt=size_to_use, bold=is_bold, italic=is_italic, 
                             color_rgb=default_color, is_complex=not pure_en)
        elif isinstance(child, Tag):
            tag_name = child.name.lower()
            child_bold = is_bold or tag_name in ['strong', 'b', 'th']
            child_italic = is_italic or tag_name in ['em', 'i']
            child_size = default_size
            child_color = default_color
            
            dir_attr = child.get('dir', '').lower()
            lang_attr = child.get('lang', '').lower()
            style_attr = child.get('style', '').lower()
            
            tag_font = default_font
            if lang_attr in ['ar', 'fa'] or 'microsoft uighur' in style_attr:
                tag_font = "Microsoft Uighur"
                child_size = 18
            elif dir_attr == 'ltr' or is_predominantly_english(child.get_text()):
                tag_font = "Calibri"
            
            if tag_name == 'small':
                child_size = max(11, default_size - 3)
                child_color = (90, 100, 110)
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

    # ==================== RUNNING HEADER (PAGES 2+) ====================
    # 2-Sided Balanced Header Table (UniTib.Com Left, Herb Right)
    header = sec.header
    tbl_h = header.add_table(rows=1, cols=2, width=Inches(6.67))
    tblPr_h = tbl_h._tbl.tblPr
    tblBorders_h = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:bottom w:val="single" w:sz="6" w:space="4" w:color="2E7D32"/>
            <w:top w:val="none"/>
            <w:left w:val="none"/>
            <w:right w:val="none"/>
            <w:insideH w:val="none"/>
            <w:insideV w:val="none"/>
        </w:tblBorders>
    ''')
    tblPr_h.append(tblBorders_h)

    c_hl = tbl_h.cell(0, 0)
    c_hr = tbl_h.cell(0, 1)
    c_hl.width = Inches(2.2)
    c_hr.width = Inches(4.47)

    p_hl = c_hl.paragraphs[0]
    apply_paragraph_formatting(p_hl, alignment="left", is_rtl=False, line_spacing_dxa=240, space_before_pt=0, space_after_pt=0)
    r_hl = p_hl.add_run("UniTib.Com")
    set_run_font(r_hl, font_name="Calibri", size_pt=10, bold=True, color_rgb=(46, 125, 50), is_complex=False)

    p_hr = c_hr.paragraphs[0]
    apply_paragraph_formatting(p_hr, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=0)
    r_hr = p_hr.add_run(f"{meta['herb_urdu']} ({meta['herb_latin']})")
    set_run_font(r_hr, font_name="Jameel Noori Nastaleeq", size_pt=12.5, bold=True, color_rgb=(27, 94, 32), is_complex=True)

    # ==================== RUNNING FOOTER (PAGES 2+) ====================
    # 2-Sided Footer Table (Series Left, Page Number strictly Far Right)
    footer = sec.footer
    tbl_f = footer.add_table(rows=1, cols=2, width=Inches(6.67))
    tblPr_f = tbl_f._tbl.tblPr
    tblBorders_f = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="4" w:space="4" w:color="CCCCCC"/>
            <w:bottom w:val="none"/>
            <w:left w:val="none"/>
            <w:right w:val="none"/>
            <w:insideH w:val="none"/>
            <w:insideV w:val="none"/>
        </w:tblBorders>
    ''')
    tblPr_f.append(tblBorders_f)

    c_fl = tbl_f.cell(0, 0)
    c_fr = tbl_f.cell(0, 1)
    c_fl.width = Inches(3.3)
    c_fr.width = Inches(3.37)

    p_fl = c_fl.paragraphs[0]
    apply_paragraph_formatting(p_fl, alignment="left", is_rtl=False, line_spacing_dxa=240, space_before_pt=0, space_after_pt=0)
    r_fl = p_fl.add_run("UniTib.com — مفرداتِ نباتیہ تحقیقی سیریز")
    set_run_font(r_fl, font_name="Calibri", size_pt=9.5, color_rgb=(120, 120, 120), is_complex=False)

    p_fr = c_fr.paragraphs[0]
    apply_paragraph_formatting(p_fr, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=0)
    r_fr = p_fr.add_run("صفحہ ")
    set_run_font(r_fr, font_name="Jameel Noori Nastaleeq", size_pt=11.5, color_rgb=(100, 110, 120), is_complex=True)
    
    fld1 = parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="PAGE"/>')
    p_fr._p.append(fld1)

    with open(html_path, "r", encoding="utf-8") as f:
        soup = BeautifulSoup(f.read(), "html.parser")

    # ==================== COVER / TITLE BLOCK ====================
    # Hero Image
    hero_img_path = os.path.join(base_dir, "media", "ferula_assa_foetida_resin.jpg")
    if os.path.exists(hero_img_path):
        p_img = doc.add_paragraph()
        apply_paragraph_formatting(p_img, alignment="center", is_rtl=False, line_spacing_dxa=240, space_before_pt=0, space_after_pt=10)
        p_img.add_run().add_picture(hero_img_path, width=Inches(6.2))

    # Main Urdu Title: CENTER
    p_t = doc.add_paragraph()
    apply_paragraph_formatting(p_t, alignment="center", is_rtl=True, line_spacing_dxa=240, space_before_pt=4, space_after_pt=4)
    r_t = p_t.add_run(meta["title"])
    set_run_font(r_t, font_name="Jameel Noori Nastaleeq", size_pt=26, bold=True, color_rgb=(27, 94, 32))

    # English Subtitle: CENTER
    p_st = doc.add_paragraph()
    apply_paragraph_formatting(p_st, alignment="center", is_rtl=False, line_spacing_dxa=240, space_before_pt=2, space_after_pt=12)
    r_st = p_st.add_run(meta["english_subtitle"])
    set_run_font(r_st, font_name="Calibri", size_pt=13, bold=True, italic=True, color_rgb=(46, 125, 50), is_complex=False)

    # Executive Summary Heading: RIGHT ALIGNED
    p_dh = doc.add_paragraph()
    apply_paragraph_formatting(p_dh, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=8, space_after_pt=2, keep_with_next=True)
    pPr_dh = p_dh._p.get_or_add_pPr()
    pBdr_dh = parse_xml(f'''
        <w:pBdr {nsdecls("w")}>
            <w:right w:val="single" w:sz="24" w:space="12" w:color="2E7D32"/>
        </w:pBdr>
    ''')
    pPr_dh.append(pBdr_dh)
    shd_dh = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F4F9F4"/>')
    pPr_dh.append(shd_dh)
    r_dh = p_dh.add_run("خلاصۂ مونوگراف (Executive Summary):")
    set_run_font(r_dh, font_name="Jameel Noori Nastaleeq", size_pt=15.5, bold=True, color_rgb=(27, 94, 32))

    # Executive Summary Body Paragraph: JUSTIFIED
    p_db = doc.add_paragraph()
    apply_paragraph_formatting(p_db, alignment="justify", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=8)
    pPr_db = p_db._p.get_or_add_pPr()
    pBdr_db = parse_xml(f'''
        <w:pBdr {nsdecls("w")}>
            <w:right w:val="single" w:sz="24" w:space="12" w:color="2E7D32"/>
        </w:pBdr>
    ''')
    pPr_db.append(pBdr_db)
    shd_db = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F4F9F4"/>')
    pPr_db.append(shd_db)
    r_db = p_db.add_run(meta["short_desc"])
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
        rw_h2 = rw.find("h2")
        if rw_h2:
            p_rh = doc.add_paragraph()
            apply_paragraph_formatting(p_rh, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=6, space_after_pt=2, keep_with_next=True)
            pPr_rh = p_rh._p.get_or_add_pPr()
            pBdr_rh = parse_xml(f'''
                <w:pBdr {nsdecls("w")}>
                    <w:right w:val="single" w:sz="24" w:space="12" w:color="D4AC0D"/>
                </w:pBdr>
            ''')
            pPr_rh.append(pBdr_rh)
            shd_rh = parse_xml(f'<w:shd {nsdecls("w")} w:fill="FEF9E7"/>')
            pPr_rh.append(shd_rh)
            r_h = p_rh.add_run(rw_h2.get_text().strip())
            set_run_font(r_h, font_name="Jameel Noori Nastaleeq", size_pt=15.5, bold=True, color_rgb=(183, 149, 11))
            
        rw_p = rw.find("p")
        if rw_p:
            p_rb = doc.add_paragraph()
            apply_paragraph_formatting(p_rb, alignment="justify", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=8)
            pPr_rb = p_rb._p.get_or_add_pPr()
            pBdr_rb = parse_xml(f'''
                <w:pBdr {nsdecls("w")}>
                    <w:right w:val="single" w:sz="24" w:space="12" w:color="D4AC0D"/>
                </w:pBdr>
            ''')
            pPr_rb.append(pBdr_rb)
            shd_rb = parse_xml(f'<w:shd {nsdecls("w")} w:fill="FEF9E7"/>')
            pPr_rb.append(shd_rb)
            process_inline(p_rb, rw_p, default_size=14, default_color=(120, 90, 0))

    # Process Sections
    sections = soup.find_all(class_="monograph-section")
    print(f"[DOCX Builder] Processing {len(sections)} sections into Word document...")
    
    for sec_idx, s in enumerate(sections):
        for elem in s.children:
            if not isinstance(elem, Tag):
                continue
            tname = elem.name.lower()
            
            if tname == "h2":
                p = doc.add_paragraph()
                apply_paragraph_formatting(p, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=14, space_after_pt=4, keep_with_next=True)
                add_heading_with_bilingual_runs(p, elem, default_size=18, default_color=(27, 94, 32))
                
            elif tname == "h3":
                p = doc.add_paragraph()
                apply_paragraph_formatting(p, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=10, space_after_pt=3, keep_with_next=True)
                add_heading_with_bilingual_runs(p, elem, default_size=16.5, default_color=(46, 125, 50))

            elif tname == "h4":
                p = doc.add_paragraph()
                apply_paragraph_formatting(p, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=8, space_after_pt=2, keep_with_next=True)
                add_heading_with_bilingual_runs(p, elem, default_size=15.5, default_color=(46, 125, 50))

            elif tname == "p":
                p = doc.add_paragraph()
                apply_paragraph_formatting(p, alignment="justify", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=4)
                
                lang = elem.get("lang", "").lower()
                style = elem.get("style", "").lower()
                font_to_use = "Jameel Noori Nastaleeq"
                p_size = 15
                if lang in ["ar", "fa"] or "microsoft uighur" in style:
                    font_to_use = "Microsoft Uighur"
                    p_size = 18
                elif elem.get("dir", "").lower() == "ltr" or is_predominantly_english(elem.get_text()):
                    font_to_use = "Calibri"
                process_inline(p, elem, default_size=p_size, default_color=(33, 33, 33), default_font=font_to_use)

            elif tname == "blockquote":
                for bchild in elem.find_all("p", recursive=False):
                    p = doc.add_paragraph()
                    apply_paragraph_formatting(p, alignment="justify", is_rtl=True, line_spacing_dxa=240, space_before_pt=2, space_after_pt=3)
                    pPr = p._p.get_or_add_pPr()
                    pBdr = parse_xml(f'''
                        <w:pBdr {nsdecls("w")}>
                            <w:right w:val="single" w:sz="18" w:space="10" w:color="2E7D32"/>
                        </w:pBdr>
                    ''')
                    pPr.append(pBdr)
                    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F4F9F4"/>')
                    pPr.append(shd)

                    lang = bchild.get("lang", "").lower()
                    style = bchild.get("style", "").lower()
                    b_font = "Jameel Noori Nastaleeq"
                    b_size = 14.5
                    if lang in ["ar", "fa"] or "microsoft uighur" in style:
                        b_font = "Microsoft Uighur"
                        b_size = 18
                    elif bchild.get("dir", "").lower() == "ltr" or is_predominantly_english(bchild.get_text()):
                        b_font = "Calibri"

                    process_inline(p, bchild, default_size=b_size, default_color=(20, 60, 20), is_italic=False, default_font=b_font)

                sm = elem.find("small")
                if sm:
                    p_sm = doc.add_paragraph()
                    apply_paragraph_formatting(p_sm, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=4)
                    pPr = p_sm._p.get_or_add_pPr()
                    pBdr = parse_xml(f'''
                        <w:pBdr {nsdecls("w")}>
                            <w:right w:val="single" w:sz="18" w:space="10" w:color="2E7D32"/>
                        </w:pBdr>
                    ''')
                    pPr.append(pBdr)
                    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F4F9F4"/>')
                    pPr.append(shd)
                    process_inline(p_sm, sm, default_size=12, default_color=(90, 100, 110), default_font="Jameel Noori Nastaleeq")

            elif tname in ["ul", "ol"]:
                is_ordered = (tname == "ol")
                for li_idx, li in enumerate(elem.find_all("li", recursive=False)):
                    p = doc.add_paragraph()
                    apply_paragraph_formatting(p, alignment="justify", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=2)
                    bullet_prefix = f"{li_idx+1}. " if is_ordered else "•  "
                    r_pre = p.add_run(bullet_prefix)
                    set_run_font(r_pre, font_name="Calibri" if is_ordered else "Jameel Noori Nastaleeq", 
                                 size_pt=14, bold=True, color_rgb=(46, 125, 50), is_complex=not is_ordered)
                    process_inline(p, li, default_size=14.5, default_color=(33, 33, 33))

            elif (tname == "div" and any(c in elem.get("class", []) for c in ["table-responsive", "table-container"])) or tname == "table":
                t = elem if tname == "table" else elem.find("table")
                if t:
                    rows = t.find_all("tr")
                    num_rows = len(rows)
                    num_cols = max(len(r.find_all(["th", "td"])) for r in rows) if num_rows else 0
                    
                    if num_rows and num_cols:
                        table = doc.add_table(rows=num_rows, cols=num_cols)
                        table.alignment = WD_TABLE_ALIGNMENT.CENTER
                        
                        tblPr = table._tbl.tblPr
                        tblBorders = parse_xml(f'''
                            <w:tblBorders {nsdecls("w")}>
                                <w:top w:val="single" w:sz="6" w:space="0" w:color="1B5E20"/>
                                <w:bottom w:val="single" w:sz="8" w:space="0" w:color="1B5E20"/>
                                <w:insideH w:val="single" w:sz="4" w:space="0" w:color="E0E0E0"/>
                                <w:left w:val="none"/>
                                <w:right w:val="none"/>
                                <w:insideV w:val="none"/>
                            </w:tblBorders>
                        ''')
                        tblPr.append(tblBorders)

                        for r_idx, row in enumerate(rows):
                            is_header = (row.find_parent("thead") is not None or r_idx == 0)
                            cells = row.find_all(["th", "td"])
                            
                            for c_idx, cell_data in enumerate(cells):
                                if c_idx >= num_cols:
                                    break
                                cell = table.cell(r_idx, c_idx)
                                set_cell_margins(cell, top=80, bottom=80, left=120, right=120)
                                
                                p = cell.paragraphs[0]
                                cell_text = cell_data.get_text().strip()
                                pure_en = is_predominantly_english(cell_text)
                                cell_align = "left" if pure_en else "right"
                                
                                apply_paragraph_formatting(p, alignment=cell_align, is_rtl=not pure_en, line_spacing_dxa=240, space_before_pt=0, space_after_pt=0)

                                if is_header:
                                    set_cell_shading(cell, "1B5E20")
                                    process_inline(p, cell_data, default_size=13.5, default_color=(255, 255, 255), is_bold=True)
                                else:
                                    bg_color = "F9FCF9" if r_idx % 2 == 1 else "FFFFFF"
                                    set_cell_shading(cell, bg_color)
                                    is_row_hdr = (cell_data.name == "th")
                                    text_color = (20, 80, 30) if is_row_hdr else (33, 33, 33)
                                    process_inline(p, cell_data, default_size=13, default_color=text_color, is_bold=is_row_hdr)
                                    
                        p_sp = doc.add_paragraph()
                        apply_paragraph_formatting(p_sp, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=4)

            elif tname == "figure":
                img = elem.find("img")
                if img and img.get("src"):
                    src = img["src"]
                    clean_src = os.path.basename(src)
                    img_disk_path = os.path.join(base_dir, "media", clean_src)
                    
                    if os.path.exists(img_disk_path):
                        p_fig = doc.add_paragraph()
                        apply_paragraph_formatting(p_fig, alignment="center", is_rtl=False, line_spacing_dxa=240, space_before_pt=6, space_after_pt=2)
                        p_fig.add_run().add_picture(img_disk_path, width=Inches(5.8))
                        
                        fc = elem.find("figcaption")
                        if fc:
                            p_cap = doc.add_paragraph()
                            apply_paragraph_formatting(p_cap, alignment="center", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=6)
                            process_inline(p_cap, fc, default_size=12.5, default_color=(27, 94, 32), is_bold=True)

            elif tname == "div" and "faq-item" in elem.get("class", []):
                for fchild in elem.children:
                    if not isinstance(fchild, Tag): continue
                    f_tag = fchild.name.lower()
                    if f_tag == "h3":
                        p = doc.add_paragraph()
                        apply_paragraph_formatting(p, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=8, space_after_pt=2, keep_with_next=True)
                        add_heading_with_bilingual_runs(p, fchild, default_size=15.5, default_color=(27, 94, 32))
                    elif f_tag == "p":
                        p = doc.add_paragraph()
                        apply_paragraph_formatting(p, alignment="justify", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=4)
                        process_inline(p, fchild, default_size=14.5, default_color=(33, 33, 33))

    out_docx = os.path.join(base_dir, "Ferula_assa_foetida_Urdu_Monograph.docx")
    fixed_docx = os.path.join(base_dir, "Ferula_assa_foetida_Urdu_Monograph_Fixed.docx")
    target_doc = out_docx
    try:
        doc.save(out_docx)
        print(f"[DOCX Output] Successfully saved python-docx output: {out_docx}")
    except PermissionError:
        target_doc = fixed_docx
        doc.save(target_doc)
        print(f"[DOCX Output] Note: {out_docx} is open in Word. Saved initial output to: {target_doc}")

    # Native Microsoft Word Layout Engine Lock (Guarantees RTL Reading Order & Single Line Spacing)
    try:
        import win32com.client, shutil
        word = win32com.client.Dispatch('Word.Application')
        word.Visible = False
        word.DisplayAlerts = 0
        wdoc = word.Documents.Open(target_doc)
        for i in range(1, wdoc.Paragraphs.Count + 1):
            wp = wdoc.Paragraphs.Item(i)
            txt = wp.Range.Text.strip()
            wp.LineSpacingRule = 0  # wdLineSpaceSingle (Strict Single Line Spacing)
            
            # Paragraph 1 is the Hero Image
            if i == 1:
                wp.Alignment = 1    # wdAlignParagraphCenter
                continue
                
            # Cover Title, Subtitle, and Metadata
            if txt == meta["title"] or txt == meta["english_subtitle"] or "تحقیق و تدوین" in txt or "ویب پورٹل" in txt:
                wp.Alignment = 1    # wdAlignParagraphCenter
                wp.ReadingOrder = 1 # wdReadingOrderRtl
                continue
                
            # Check if heading (H2, H3, H4, FAQ Questions, Executive Summary Heading, Disclaimer Heading)
            is_hdr = (txt.startswith('سیکشن') or 'سیکشن ' in txt[:15] or 
                      any(txt.startswith(f'{n}.') for n in range(1, 22)) or 
                      txt.startswith('سوال') or 
                      'خلاصۂ مونوگراف' in txt or 
                      'طبی و تحقیقی انتباہ' in txt)
                      
            if is_hdr and len(txt) < 140:
                wp.Alignment = 2    # wdAlignParagraphRight (Strict Right-Aligned Headings)
                wp.ReadingOrder = 1 # wdReadingOrderRtl (Strict RTL Reading Order)
            else:
                if len(txt) > 0 and not txt.startswith('— مرجع'):
                    wp.ReadingOrder = 1 # wdReadingOrderRtl (Strict RTL Reading Order)
                    wp.Alignment = 3    # wdAlignParagraphJustify (Strict Justified Body)
                elif txt.startswith('— مرجع'):
                    wp.ReadingOrder = 1
                    wp.Alignment = 2    # Right-aligned references
        wdoc.Save()
        wdoc.Close(False)
        word.Quit()
        try:
            if target_doc == out_docx:
                shutil.copyfile(out_docx, fixed_docx)
            else:
                shutil.copyfile(fixed_docx, out_docx)
        except Exception:
            pass
        print("[Native Word Engine] Successfully enforced RTL reading order, right-aligned headings, and single line spacing on all paragraphs!")
    except Exception as e:
        print(f"[Native Word Engine] Pass skipped: {e}")

    return out_docx

def audit_word_count(html_path, docx_path):
    with open(html_path, "r", encoding="utf-8") as f:
        soup = BeautifulSoup(f.read(), "html.parser")
    html_text = soup.get_text()
    html_words = len(re.findall(r'\b\w+\b', html_text))

    doc = docx.Document(docx_path)
    docx_text = "\n".join([p.text for p in doc.paragraphs] + [c.text for t in doc.tables for r in t.rows for c in r.cells])
    docx_words = len(re.findall(r'\b\w+\b', docx_text))

    parity = (docx_words / html_words) * 100 if html_words else 0
    print("\n" + "="*58)
    print("WORD COUNT AND CONTENT PARITY AUDIT:")
    print(f"HTML Word Count : {html_words:,} words")
    print(f"DOCX Word Count : {docx_words:,} words")
    print(f"Text Equivalence: {parity:.2f}% (Target: 99.0%+)")
    print("="*58)

if __name__ == "__main__":
    print(f"Starting UniTib Monograph Compiler Engine for Ferula assa-foetida L. (ایرانی ھینگ) in: {BASE_DIR}")
    meta = read_meta_info(META_PATH)
    html_file = build_master_html(BASE_DIR, SECTIONS_DIR, meta)
    docx_file = convert_html_to_docx(BASE_DIR, html_file, meta)
    audit_word_count(html_file, docx_file)
