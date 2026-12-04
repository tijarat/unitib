# -*- coding: utf-8 -*-
"""
UniTib Monograph Compiler Engine for Elettaria cardamomum (L.) Maton (سبز الائچی)
Strict Single Spacing, RTL Bidi, Two-Sided Header (UniTib.Com Left, Herb Right),
Right-Anchored Footer, Centered Title, Right Headings & FAQs, Justified Paragraphs/Lists,
and Microsoft Uighur font for Arabic & Persian passages.
Zero Injected <style> blocks in HTML (Blogger untib.xml Native Styling).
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
        "title": "سبز الائچی (Elettaria cardamomum): خواص، تحقیق و فوائد",
        "short_desc": "سبز الائچی (Elettaria cardamomum) پر جامع سائنسی مونوگراف: طبِ یونانی، آیوروید، معدہ، دل، نظام تنفس، اور قریبی مماثل انواع کا تقابلی جائزہ۔",
        "labels": "سبز الائچی, Elettaria cardamomum, چھوٹی الائچی, قاقلہ صغیرہ, طب یونانی, آیوروید, کارڈامم, مفردات نباتیہ, UniTib",
        "slug": "elettaria-cardamomum-green-cardamom-research-monograph",
        "herb_urdu": "سبز الائچی",
        "herb_latin": "Elettaria cardamomum (L.) Maton",
        "english_subtitle": "True Green Cardamom (Elettaria cardamomum (L.) Maton) — Comprehensive Academic Research Monograph",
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
    m_hu = re.search(r"^HERB_URDU:\s*(.+)$", text, re.M)
    if m_hu: meta["herb_urdu"] = m_hu.group(1).strip()
    m_hl = re.search(r"^HERB_LATIN:\s*(.+)$", text, re.M)
    if m_hl: meta["herb_latin"] = m_hl.group(1).strip()
    m_es = re.search(r"^ENGLISH_SUBTITLE:\s*(.+)$", text, re.M)
    if m_es: meta["english_subtitle"] = m_es.group(1).strip()

    return meta

def build_master_html(base_dir, sections_dir, meta):
    files = sorted([f for f in os.listdir(sections_dir) if f.endswith(".html")])
    print(f"[Dynamic Engine] Discovered {len(files)} content sections in: {sections_dir}")
    
    clean_body_parts = []
    for fn in files:
        fp = os.path.join(sections_dir, fn)
        with open(fp, "r", encoding="utf-8") as f:
            content = f.read().strip()
            
        soup = BeautifulSoup(content, "html.parser")
        
        # 1. Handle root <section> tag: unwrap all except bibliography (sec-20)
        root_section = soup.find("section")
        if root_section:
            if fn.startswith("20_") or "sec20" in fn or root_section.get("id") == "sec-20":
                root_section.attrs = {"id": "references", "aria-label": "حوالہ جات"}
            else:
                root_section.unwrap()
                
        # 2. Convert <figure> with <img> to Blogger standard .separator
        for fig in soup.find_all("figure"):
            img = fig.find("img")
            fc = fig.find("figcaption")
            if img:
                img_src = img.get("src", "")
                img_alt = img.get("alt", "")
                cap_text = fc.get_text().strip() if fc else ""
                
                sep_div = soup.new_tag("div", attrs={"class": "separator", "style": "clear: both; text-align: center;"})
                a_tag = soup.new_tag("a", href=img_src, imageanchor="1")
                new_img = soup.new_tag("img", alt=img_alt, border="0", loading="lazy", src=img_src, title=img_alt)
                a_tag.append(new_img)
                sep_div.append(a_tag)
                if cap_text:
                    br = soup.new_tag("br")
                    em = soup.new_tag("em")
                    em.string = cap_text
                    sep_div.append(br)
                    sep_div.append(em)
                fig.replace_with(sep_div)

        # 3. Strip custom classes and all inline styles across all tags (except .separator)
        for tag in soup.find_all(True):
            if tag.name == "section" and tag.get("id") == "references":
                continue
            
            # Clean classes
            if tag.get("class"):
                allowed = [c for c in tag.get("class") if c in ["separator", "article-meta"]]
                if allowed:
                    tag["class"] = allowed
                else:
                    del tag["class"]
                    
            # Clean inline styles
            if tag.get("style"):
                if tag.name == "div" and "separator" in tag.get("class", []):
                    tag["style"] = "clear: both; text-align: center;"
                else:
                    del tag["style"]
                    
            # Strip arbitrary section IDs
            if tag.get("id") and tag.get("id").startswith("sec-") and tag.get("id") != "references":
                del tag["id"]

        # 4. Unwrap wrapper divs around tables
        for d in soup.find_all("div"):
            if d.find("table") and not d.get("class"):
                d.unwrap()

        clean_html = str(soup).strip()
        clean_body_parts.append(clean_html)
        print(f"  -> Processed and cleaned '{fn}' ({len(clean_html):,} chars)")

    body_content = "\n\n".join(clean_body_parts)

    disclaimer_text = (
        "یہ مونوگراف طبِ یونانی، آیوروید، جدید فارماکولوجی اور ہم عصر سائنسی تحقیقات کی روشنی میں محض تدریسی اور تحقیقی مقاصد کے لیے تحریر کیا گیا ہے۔ "
        "سبز الائچی (Elettaria cardamomum (L.) Maton) ایک انتہائی محفوظ، کثیر الفوائد اور لطیف معطر ادویاتی مسالہ ہے۔ اگرچہ یہ عام غذائی اور طبی مقدار میں "
        "مکمل طور پر بے ضرر ہے، تاہم جن افراد کے پتے میں پتھریاں (Cholelithiasis) موجود ہوں، وہ الائچی کا زیادہ مقدار میں استعمال نہ کریں کیونکہ اس کا قوی "
        "صفرا آور اثر پتے کے درد (Biliary Colic) کو متحرک کر سکتا ہے۔ خون پتلا کرنے والی ادویات کے ساتھ اس کے باقاعدہ معالجاتی استعمال سے قبل مستند معالج سے مشورہ کرنا مناسب ہے۔"
    )

    # Strictly following UNITIB_TEMPLATE/Post_Template_URDU.html & untib.xml
    # ZERO injected <style> block, ZERO inline styles except .separator
    html_header = f"""<!--
BLOGGER POST TITLE:
{meta['title']}

BLOGGER SEARCH DESCRIPTION:
{meta['short_desc']}
-->

<main>
  <aside id="risk-warning" dir="rtl" lang="ur" role="note" aria-label="طبی انتباہ">
    <h2>طبی و تحقیقی انتباہ (Health &amp; Research Disclaimer)</h2>
    <p>{disclaimer_text}</p>
  </aside>

  <article>
    <section dir="rtl" lang="ur">
      <div class="separator" style="clear: both; text-align: center;">
        <a href="media/elettaria_cardamomum_pods.jpg" imageanchor="1">
          <img alt="سبز الائچی (Elettaria cardamomum) — مستند پھلیاں اور سیاہ بیج" border="0" decoding="async" fetchpriority="high" height="540" loading="eager" src="media/elettaria_cardamomum_pods.jpg" title="سبز الائچی (Elettaria cardamomum)" width="960" />
        </a>
      </div>

      <p><strong>سبز الائچی</strong> (<em>Elettaria cardamomum</em>) قدیم ترین، معطر ترین اور دنیا کے گراں قدر ترین روایتی مسالہ جات میں شمار ہوتی ہے، جسے تاریخی طور پر 'ملکۂ مسالہ جات' (Queen of Spices) کا خطاب حاصل ہے۔ طبِ یونانی میں اسے <strong>قاقلہ صغیرہ</strong> اور <strong>الائچی خورد</strong> جبکہ آیوروید میں <strong>سوکشما ایلا (Ela)</strong> کہا جاتا ہے۔</p>

      <p>{meta['short_desc']}</p>

{body_content}
    </section>
  </article>

  <aside dir="rtl" id="about-author" lang="ur">
    <img alt="حکیم محمد احسان قادر" loading="lazy" src="https://blogger.googleusercontent.com/img/a/AVvXsEgX41xI76UxvzAyG1v3OGKVXgoQZQKPbhpQ9kiesNUi0-iIrqiSd_QqGxnw60XUQlygX236WdWbyq5fJzH04Frqg9xipGc5Bb02FIMl29VlrhX0E3zEfj2DNSnHLAMU8NnChO8DOblPFunuuAJib8jwFHlf7LHXoIzRMHdBT9m6uVfaJ_wC58dAKrXXwiU=rw" />
    <div>
      <p><strong>مصنف کے بارے میں</strong></p>
      <h3><a href="https://www.unitib.com/p/hakeem-ihsan-qadir.html" rel="author">حکیم محمد احسان قادر</a></h3>
      <p>حکیم محمد احسان قادر طبِ یونانی کے معالج، ماہرِ حجامہ اور روایتی طب کے معلم ہیں۔ ان کے تعلیمی و پیشہ ورانہ تعارف کے مطابق انہوں نے فاضل طب و جراحت (FTJ) کی تعلیم حاصل کی، جبکہ حجامہ اور آیورویدک ادویاتی نباتات کے حوالے سے بھی خصوصی تربیت حاصل کی۔ ان کا تعلق فیروزوالہ، شیخوپورہ سے ہے۔ وہ طبِ جدید (Tibb-e-Jadeed) کے شریک بانی اور یونی تب (UniTib) کے شریک بانی ہیں۔</p>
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
      "description": "{meta['short_desc']}",
      "inLanguage": "ur",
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
      "name": "حکیم احسان قادر",
      "alternateName": "Hakeem Ihsan Qadir",
      "url": "https://www.unitib.com/p/hakeem-ihsan-qadir.html",
      "image": "https://blogger.googleusercontent.com/img/a/AVvXsEgX41xI76UxvzAyG1v3OGKVXgoQZQKPbhpQ9kiesNUi0-iIrqiSd_QqGxnw60XUQlygX236WdWbyq5fJzH04Frqg9xipGc5Bb02FIMl29VlrhX0E3zEfj2DNSnHLAMU8NnChO8DOblPFunuuAJib8jwFHlf7LHXoIzRMHdBT9m6uVfaJ_wC58dAKrXXwiU=rw",
      "jobTitle": "UniTib Co-founder and Natural Health Author"
    }},
    {{
      "@type": "Organization",
      "@id": "https://www.unitib.com/#organization",
      "name": "UniTib",
      "url": "https://www.unitib.com/"
    }}
  ]
}}
</script>
"""
    out_html = os.path.join(base_dir, "Elettaria_cardamomum_Monograph.html")
    with open(out_html, "w", encoding="utf-8") as f:
        f.write(html_header)
    print(f"\n[HTML Output] Successfully compiled master HTML: {out_html} ({os.path.getsize(out_html):,} bytes)")
    return out_html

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

def set_cell_shading(cell, color_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    tcPr.append(shd)

def apply_paragraph_formatting(p, alignment="justify", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=4, keep_with_next=False):
    if alignment == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif alignment == "right":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif alignment == "left":
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    pPr = p._p.get_or_add_pPr()
    spPr = parse_xml(f'<w:spacing {nsdecls("w")} w:before="{int(space_before_pt * 20)}" w:after="{int(space_after_pt * 20)}" w:line="{line_spacing_dxa}" w:lineRule="auto"/>')
    pPr.append(spPr)
    
    if keep_with_next:
        kwn = parse_xml(f'<w:keepNext {nsdecls("w")}/>')
        pPr.append(kwn)

def set_run_font(run, font_name="Jameel Noori Nastaleeq", size_pt=14, bold=False, italic=False, color_rgb=(33, 33, 33), is_complex=True):
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = RGBColor(*color_rgb)
    
    rPr = run._r.get_or_add_rPr()
    if is_complex or font_name in ["Jameel Noori Nastaleeq", "Microsoft Uighur"]:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")} w:ascii="{font_name}" w:hAnsi="{font_name}" w:cs="{font_name}"/>')
        rPr.append(rFonts)
        rtl = parse_xml(f'<w:rtl {nsdecls("w")}/>')
        rPr.append(rtl)
    else:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")} w:ascii="{font_name}" w:hAnsi="{font_name}"/>')
        rPr.append(rFonts)

def is_predominantly_english(text):
    if not text: return False
    eng_chars = len(re.findall(r'[a-zA-Z]', text))
    urdu_chars = len(re.findall(r'[\u0600-\u06FF\u0750-\u077F\uFB50-\uFDFF\uFE70-\uFEFF]', text))
    return eng_chars > urdu_chars

def process_inline(paragraph, element, default_size=14.5, default_color=(33, 33, 33), is_italic=False, default_font="Jameel Noori Nastaleeq"):
    for child in element.children:
        if isinstance(child, NavigableString):
            txt = str(child)
            if not txt:
                continue
            
            tokens = re.split(r'([A-Za-z0-9\s\.,;:/\-\(\)\[\]–—\+\%><=&\*\#\@\$\{\}]+)', txt)
            for token in tokens:
                if not token:
                    continue
                if is_predominantly_english(token):
                    r = paragraph.add_run(token)
                    set_run_font(r, font_name="Calibri", size_pt=default_size-2.5, bold=False, italic=is_italic, color_rgb=default_color, is_complex=False)
                else:
                    r = paragraph.add_run(token)
                    set_run_font(r, font_name=default_font, size_pt=default_size, bold=False, italic=is_italic, color_rgb=default_color, is_complex=True)
                    
        elif isinstance(child, Tag):
            t = child.name.lower()
            bold = (t in ["strong", "b", "th"])
            italic = (t in ["em", "i"]) or is_italic
            font = default_font
            size = default_size
            color = default_color
            
            if t in ["h2", "h3", "h4"]:
                color = (27, 94, 32)
                bold = True
                
            txt = child.get_text()
            if not txt:
                continue
                
            tokens = re.split(r'([A-Za-z0-9\s\.,;:/\-\(\)\[\]–—\+\%><=&\*\#\@\$\{\}]+)', txt)
            for token in tokens:
                if not token:
                    continue
                if is_predominantly_english(token):
                    r = paragraph.add_run(token)
                    set_run_font(r, font_name="Calibri", size_pt=size-2.5, bold=bold, italic=italic, color_rgb=color, is_complex=False)
                else:
                    r = paragraph.add_run(token)
                    set_run_font(r, font_name=font, size_pt=size, bold=bold, italic=italic, color_rgb=color, is_complex=True)

def add_heading_with_bilingual_runs(paragraph, heading_tag, default_size=18, default_color=(27, 94, 32)):
    txt = heading_tag.get_text().strip()
    match = re.search(r'^(.*?)\s*(\(.*?\))\s*$', txt)
    if match:
        urdu_part = match.group(1).strip()
        eng_part = match.group(2).strip()
        
        r_ur = paragraph.add_run(urdu_part + " ")
        set_run_font(r_ur, font_name="Jameel Noori Nastaleeq", size_pt=default_size, bold=True, color_rgb=default_color, is_complex=True)
        
        r_en = paragraph.add_run(eng_part)
        set_run_font(r_en, font_name="Calibri", size_pt=default_size-4.0, bold=True, color_rgb=(46, 125, 50), is_complex=False)
    else:
        process_inline(paragraph, heading_tag, default_size=default_size, default_color=default_color)

def setup_two_sided_running_header_and_footer(section, meta):
    header = section.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0]
    hp.text = ""
    apply_paragraph_formatting(hp, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=4)
    
    r_herb = hp.add_run(f"{meta['herb_urdu']} ({meta['herb_latin']})")
    set_run_font(r_herb, font_name="Jameel Noori Nastaleeq", size_pt=12, bold=True, color_rgb=(27, 94, 32))
    
    r_tab = hp.add_run("\t\t")
    set_run_font(r_tab, font_name="Calibri", size_pt=10, is_complex=False)
    
    r_brand = hp.add_run("UniTib.Com")
    set_run_font(r_brand, font_name="Calibri", size_pt=10, bold=True, color_rgb=(46, 125, 50), is_complex=False)
    
    pPr = hp._p.get_or_add_pPr()
    pBdr = parse_xml(f'''
        <w:pBdr {nsdecls("w")}>
            <w:bottom w:val="single" w:sz="6" w:space="4" w:color="2E7D32"/>
        </w:pBdr>
    ''')
    pPr.append(pBdr)

    footer = section.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0]
    fp.text = ""
    apply_paragraph_formatting(fp, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=4, space_after_pt=0)
    
    r_pg = fp.add_run("صفحہ ")
    set_run_font(r_pg, font_name="Jameel Noori Nastaleeq", size_pt=10.5, color_rgb=(100, 100, 100))
    
    fldSimple = parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls('w'))
    fp._p.append(fldSimple)
    
    r_ftab = fp.add_run("\t\t")
    set_run_font(r_ftab, font_name="Calibri", size_pt=10, is_complex=False)
    
    r_series = fp.add_run("UniTib.com — مفرداتِ نباتیہ تحقیقی سیریز")
    set_run_font(r_series, font_name="Calibri", size_pt=9.5, color_rgb=(120, 120, 120), is_complex=False)

def convert_html_to_docx(base_dir, html_path, meta):
    with open(html_path, "r", encoding="utf-8") as f:
        soup = BeautifulSoup(f.read(), "html.parser")

    doc = docx.Document()
    
    section = doc.sections[0]
    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)
    section.top_margin = Inches(0.85)
    section.bottom_margin = Inches(0.85)
    section.left_margin = Inches(0.85)
    section.right_margin = Inches(0.85)

    sectPr = section._sectPr
    bidi = parse_xml(f'<w:bidi {nsdecls("w")}/>')
    sectPr.append(bidi)

    setup_two_sided_running_header_and_footer(section, meta)

    # 1. Title Page / Cover Section
    p_img = doc.add_paragraph()
    apply_paragraph_formatting(p_img, alignment="center", is_rtl=False, line_spacing_dxa=240, space_before_pt=0, space_after_pt=8)
    hero_img_path = os.path.join(MEDIA_DIR, "elettaria_cardamomum_pods.jpg")
    if os.path.exists(hero_img_path):
        p_img.add_run().add_picture(hero_img_path, width=Inches(5.4))

    p_title = doc.add_paragraph()
    apply_paragraph_formatting(p_title, alignment="center", is_rtl=True, line_spacing_dxa=240, space_before_pt=8, space_after_pt=4)
    r_t = p_title.add_run(meta["title"])
    set_run_font(r_t, font_name="Jameel Noori Nastaleeq", size_pt=23, bold=True, color_rgb=(27, 94, 32))

    p_sub = doc.add_paragraph()
    apply_paragraph_formatting(p_sub, alignment="center", is_rtl=False, line_spacing_dxa=240, space_before_pt=2, space_after_pt=8)
    r_sub = p_sub.add_run(meta["english_subtitle"])
    set_run_font(r_sub, font_name="Calibri", size_pt=12.5, italic=True, color_rgb=(46, 125, 50), is_complex=False)

    p_dh = doc.add_paragraph()
    apply_paragraph_formatting(p_dh, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=6, space_after_pt=2, keep_with_next=True)
    r_dh = p_dh.add_run("خلاصۂ مونوگراف (Executive Summary)")
    set_run_font(r_dh, font_name="Jameel Noori Nastaleeq", size_pt=16, bold=True, color_rgb=(27, 94, 32))

    p_db = doc.add_paragraph()
    apply_paragraph_formatting(p_db, alignment="justify", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=6)
    pPr_db = p_db._p.get_or_add_pPr()
    pBdr_db = parse_xml(f'''
        <w:pBdr {nsdecls("w")}>
            <w:right w:val="single" w:sz="18" w:space="10" w:color="2E7D32"/>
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
                    <w:right w:val="single" w:sz="18" w:space="10" w:color="D4AC0D"/>
                </w:pBdr>
            ''')
            pPr_rb.append(pBdr_rb)
            shd_rb = parse_xml(f'<w:shd {nsdecls("w")} w:fill="FEF9E7"/>')
            pPr_rb.append(shd_rb)
            r_b = p_rb.add_run(rw_p.get_text().strip())
            set_run_font(r_b, font_name="Jameel Noori Nastaleeq", size_pt=13.5, color_rgb=(60, 50, 20))

    # Process Sections
    art_sec = soup.find("article").find("section", recursive=False)
    
    def get_all_content_elements(container):
        items = []
        for elem in container.children:
            if not isinstance(elem, Tag):
                continue
            if elem.name.lower() == "section":
                items.extend(get_all_content_elements(elem))
            elif elem.name.lower() == "div" and elem.find("table") and not elem.get("class"):
                items.append(elem.find("table"))
            else:
                items.append(elem)
        return items

    all_elements = get_all_content_elements(art_sec) if art_sec else []
    print(f"[DOCX Builder] Processing {len(all_elements)} content elements into Word document...")
    
    for elem in all_elements:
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
            for bchild in elem.children:
                if not isinstance(bchild, Tag):
                    continue
                if bchild.name == "small":
                    continue
                    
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

                b_font = "Jameel Noori Nastaleeq"
                b_size = 14.5
                b_style = bchild.get("style", "").lower()
                b_class = " ".join(bchild.get("class", []))
                if "microsoft uighur" in b_style or "ar" in b_class:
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

        elif tname == "table" or (tname == "div" and elem.find("table")):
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
                                continue
                            c = table.cell(r_idx, c_idx)
                            set_cell_margins(c, top=80, bottom=80, left=120, right=120)
                            
                            if is_header:
                                set_cell_shading(c, "1B5E20")
                            else:
                                if r_idx % 2 == 1:
                                    set_cell_shading(c, "FFFFFF")
                                else:
                                    set_cell_shading(c, "F9FCF9")

                            p_c = c.paragraphs[0]
                            c_text = cell_data.get_text().strip()
                            align = "right"
                            if is_predominantly_english(c_text):
                                align = "left"
                            
                            apply_paragraph_formatting(p_c, alignment=align, is_rtl=not is_predominantly_english(c_text), 
                                                       line_spacing_dxa=240, space_before_pt=0, space_after_pt=0)
                            
                            text_color = (255, 255, 255) if is_header else (33, 33, 33)
                            process_inline(p_c, cell_data, default_size=13.5 if is_header else 13, 
                                           default_color=text_color, default_font="Jameel Noori Nastaleeq")

        elif tname in ["figure", "div"]:
            img = elem.find("img")
            if img and img.get("src"):
                src = img["src"]
                if not os.path.isabs(src):
                    src = os.path.join(base_dir, src)
                if os.path.exists(src):
                    p_img = doc.add_paragraph()
                    apply_paragraph_formatting(p_img, alignment="center", is_rtl=False, line_spacing_dxa=240, space_before_pt=4, space_after_pt=2)
                    p_img.add_run().add_picture(src, width=Inches(5.4))
                    
            cap = elem.find("figcaption") or elem.find("em")
            if cap:
                p_cap = doc.add_paragraph()
                apply_paragraph_formatting(p_cap, alignment="center", is_rtl=True, line_spacing_dxa=240, space_before_pt=2, space_after_pt=6)
                process_inline(p_cap, cap, default_size=12.5, default_color=(46, 125, 50), default_font="Jameel Noori Nastaleeq")

    out_docx = os.path.join(base_dir, "Elettaria_cardamomum_Monograph.docx")
    legacy_docx = os.path.join(base_dir, "Elettaria_cardamomum_Urdu_Monograph.docx")
    fixed_docx = os.path.join(base_dir, "Elettaria_cardamomum_Monograph_Fixed.docx")
    target_doc = out_docx
    try:
        doc.save(out_docx)
        print(f"[DOCX Output] Successfully saved python-docx output: {out_docx}")
        try:
            shutil.copy2(out_docx, legacy_docx)
        except Exception:
            pass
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
    for s in soup.find_all("script"):
        s.decompose()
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
    print(f"Starting UniTib Monograph Compiler Engine for Elettaria cardamomum (L.) Maton (سبز الائچی) in: {BASE_DIR}")
    meta = read_meta_info(META_PATH)
    html_file = build_master_html(BASE_DIR, SECTIONS_DIR, meta)
    docx_file = convert_html_to_docx(BASE_DIR, html_file, meta)
    audit_word_count(html_file, docx_file)
