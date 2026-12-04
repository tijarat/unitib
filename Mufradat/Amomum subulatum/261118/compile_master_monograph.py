# -*- coding: utf-8 -*-
"""
UniTib Master Monograph Compiler Engine for Amomum subulatum Roxb. (بڑی الائچی / Black Cardamom)
Strictly adheres to:
1. UNITIB_TEMPLATE/Post_Template_URDU.html & untib.xml (Zero injected styles, clean semantic DOM)
2. Master_Herb_Prompt.txt & Prompt.txt quality gates
Outputs:
- Amomum_subulatum_Monograph.html
- Amomum_subulatum_Monograph.docx
"""
import os
import re
import sys
import shutil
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
        "title": "بڑی الائچی (Amomum subulatum): خواص، فوائد و تحقیق",
        "short_desc": "بڑی الائچی (Amomum subulatum) پر جامع سائنسی مونوگراف: طب یونانی، آیوروید، معدہ، نظام تنفس، کیمیا اور مماثل اقسام کا تقابلی جائزہ۔",
        "labels": "بڑی الائچی, Amomum subulatum, الائچی کلاں, قاقلہ کبار, طب یونانی, آیوروید, مفردات نباتیہ, Black Cardamom, UniTib",
        "slug": "amomum-subulatum-black-cardamom-research-monograph",
        "herb_urdu": "بڑی الائچی",
        "herb_latin": "Amomum subulatum Roxb.",
        "english_subtitle": "Black Cardamom (Amomum subulatum Roxb.) — Comprehensive Academic Research Monograph"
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
        "بڑی الائچی (Amomum subulatum Roxb.) ایک کثیر الفوائد، قوی مقویِ معدہ اور روایتی معطر ادویاتی مسالہ ہے۔ اگرچہ یہ عام غذائی اور طبی مقدار میں "
        "محفوظ ہے، تاہم جن افراد کے پتے میں پتھریاں (Cholelithiasis) موجود ہوں، وہ اس کا زیادہ مقدار میں ادویاتی استعمال نہ کریں کیونکہ اس کا صفرا رساں اثر "
        "پتے کے درد (Biliary Colic) کو متحرک کر سکتا ہے۔ خون پتلا کرنے والی ادویات کے ساتھ اس کے باقاعدہ معالجاتی استعمال سے قبل مستند معالج سے مشورہ کرنا مناسب ہے۔"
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
        <a href="media/amomum_subulatum_pods.jpg" imageanchor="1">
          <img alt="بڑی الائچی (Amomum subulatum) — مستند روایتی پھلیاں اور سیاہ بیج" border="0" decoding="async" fetchpriority="high" height="540" loading="eager" src="media/amomum_subulatum_pods.jpg" title="بڑی الائچی (Amomum subulatum)" width="960" />
        </a>
      </div>

      <p><strong>بڑی الائچی</strong> (<em>Amomum subulatum</em>) مشرقی ہمالیہ کے بلند سدا بہار جنگلات کا ایک تاریخی، گراں قدر اور قوی معطر مسالہ ہے، جسے روایتی کھانوں، گرم مصالحہ جات اور طبی تراکیب میں لازوال مقام حاصل ہے۔ طبِ یونانی میں اسے <strong>قاقلہ کبار</strong> اور <strong>الائچی کلاں</strong> جبکہ آیوروید میں <strong>ستھولا ایلا (Sthula Ela)</strong> اور <strong>برہت ایلا</strong> کہا جاتا ہے۔</p>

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
    out_html = os.path.join(base_dir, "Amomum_subulatum_Monograph.html")
    with open(out_html, "w", encoding="utf-8") as f:
        f.write(html_header)
    print(f"\n[HTML Output] Successfully compiled master HTML: {out_html} ({os.path.getsize(out_html):,} bytes)")
    return out_html

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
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
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{color_hex}"/>')
    tcPr.append(shd)

def apply_paragraph_formatting(p, alignment="justify", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=4, keep_with_next=False):
    pPr = p._p.get_or_add_pPr()
    if alignment == "right":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif alignment == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif alignment == "left":
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    if is_rtl:
        pPr.append(parse_xml(f'<w:bidi {nsdecls("w")}/>'))

    pPr_spacing = parse_xml(f'''
        <w:spacing {nsdecls("w")} w:before="{int(space_before_pt * 20)}" w:after="{int(space_after_pt * 20)}" 
                   w:line="{line_spacing_dxa}" w:lineRule="auto"/>
    ''')
    pPr.append(pPr_spacing)

    if keep_with_next:
        pPr.append(parse_xml(f'<w:keepNext {nsdecls("w")}/>'))

def set_run_font(run, font_name="Jameel Noori Nastaleeq", size_pt=14, bold=False, italic=False, color_rgb=(33, 33, 33), is_complex=True):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor(*color_rgb)

    rPr = run._r.get_or_add_rPr()
    rFonts = parse_xml(f'''
        <w:rFonts {nsdecls("w")} w:ascii="{font_name}" w:hAnsi="{font_name}" 
                   w:cs="{font_name}" w:eastAsia="{font_name}"/>
    ''')
    rPr.append(rFonts)

    sz_val = str(int(size_pt * 2))
    rPr.append(parse_xml(f'<w:sz {nsdecls("w")} w:val="{sz_val}"/>'))
    rPr.append(parse_xml(f'<w:szCs {nsdecls("w")} w:val="{sz_val}"/>'))

    if is_complex:
        rPr.append(parse_xml(f'<w:rtl {nsdecls("w")}/>'))
    else:
        rPr.append(parse_xml(f'<w:cs {nsdecls("w")}/>'))

def is_predominantly_english(text):
    clean = re.sub(r'[\s\d\W_]+', '', text)
    if not clean:
        return False
    eng_chars = len(re.findall(r'[a-zA-Z]', clean))
    return (eng_chars / len(clean)) > 0.55

def process_inline(paragraph, element, default_size=14.5, default_color=(33, 33, 33), is_italic=False, default_font="Jameel Noori Nastaleeq"):
    for child in element.children:
        if isinstance(child, NavigableString):
            raw_text = str(child)
            if not raw_text.strip() and not raw_text:
                continue
            
            tokens = re.split(r'(\([A-Za-z0-9\s.,–\-_/&%:]+\)|[A-Za-z0-9\s.,–\-_/&%:]+)', raw_text)
            for token in tokens:
                if not token:
                    continue
                if is_predominantly_english(token):
                    r = paragraph.add_run(token)
                    set_run_font(r, font_name="Calibri", size_pt=default_size - 1.5, 
                                 bold=False, italic=is_italic, color_rgb=default_color, is_complex=False)
                else:
                    r = paragraph.add_run(token)
                    set_run_font(r, font_name=default_font, size_pt=default_size, 
                                 bold=False, italic=is_italic, color_rgb=default_color, is_complex=True)

        elif isinstance(child, Tag):
            t_name = child.name.lower()
            t_bold = (t_name in ["strong", "b"])
            t_italic = is_italic or (t_name in ["em", "i", "cite"])
            t_text = child.get_text()

            sub_font = default_font
            sub_size = default_size
            sub_color = default_color

            if child.get("lang") in ["ar", "fa"] or "uighur" in child.get("class", []):
                sub_font = "Microsoft Uighur"
                sub_size = default_size + 2.5
            elif t_name == "cite":
                sub_font = "Calibri" if is_predominantly_english(t_text) else default_font
                sub_size = default_size - 0.5
            elif t_name == "small":
                sub_size = default_size - 2.0
                sub_color = (90, 100, 110)

            if is_predominantly_english(t_text):
                sub_font = "Calibri"
                sub_size = sub_size - 1.5
                is_comp = False
            else:
                is_comp = (sub_font != "Calibri")

            r = paragraph.add_run(t_text)
            set_run_font(r, font_name=sub_font, size_pt=sub_size, 
                         bold=t_bold, italic=t_italic, color_rgb=sub_color, is_complex=is_comp)

def add_heading_with_bilingual_runs(paragraph, heading_tag, default_size=18, default_color=(27, 94, 32)):
    text = heading_tag.get_text().strip()
    match = re.match(r'^(.*?)\s*(\([A-Za-z0-9\s.,–\-_/&%:]+\))$', text)
    if match:
        urdu_part = match.group(1).strip()
        eng_part = " " + match.group(2).strip()
        
        r1 = paragraph.add_run(urdu_part)
        set_run_font(r1, font_name="Jameel Noori Nastaleeq", size_pt=default_size, 
                     bold=True, italic=False, color_rgb=default_color, is_complex=True)
        
        r2 = paragraph.add_run(eng_part)
        set_run_font(r2, font_name="Calibri", size_pt=default_size - 3.5, 
                     bold=True, italic=False, color_rgb=(70, 110, 80), is_complex=False)
    else:
        tokens = re.split(r'(\([A-Za-z0-9\s.,–\-_/&%:]+\))', text)
        for token in tokens:
            if not token:
                continue
            if is_predominantly_english(token):
                r = paragraph.add_run(token)
                set_run_font(r, font_name="Calibri", size_pt=default_size - 3.5, 
                             bold=True, italic=False, color_rgb=(70, 110, 80), is_complex=False)
            else:
                r = paragraph.add_run(token)
                set_run_font(r, font_name="Jameel Noori Nastaleeq", size_pt=default_size, 
                             bold=True, italic=False, color_rgb=default_color, is_complex=True)

def setup_two_sided_running_header_and_footer(section, meta):
    section.header_distance = Inches(0.4)
    section.footer_distance = Inches(0.4)
    section.different_first_page_header_footer = True
    
    header = section.header
    hp = header.paragraphs[0]
    hp.text = ""
    apply_paragraph_formatting(hp, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=2)
    
    pPr = hp._p.get_or_add_pPr()
    pBdr = parse_xml(f'''
        <w:pBdr {nsdecls("w")}>
            <w:bottom w:val="single" w:sz="6" w:space="4" w:color="2E7D32"/>
        </w:pBdr>
    ''')
    pPr.append(pBdr)

    # Far Right: Herb Name (Urdu & Latin)
    r_right = hp.add_run(f"{meta['herb_urdu']} ({meta['herb_latin']})")
    set_run_font(r_right, font_name="Jameel Noori Nastaleeq", size_pt=11.5, bold=True, color_rgb=(27, 94, 32), is_complex=True)

    # Tab spacing to push UniTib.Com to Far Left
    tabs = parse_xml(f'''
        <w:tabs {nsdecls("w")}>
            <w:tab w:val="left" w:pos="10000"/>
        </w:tabs>
    ''')
    pPr.append(tabs)
    hp.add_run("\t")

    # Far Left: UniTib.Com
    r_left = hp.add_run("UniTib.Com — مفرداتِ نباتیہ تحقیقی سیریز")
    set_run_font(r_left, font_name="Calibri", size_pt=9.5, bold=True, color_rgb=(90, 100, 110), is_complex=False)

    # Footer Setup
    footer = section.footer
    fp = footer.paragraphs[0]
    fp.text = ""
    apply_paragraph_formatting(fp, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=4, space_after_pt=0)

    fpPr = fp._p.get_or_add_pPr()
    fpBdr = parse_xml(f'''
        <w:pBdr {nsdecls("w")}>
            <w:top w:val="single" w:sz="4" w:space="4" w:color="E0E0E0"/>
        </w:pBdr>
    ''')
    fpPr.append(fpBdr)

    r_f1 = fp.add_run("صفحہ ")
    set_run_font(r_f1, font_name="Jameel Noori Nastaleeq", size_pt=10.5, bold=False, color_rgb=(100, 100, 100), is_complex=True)

    fldSimple = parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls('w'))
    fp._p.append(fldSimple)

    fp_tabs = parse_xml(f'''
        <w:tabs {nsdecls("w")}>
            <w:tab w:val="left" w:pos="10000"/>
        </w:tabs>
    ''')
    fpPr.append(fp_tabs)
    fp.add_run("\t")

    r_f2 = fp.add_run("UniTib.Com | جامع سائنسی و روایتی مونوگراف")
    set_run_font(r_f2, font_name="Calibri", size_pt=9, bold=False, color_rgb=(120, 120, 120), is_complex=False)

def convert_html_to_docx(base_dir, html_path, meta):
    with open(html_path, "r", encoding="utf-8") as f:
        html_content = f.read()

    soup = BeautifulSoup(html_content, "html.parser")
    doc = docx.Document()

    # Page Margins: 0.75" everywhere
    for sec in doc.sections:
        sec.top_margin = Inches(0.75)
        sec.bottom_margin = Inches(0.75)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.page_width = Inches(8.27)  # A4
        sec.page_height = Inches(11.69)
        
        # Section-level Bidi to guarantee right alignment without paragraph reversion
        sectPr = sec._sectPr
        bidi = parse_xml(f'<w:bidi {nsdecls("w")}/>')
        sectPr.append(bidi)
        
        setup_two_sided_running_header_and_footer(sec, meta)

    # 1. Main Cover Hero Image (Centered)
    hero_img_path = os.path.join(base_dir, "media", "amomum_subulatum_pods.jpg")
    if os.path.exists(hero_img_path):
        p_hero = doc.add_paragraph()
        apply_paragraph_formatting(p_hero, alignment="center", is_rtl=False, line_spacing_dxa=240, space_before_pt=0, space_after_pt=6)
        p_hero.add_run().add_picture(hero_img_path, width=Inches(5.6))

    # 2. Main Title (Centered)
    p_title = doc.add_paragraph()
    apply_paragraph_formatting(p_title, alignment="center", is_rtl=True, line_spacing_dxa=240, space_before_pt=4, space_after_pt=2)
    r_title = p_title.add_run(meta["title"])
    set_run_font(r_title, font_name="Jameel Noori Nastaleeq", size_pt=23, bold=True, color_rgb=(27, 94, 32), is_complex=True)

    # 3. English Subtitle (Centered)
    p_sub = doc.add_paragraph()
    apply_paragraph_formatting(p_sub, alignment="center", is_rtl=False, line_spacing_dxa=240, space_before_pt=1, space_after_pt=4)
    r_sub = p_sub.add_run(meta["english_subtitle"])
    set_run_font(r_sub, font_name="Calibri", size_pt=11.5, bold=True, italic=True, color_rgb=(70, 110, 80), is_complex=False)

    # 4. Academic Metadata Line (Centered)
    p_meta = doc.add_paragraph()
    apply_paragraph_formatting(p_meta, alignment="center", is_rtl=True, line_spacing_dxa=240, space_before_pt=1, space_after_pt=8)
    r_meta1 = p_meta.add_run("تحقیق و تدوین: شعبہ نباتیات و مفردات، یونٹ بی فاؤنڈیشن (UniTib Foundation) | ویب پورٹل: UniTib.Com")
    set_run_font(r_meta1, font_name="Jameel Noori Nastaleeq", size_pt=11.5, bold=False, color_rgb=(100, 110, 120), is_complex=True)

    # 5. Executive Summary (Right-aligned Heading, Justified Paragraph)
    p_esh = doc.add_paragraph()
    apply_paragraph_formatting(p_esh, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=8, space_after_pt=2, keep_with_next=True)
    r_esh = p_esh.add_run("خلاصۂ مونوگراف (Executive Summary)")
    set_run_font(r_esh, font_name="Jameel Noori Nastaleeq", size_pt=16, bold=True, color_rgb=(27, 94, 32), is_complex=True)

    p_esb = doc.add_paragraph()
    apply_paragraph_formatting(p_esb, alignment="justify", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=6)
    r_esb = p_esb.add_run(meta["short_desc"])
    set_run_font(r_esb, font_name="Jameel Noori Nastaleeq", size_pt=14, bold=False, color_rgb=(33, 33, 33), is_complex=True)

    # 6. Health & Research Disclaimer Box
    rw = soup.find(id="risk-warning")
    if rw:
        p_rwh = doc.add_paragraph()
        apply_paragraph_formatting(p_rwh, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=8, space_after_pt=2, keep_with_next=True)
        r_rwh = p_rwh.add_run("طبی و تحقیقی انتباہ (Health & Research Disclaimer)")
        set_run_font(r_rwh, font_name="Jameel Noori Nastaleeq", size_pt=15.5, bold=True, color_rgb=(180, 80, 0), is_complex=True)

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

    # Process Content Elements recursively inside <article>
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
            txt_content = elem.get_text().strip()
            
            if "uighur" in elem.get("class", []) or lang in ["ar", "fa"] or any('\u0600' <= char <= '\u06ff' for char in txt_content[:15]) and "قال" in txt_content:
                process_inline(p, elem, default_size=16.5, default_font="Microsoft Uighur", default_color=(20, 20, 20))
            else:
                process_inline(p, elem, default_size=14.5, default_font="Jameel Noori Nastaleeq", default_color=(33, 33, 33))

        elif tname == "blockquote":
            sub_elems = elem.find_all(["p", "small"])
            if sub_elems:
                for idx_sub, sub in enumerate(sub_elems):
                    p = doc.add_paragraph()
                    if sub.name == "small":
                        apply_paragraph_formatting(p, alignment="right", is_rtl=True, line_spacing_dxa=240, space_before_pt=0, space_after_pt=4)
                        process_inline(p, sub, default_size=12, default_color=(90, 100, 110), default_font="Jameel Noori Nastaleeq")
                    else:
                        apply_paragraph_formatting(p, alignment="justify", is_rtl=True, line_spacing_dxa=240, space_before_pt=2 if idx_sub == 0 else 0, space_after_pt=4)
                        pPr = p._p.get_or_add_pPr()
                        pPr.append(parse_xml(f'''
                            <w:pBdr {nsdecls("w")}>
                                <w:right w:val="single" w:sz="18" w:space="12" w:color="2E7D32"/>
                            </w:pBdr>
                        '''))
                        pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="F4F8F4"/>'))
                        
                        sub_txt = sub.get_text().strip()
                        if any('\u0600' <= char <= '\u06ff' for char in sub_txt[:10]) and ("قال" in sub_txt or "القانُون" in sub_txt or "فی" in sub_txt[:15] or "القاقلة" in sub_txt[:15]):
                            process_inline(p, sub, default_size=16.5, default_font="Microsoft Uighur", default_color=(20, 20, 20), is_italic=False)
                        else:
                            process_inline(p, sub, default_size=14, default_font="Jameel Noori Nastaleeq", default_color=(40, 40, 40), is_italic=False)
            else:
                p = doc.add_paragraph()
                apply_paragraph_formatting(p, alignment="justify", is_rtl=True, line_spacing_dxa=240, space_before_pt=4, space_after_pt=4)
                process_inline(p, elem, default_size=14, default_font="Jameel Noori Nastaleeq", default_color=(40, 40, 40))

        elif tname in ["ul", "ol"]:
            for li in elem.find_all("li", recursive=False):
                p = doc.add_paragraph(style='List Bullet' if tname == "ul" else 'List Number')
                apply_paragraph_formatting(p, alignment="justify", is_rtl=True, line_spacing_dxa=240, space_before_pt=1, space_after_pt=2)
                process_inline(p, li, default_size=14, default_font="Jameel Noori Nastaleeq", default_color=(33, 33, 33))

        elif tname == "table" or (tname == "div" and elem.find("table")):
            t = elem if tname == "table" else elem.find("table")
            if t:
                rows = t.find_all("tr")
                if rows:
                    num_cols = max(len(r.find_all(["th", "td"])) for r in rows)
                    if num_cols > 0:
                        table = doc.add_table(rows=len(rows), cols=num_cols)
                        table.alignment = WD_TABLE_ALIGNMENT.CENTER
                        
                        tblPr = table._tbl.tblPr
                        tblBorders = parse_xml(f'''
                            <w:tblBorders {nsdecls("w")}>
                                <w:top w:val="single" w:sz="6" w:space="0" w:color="2E7D32"/>
                                <w:bottom w:val="single" w:sz="6" w:space="0" w:color="2E7D32"/>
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

        elif (tname == "div" and "separator" in elem.get("class", [])) or tname == "figure":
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

    out_docx = os.path.join(base_dir, "Amomum_subulatum_Monograph.docx")
    fixed_docx = os.path.join(base_dir, "Amomum_subulatum_Monograph_Fixed.docx")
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
                      any(txt.startswith(f'{n}.') for n in range(1, 60)) or 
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
    print(f"Starting UniTib Monograph Compiler Engine for Amomum subulatum Roxb. (بڑی الائچی) in: {BASE_DIR}")
    meta = read_meta_info(META_PATH)
    html_file = build_master_html(BASE_DIR, SECTIONS_DIR, meta)
    docx_file = convert_html_to_docx(BASE_DIR, html_file, meta)
    audit_word_count(html_file, docx_file)
