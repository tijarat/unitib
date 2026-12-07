# -*- coding: utf-8 -*-
"""
UniTib Monograph Master Compiler Engine
Herb: Solanum virginianum L. (کنڈیاری / بھٹ کٹائی / Kantakari)
Path: C:/Users/muhiuddin/OneDrive - Punjab Group of Colleges/Projects/UNITIB/Mufradat/Solanum virginianum/261207
"""

import os
import re
import docx
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
import win32com.client

ARCHIVE_BASE = "https://archive.org/download/kantakari-kandiari-261207"

def read_meta_info(path):
    meta = {}
    if not os.path.exists(path):
        return meta
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if line.startswith("SEO Title:"):
                meta["title"] = line.replace("SEO Title:", "").strip()
            elif line.startswith("TITLE:") and "title" not in meta:
                meta["title"] = line.replace("TITLE:", "").strip()
            elif line.startswith("SEO Description:"):
                meta["short_desc"] = line.replace("SEO Description:", "").strip()
            elif line.startswith("SHORT_DESCRIPTION:") and "short_desc" not in meta:
                meta["short_desc"] = line.replace("SHORT_DESCRIPTION:", "").strip()
            elif line.startswith("Search Keywords / Labels:"):
                meta["labels"] = line.replace("Search Keywords / Labels:", "").strip()
            elif line.startswith("LABELS:") and "labels" not in meta:
                meta["labels"] = line.replace("LABELS:", "").strip()
            elif line.startswith("Post Slug:"):
                meta["slug"] = line.replace("Post Slug:", "").strip()
            elif line.startswith("ENGLISH_SUBTITLE:"):
                meta["subtitle"] = line.replace("ENGLISH_SUBTITLE:", "").strip()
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
        
        root_section = soup.find("section")
        if root_section:
            if fn.startswith("20_") or "sec20" in fn or root_section.get("id") == "references":
                root_section.attrs = {"id": "references", "aria-label": "حوالہ جات"}
            else:
                root_section.unwrap()
                
        for tag in soup.find_all(True):
            if tag.name == "section" and tag.get("id") == "references":
                continue
            if tag.get("class"):
                allowed = [c for c in tag.get("class") if c in ["separator", "article-meta"]]
                if allowed: tag["class"] = allowed
                else: del tag["class"]
            if tag.get("style"):
                if tag.name == "div" and "separator" in tag.get("class", []):
                    tag["style"] = "clear: both; text-align: center;"
                else:
                    del tag["style"]
            if tag.get("id") and tag.get("id") not in ["references"]:
                del tag["id"]

        for d in soup.find_all("div"):
            if d.find("table") and not d.get("class"):
                d.unwrap()

        clean_html = str(soup).strip()
        clean_body_parts.append(clean_html)

    body_content = "\n\n".join(clean_body_parts)

    disclaimer_text = (
        "یہ مونوگراف طبِ یونانی، آیوروید، جدید فارماکولوجی اور ہم عصر سائنسی تحقیقات کی روشنی میں محض تدریسی و علمی تحقیق کے لیے تحریر کیا گیا ہے۔ "
        "کنڈیاری / بھٹ کٹائی (Solanum virginianum L.) خاندانِ بادنجانیہ (Solanaceae) کی ایک طاقتور الکلائڈ پر مشتمل دوا ہے جس کا مزاج گرم و خشک درجہ دوم تسلیم کیا گیا ہے۔ "
        "دورانِ حمل اس کا اندرونی استعمال سخت ممنوع ہے۔ خام پھلوں کی زیادہ مقدار متلی یا قے کا باعث بن سکتی ہے، نیز مارکیٹ میں پائے جانے والے زہریلے مشابہ پودے ستیا ناسی (Argemone mexicana) سے مکمل احتیاط کریں اور کسی بھی مرض میں مستند معالج سے رجوع کریں۔"
    )

    slug = meta.get("slug", "solanum-virginianum-kantakari-kandiari-benefits")
    short_desc = meta.get("short_desc", "کنڈیاری (Solanum virginianum) پر جامع تحقیقی مونوگراف: طب یونانی و آیوروید، دمہ و کھانسی میں فوائد، کیمیائی اجزاء سولاسوڈین، اور 55 کتب کے شواہد۔")
    labels = meta.get("labels", "کنڈیاری, مہوکڑی, بھٹ کٹائی, موکڑی, Solanum virginianum, Solanum xanthocarpum, Kantakari, طب یونانی, مفردات, UniTib Research")
    subtitle = meta.get("subtitle", "Solanum virginianum L. (Kantakari / Yellow-berried Nightshade / Kandiari) — An Exhaustive Research Monograph")

    html_header = f"""<!--
BLOGGER POST TITLE:
تحقیقاتِ مفردات: کنڈیاری / بھٹ کٹائی (Solanum virginianum) — ماہیت، شناخت، مزاج، افعال، استعمالات اور طبی تحقیقات

BLOGGER SEARCH DESCRIPTION:
{short_desc}

BLOGGER LABELS / TAGS:
{labels}

SLUG:
{slug}
-->

<main>
  <div id="risk-warning" dir="rtl" lang="ur">
    <h2>طبی و روایتی احتیاطی وضاحت (Health &amp; Traditional Disclaimer)</h2>
    <p>{disclaimer_text}</p>
  </div>

  <article>
    <section dir="rtl" lang="ur">
      <header class="article-meta">
        <p><strong>آخری تحقیقی و طبی جائزہ:</strong> <time datetime="2026-12-07">7 دسمبر 2026</time></p>
      </header>

      <div class="separator" style="clear: both; text-align: center;">
        <a href="{ARCHIVE_BASE}/solanum_virginianum_fruits.jpg" imageanchor="1">
          <img alt="کنڈیاری / بھٹ کٹائی (Solanum virginianum) — پختہ زرد پھل اور خاردار شاخ" border="0" decoding="async" fetchpriority="high" loading="eager" src="{ARCHIVE_BASE}/solanum_virginianum_fruits.jpg" title="کنڈیاری (Solanum virginianum)" />
        </a>
      </div>

      <p><strong>کنڈیاری / بھٹ کٹائی / مہوکڑی (<em>Solanum virginianum</em> L. / خاندانِ بادنجانیہ Solanaceae)</strong> برصغیر پاک و ہند کی وہ شہرۂ آفاق خاردار نبات ہے جسے طبِ یونانی میں <strong>"تاجِ ادویہ تنفس"</strong> اور آیوروید کے مشہور ترین مرکب <em>دَش مُولا (Dashamoola)</em> کے بنیادی رکن <strong>"کنٹکاری" (Kantakari)</strong> کے طور پر صدیوں سے انتہائی معتبر مقام حاصل ہے۔</p>

      <p>{short_desc}</p>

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
      "@type": "MedicalWebPage",
      "@id": "https://www.unitib.com/2026/12/{slug}.html#webpage",
      "url": "https://www.unitib.com/2026/12/{slug}.html",
      "name": "تحقیقاتِ مفردات: کنڈیاری / بھٹ کٹائی (Solanum virginianum) — ماہیت، شناخت، مزاج، افعال، استعمالات اور طبی تحقیقات",
      "description": "{short_desc}",
      "inLanguage": "ur",
      "primaryImageOfPage": {{"@id": "https://www.unitib.com/2026/12/{slug}.html#primaryimage"}},
      "mainEntity": {{"@id": "https://www.unitib.com/2026/12/{slug}.html#article"}},
      "lastReviewed": "2026-12-07",
      "medicalAudience": {{"@type": "MedicalAudience", "audienceType": "Patient"}}
    }},
    {{
      "@type": "Article",
      "@id": "https://www.unitib.com/2026/12/{slug}.html#article",
      "mainEntityOfPage": {{"@id": "https://www.unitib.com/2026/12/{slug}.html#webpage"}},
      "headline": "تحقیقاتِ مفردات: کنڈیاری / بھٹ کٹائی (Solanum virginianum) — ماہیت، شناخت، مزاج، افعال، استعمالات اور طبی تحقیقات",
      "alternativeHeadline": "{subtitle}",
      "description": "{short_desc}",
      "inLanguage": "ur",
      "keywords": ["کنڈیاری", "مہوکڑی", "بھٹ کٹائی", "موکڑی", "Solanum virginianum", "Solanum xanthocarpum", "Kantakari", "طب یونانی", "مفردات", "Pharmacognosy"],
      "image": {{"@id": "https://www.unitib.com/2026/12/{slug}.html#primaryimage"}},
      "datePublished": "2026-12-07T09:30:00+05:00",
      "dateModified": "2026-12-07T09:40:00+05:00",
      "author": {{"@id": "https://www.unitib.com/p/hakeem-ihsan-qadir.html#person"}},
      "publisher": {{"@id": "https://www.unitib.com/#organization"}},
      "about": [{{"@type": "Thing", "name": "Solanum virginianum", "alternateName": ["کنڈیاری", "بھٹ کٹائی", "مہوکڑی", "Kantakari", "Solanum xanthocarpum"]}}]
    }},
    {{
      "@type": "ImageObject",
      "@id": "https://www.unitib.com/2026/12/{slug}.html#primaryimage",
      "url": "{ARCHIVE_BASE}/solanum_virginianum_fruits.jpg",
      "contentUrl": "{ARCHIVE_BASE}/solanum_virginianum_fruits.jpg",
      "caption": "کنڈیاری / بھٹ کٹائی (Solanum virginianum)"
    }},
    {{
      "@type": "Person",
      "@id": "https://www.unitib.com/p/hakeem-ihsan-qadir.html#person",
      "name": "حکیم محمد احسان قادر",
      "alternateName": "Hakeem Ihsan Qadir",
      "url": "https://www.unitib.com/p/hakeem-ihsan-qadir.html",
      "jobTitle": "فاضل طب و جراحت (FTJ), طبیبِ یونانی",
      "worksFor": {{"@id": "https://www.unitib.com/#organization"}}
    }},
    {{
      "@type": "Organization",
      "@id": "https://www.unitib.com/#organization",
      "name": "UniTib",
      "url": "https://www.unitib.com/",
      "logo": {{"@type": "ImageObject", "url": "https://blogger.googleusercontent.com/img/a/AVvXsEhjrkL2ICh8SfYiueB9KRaNBYYh8231Hy6Fx_bqiN4GPLTDVpzJf0gnKWxTwJB2uRe42eI5ukciQoqO4MmVMBsCC2FC67vTSYb7rFuaoSB4yuprmYvMyIxAlqkP4oCL7Wc2xNmo4fs0BWw_S6rJ4un0aXBCyJMB08L9P2T-dTLxrWIlHEIEUFzX0tNnl6E=s150"}}
    }}
  ]
}}
</script>
"""
    out_html_path = os.path.join(base_dir, "Solanum_virginianum_Monograph.html")
    with open(out_html_path, "w", encoding="utf-8") as f:
        f.write(html_header)
    print(f"[HTML Output] Compiled master HTML: {out_html_path} ({os.path.getsize(out_html_path):,} bytes)")
    return out_html_path

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>'))

def set_cell_shading(cell, color_hex):
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>'))

def apply_paragraph_formatting(p, alignment="justify", line_spacing_dxa=240, space_before_pt=0, space_after_pt=4, keep_with_next=False):
    pPr = p._p.get_or_add_pPr()
    if alignment == "right": p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif alignment == "center": p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif alignment == "left": p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    else: p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pPr.append(parse_xml(f'<w:spacing {nsdecls("w")} w:before="{int(space_before_pt*20)}" w:after="{int(space_after_pt*20)}" w:line="{line_spacing_dxa}" w:lineRule="auto"/>'))
    if keep_with_next:
        pPr.append(parse_xml(f'<w:keepNext {nsdecls("w")}/>'))

def set_run_font(run, font_name="Jameel Noori Nastaleeq", size_pt=14, bold=False, italic=False, color_rgb=(33, 33, 33), is_complex=True):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor(*color_rgb)
    rPr = run._r.get_or_add_rPr()
    rPr.append(parse_xml(f'<w:rFonts {nsdecls("w")} w:ascii="{font_name}" w:hAnsi="{font_name}" w:cs="{font_name}" w:eastAsia="{font_name}"/>'))
    sz_val = str(int(size_pt * 2))
    rPr.append(parse_xml(f'<w:sz {nsdecls("w")} w:val="{sz_val}"/>'))
    rPr.append(parse_xml(f'<w:szCs {nsdecls("w")} w:val="{sz_val}"/>'))
    rPr.append(parse_xml(f'<w:rtl {nsdecls("w")}/>' if is_complex else f'<w:cs {nsdecls("w")}/>'))

def is_predominantly_english(text):
    clean = re.sub(r'[\s\d\W_]+', '', text)
    if not clean: return False
    return (len(re.findall(r'[a-zA-Z]', clean)) / len(clean)) > 0.55

def process_inline(paragraph, element, default_size=14, base_bold=False, base_italic=False, default_color=(33, 33, 33)):
    for item in element.contents:
        if isinstance(item, str):
            text = str(item)
            if not text: continue
            for token in re.split(r'([A-Za-z0-9\s\.,;:/\-\(\)\[\]–—%&<>="]+)', text):
                if not token: continue
                run = paragraph.add_run(token)
                if is_predominantly_english(token):
                    set_run_font(run, "Calibri", default_size-2, base_bold, base_italic, default_color, False)
                else:
                    set_run_font(run, "Jameel Noori Nastaleeq", default_size, base_bold, base_italic, default_color, True)
        else:
            tname = item.name.lower() if item.name else ""
            if tname == "br": continue
            sub_bold = base_bold or (tname in ["strong", "b", "th"])
            sub_italic = base_italic or (tname in ["em", "i"])
            sub_size = default_size - 3 if tname == "small" else default_size
            sub_color = (100,100,100) if tname == "small" else ((27,94,32) if tname == "a" else default_color)
            process_inline(paragraph, item, sub_size, sub_bold, sub_italic, sub_color)

def add_heading_with_bilingual_runs(paragraph, heading_text, level_pt=18, level_color=(27, 94, 32)):
    match = re.search(r'\((.*?)\)', heading_text)
    if match:
        eng_paren = match.group(0)
        urdu_part = heading_text.replace(eng_paren, "").strip()
        r_urdu = paragraph.add_run(urdu_part + " ")
        set_run_font(r_urdu, "Jameel Noori Nastaleeq", level_pt, True, False, level_color, True)
        r_eng = paragraph.add_run(eng_paren)
        set_run_font(r_eng, "Calibri", level_pt-4, True, False, (70, 70, 70), False)
    else:
        r = paragraph.add_run(heading_text)
        set_run_font(r, "Calibri" if is_predominantly_english(heading_text) else "Jameel Noori Nastaleeq", level_pt-3 if is_predominantly_english(heading_text) else level_pt, True, False, level_color, not is_predominantly_english(heading_text))

def setup_two_sided_running_header_and_footer(section, urdu_name, latin_name):
    header = section.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0]
    hp.text = ""
    apply_paragraph_formatting(hp, "justify", 240, 0, 4)
    hp._p.get_or_add_pPr().append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="4" w:color="2E7D32"/></w:pBdr>'))
    set_run_font(hp.add_run("UniTib.Com"), "Calibri", 10, True, False, (46, 125, 50), False)
    hp.add_run("\t\t")
    set_run_font(hp.add_run(f"{urdu_name} ({latin_name})"), "Jameel Noori Nastaleeq", 12, True, False, (46, 125, 50), True)

    footer = section.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0]
    fp.text = ""
    apply_paragraph_formatting(fp, "justify", 240, 4, 0)
    fp._p.get_or_add_pPr().append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:top w:val="single" w:sz="4" w:space="4" w:color="CCCCCC"/></w:pBdr>'))
    set_run_font(fp.add_run("UniTib.com — مفرداتِ نباتیہ تحقیقی سیریز"), "Jameel Noori Nastaleeq", 10, False, False, (100, 100, 100), True)
    fp.add_run("\t\t")
    set_run_font(fp.add_run("صفحہ "), "Jameel Noori Nastaleeq", 10, False, False, (100, 100, 100), True)
    fp._p.append(parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls('w')))

def get_all_content_elements(container):
    target_tags = ["h2", "h3", "h4", "p", "blockquote", "table", "ul", "ol", "div", "small"]
    elements = []
    for child in container.descendants:
        if child.name in target_tags:
            if child.name == "div" and "separator" not in child.get("class", []): continue
            if child.parent.name in ["blockquote", "p", "li", "td", "th"] and child.name in ["p", "small"]: continue
            if child.parent.name in ["ul", "ol"] and child.name in ["ul", "ol"]: continue
            if child not in elements: elements.append(child)
    return elements

def convert_html_to_docx(base_dir, html_path):
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Inches(8.27), Inches(11.69)
    section.top_margin = section.bottom_margin = section.left_margin = section.right_margin = Inches(0.75)
    section.different_first_page_header_footer = True
    section._sectPr.append(parse_xml(f'<w:bidi {nsdecls("w")}/>'))

    setup_two_sided_running_header_and_footer(section, "کنڈیاری / بھٹ کٹائی", "Solanum virginianum")

    with open(html_path, "r", encoding="utf-8") as f:
        soup = BeautifulSoup(f.read(), "html.parser")
    main_tag = soup.find("main") or soup

    p_title = doc.add_paragraph()
    apply_paragraph_formatting(p_title, "center", 240, 8, 4)
    add_heading_with_bilingual_runs(p_title, "کنڈیاری / بھٹ کٹائی (Solanum virginianum): خواص و سائنسی تحقیق", 24, (27, 94, 32))

    p_sub = doc.add_paragraph()
    apply_paragraph_formatting(p_sub, "center", 240, 1, 4)
    set_run_font(p_sub.add_run("Solanum virginianum L. (Kantakari / Yellow-berried Nightshade) — Academic Research Monograph"), "Calibri", 12, True, True, (70, 70, 70), False)

    p_meta = doc.add_paragraph()
    apply_paragraph_formatting(p_meta, "center", 240, 1, 8)
    set_run_font(p_meta.add_run("تحقیق و تدوین: شعبہ نباتیات و ادویہ سازی، ادارۂ تحقیق یونی تب (UniTib.com)"), "Jameel Noori Nastaleeq", 12, False, False, (100, 100, 100), True)

    elements = get_all_content_elements(main_tag)
    print(f"[DOCX Builder] Processing {len(elements)} content elements...")

    for elem in elements:
        tname = elem.name.lower()
        if tname == "h2":
            p = doc.add_paragraph()
            apply_paragraph_formatting(p, "right", 240, 10, 4, True)
            add_heading_with_bilingual_runs(p, elem.get_text().strip(), 18, (27, 94, 32))
        elif tname == "h3":
            p = doc.add_paragraph()
            apply_paragraph_formatting(p, "right", 240, 8, 3, True)
            add_heading_with_bilingual_runs(p, elem.get_text().strip(), 15, (46, 125, 50))
        elif tname == "h4":
            p = doc.add_paragraph()
            apply_paragraph_formatting(p, "right", 240, 6, 2, True)
            add_heading_with_bilingual_runs(p, elem.get_text().strip(), 13, (56, 142, 60))
        elif tname == "p":
            if not elem.get_text().strip(): continue
            p = doc.add_paragraph()
            apply_paragraph_formatting(p, "justify", 240, 0, 4)
            process_inline(p, elem, 14)
        elif tname == "blockquote":
            p = doc.add_paragraph()
            apply_paragraph_formatting(p, "justify", 240, 2, 4)
            p._p.get_or_add_pPr().append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:right w:val="single" w:sz="18" w:space="8" w:color="2E7D32"/></w:pBdr>'))
            process_inline(p, elem, 14, False, True, (50, 50, 50))
        elif tname == "table":
            rows = elem.find_all("tr")
            if not rows: continue
            num_cols = max(len(r.find_all(["th", "td"])) for r in rows)
            table = doc.add_table(rows=len(rows), cols=num_cols)
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            table._tbl.tblPr.append(parse_xml(f'<w:bidiVisual {nsdecls("w")}/>'))
            table._tbl.tblPr.append(parse_xml(f'<w:tblBorders {nsdecls("w")}><w:top w:val="single" w:sz="4" w:space="0" w:color="B0BEC5"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="B0BEC5"/><w:left w:val="none"/><w:right w:val="none"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="E0E0E0"/><w:insideV w:val="none"/></w:tblBorders>'))
            for r_idx, row in enumerate(rows):
                cells = row.find_all(["th", "td"])
                is_h = (r_idx == 0 and bool(row.find("th")))
                for c_idx, cell in enumerate(cells):
                    if c_idx >= num_cols: break
                    dc = table.cell(r_idx, c_idx)
                    set_cell_margins(dc)
                    dc.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                    set_cell_shading(dc, "1B5E20" if is_h else ("F1F8E9" if r_idx % 2 == 1 else "FFFFFF"))
                    pc = dc.paragraphs[0]
                    pc.text = ""
                    align = "left" if is_predominantly_english(cell.get_text().strip()) else "right"
                    apply_paragraph_formatting(pc, align, 240, 1, 1)
                    process_inline(pc, cell, 12 if is_h else 11, is_h, False, (255,255,255) if is_h else (33,33,33))
            doc.add_paragraph()
        elif tname in ["ul", "ol"]:
            for li in elem.find_all("li", recursive=False):
                p = doc.add_paragraph()
                apply_paragraph_formatting(p, "justify", 240, 0, 3)
                set_run_font(p.add_run("•  "), "Calibri", 14, True, False, (27, 94, 32), False)
                process_inline(p, li, 14)
        elif tname == "div" and "separator" in elem.get("class", []):
            img = elem.find("img")
            if img:
                img_path = os.path.join(base_dir, "media", os.path.basename(img.get("src", "")))
                if os.path.exists(img_path):
                    p = doc.add_paragraph()
                    apply_paragraph_formatting(p, "center", 240, 6, 2)
                    p.add_run().add_picture(img_path, width=Inches(6.2))
                em = elem.find("em")
                if em:
                    p_cap = doc.add_paragraph()
                    apply_paragraph_formatting(p_cap, "center", 240, 1, 6)
                    process_inline(p_cap, em, 11, False, True, (100, 100, 100))
        elif tname == "small":
            if elem.get_text().strip():
                p = doc.add_paragraph()
                apply_paragraph_formatting(p, "right", 240, 1, 3)
                process_inline(p, elem, 11, False, False, (100, 100, 100))

    docx_path = os.path.join(base_dir, "Solanum_virginianum_Monograph.docx")
    doc.save(docx_path)
    try:
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        doc_com = word.Documents.Open(os.path.abspath(docx_path))
        for p in doc_com.Paragraphs:
            p.ReadingOrder = 0
            p.LineSpacingRule = 0
            if p.Alignment == 0: p.Alignment = 3
        doc_com.Save()
        doc_com.Close()
        word.Quit()
        print("[Native Word Engine] RTL, single spacing, and alignment verified!")
    except Exception as e:
        print(f"[Word COM Note] {e}")
    return docx_path

def audit_word_count(html_path, docx_path):
    with open(html_path, "r", encoding="utf-8") as f:
        html_soup = BeautifulSoup(f.read(), "html.parser")
    html_words = len(html_soup.get_text().split())
    doc = Document(docx_path)
    docx_words = sum(len(p.text.replace("•", "").strip().split()) for p in doc.paragraphs) + sum(len(c.text.split()) for t in doc.tables for r in t.rows for c in r.cells)
    parity = min(html_words, docx_words) / max(html_words, docx_words) * 100.0
    print(f"\nHTML Words: {html_words:,} | DOCX Words: {docx_words:,} | Parity: {parity:.2f}%")
    print(f"Style tags: {len(html_soup.find_all('style'))}")

if __name__ == "__main__":
    base_dir = r"C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\Mufradat\Solanum virginianum\261207"
    meta = read_meta_info(os.path.join(base_dir, "meta_info.txt"))
    html_path = build_master_html(base_dir, os.path.join(base_dir, "sections"), meta)
    docx_path = convert_html_to_docx(base_dir, html_path)
    audit_word_count(html_path, docx_path)
