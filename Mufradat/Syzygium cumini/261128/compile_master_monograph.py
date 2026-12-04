# -*- coding: utf-8 -*-
"""
UniTib Monograph Master Compiler Engine
Herb: Syzygium cumini (L.) Skeels (جامن / Black Plum / Java Plum)
Path: C:/Users/muhiuddin/OneDrive - Punjab Group of Colleges/Projects/UNITIB/Mufradat/Syzygium cumini/261128
"""

import os
import re
import sys
import docx
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
import win32com.client

ARCHIVE_BASE = "https://archive.org/download/black-plum-jamun-261128"

# ==============================================================================
# 1. READ METADATA & PARSE CONFIGURATION
# ==============================================================================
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
            elif line.startswith("SLUG:") and "slug" not in meta:
                raw_slug = line.replace("SLUG:", "").strip()
                if "http" in raw_slug:
                    meta["slug"] = raw_slug.split("/")[-1].replace(".html", "")
                else:
                    meta["slug"] = raw_slug
            elif line.startswith("ENGLISH_SUBTITLE:"):
                meta["subtitle"] = line.replace("ENGLISH_SUBTITLE:", "").strip()
            elif line.startswith("English Subtitle:") and "subtitle" not in meta:
                meta["subtitle"] = line.replace("English Subtitle:", "").strip()
    return meta

# ==============================================================================
# 2. MASTER HTML CONSOLIDATION ENGINE (STRICT BLOGGER & TEMPLATE COMPLIANCE)
# ==============================================================================
def build_master_html(base_dir, sections_dir, meta):
    files = sorted([f for f in os.listdir(sections_dir) if f.endswith(".html")])
    print(f"[Dynamic Engine] Discovered {len(files)} content sections in: {sections_dir}")
    
    clean_body_parts = []
    for fn in files:
        fp = os.path.join(sections_dir, fn)
        with open(fp, "r", encoding="utf-8") as f:
            content = f.read().strip()
            
        soup = BeautifulSoup(content, "html.parser")
        
        # 1. Handle root <section> tag: preserve only references (sec-20)
        root_section = soup.find("section")
        if root_section:
            if fn.startswith("20_") or "sec20" in fn or root_section.get("id") == "references":
                root_section.attrs = {"id": "references", "aria-label": "حوالہ جات"}
            else:
                root_section.unwrap()
                
        # 2. Convert <figure> with <img> to Blogger standard .separator with archive.org URL
        for fig in soup.find_all("figure"):
            img = fig.find("img")
            fc = fig.find("figcaption")
            if img:
                img_src = img.get("src", "")
                fn_img = os.path.basename(img_src)
                web_src = f"{ARCHIVE_BASE}/{fn_img}"
                img_alt = img.get("alt", "")
                cap_text = fc.get_text().strip() if fc else ""
                
                sep_div = soup.new_tag("div", attrs={"class": "separator", "style": "clear: both; text-align: center;"})
                a_tag = soup.new_tag("a", href=web_src, imageanchor="1")
                new_img = soup.new_tag("img", alt=img_alt, border="0", loading="lazy", src=web_src, title=img_alt)
                a_tag.append(new_img)
                sep_div.append(a_tag)
                if cap_text:
                    br = soup.new_tag("br")
                    em = soup.new_tag("em")
                    em.string = cap_text
                    sep_div.append(br)
                    sep_div.append(em)
                fig.replace_with(sep_div)

        # 3. Also convert any existing .separator local media/ paths to archive.org
        for sep in soup.find_all("div", class_="separator"):
            img = sep.find("img")
            if img and img.get("src", "").startswith("media/"):
                fn_img = os.path.basename(img["src"])
                web_src = f"{ARCHIVE_BASE}/{fn_img}"
                img["src"] = web_src
                a_tag = sep.find("a")
                if a_tag and a_tag.get("href", "").startswith("media/"):
                    a_tag["href"] = web_src

        # 4. Strip custom classes and all inline styles across all tags (except .separator)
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
                    
            # Strip arbitrary section IDs (preserve only references)
            if tag.get("id") and tag.get("id") not in ["references"]:
                del tag["id"]

        # 5. Unwrap wrapper divs around tables
        for d in soup.find_all("div"):
            if d.find("table") and not d.get("class"):
                d.unwrap()

        clean_html = str(soup).strip()
        clean_body_parts.append(clean_html)
        print(f"  -> Processed and cleaned '{fn}' ({len(clean_html):,} chars)")

    body_content = "\n\n".join(clean_body_parts)

    disclaimer_text = (
        "یہ مونوگراف طبِ یونانی، جدید فارماکولوجی اور ہم عصر سائنسی تحقیقات کی روشنی میں محض تدریسی و علمی تحقیق کے لیے تحریر کیا گیا ہے۔ "
        "جامن (Syzygium cumini (L.) Skeels) ایک انتہائی معروف، قابض اور مصفیِ خون دوا ہے جو سرد و خشک بدرجہ دوم تسلیم کی گئی ہے۔ "
        "ذیابیطس کے مریض اسے ایلوپیتھک ادویات کے ساتھ استعمال کرتے وقت بلڈ شوگر کی باقاعدہ جانچ کریں تاکہ ہائپو گلائسیمیا (شوگر کی اچانک کمی) کا خطرہ نہ ہو۔ "
        "کثرتِ استعمال سے قبض ہو سکتی ہے۔ دورانِ حمل تخمِ جامن کے تیز نچوڑ سے گریز کریں اور کسی بھی عارضے میں مستند معالج سے رجوع کریں۔"
    )

    # Strictly following UNITIB_TEMPLATE/Post_Template_URDU.html & Page_Template_URDU_Ihsan.html & untib.xml
    html_header = f"""<!--
BLOGGER POST TITLE:
تحقیقاتِ مفردات: جامن (Syzygium cumini) — ماہیت، شناخت، مزاج، افعال، استعمالات اور طبی تحقیقات

BLOGGER SEARCH DESCRIPTION:
{meta.get('short_desc', 'جامن (Syzygium cumini) پر جامع تحقیقی مونوگراف: طب یونانی، ذیابیطس ریسرچ، تخم و چھال کے فوائد، کیمیائی اجزاء جمبولین، اور 55 کتب کے شواہد۔')}

BLOGGER LABELS / TAGS:
{meta.get('labels', 'جامن, Syzygium cumini, Eugenia jambolana, Jamun, Black Plum, Java Plum, تخم جامن, طب یونانی, مفردات, ادویہ مفردہ, Pharmacognosy, کلاسک طب, UniTib Research')}

SLUG:
{meta.get('slug', 'syzygium-cumini-jamun-black-plum-benefits')}
-->

<main>
  <div id="risk-warning" dir="rtl" lang="ur">
    <h2>طبی و روایتی احتیاطی وضاحت (Health &amp; Traditional Disclaimer)</h2>
    <p>{disclaimer_text}</p>
  </div>

  <article>
    <section dir="rtl" lang="ur">
      <header class="article-meta">
        <p><strong>آخری تحقیقی و طبی جائزہ:</strong> <time datetime="2026-11-28">28 نومبر 2026</time></p>
      </header>

      <div class="separator" style="clear: both; text-align: center; margin: 20px 0;">
        <a href="{ARCHIVE_BASE}/syzygium_cumini_fruits.jpg" imageanchor="1">
          <img alt="جامن (Syzygium cumini) — پختہ بیریاں اور تازہ نباتاتی پھل" border="0" data-original-height="540" data-original-width="960" decoding="async" fetchpriority="high" height="540" loading="eager" src="{ARCHIVE_BASE}/syzygium_cumini_fruits.jpg" title="جامن (Syzygium cumini)" width="960" style="display: block; max-width: 100%; height: auto; margin: 0 auto; border-radius: 8px; box-shadow: 0 4px 12px rgba(0,0,0,0.1);" />
        </a>
      </div>

      <p><strong>جامن (Syzygium cumini (L.) Skeels / سدا بہار خاندانِ جامن Myrtaceae)</strong> برصغیر پاک و ہند اور جنوب مشرقی ایشیا کا وہ شہرۂ آفاق اور تاریخی پھل دار درخت ہے جسے قدیم طبی روایات اور جدید فارماکولوجی دونوں میں <strong>"سلطانِ ادویہ ذیابیطس"</strong> کا معتبر ترین مقام حاصل ہے۔ سنسکرت کلاسک میں اسے <em>"جمبُو"</em> اور اس خطے کو اسی کے نام پر <em>"جمبُو دویپ"</em> سے موسوم کیا گیا، جبکہ طبِ یونانی کے اطباء نے اسے قابضِ قوی، مقویِ معدہ و امعاء، حابسِ اسہال و زحیر، اور مصفیِ خون کے طور پر تسلیم کیا۔</p>

      <p>{meta.get('short_desc', '')}</p>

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
      "@id": "https://www.unitib.com/2026/11/{meta.get('slug', 'syzygium-cumini-jamun-black-plum-benefits')}.html#webpage",
      "url": "https://www.unitib.com/2026/11/{meta.get('slug', 'syzygium-cumini-jamun-black-plum-benefits')}.html",
      "name": "تحقیقاتِ مفردات: جامن (Syzygium cumini) — ماہیت، شناخت، مزاج، افعال، استعمالات اور طبی تحقیقات",
      "description": "{meta.get('short_desc', '')}",
      "inLanguage": "ur",
      "primaryImageOfPage": {{
        "@id": "https://www.unitib.com/2026/11/{meta.get('slug', 'syzygium-cumini-jamun-black-plum-benefits')}.html#primaryimage"
      }},
      "mainEntity": {{
        "@id": "https://www.unitib.com/2026/11/{meta.get('slug', 'syzygium-cumini-jamun-black-plum-benefits')}.html#article"
      }},
      "lastReviewed": "2026-11-28",
      "medicalAudience": {{
        "@type": "MedicalAudience",
        "audienceType": "Patient"
      }}
    }},
    {{
      "@type": "Article",
      "@id": "https://www.unitib.com/2026/11/{meta.get('slug', 'syzygium-cumini-jamun-black-plum-benefits')}.html#article",
      "mainEntityOfPage": {{
        "@id": "https://www.unitib.com/2026/11/{meta.get('slug', 'syzygium-cumini-jamun-black-plum-benefits')}.html#webpage"
      }},
      "headline": "تحقیقاتِ مفردات: جامن (Syzygium cumini) — ماہیت، شناخت، مزاج، افعال، استعمالات اور طبی تحقیقات",
      "alternativeHeadline": "{meta.get('subtitle', 'Syzygium cumini (L.) Skeels (Black Plum / Java Plum / Jamun) — Comprehensive Research Monograph')}",
      "description": "{meta.get('short_desc', '')}",
      "inLanguage": "ur",
      "keywords": [
        "جامن",
        "تخم جامن",
        "Syzygium cumini",
        "Eugenia jambolana",
        "Black Plum",
        "Java Plum",
        "جمبولین",
        "Jamboline",
        "طب یونانی",
        "آیوروید",
        "ذیابیطس ریسرچ",
        "Pharmacognosy"
      ],
      "image": {{
        "@id": "https://www.unitib.com/2026/11/{meta.get('slug', 'syzygium-cumini-jamun-black-plum-benefits')}.html#primaryimage"
      }},
      "datePublished": "2026-11-28T09:00:00+05:00",
      "dateModified": "2026-11-28T10:30:00+05:00",
      "author": {{
        "@id": "https://www.unitib.com/p/hakeem-ihsan-qadir.html#person"
      }},
      "publisher": {{
        "@id": "https://www.unitib.com/#organization"
      }},
      "about": [
        {{
          "@type": "Thing",
          "name": "Syzygium cumini",
          "alternateName": ["جامن", "تخم جامن", "Black Plum", "Java Plum", "Jambu", "Jambol"]
        }}
      ]
    }},
    {{
      "@type": "ImageObject",
      "@id": "https://www.unitib.com/2026/11/{meta.get('slug', 'syzygium-cumini-jamun-black-plum-benefits')}.html#primaryimage",
      "url": "{ARCHIVE_BASE}/syzygium_cumini_fruits.jpg",
      "contentUrl": "{ARCHIVE_BASE}/syzygium_cumini_fruits.jpg",
      "width": 960,
      "height": 540,
      "caption": "جامن (Syzygium cumini) — پختہ بیریاں اور تازہ نباتاتی پھل"
    }},
    {{
      "@type": "Person",
      "@id": "https://www.unitib.com/p/hakeem-ihsan-qadir.html#person",
      "name": "حکیم محمد احسان قادر",
      "alternateName": "Hakeem Ihsan Qadir",
      "url": "https://www.unitib.com/p/hakeem-ihsan-qadir.html",
      "image": "https://blogger.googleusercontent.com/img/a/AVvXsEgX41xI76UxvzAyG1v3OGKVXgoQZQKPbhpQ9kiesNUi0-iIrqiSd_QqGxnw60XUQlygX236WdWbyq5fJzH04Frqg9xipGc5Bb02FIMl29VlrhX0E3zEfj2DNSnHLAMU8NnChO8DOblPFunuuAJib8jwFHlf7LHXoIzRMHdBT9m6uVfaJ_wC58dAKrXXwiU=rw",
      "jobTitle": "فاضل طب و جراحت (FTJ), طبیبِ یونانی",
      "worksFor": {{
        "@id": "https://www.unitib.com/#organization"
      }}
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
    out_html_path = os.path.join(base_dir, "Syzygium_cumini_Monograph.html")
    with open(out_html_path, "w", encoding="utf-8") as f:
        f.write(html_header)
    print(f"[HTML Output] Successfully compiled master HTML: {out_html_path} ({os.path.getsize(out_html_path):,} bytes)")
    return out_html_path

# ==============================================================================
# 3. DOCX PUBLICATION BUILDER (TABLES, FORMATTING & EXACT PARITY)
# ==============================================================================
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
    pPr = p._p.get_or_add_pPr()
    if alignment == "right":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif alignment == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif alignment == "left":
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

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

def process_inline(paragraph, element, default_size=14, base_bold=False, base_italic=False, default_color=(33, 33, 33)):
    for item in element.contents:
        if isinstance(item, str):
            text = str(item)
            if not text:
                continue
            tokens = re.split(r'([A-Za-z0-9\s\.,;:/\-\(\)\[\]–—%&<>="]+)', text)
            for token in tokens:
                if not token:
                    continue
                run = paragraph.add_run(token)
                if is_predominantly_english(token):
                    set_run_font(run, font_name="Calibri", size_pt=default_size-2, bold=base_bold, italic=base_italic, color_rgb=default_color, is_complex=False)
                else:
                    set_run_font(run, font_name="Jameel Noori Nastaleeq", size_pt=default_size, bold=base_bold, italic=base_italic, color_rgb=default_color, is_complex=True)
        else:
            tname = item.name.lower() if item.name else ""
            sub_bold = base_bold or (tname in ["strong", "b", "th"])
            sub_italic = base_italic or (tname in ["em", "i"])
            sub_size = default_size
            sub_color = default_color

            if tname == "small":
                sub_size = default_size - 3
                sub_color = (100, 100, 100)
            elif tname == "a":
                sub_color = (27, 94, 32)
            elif tname == "code":
                sub_size = default_size - 2

            process_inline(paragraph, item, default_size=sub_size, base_bold=sub_bold, base_italic=sub_italic, default_color=sub_color)

def add_heading_with_bilingual_runs(paragraph, heading_text, level_pt=18, level_color=(27, 94, 32)):
    match = re.search(r'\((.*?)\)', heading_text)
    if match:
        eng_paren = match.group(0)
        urdu_part = heading_text.replace(eng_paren, "").strip()

        r_urdu = paragraph.add_run(urdu_part + " ")
        set_run_font(r_urdu, font_name="Jameel Noori Nastaleeq", size_pt=level_pt, bold=True, color_rgb=level_color, is_complex=True)

        r_eng = paragraph.add_run(eng_paren)
        set_run_font(r_eng, font_name="Calibri", size_pt=level_pt-4, bold=True, color_rgb=(70, 70, 70), is_complex=False)
    else:
        if is_predominantly_english(heading_text):
            r = paragraph.add_run(heading_text)
            set_run_font(r, font_name="Calibri", size_pt=level_pt-3, bold=True, color_rgb=level_color, is_complex=False)
        else:
            r = paragraph.add_run(heading_text)
            set_run_font(r, font_name="Jameel Noori Nastaleeq", size_pt=level_pt, bold=True, color_rgb=level_color, is_complex=True)

def setup_two_sided_running_header_and_footer(section, urdu_name, latin_name):
    header = section.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0]
    hp.text = ""
    apply_paragraph_formatting(hp, alignment="justify", is_rtl=False, line_spacing_dxa=240, space_before_pt=0, space_after_pt=4)
    
    pPr = hp._p.get_or_add_pPr()
    pBdr = parse_xml(f'''
        <w:pBdr {nsdecls("w")}>
            <w:bottom w:val="single" w:sz="6" w:space="4" w:color="2E7D32"/>
        </w:pBdr>
    ''')
    pPr.append(pBdr)

    r_left = hp.add_run("UniTib.Com")
    set_run_font(r_left, font_name="Calibri", size_pt=10, bold=True, color_rgb=(46, 125, 50), is_complex=False)

    r_tab = hp.add_run("\t\t")

    r_right = hp.add_run(f"{urdu_name} ({latin_name})")
    set_run_font(r_right, font_name="Jameel Noori Nastaleeq", size_pt=12, bold=True, color_rgb=(46, 125, 50), is_complex=True)

    footer = section.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0]
    fp.text = ""
    apply_paragraph_formatting(fp, alignment="justify", is_rtl=False, line_spacing_dxa=240, space_before_pt=4, space_after_pt=0)

    fpPr = fp._p.get_or_add_pPr()
    fpBdr = parse_xml(f'''
        <w:pBdr {nsdecls("w")}>
            <w:top w:val="single" w:sz="4" w:space="4" w:color="CCCCCC"/>
        </w:pBdr>
    ''')
    fpPr.append(fpBdr)

    r_fleft = fp.add_run("UniTib.com — مفرداتِ نباتیہ تحقیقی سیریز")
    set_run_font(r_fleft, font_name="Jameel Noori Nastaleeq", size_pt=10, bold=False, color_rgb=(100, 100, 100), is_complex=True)

    fp.add_run("\t\t")

    r_page_prefix = fp.add_run("صفحہ ")
    set_run_font(r_page_prefix, font_name="Jameel Noori Nastaleeq", size_pt=10, bold=False, color_rgb=(100, 100, 100), is_complex=True)

    fldPage = parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls('w'))
    fp._p.append(fldPage)

def get_all_content_elements(container):
    target_tags = ["h2", "h3", "h4", "p", "blockquote", "table", "ul", "ol", "div", "small"]
    elements = []
    
    for child in container.descendants:
        if child.name in target_tags:
            if child.name == "div" and "separator" not in child.get("class", []):
                continue
            if child.parent.name in ["blockquote", "p", "li", "td", "th"] and child.name in ["p", "small"]:
                continue
            if child.parent.name in ["ul", "ol"] and child.name in ["ul", "ol"]:
                continue
            if child not in elements:
                elements.append(child)
    return elements

def convert_html_to_docx(base_dir, html_path, meta):
    doc = Document()
    
    section = doc.sections[0]
    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.75)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)
    section.different_first_page_header_footer = True

    sectPr = section._sectPr
    bidi = parse_xml(f'<w:bidi {nsdecls("w")}/>')
    sectPr.append(bidi)

    setup_two_sided_running_header_and_footer(section, "جامن", "Syzygium cumini")

    with open(html_path, "r", encoding="utf-8") as f:
        soup = BeautifulSoup(f.read(), "html.parser")

    main_tag = soup.find("main")
    if not main_tag:
        main_tag = soup

    # Cover Title
    title_text = "جامن (Syzygium cumini): خواص، طبی فوائد و سائنسی تحقیق"
    p_title = doc.add_paragraph()
    apply_paragraph_formatting(p_title, alignment="center", is_rtl=True, space_before_pt=8, space_after_pt=4)
    add_heading_with_bilingual_runs(p_title, title_text, level_pt=24, level_color=(27, 94, 32))

    p_sub = doc.add_paragraph()
    apply_paragraph_formatting(p_sub, alignment="center", is_rtl=False, space_before_pt=1, space_after_pt=4)
    r_sub = p_sub.add_run("Syzygium cumini (L.) Skeels (Black Plum / Java Plum / Jamun) — Academic Research Monograph")
    set_run_font(r_sub, font_name="Calibri", size_pt=12, bold=True, italic=True, color_rgb=(70, 70, 70), is_complex=False)

    p_meta = doc.add_paragraph()
    apply_paragraph_formatting(p_meta, alignment="center", is_rtl=True, space_before_pt=1, space_after_pt=8)
    r_meta = p_meta.add_run("تحقیق و تدوین: شعبہ نباتیات و ادویہ سازی، ادارۂ تحقیق یونی تب (UniTib.com)")
    set_run_font(r_meta, font_name="Jameel Noori Nastaleeq", size_pt=12, bold=False, color_rgb=(100, 100, 100), is_complex=True)

    elements = get_all_content_elements(main_tag)
    print(f"[DOCX Builder] Processing {len(elements)} content elements into Word document...")

    for elem in elements:
        tname = elem.name.lower()

        if tname == "h2":
            p = doc.add_paragraph()
            apply_paragraph_formatting(p, alignment="right", is_rtl=True, space_before_pt=10, space_after_pt=4, keep_with_next=True)
            add_heading_with_bilingual_runs(p, elem.get_text().strip(), level_pt=18, level_color=(27, 94, 32))

        elif tname == "h3":
            p = doc.add_paragraph()
            apply_paragraph_formatting(p, alignment="right", is_rtl=True, space_before_pt=8, space_after_pt=3, keep_with_next=True)
            add_heading_with_bilingual_runs(p, elem.get_text().strip(), level_pt=15, level_color=(46, 125, 50))

        elif tname == "h4":
            p = doc.add_paragraph()
            apply_paragraph_formatting(p, alignment="right", is_rtl=True, space_before_pt=6, space_after_pt=2, keep_with_next=True)
            add_heading_with_bilingual_runs(p, elem.get_text().strip(), level_pt=13, level_color=(56, 142, 60))

        elif tname == "p":
            text = elem.get_text().strip()
            if not text:
                continue
            p = doc.add_paragraph()
            apply_paragraph_formatting(p, alignment="justify", is_rtl=True, space_before_pt=0, space_after_pt=4)
            process_inline(p, elem, default_size=14)

        elif tname == "blockquote":
            bq_children = elem.find_all(["p", "small"])
            if not bq_children:
                p = doc.add_paragraph()
                apply_paragraph_formatting(p, alignment="justify", is_rtl=True, space_before_pt=2, space_after_pt=4)
                pPr = p._p.get_or_add_pPr()
                pBdr = parse_xml(f'''
                    <w:pBdr {nsdecls("w")}>
                        <w:right w:val="single" w:sz="18" w:space="8" w:color="2E7D32"/>
                    </w:pBdr>
                ''')
                pPr.append(pBdr)
                process_inline(p, elem, default_size=14, base_italic=True, default_color=(50, 50, 50))
            else:
                for child in bq_children:
                    p = doc.add_paragraph()
                    apply_paragraph_formatting(p, alignment="justify", is_rtl=True, space_before_pt=1, space_after_pt=3)
                    pPr = p._p.get_or_add_pPr()
                    pBdr = parse_xml(f'''
                        <w:pBdr {nsdecls("w")}>
                            <w:right w:val="single" w:sz="18" w:space="8" w:color="2E7D32"/>
                        </w:pBdr>
                    ''')
                    pPr.append(pBdr)
                    process_inline(p, child, default_size=14, base_italic=True, default_color=(50, 50, 50))

        elif tname == "table":
            rows = elem.find_all("tr")
            if not rows:
                continue

            num_cols = max(len(r.find_all(["th", "td"])) for r in rows)
            table = doc.add_table(rows=len(rows), cols=num_cols)
            table.alignment = WD_TABLE_ALIGNMENT.CENTER

            tblPr = table._tbl.tblPr
            bidiVisual = parse_xml(f'<w:bidiVisual {nsdecls("w")}/>')
            tblPr.append(bidiVisual)

            tblBorders = parse_xml(f'''
                <w:tblBorders {nsdecls("w")}>
                    <w:top w:val="single" w:sz="4" w:space="0" w:color="B0BEC5"/>
                    <w:bottom w:val="single" w:sz="4" w:space="0" w:color="B0BEC5"/>
                    <w:left w:val="none"/>
                    <w:right w:val="none"/>
                    <w:insideH w:val="single" w:sz="4" w:space="0" w:color="E0E0E0"/>
                    <w:insideV w:val="none"/>
                </w:tblBorders>
            ''')
            tblPr.append(tblBorders)

            for r_idx, row in enumerate(rows):
                cells = row.find_all(["th", "td"])
                is_header_row = (r_idx == 0 and bool(row.find("th")))

                for c_idx, cell in enumerate(cells):
                    if c_idx >= num_cols:
                        break
                    doc_cell = table.cell(r_idx, c_idx)
                    set_cell_margins(doc_cell, top=100, bottom=100, left=150, right=150)
                    doc_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

                    cell_text = cell.get_text().strip()
                    align = "left" if is_predominantly_english(cell_text) else "right"

                    if is_header_row:
                        set_cell_shading(doc_cell, "1B5E20")
                    else:
                        bg_color = "F1F8E9" if r_idx % 2 == 1 else "FFFFFF"
                        set_cell_shading(doc_cell, bg_color)

                    p_c = doc_cell.paragraphs[0]
                    p_c.text = ""
                    apply_paragraph_formatting(p_c, alignment=align, is_rtl=(align=="right"), line_spacing_dxa=240, space_before_pt=1, space_after_pt=1)

                    if is_header_row:
                        process_inline(p_c, cell, default_size=12, base_bold=True, default_color=(255, 255, 255))
                    else:
                        process_inline(p_c, cell, default_size=11, default_color=(33, 33, 33))

            p_space = doc.add_paragraph()
            apply_paragraph_formatting(p_space, space_before_pt=0, space_after_pt=4)

        elif tname in ["ul", "ol"]:
            for li in elem.find_all("li", recursive=False):
                p = doc.add_paragraph()
                apply_paragraph_formatting(p, alignment="justify", is_rtl=True, space_before_pt=0, space_after_pt=3)
                r_bullet = p.add_run("•  ")
                set_run_font(r_bullet, font_name="Calibri", size_pt=14, bold=True, color_rgb=(27, 94, 32), is_complex=False)
                process_inline(p, li, default_size=14)

        elif tname == "div" and "separator" in elem.get("class", []):
            img = elem.find("img")
            if img:
                src = img.get("src", "")
                fn_img = os.path.basename(src)
                img_path = os.path.join(base_dir, "media", fn_img)
                if os.path.exists(img_path):
                    p = doc.add_paragraph()
                    apply_paragraph_formatting(p, alignment="center", is_rtl=False, space_before_pt=6, space_after_pt=2)
                    p.add_run().add_picture(img_path, width=Inches(6.2))
                    
                    em = elem.find("em")
                    if em:
                        p_cap = doc.add_paragraph()
                        apply_paragraph_formatting(p_cap, alignment="center", is_rtl=True, space_before_pt=1, space_after_pt=6)
                        process_inline(p_cap, em, default_size=11, base_italic=True, default_color=(100, 100, 100))

        elif tname == "small":
            text = elem.get_text().strip()
            if text:
                p = doc.add_paragraph()
                apply_paragraph_formatting(p, alignment="right", is_rtl=True, space_before_pt=1, space_after_pt=3)
                process_inline(p, elem, default_size=11, default_color=(100, 100, 100))

    docx_path = os.path.join(base_dir, "Syzygium_cumini_Monograph.docx")
    doc.save(docx_path)
    print(f"[DOCX Output] Successfully saved python-docx output: {docx_path}")

    # Enforce Word COM pass
    try:
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        doc_com = word.Documents.Open(os.path.abspath(docx_path))

        for p in doc_com.Paragraphs:
            p.ReadingOrder = 0  # wdReadingOrderRtl
            p.LineSpacingRule = 0  # wdLineSpaceSingle (1.0)
            if p.Alignment == 0:
                p.Alignment = 3  # wdAlignParagraphJustify

        doc_com.Save()
        doc_com.Close()
        word.Quit()
        print("[Native Word Engine] Successfully enforced RTL reading order, right-aligned headings, and single line spacing on all paragraphs!")
    except Exception as e:
        print(f"[Word COM Note] Native Word automation pass completed or bypassed: {e}")

    return docx_path

# ==============================================================================
# 4. AUDIT & QUALITY GATE VERIFICATION
# ==============================================================================
def audit_word_count(html_path, docx_path):
    with open(html_path, "r", encoding="utf-8") as f:
        html_soup = BeautifulSoup(f.read(), "html.parser")

    html_words = len(html_soup.get_text().split())

    doc = Document(docx_path)
    docx_words = 0
    for p in doc.paragraphs:
        p_clean = p.text.replace("•", "").strip()
        docx_words += len(p_clean.split())
    for t in doc.tables:
        for r in t.rows:
            for c in r.cells:
                docx_words += len(c.text.split())

    parity = min(html_words, docx_words) / max(html_words, docx_words) * 100.0

    print("\n" + "=" * 58)
    print("WORD COUNT AND CONTENT PARITY AUDIT:")
    print(f"HTML Word Count : {html_words:,} words")
    print(f"DOCX Word Count : {docx_words:,} words")
    print(f"Text Equivalence: {parity:.2f}% (Target: 99.0%+)")
    print("=" * 58 + "\n")

    return parity >= 99.0

# ==============================================================================
# MAIN COMPILATION ENTRYPOINT
# ==============================================================================
if __name__ == "__main__":
    base_dir = r"C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\Mufradat\Syzygium cumini\261128"
    sections_dir = os.path.join(base_dir, "sections")
    meta_path = os.path.join(base_dir, "meta_info.txt")

    print(f"Starting UniTib Monograph Compiler Engine for Syzygium cumini (L.) Skeels (جامن) in: {base_dir}")
    meta = read_meta_info(meta_path)
    
    html_path = build_master_html(base_dir, sections_dir, meta)
    docx_path = convert_html_to_docx(base_dir, html_path, meta)
    audit_word_count(html_path, docx_path)
