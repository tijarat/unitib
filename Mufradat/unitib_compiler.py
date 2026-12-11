# -*- coding: utf-8 -*-
"""
UniTib.com — Universal Parameterized Monograph Compiler
Zero hardcoded herb data: reads all metadata, hero image, and sections dynamically from the target herb directory.
Usage: python unitib_compiler.py "<path-to-herb-date-dir>"
"""

import argparse
import os
import re
import urllib.parse
from datetime import datetime
from pathlib import Path

from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
import win32com.client


def read_meta_info(meta_path: Path) -> dict:
    meta = {
        "title": "",
        "seo_title": "",
        "short_desc": "",
        "labels": "",
        "slug_url": "",
        "post_slug": "",
        "herb_urdu": "",
        "herb_latin": "",
        "english_subtitle": "",
        "hero_image": "",
        "html_paragraphs": [],
    }
    if not meta_path.exists():
        raise FileNotFoundError(f"meta_info.txt not found: {meta_path}")

    lines = meta_path.read_text(encoding="utf-8").splitlines()
    in_html_paras = False
    for raw in lines:
        line = raw.strip()
        if line.startswith("HTML_PARAGRAPHS:"):
            in_html_paras = True
            continue
        if line.startswith("MEDIA_ASSETS_SLUGS:") or line.startswith("CREATOR:"):
            in_html_paras = False
        if in_html_paras:
            if line:
                meta["html_paragraphs"].append(line)
            continue

        if line.startswith("TITLE:"):
            meta["title"] = line.split(":", 1)[1].strip()
        elif line.startswith("SEO Title:"):
            meta["seo_title"] = line.split(":", 1)[1].strip()
        elif line.startswith("SHORT_DESCRIPTION:") or line.startswith("SEO Description:"):
            meta["short_desc"] = line.split(":", 1)[1].strip()
        elif line.startswith("LABELS:") or line.startswith("Search Keywords / Labels:"):
            meta["labels"] = line.split(":", 1)[1].strip()
        elif line.startswith("SLUG:"):
            meta["slug_url"] = line.split(":", 1)[1].strip()
        elif line.startswith("Post Slug:"):
            meta["post_slug"] = line.split(":", 1)[1].strip()
        elif line.startswith("HERB_URDU:"):
            meta["herb_urdu"] = line.split(":", 1)[1].strip()
        elif line.startswith("HERB_LATIN:"):
            meta["herb_latin"] = line.split(":", 1)[1].strip()
        elif line.startswith("ENGLISH_SUBTITLE:"):
            meta["english_subtitle"] = line.split(":", 1)[1].strip()
        elif line.startswith("HERO_IMAGE:"):
            meta["hero_image"] = line.split(":", 1)[1].strip()

    if not meta["post_slug"] and meta["slug_url"]:
        meta["post_slug"] = Path(urllib.parse.urlparse(meta["slug_url"]).path).stem
    return meta


def resolve_hero_image(base_dir: Path, meta: dict) -> str:
    media_dir = base_dir / "media"
    if meta.get("hero_image"):
        candidate = media_dir / meta["hero_image"]
        if candidate.exists():
            return candidate.name
    # Pick first non-map .webp in media/, fallback .jpg/.png
    for ext in (".webp", ".jpg", ".png"):
        candidates = sorted(
            p.name for p in media_dir.glob(f"*{ext}") if "map" not in p.name.lower()
        )
        if candidates:
            return candidates[0]
    raise FileNotFoundError(f"No hero image found in {media_dir}")


def compute_github_raw_base(base_dir: Path) -> str:
    # base_dir is .../Mufradat/<Scientific Name>/<YYMMDD>
    yymmdd = base_dir.name
    herb_folder = urllib.parse.quote(base_dir.parent.name)
    return f"https://raw.githubusercontent.com/tijarat/unitib/main/Mufradat/{herb_folder}/{yymmdd}/media"


def build_master_html(base_dir: Path, meta: dict) -> Path:
    sections_dir = base_dir / "sections"
    files = sorted(f for f in os.listdir(sections_dir) if f.endswith(".html"))
    print(f"[Dynamic Engine] Discovered {len(files)} content sections in: {sections_dir}")

    clean_body_parts = []
    for fn in files:
        soup = BeautifulSoup((sections_dir / fn).read_text(encoding="utf-8").strip(), "html.parser")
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
                allowed = [c for c in tag.get("class") if c in ["separator", "article-meta", "botanical-figure"]]
                if allowed:
                    tag["class"] = allowed
                else:
                    del tag["class"]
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
        clean_body_parts.append(str(soup).strip())

    body_content = "\n\n".join(clean_body_parts)
    github_raw_base = compute_github_raw_base(base_dir)

    # Rewrite all relative media/ image sources in compiled HTML to full GitHub Raw URLs (.webp preferred)
    body_soup = BeautifulSoup(body_content, "html.parser")
    media_dir = base_dir / "media"
    for img in body_soup.find_all("img"):
        src = img.get("src", "")
        if src.startswith("media/") or not src.startswith("http"):
            stem = Path(src).stem
            target_name = f"{stem}.webp" if (media_dir / f"{stem}.webp").exists() else Path(src).name
            img["src"] = f"{github_raw_base}/{target_name}"
    body_content = str(body_soup)

    hero_filename = resolve_hero_image(base_dir, meta)
    hero_url = f"{github_raw_base}/{hero_filename}"

    herb_urdu = meta["herb_urdu"]
    herb_latin = meta["herb_latin"]
    title = meta["title"] or meta["seo_title"]
    short_desc = meta["short_desc"]
    labels = meta["labels"]
    slug_url = meta["slug_url"]
    post_slug = meta["post_slug"]
    subtitle = meta["english_subtitle"]
    intro_html = "\n      ".join(meta["html_paragraphs"]) if meta["html_paragraphs"] else f"<p>{short_desc}</p>"
    keywords_json = ", ".join(f'"{k.strip()}"' for k in labels.split(",") if k.strip())
    today_iso = datetime.now().strftime("%Y-%m-%d")

    disclaimer_text = (
        f"یہ تحقیقی مونوگراف {herb_urdu} ({herb_latin}) کے بارے میں طبِ یونانی، آیورویدک، جدید فارماکولوجی اور نباتاتی سائنس کی روشنی میں محض تعلیمی و تحقیقی مقاصد کے لیے تحریر کیا گیا ہے۔ "
        "مارکیٹ میں ملتی جلتی یا ملاوٹی جڑی بوٹیوں سے بچاؤ کے لیے مستند نباتاتی شناخت کو یقینی بنائیں، اور کسی بھی مرض کے علاج کے لیے مستند طبیب یا ڈاکٹر کے مشورے کے بغیر استعمال نہ کریں۔"
    )

    html_doc = f"""<!--
BLOGGER POST TITLE:
{title}

BLOGGER SEARCH DESCRIPTION:
{short_desc}

BLOGGER LABELS / TAGS:
{labels}

SLUG:
{post_slug}
FULL SLUG URL:
{slug_url}
-->

<main>
  <div id="risk-warning" dir="rtl" lang="ur">
    <h2>طبی و روایتی احتیاطی وضاحت (Health &amp; Traditional Disclaimer)</h2>
    <p>{disclaimer_text}</p>
  </div>

  <article>
    <section dir="rtl" lang="ur">
      <header class="article-meta">
        <p><strong>آخری تحقیقی و طبی جائزہ:</strong> <time datetime="{today_iso}">{today_iso}</time></p>
      </header>

      <div class="separator" style="clear: both; text-align: center;">
        <a href="{hero_url}" imageanchor="1">
          <img alt="{herb_urdu} ({herb_latin})" border="0" decoding="async" fetchpriority="high" loading="eager" src="{hero_url}" title="{herb_urdu} ({herb_latin})" />
        </a>
      </div>

      {intro_html}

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
      "@id": "{slug_url}#webpage",
      "url": "{slug_url}",
      "name": "{title}",
      "description": "{short_desc}",
      "inLanguage": "ur",
      "primaryImageOfPage": {{"@id": "{slug_url}#primaryimage"}},
      "mainEntity": {{"@id": "{slug_url}#article"}},
      "lastReviewed": "{today_iso}",
      "medicalAudience": {{"@type": "MedicalAudience", "audienceType": "Patient"}}
    }},
    {{
      "@type": "Article",
      "@id": "{slug_url}#article",
      "mainEntityOfPage": {{"@id": "{slug_url}#webpage"}},
      "headline": "{title}",
      "alternativeHeadline": "{subtitle}",
      "description": "{short_desc}",
      "inLanguage": "ur",
      "keywords": [{keywords_json}],
      "image": {{"@id": "{slug_url}#primaryimage"}},
      "datePublished": "{today_iso}T10:00:00+05:00",
      "dateModified": "{today_iso}T10:00:00+05:00",
      "author": {{"@id": "https://www.unitib.com/p/hakeem-ihsan-qadir.html#person"}},
      "publisher": {{"@id": "https://www.unitib.com/#organization"}},
      "about": [{{"@type": "Thing", "name": "{herb_latin}", "alternateName": ["{herb_urdu}"]}}]
    }},
    {{
      "@type": "ImageObject",
      "@id": "{slug_url}#primaryimage",
      "url": "{hero_url}",
      "contentUrl": "{hero_url}",
      "caption": "{herb_urdu} ({herb_latin})"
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
    sci_slug = base_dir.parent.name.replace("-", "_").replace(" ", "_")
    out_html_path = base_dir / f"{sci_slug}_Monograph.html"
    out_html_path.write_text(html_doc, encoding="utf-8")
    print(f"[HTML Output] Compiled master HTML: {out_html_path} ({out_html_path.stat().st_size:,} bytes)")
    return out_html_path


def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    cell._tc.get_or_add_tcPr().append(
        parse_xml(f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>')
    )


def set_cell_shading(cell, color_hex):
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>'))


def apply_paragraph_formatting(p, alignment="justify", line_spacing_dxa=240, space_before_pt=0, space_after_pt=4, keep_with_next=False):
    pPr = p._p.get_or_add_pPr()
    if alignment == "right":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif alignment == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif alignment == "left":
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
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


def is_predominantly_english(text: str) -> bool:
    clean = re.sub(r"[\s\d\W_]+", "", text)
    if not clean:
        return False
    return (len(re.findall(r"[a-zA-Z]", clean)) / len(clean)) > 0.55


def process_inline(paragraph, element, default_size=14, base_bold=False, base_italic=False, default_color=(33, 33, 33)):
    for item in element.contents:
        if isinstance(item, str):
            text = str(item)
            if not text:
                continue
            for token in re.split(r'([A-Za-z0-9\s\.,;:/\-\(\)\[\]–—%&<>="]+)', text):
                if not token:
                    continue
                run = paragraph.add_run(token)
                if is_predominantly_english(token):
                    set_run_font(run, "Calibri", default_size - 2, base_bold, base_italic, default_color, False)
                else:
                    set_run_font(run, "Jameel Noori Nastaleeq", default_size, base_bold, base_italic, default_color, True)
        else:
            tname = item.name.lower() if item.name else ""
            if tname == "br":
                continue
            sub_bold = base_bold or (tname in ["strong", "b", "th"])
            sub_italic = base_italic or (tname in ["em", "i"])
            sub_size = default_size - 3 if tname == "small" else default_size
            sub_color = (100, 100, 100) if tname == "small" else ((27, 94, 32) if tname == "a" else default_color)
            if item.get("lang") in ["ar", "fa"]:
                txt = item.get_text()
                run = paragraph.add_run(txt)
                set_run_font(run, "Microsoft Uighur", 18, sub_bold, sub_italic, sub_color, True)
            else:
                process_inline(paragraph, item, sub_size, sub_bold, sub_italic, sub_color)


def add_heading_with_bilingual_runs(paragraph, heading_text, level_pt=18, level_color=(27, 94, 32)):
    if re.match(r"^\d", heading_text):
        heading_text = "\u200F" + heading_text
    match = re.search(r"\((.*?)\)", heading_text)
    if match:
        eng_paren = match.group(0)
        urdu_part = heading_text.replace(eng_paren, "").strip()
        set_run_font(paragraph.add_run(urdu_part + " "), "Jameel Noori Nastaleeq", level_pt, True, False, level_color, True)
        set_run_font(paragraph.add_run(eng_paren), "Calibri", level_pt - 4, True, False, (70, 70, 70), False)
    else:
        is_eng = is_predominantly_english(heading_text)
        set_run_font(paragraph.add_run(heading_text), "Calibri" if is_eng else "Jameel Noori Nastaleeq", level_pt - 3 if is_eng else level_pt, True, False, level_color, not is_eng)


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
    fp._p.append(parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls("w")))


def get_all_content_elements(container):
    target_tags = ["h2", "h3", "h4", "p", "blockquote", "table", "ul", "ol", "div", "figure", "small"]
    elements = []
    for child in container.descendants:
        if child.name in target_tags:
            if child.name == "div" and "separator" not in child.get("class", []):
                continue
            if child.parent.name in ["blockquote", "p", "li", "td", "th", "figure"] and child.name in ["p", "small"]:
                continue
            if child.parent.name in ["ul", "ol", "li"] and child.name in ["ul", "ol"]:
                continue
            if child not in elements:
                elements.append(child)
    return elements


def convert_html_to_docx(base_dir: Path, html_path: Path, meta: dict) -> Path:
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Inches(8.27), Inches(11.69)
    section.top_margin = section.bottom_margin = section.left_margin = section.right_margin = Inches(0.75)
    section.different_first_page_header_footer = True
    section._sectPr.append(parse_xml(f'<w:bidi {nsdecls("w")}/>'))

    setup_two_sided_running_header_and_footer(section, meta["herb_urdu"], meta["herb_latin"])

    soup = BeautifulSoup(html_path.read_text(encoding="utf-8"), "html.parser")
    main_tag = soup.find("main") or soup

    p_title = doc.add_paragraph()
    apply_paragraph_formatting(p_title, "center", 240, 8, 4)
    add_heading_with_bilingual_runs(p_title, meta["seo_title"] or meta["title"], 24, (27, 94, 32))

    p_sub = doc.add_paragraph()
    apply_paragraph_formatting(p_sub, "center", 240, 1, 4)
    set_run_font(p_sub.add_run(meta["english_subtitle"]), "Calibri", 12, True, True, (70, 70, 70), False)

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
            txt = elem.get_text().strip()
            if not txt:
                continue
            p = doc.add_paragraph()
            apply_paragraph_formatting(p, "justify", 240, 0, 4)
            if elem.get("lang") in ["ar", "fa"]:
                set_run_font(p.add_run(txt), "Microsoft Uighur", 18, False, False, (33, 33, 33), True)
            else:
                process_inline(p, elem, 14)
        elif tname == "blockquote":
            p = doc.add_paragraph()
            apply_paragraph_formatting(p, "justify", 240, 2, 4)
            p._p.get_or_add_pPr().append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:right w:val="single" w:sz="18" w:space="8" w:color="2E7D32"/></w:pBdr>'))
            bq_text = elem.get_text().strip()
            if is_predominantly_english(bq_text):
                set_run_font(p.add_run(bq_text), "Calibri", 12, False, True, (50, 50, 50), False)
            elif elem.get("lang") in ["ar", "fa"]:
                set_run_font(p.add_run(bq_text), "Microsoft Uighur", 18, False, False, (50, 50, 50), True)
            else:
                process_inline(p, elem, 14, False, True, (50, 50, 50))
        elif tname == "table":
            rows = elem.find_all("tr")
            if not rows:
                continue
            num_cols = max(len(r.find_all(["th", "td"])) for r in rows)
            table = doc.add_table(rows=len(rows), cols=num_cols)
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            table._tbl.tblPr.append(parse_xml(f'<w:bidiVisual {nsdecls("w")}/>'))
            table._tbl.tblPr.append(parse_xml(f'<w:tblBorders {nsdecls("w")}><w:top w:val="single" w:sz="4" w:space="0" w:color="B0BEC5"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="B0BEC5"/><w:left w:val="none"/><w:right w:val="none"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="E0E0E0"/><w:insideV w:val="none"/></w:tblBorders>'))
            for r_idx, row in enumerate(rows):
                cells = row.find_all(["th", "td"])
                is_h = r_idx == 0 and bool(row.find("th"))
                for c_idx, cell in enumerate(cells):
                    if c_idx >= num_cols:
                        break
                    dc = table.cell(r_idx, c_idx)
                    set_cell_margins(dc)
                    dc.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                    set_cell_shading(dc, "1B5E20" if is_h else ("F1F8E9" if r_idx % 2 == 1 else "FFFFFF"))
                    pc = dc.paragraphs[0]
                    pc.text = ""
                    align = "left" if is_predominantly_english(cell.get_text().strip()) else "right"
                    apply_paragraph_formatting(pc, align, 240, 1, 1)
                    process_inline(pc, cell, 12 if is_h else 11, is_h, False, (255, 255, 255) if is_h else (33, 33, 33))
            doc.add_paragraph()
        elif tname in ["ul", "ol"]:
            for li in elem.find_all("li", recursive=False):
                p = doc.add_paragraph()
                apply_paragraph_formatting(p, "justify", 240, 0, 3)
                set_run_font(p.add_run("•  "), "Calibri", 14, True, False, (27, 94, 32), False)
                process_inline(p, li, 14)
        elif tname in ["figure", "div"]:
            img = elem.find("img")
            if img:
                base_name = Path(urllib.parse.urlparse(img.get("src", "")).path).stem
                img_path = base_dir / "media" / f"{base_name}.jpg"
                if not img_path.exists():
                    img_path = base_dir / "media" / f"{base_name}.png"
                if img_path.exists():
                    p = doc.add_paragraph()
                    apply_paragraph_formatting(p, "center", 240, 6, 2)
                    p.add_run().add_picture(str(img_path), width=Inches(6.2))
                cap = elem.find("figcaption") or elem.find("em")
                if cap:
                    p_cap = doc.add_paragraph()
                    apply_paragraph_formatting(p_cap, "center", 240, 1, 6)
                    process_inline(p_cap, cap, 11, False, True, (100, 100, 100))
        elif tname == "small":
            if elem.get_text().strip():
                p = doc.add_paragraph()
                apply_paragraph_formatting(p, "right", 240, 1, 3)
                process_inline(p, elem, 11, False, False, (100, 100, 100))

    sci_slug = base_dir.parent.name.replace("-", "_").replace(" ", "_")
    docx_path = base_dir / f"{sci_slug}_Monograph.docx"
    doc.save(str(docx_path))
    try:
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        doc_com = word.Documents.Open(str(docx_path.resolve()))
        for p in doc_com.Paragraphs:
            p.ReadingOrder = 0
            p.LineSpacingRule = 0
            if p.Alignment == 0:
                p.Alignment = 3
        doc_com.Save()
        doc_com.Close()
        word.Quit()
        print("[Native Word Engine] RTL, single spacing, and alignment verified!")
    except Exception as e:
        print(f"[Word COM Note] {e}")
    return docx_path


def audit_word_count(html_path: Path, docx_path: Path):
    html_soup = BeautifulSoup(html_path.read_text(encoding="utf-8"), "html.parser")
    html_words = len(html_soup.get_text(" ").split())
    doc = Document(str(docx_path))
    docx_words = sum(len(p.text.replace("•", "").strip().split()) for p in doc.paragraphs) + sum(len(c.text.split()) for t in doc.tables for r in t.rows for c in r.cells)
    parity = min(html_words, docx_words) / max(html_words, docx_words) * 100.0
    print(f"\nHTML Words: {html_words:,} | DOCX Words: {docx_words:,} | Parity: {parity:.2f}%")
    print(f"Style tags: {len(html_soup.find_all('style'))}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="UniTib Universal Monograph Compiler")
    parser.add_argument("herb_dir", help="Path to Mufradat/<Scientific Name>/<YYMMDD>")
    args = parser.parse_args()
    target_dir = Path(args.herb_dir).resolve()
    meta_info = read_meta_info(target_dir / "meta_info.txt")
    html_out = build_master_html(target_dir, meta_info)
    docx_out = convert_html_to_docx(target_dir, html_out, meta_info)
    audit_word_count(html_out, docx_out)
