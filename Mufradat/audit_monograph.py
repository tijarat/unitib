# -*- coding: utf-8 -*-
"""
UniTib.com — Automated Pre-Delivery Monograph Audit Gate
Fails with exit code 1 if ANY mandatory Prompt.txt / article_structure_20_sections.txt gate is violated.
Usage: python audit_monograph.py "<path-to-herb-date-dir>"
"""

import argparse
import re
import sys
import urllib.parse
from pathlib import Path
from bs4 import BeautifulSoup
from PIL import Image


def run_audit(base_dir: Path) -> bool:
    errors = []
    if " " in base_dir.parent.name or base_dir.parent.name != base_dir.parent.name.lower():
        errors.append(f"Directory name '{base_dir.parent.name}' must be lowercase hyphenated (e.g. 'amaranthus-viridis'), no spaces!")
    sci_slug = base_dir.parent.name.replace("-", "_").replace(" ", "_").lower()
    sci_prefix = sci_slug.split("_")[0]

    # 1. meta_info.txt checks
    meta_path = base_dir / "meta_info.txt"
    if not meta_path.exists():
        errors.append("Missing meta_info.txt")
        meta_text = ""
    else:
        meta_text = meta_path.read_text(encoding="utf-8")

    slug_match = re.search(r"^SLUG:\s*(.+)$", meta_text, re.MULTILINE)
    if not slug_match:
        errors.append("meta_info.txt missing SLUG:")
    else:
        slug_val = slug_match.group(1).strip()
        if not re.match(r"^https://www\.unitib\.com/\d{4}/\d{2}/[a-z0-9-]+-benefits\.html$", slug_val):
            errors.append(f"SLUG format violation: '{slug_val}' (must match https://www.unitib.com/YYYY/MM/...-benefits.html)")

    short_desc_match = re.search(r"^SHORT_DESCRIPTION:\s*(.+)$", meta_text, re.MULTILINE)
    if short_desc_match and len(short_desc_match.group(1).strip()) > 160:
        errors.append(f"SHORT_DESCRIPTION too long ({len(short_desc_match.group(1).strip())} chars)")

    # 2. Sections count and blueprint checks
    sec_dir = base_dir / "sections"
    sec_files = sorted(sec_dir.glob("*.html")) if sec_dir.exists() else []
    if len(sec_files) != 20:
        errors.append(f"Expected 20 section HTML files, found {len(sec_files)}")

    # Section 9 checks
    sec9 = sec_dir / "09_sec9_classical_literature.html"
    if sec9.exists():
        s9 = BeautifulSoup(sec9.read_text(encoding="utf-8"), "html.parser")
        if len(s9.find_all("h4")) != 55:
            errors.append(f"Section 9 must have 55 H4 books, found {len(s9.find_all('h4'))}")
        if len(s9.find_all("table")) > 0:
            errors.append("Section 9 must NOT contain summary tables")
        if len(s9.find_all("small")) != 55:
            errors.append(f"Section 9 must have 55 <small> references, found {len(s9.find_all('small'))}")

    # Section 18 FAQs count check (10-15)
    sec18 = sec_dir / "18_sec18_faqs.html"
    if sec18.exists():
        s18 = BeautifulSoup(sec18.read_text(encoding="utf-8"), "html.parser")
        faq_count = len(s18.find_all("h3"))
        if not (10 <= faq_count <= 15):
            errors.append(f"Section 18 must have 10-15 FAQ H3 questions, found {faq_count}")

    # 3. Master HTML & DOCX checks
    html_files = list(base_dir.glob("*_Monograph.html"))
    docx_files = list(base_dir.glob("*_Monograph.docx"))
    if not html_files:
        errors.append("Missing compiled *_Monograph.html")
    if not docx_files:
        errors.append("Missing compiled *_Monograph.docx")

    if html_files:
        html_text = html_files[0].read_text(encoding="utf-8")
        soup = BeautifulSoup(html_text, "html.parser")
        if len(soup.find_all("style")) > 0:
            errors.append(f"Master HTML contains {len(soup.find_all('style'))} <style> tags (must be 0)")

        # Check all local / github-raw images exist physically in media/
        media_dir = base_dir / "media"
        for img in soup.find_all("img"):
            src = img.get("src", "")
            if "blogger.googleusercontent.com" in src:
                continue
            if not src.startswith("https://raw.githubusercontent.com/"):
                errors.append(f"HTML <img> src is NOT a full GitHub Raw URL: '{src}'")
            fname = Path(urllib.parse.urlparse(src).path).name
            if not (media_dir / fname).exists():
                errors.append(f"Referenced image missing in media/: {fname} (from src='{src}')")
            elif sci_prefix not in fname.lower() and "pakistani" not in fname.lower():
                errors.append(f"Suspicious foreign-herb image filename in HTML: {fname}")

    # 4. Physical media & non-empty map check
    media_dir = base_dir / "media"
    if media_dir.exists():
        maps = list(media_dir.glob("*global_map*.png"))
        if not maps:
            errors.append("Missing global_map.png in media/")
        else:
            im = Image.open(maps[0]).convert("RGB")
            colors = im.getcolors(maxcolors=500000)
            if colors is not None and len(colors) < 50:
                errors.append(f"Map image {maps[0].name} appears visually empty/flat ({len(colors)} unique colors)")

    if errors:
        print("AUDIT FAILED:")
        for e in errors:
            print("  [FAIL]", e)
        return False
    print("AUDIT PASSED: 100% compliant across all gates!")
    return True


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="UniTib Automated Monograph Auditor")
    parser.add_argument("herb_dir", help="Path to Mufradat/<Scientific Name>/<YYMMDD>")
    args = parser.parse_args()
    ok = run_audit(Path(args.herb_dir).resolve())
    sys.exit(0 if ok else 1)
