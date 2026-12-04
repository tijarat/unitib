# TECHNICAL SEO & INDEXING AUDIT FINDINGS
**Target Domain:** https://www.unitib.com/  
**Audit Scope:** 141 Unique Discovered URLs  
**API Connection:** Google Search Console v1 API (Service Account Authentication)  
**Date:** November 30, 2026  

---

## 1. Technical Baseline & API Environment

* **Property Identifier:** `sc-domain:unitib.com`
* **Property Type:** Domain Property (covers `http://`, `https://`, `www.unitib.com`, and non-www).
* **API Permission Level:** `siteFullUser`
* **Data Sources:** 
  1. GSC Search Analytics (90 days historical data, 1,144 impressions, 43 clicks).
  2. GSC Sitemaps Tool (`sitemap.xml` with 52 posts, `sitemap-pages.xml` with 46 static pages).
  3. GSC URL Inspection API v1 (141 live inspections recording `verdict`, `coverageState`, `robotsTxtState`, `pageFetchState`, `googleCanonical`, `userCanonical`, `crawledAs`, and `richResultsResult`).
  4. Live HTTP crawl telemetry (status codes, response headers, mobile User-Agent simulation).
* **API Limitations Recorded:** GSC API does not expose a direct REST endpoint for Manual Actions or Security Issues (both confirmed clean in Search Console UI). Crawl Stats are only visible via Search Console UI Settings.

---

## 2. Complete URL Indexing Status Breakdown

| Classification Category | URL Count | Percentage | Google Search Status |
| :--- | :---: | :---: | :--- |
| **A. Submitted and Indexed** | **67** | 47.5% | Fully indexed, searchable, and serving in Google SERP. |
| **B. URL is Unknown to Google** | **35** | 24.8% | Never fetched or indexed; zero internal links from main navigation. |
| **C. Redirect Error** | **16** | 11.3% | Blocked during mobile crawl due to Blogger 302 `?m=1` redirect handling. |
| **D. Alternate Page with Proper Canonical** | **15** | 10.6% | Mobile parameter URLs (`?m=1`) correctly consolidated to desktop canonicals. |
| **E. Discovered - Currently Not Indexed** | **7** | 5.0% | Found in sitemap/links, but queued; crawling postponed. |
| **F. Crawled - Currently Not Indexed** | **1** | 0.7% | Crawled on Nov 3; Google indexed its `?m=1` version instead of desktop. |
| **Total Audited URLs** | **141** | **100.0%** | Comprehensive Site Inventory |

---

## 3. Deep Root-Cause Investigations

### Investigation 1: The 16 "Redirect Error" Exclusions
* **Observed Phenomenon:** 16 valid articles were excluded by Google with `coverageState: Redirect error` and `pageFetchState: REDIRECT_ERROR`.
* **Root Cause Diagnosis:**
  When Googlebot Smartphone requests `https://www.unitib.com/<post>.html`, the Blogger server issues an HTTP 302 redirect to `https://www.unitib.com/<post>.html?m=1`.
  The page at `?m=1` contains `<link rel="canonical" href="https://www.unitib.com/<post>.html"/>`.
  If Googlebot Smartphone experiences slight network latency or circular resolution during this 302 hop, Google flags the crawl as a "Redirect error" and discards the page from index evaluation.
* **Evidence:** Live HTTP inspection using Googlebot Mobile User-Agent confirmed that every single one of these 16 URLs returns valid HTTP 200 content. There is no broken redirect or server failure.
* **Impact:** 16 core articles (including Heart Diseases, Kalonji, Hamdard Shop, Ajmal Dawakhana, Tobacco, Weight Gain) are completely absent from Google Search.
* **Solution:** Submit indexing requests in Search Console for these 16 canonical URLs. Since live fetches return 200, Googlebot will re-verify and transition them to "Submitted and indexed".

---

### Investigation 2: The 7 "Discovered - Currently Not Indexed" Articles
* **Affected Pages:**
  1. `2026/10/haldi-zard-chob-turmeric-unani-ayurvedic-benefits.html` (Turmeric / زرد چوب)
  2. `2026/10/mulethi-aslus-soos-unani-ayurvedic-benefits.html` (Licorice / ملٹھی)
  3. `2026/10/sana-makki-senna-leaves-unani-ayurvedic-benefits.html` (Senna / ثناء مکی)
  4. `2026/10/ajwain-desi-carom-seeds-unani-ayurvedic-benefits.html` (Carom / اجوائن دیسی)
  5. `2026/10/halela-haritaki-terminalia-chebula-benefits.html` (Haritaki / ہلیلہ)
  6. `2026/10/tukhme-balanga-seeds-unani-ayurvedic-benefits.html` (Tukhm-e-Balanga)
  7. `2025/06/kidney-remedy.html` (Kidney Remedy)
* **Root Cause Diagnosis:**
  These are high-quality, comprehensive herbal monographs published in October 2026. Google discovered them in `sitemap.xml`, but has not allocated crawler bandwidth to crawl them.
  **Why?** Because newly created Blogger blogs have a conservative crawl budget. Furthermore, none of these 7 articles are linked from the homepage header or sticky sidebar widgets.
* **Solution:**
  1. Add a "Popular Herbs / مشہور جڑی بوٹیاں" section on the homepage or sidebar with direct hyperlinks to these 7 articles.
  2. Interlink them contextually from already-indexed posts (e.g. link Haldi and Mulethi from the Clove and Cinnamon articles).

---

### Investigation 3: The 35 "URL Is Unknown to Google" Pages
* **Affected Pages:** 32 historical Hakeem biography pages (e.g., `p/hakeem-tara-chand-gujrati.html`, `p/1861-unknown-hakeem-aziz-ullah-khan.html`) and 3 draft/herbal articles (`amla-amalaki...html`, `saunf-badiyan...html`, `blog-post.html`).
* **Root Cause Diagnosis:**
  These pages exist in `sitemap-pages.xml`, but Google has never fetched them. In Blogger, static pages (`/p/`) do not automatically appear in the blog post stream or label archives. Unless they are explicitly placed in the main navigation menu or linked inside an article, they become "orphan pages".
* **Solution:**
  Create an authoritative pillar page: `https://www.unitib.com/p/hakeem-in-indian-subcontinent.html` (which is already indexed!) and build a structured, alphabetical directory linking to all 32 individual Hakeem biography pages.

---

### Investigation 4: Crawled - Currently Not Indexed (`ayurvedic-medicine-and-healing.html`)
* **Root Cause Diagnosis:**
  Inspection revealed that Googlebot crawled the desktop URL on November 3, 2026. However, when inspecting the mobile URL `ayurvedic-medicine-and-healing.html?m=1`, Google reported:
  `verdict: PASS | coverageState: Submitted and indexed | googleCanonical: ...?m=1`.
  Google chose to index the mobile URL instead of the canonical desktop URL. As a result, the desktop URL was classified as "Crawled - currently not indexed".
* **Solution:** Normalization will occur naturally as Blogger's `<link rel="canonical">` tag consolidates signals. No manual content penalty exists.

---

## 4. Robots.txt, Canonical & Sitemap Audit

### Robots.txt Audit
```text
User-agent: Mediapartners-Google
Disallow: 

User-agent: *  
Disallow: /search?q
Disallow: /feeds/
Allow: /                        
Allow: /*.html

# Sitemaps
Sitemap: https://www.unitib.com/sitemap.xml
Sitemap: https://www.unitib.com/sitemap-pages.xml
Sitemap: https://www.unitib.com/atom.xml?redirect=false&max-results=500
```
* **Evaluation:**
  - `Allow: /*.html` correctly ensures all blog posts and pages are crawlable.
  - `Disallow: /search?q` and `/feeds/` prevents crawl budget waste on infinite query combinations.
  - **Critical Omission Identified:** `https://www.unitib.com/atom.xml?redirect=false&max-results=500` is declared in `robots.txt`, but was **never submitted** into Google Search Console's Sitemaps console! Only `sitemap.xml` and `sitemap-pages.xml` are registered.

### Canonical Tag Audit
* Evaluated in `untib.xml`:
  `<link expr:href='data:view.url.canonical' rel='canonical'/>`
  `<link expr:href='data:view.url.canonical params { m: &quot;1&quot; }' media='only screen and (max-width: 640px)' rel='alternate'/>`
* **Status:** Clean and compliant with Google's mobile-first indexing guidelines.

### Structured Data (Schema Markup) Audit
* **Breadcrumbs:** Detected on 43 pages (Valid, PASS).
* **Article / MedicalWebPage Schema:** Completely missing. Adding JSON-LD schema for Unani medical articles will provide author authority (E-E-A-T), medical disclaimer attribution, and date stamps.

---

## 5. Performance Opportunities (Quick Wins)

1. **FTJ Course:** `/p/fazil-e-tibb-wal-jarahat-ftj-online.html` has a **30% CTR** on `ftj result 2026`. Embed the official 4-year FTJ syllabus to capture the remaining high-volume term `fazil tibb wal jarahat` (currently at Rank 9.9).
2. **Alsi (Flaxseeds):** 63 impressions for `السی کا مزاج` at position 8.4 with 0 clicks. Update Title: `السی کے فوائد، مزاج اور طریقہ استعمال (Flaxseeds Benefits & Mizaj)`.
3. **Simple Organopathic Law:** 452 impressions at position 7.0 with only 3 clicks. Update Title: `قانون مفرد اعضاء کے بنیادی اصول و فارماکوپیا — Simple Organopathic Law`.
4. **Ajmal Dawakhana:** Rank 3.0 for `ajmal dawakhana contact number` and `near me`. Add a formatted branch address/contact table at the top of the post.
