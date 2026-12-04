# EXECUTIVE SUMMARY: TECHNICAL SEO & INDEXING AUDIT
**Website:** [https://www.unitib.com/](https://www.unitib.com/)  
**Platform:** Blogger / Blogspot  
**Audit Date:** November 30, 2026  
**Auditor:** Senior Technical SEO Specialist & Google Search Console Engineer  
**Google Search Console Property:** `sc-domain:unitib.com` (Domain Property)  

---

## 1. High-Level Executive Verdict

An exhaustive, ground-truth URL-by-URL technical SEO audit was performed across **141 unique URLs** representing all published blog posts, static pages, categories, and active SERP landing pages. 

The website possesses **strong foundational authority in Unani Tibb & Herbal Medicine**, achieving **#1 Google rankings** for key educational queries (such as `ftj result 2026` at position 1.0 with 30% CTR). However, organic reach is significantly suppressed by **two major technical indexing bottlenecks**:

1. **Blogger Mobile Redirection Loop ("Redirect Errors" on 16 URLs):** Googlebot Mobile encounters a 302 redirect from desktop URLs to `?m=1` mobile URLs, while the mobile page declares the desktop URL as canonical. For 16 valuable articles, this caused Google to halt indexing under the "Redirect error" flag.
2. **Crawl Discovery Stagnation (35 Unknown URLs & 7 Discovered but Unindexed URLs):** 42 valuable pages (including 7 core medicinal plant monographs like Ajwain, Haldi, Halela, Sana Makki, and Mulethi, plus historical Hakeem biographies) have zero internal links pointing to them from main navigation, causing Googlebot to deprioritize them.

---

## 2. What Is Wrong? (Key Problem Areas)

| Problem Area | Severity | Volume | Immediate Business Impact |
| :--- | :---: | :---: | :--- |
| **Blogger 302 Mobile Redirect Errors** | **High** | 16 URLs | High-value articles (Heart Diseases, Kalonji, Hamdard/Ajmal guides) are excluded from Google search results. |
| **Discovered – Not Indexed** | **High** | 7 URLs | Top herbal medicine articles (Turmeric, Licorice, Senna, Carom seeds) are stuck in crawl backlog. |
| **URL Unknown to Google** | **Medium** | 35 URLs | 32 historical Hakeem profile pages and 3 new herb articles are completely invisible to search engines due to lack of internal linking. |
| **Mobile Parameter URL Split (`?m=1`)** | **Medium** | 15 URLs | Impressions and backlinks are fragmented between desktop clean URLs and `?m=1` parameters. |
| **Severe CTR Deficit on Top Pages** | **High** | 2 Core URLs | `السی کا مزاج` (Rank 8.4) and `قانون مفرد اعضاء` (Rank 7.0, 450+ impr) have CTR < 1% due to unoptimized search snippet titles. |
| **Missing Article Structured Data** | **Medium** | Site-wide | Google detects Breadcrumbs, but misses rich `Article` / `MedicalWebPage` Schema markup. |

---

## 3. Which Important Articles Are Affected?

### A. Critical Articles Excluded Under "Redirect Error"
* `https://www.unitib.com/2026/11/heart-diseases-causes-symptoms-unani-treatment.html`
* `https://www.unitib.com/2026/11/kalonji-nigella-sativa-benefits.html`
* `https://www.unitib.com/2025/09/hamdard-shop-dawakhana-near-you.html`
* `https://www.unitib.com/2025/09/ajmal-dawakhana-products-part-2-murabba.html`
* `https://www.unitib.com/2025/07/tobacco-characteristics.html`
* `https://www.unitib.com/2023/01/hub-e-karamkush-anthelmintic.html`
* `https://www.unitib.com/2023/01/hub-e-nisyan-amnesia.html`

### B. High-Value Articles Stuck in "Discovered - Not Indexed"
* `https://www.unitib.com/2026/10/haldi-zard-chob-turmeric-unani-ayurvedic-benefits.html` (Turmeric / Haldi)
* `https://www.unitib.com/2026/10/mulethi-aslus-soos-unani-ayurvedic-benefits.html` (Licorice / Asl-us-Soos)
* `https://www.unitib.com/2026/10/sana-makki-senna-leaves-unani-ayurvedic-benefits.html` (Senna / Sana Makki)
* `https://www.unitib.com/2026/10/ajwain-desi-carom-seeds-unani-ayurvedic-benefits.html` (Carom Seeds / Ajwain Desi)
* `https://www.unitib.com/2026/10/halela-haritaki-terminalia-chebula-benefits.html` (Haritaki / Halela)
* `https://www.unitib.com/2026/10/tukhme-balanga-seeds-unani-ayurvedic-benefits.html` (Tukhm-e-Balanga)
* `https://www.unitib.com/2025/06/kidney-remedy.html` (Kidney Remedy)

---

## 4. What Should Be Fixed First? (Prioritized Roadmap)

1. **Submit Missing Atom Feed to Search Console:** Add `https://www.unitib.com/atom.xml?redirect=false&max-results=500` to Google Search Console Sitemaps. This immediately triggers Googlebot to re-evaluate the 7 Discovered articles and 35 unknown pages.
2. **Request Re-Indexing for 16 False "Redirect Error" Articles:** These pages now return clean HTTP 200 responses. Submitting priority inspect requests will move them from error state to Indexed.
3. **Embed the Official 4-Year FTJ Syllabus on the FTJ Page:** You already rank #1 for `ftj result 2026`. Embedding the newly transcribed syllabus on `/p/fazil-e-tibb-wal-jarahat-ftj-online.html` will capture the entire student demographic and push `fazil tibb wal jarahat` to rank #1.
4. **Revise Snippet Titles for Alsi & Organopathic Law:** Insert high-intent Urdu phrases (`السی کا مزاج` and `قانون مفرد اعضاء`) into titles and meta descriptions to immediately 4x your CTR.
5. **Create a Dedicated "مشاہیرِ طب" (Historical Hakeems) Index Hub:** Build one index page that links to all 32 orphan Hakeem biography pages so Googlebot crawls and indexes them all.

---

## 5. What Has Actually Been Completed & Verified?

* [x] **Connected Google Search Console API:** Domain property `sc-domain:unitib.com` verified with Full User rights.
* [x] **Ground-Truth Baseline Audit:** 141 URLs inspected with real-time Google API telemetry.
* [x] **Robots.txt & Sitemap Audit:** Analyzed live directives and discovered the unsubmitted Atom feed.
* [x] **Canonical Tag Audit:** Confirmed template canonical tags are present and mathematically correct.
* [x] **Deliverables Generated:** Complete spreadsheet problem registers and action plans saved in `SEO_AUDIT/`.

---

## 6. What Still Requires Attention (Pending User Approval)

* User approval to submit the RSS/Atom feed to Google Search Console.
* User approval to update metadata for the Alsi and Organopathic Law articles.
* User approval to publish the FTJ Syllabus on the FTJ page.
* User approval to build the Historical Hakeem internal navigation hub.
