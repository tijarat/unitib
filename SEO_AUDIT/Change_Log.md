# TECHNICAL SEO CHANGE LOG & AUDIT HISTORY
**Domain:** https://www.unitib.com/  

---

### [2026-11-30] Initial Baseline Technical Audit & Recovery Planning
* **Action:** Connected Google Search Console API via Service Account `unitib-gsc-reader@unitib-seo-analytics.iam.gserviceaccount.com`.
* **Action:** Harvested all live URLs from `sitemap.xml` (52 posts), `sitemap-pages.xml` (46 pages), and Search Analytics (76 active URLs).
* **Action:** Executed 141 individual URL inspections using the Google Search Console URL Inspection API.
* **Finding:** Uncovered 16 false "Redirect errors" caused by Blogger mobile 302 user-agent redirection. Verified all 16 URLs return valid HTTP 200.
* **Finding:** Identified 7 high-value herbal articles stuck in "Discovered - currently not indexed" due to crawl prioritization and lack of internal links.
* **Finding:** Identified 35 "URL is unknown to Google" orphan static pages (predominantly historical Hakeem profiles).
* **Finding:** Discovered `atom.xml?redirect=false&max-results=500` still declared in `robots.txt` despite being removed from Search Console Sitemaps.
* **Deliverables Generated in `SEO_AUDIT/`:**
  - `Executive_Summary.md`
  - `Indexing_Overview.xlsx`
  - `URL_Level_Audit.xlsx`
  - `Technical_SEO_Findings.md`
  - `Correction_Action_Plan.xlsx`
  - `Monthly_Monitoring_Report.md`
  - `Change_Log.md`
* **Status:** Baseline recorded. Implementation started step-by-step.

### [2026-11-30] Implementation Step 1, Step 2 & Step 3 Verified
* **Step 1 (Done):** Verified all 16 "Redirect error" URLs return HTTP 200 on Desktop and HTTP 302 -> 200 on Mobile with matching canonicals. User initiated "Validate Fix" in Google Search Console.
* **Step 2 (Done):** User submitted priority "Request Indexing" for 3 top Discovered herb articles (`haldi-zard-chob`, `mulethi-aslus-soos`, `sana-makki-senna-leaves`).
* **Step 3 (Done & Verified Live):**
  - Removed heavy `atom.xml` directive from live `robots.txt` (now cleanly declares only `sitemap.xml` and `sitemap-pages.xml`).
  - Added selective `<meta name='robots'>` rule in live Blogger theme keeping Page 1 of approved labels (`آیوروید`, `طب یونانی`, `تحقیقات مفردات`) set to `index, follow` while setting `noindex, follow` on `/search`, pagination (`?updated-max`), date archives, and 125 minor single-post tags.
  - Verified live HTTP responses across all URL categories (100% pass).
* **Step 4 (API Sitemap Ping Completed):** Re-submitted/pinged both `sitemap.xml` and `sitemap-pages.xml` via GSC API at `2026-11-30T10:38Z` after Step 3 fixes (`sitemap.xml` re-downloaded cleanly at `10:38:08Z`). Documented GSC API limitation: Google does not expose a public API endpoint for manual "Request Indexing".
* **Step 5A (Done & Verified Live):** Shortened `<title>` suffix for posts and static pages in live Blogger theme from `- Benefits, Uses & Herbal Remedies | UniTib` to `| UniTib` (+32 chars saved, verified live on Alsi, Simple Organopathic Law, and FTJ Online).
* **Step 5B (Done & Verified Live):** Updated Search Descriptions (118–133 chars, zero mid-word truncation) on `alsi-flaxseeds-unani-ayurvedic-benefits.html`, `simple-organopathic-law.html`, and `fazil-e-tibb-wal-jarahat-ftj-online.html` to target high-intent queries and improve CTR.
* **Step 6A (Done & Verified Live):** Replaced broken placeholder JSON-LD schemas on `ajmal-dawakhana-products-part-2-murabba.html`, `ashwagandha-benefits-men-women.html`, and `kalonji-nigella-sativa-benefits.html` with valid URLs, dates, and images (all 3 verified PASS live).
* **Step 6B (Done & Verified Live):** Fixed relative image paths (`images/...`, `media/...`), missing publish dates, and wrong `@id` URLs on `heart-diseases-causes-symptoms-unani-treatment.html`, `crocus-sativus-saffron-benefits.html`, `pimpinella-anisum-aniseed-saunf-benefits.html`, and `illicium-verum-star-anise-benefits.html` (all 4 verified PASS live).
* **Step 6C (Done & Verified Live):** Fixed mismatched schema URLs, author `@id`, missing images, and missing publish dates on `amomum-subulatum-black-cardamom-benefits.html`, `elettaria-cardamomum-green-cardamom-benefits.html`, `albizia-lebbeck-tukhm-e-sars-benefits.html`, `ferula-assa-foetida-hing-irani-benefits.html`, and `2026/10/blog-post.html` (Gond Katira). Full 52-post live schema audit now shows **0 mismatched schema URLs** across the entire website!
* **Step 7 (404 Broken Link 301 Fix Verified Live):** Verified `https://www.unitib.com/p/blog-page_28.html` now cleanly returns `HTTP 301` ➔ `/p/hakeem-in-indian-subcontinent.html` (`HTTP 200 OK`). Note: JSON-LD references to `blog-page_28.html` inside `hakeem-in-indian-subcontinent.html` and `hakeem-sita-ram-datt-jahlami-kaviraj.html` inside `blog-page_10.html` are still present on those 2 pages.
