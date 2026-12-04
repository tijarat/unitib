# MONTHLY SEO GROWTH & PERFORMANCE MONITORING PROTOCOL
**Website:** [https://www.unitib.com/](https://www.unitib.com/)  
**Baseline Date:** November 30, 2026 (`2026-10-31` to `2026-11-27` 28-day window)  

---

## 1. Established Pre-Optimization Baseline (November 2026)

| Metric | Last 28 Days Baseline | 3-Month Baseline | 16-Month Total |
| :--- | :---: | :---: | :---: |
| **Total Clicks** | 36 | 43 | 48 |
| **Total Impressions** | 1,024 | 1,144 | 1,215 |
| **Sitewide Avg CTR** | 3.52% | 3.76% | 3.95% |
| **Avg SERP Position** | 8.37 | 8.21 | 7.82 |
| **Submitted & Indexed URLs (Sample)** | 67 / 141 audited | — | — |
| **Articles with >= 1 Inbound Link** | 7 / 55 audited (12.7%) | — | — |

---

## 2. Scheduled Review Checkpoints (28 / 56 / 84 Days)

### Checkpoint 1: 28-Day Review (`2026-12-28`)
* Re-run GSC API script comparing `2026-11-28 – 2026-12-25` vs `2026-10-31 – 2026-11-27`.
* **Evaluate Technical & CTR Impact:**
  * Check CTR shift on **Alsi** (`alsi-flaxseeds...html`, baseline `1.84%`) following Step 5B Mizaj snippet update.
  * Check CTR shift on **Simple Organopathic Law** (`452` impr, baseline `0.66%` CTR).
  * Verify `Redirect error` clearance across the 16 flagged articles (including **Kalonji** & **Heart Diseases**).
  * Verify indexing status of October 2026 herbal posts (*Haldi*, *Mulethi*, *Sana Makki*, *Ajwain*, *Halela*, *Tukhm-e-Balanga*).

### Checkpoint 2: 56-Day Review (`2027-01-25`)
* Compare rolling 28-day windows to account for December/January seasonal shifts (winter herbs like *Alsi*, *Zafran*, *Cardamom*, and *Heart Health* may show natural seasonal variance).
* Measure impressions gained by newly interlinked articles (`Internal_Linking_Strategy.xlsx`).
* Evaluate position movement for **`fazil tibb wal jarahat`** (baseline `Pos 9.9`) after FTJ syllabus deployment.

### Checkpoint 3: 84-Day (Quarterly) Review (`2027-02-22`)
* Full quarter-over-quarter (`84d` vs previous `84d`) audit across queries, pages, India vs Pakistan CTR, and mobile vs desktop metrics.
* Identify **New Queries Gained** and **Lost Queries**.
* Export manual Search Console **Links (External & Internal)** CSV to compare domain citation growth.

---

## 3. Analytical Integrity Safeguards
* **Seasonality Adjustment:** Herbal queries (e.g., *Alsi ki pinniyan*, *Gond Katira cooling drinks*, *Winter colds/cough*) are strongly seasonal in Pakistan and India. Never attribute 100% of winter or summer demand spikes solely to metadata edits without year-over-year or query-level control checks.
* **Anonymized Query Awareness:** Remember ~85% of impressions come from anonymized queries not shown in `query` dimension rows. Always track `page`-level totals alongside `query`-level breakdowns.
* **?m=1 Consolidation Tracking:** Track combined desktop + `?m=1` impressions/clicks per article until Google completes mobile-first canonical consolidation.
