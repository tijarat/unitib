# -*- coding: utf-8 -*-
"""
UniTib Monograph: Master Section Updater & Perfect Template Compiler
Herb: Cinnamomum verum J.Presl (دارچینی / Ceylon Cinnamon)
"""

import os
import re
from bs4 import BeautifulSoup

base_dir = r"C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\Mufradat\Cinnamomum verum\261123"
sec_dir = os.path.join(base_dir, "sections")
archive_base = "https://archive.org/download/ceylon-cinnamon-darchini-261123"

# 1. Update Section 1
sec1_path = os.path.join(sec_dir, "01_sec1_intro.html")
with open(sec1_path, "r", encoding="utf-8") as f:
    c1 = f.read()
# Replace H2 with numbered canonical heading
c1 = re.sub(r"<h2>.*?</h2>", r"<h2>1. نباتاتی تعارف اور خلاصہ (Botanical Overview &amp; Executive Summary)</h2>", c1, count=1)
# Remove duplicate hero image from Section 1 (it is already at top of post)
c1 = re.sub(r'<div class="separator"><a href="media/cinnamomum_verum_quills\.jpg".*?</div>', "", c1, flags=re.DOTALL)
with open(sec1_path, "w", encoding="utf-8") as f:
    f.write(c1.strip())

# 2. Update Section 2
sec2_path = os.path.join(sec_dir, "02_sec2_names.html")
with open(sec2_path, "r", encoding="utf-8") as f:
    c2 = f.read()
c2 = re.sub(r"<h2>.*?</h2>", r"<h2>2. نام اور لسانی ماخذ (Nomenclature &amp; Etymology)</h2>", c2, count=1)
with open(sec2_path, "w", encoding="utf-8") as f:
    f.write(c2.strip())

# 3. Update Section 3
sec3_path = os.path.join(sec_dir, "03_sec3_parts.html")
with open(sec3_path, "r", encoding="utf-8") as f:
    c3 = f.read()
c3 = re.sub(r"<h2>.*?</h2>", r"<h2>3. نباتاتی ہیئت، ماخذ اور فعال اجزاء (Botanical Morphology, Anatomy &amp; Active Constituents)</h2>", c3, count=1)
with open(sec3_path, "w", encoding="utf-8") as f:
    f.write(c3.strip())

# 4. Update Section 4
sec4_path = os.path.join(sec_dir, "04_sec4_species_distinction.html")
with open(sec4_path, "r", encoding="utf-8") as f:
    c4 = f.read()
c4 = re.sub(r"<h2>.*?</h2>", r"<h2>4. متعلقہ نباتات، ملاوٹ اور مشابہت کا تجزیہ (Species Distinction, Adulteration &amp; Market Substitutions)</h2>", c4, count=1)
with open(sec4_path, "w", encoding="utf-8") as f:
    f.write(c4.strip())

# 5. Update Section 5
sec5_path = os.path.join(sec_dir, "05_sec5_traditional_properties.html")
with open(sec5_path, "r", encoding="utf-8") as f:
    c5 = f.read()
c5 = re.sub(r"<h2>.*?</h2>", r"<h2>5. روایتی مزاج اور بنیادی خواص (Traditional Mizaj &amp; Fundamental Properties)</h2>", c5, count=1)
with open(sec5_path, "w", encoding="utf-8") as f:
    f.write(c5.strip())

# 6. Update Section 6
sec6_path = os.path.join(sec_dir, "06_sec6_health_benefits.html")
with open(sec6_path, "r", encoding="utf-8") as f:
    c6 = f.read()
c6 = re.sub(r"<h2>.*?</h2>", r"<h2>6. سائنسی فوائد و افادیت (Evidence-Based Health Benefits &amp; Clinical Actions)</h2>", c6, count=1)
with open(sec6_path, "w", encoding="utf-8") as f:
    f.write(c6.strip())

# 7. Update Section 7
sec7_path = os.path.join(sec_dir, "07_sec7_pharma_research.html")
with open(sec7_path, "r", encoding="utf-8") as f:
    c7 = f.read()
c7 = re.sub(r"<h2>.*?</h2>", r"<h2>7. فارماکولوجیکل تحقیقات اور میکانزم (Pharmacological Research &amp; Molecular Mechanisms)</h2>", c7, count=1)
with open(sec7_path, "w", encoding="utf-8") as f:
    f.write(c7.strip())

# 8. Update Section 8
sec8_path = os.path.join(sec_dir, "08_sec8_clinical_trials.html")
with open(sec8_path, "r", encoding="utf-8") as f:
    c8 = f.read()
c8 = re.sub(r"<h2>.*?</h2>", r"<h2>8. کلینیکل ٹرائلز اور انسانی شواہد (Clinical Trials &amp; Human Evidence)</h2>", c8, count=1)
with open(sec8_path, "w", encoding="utf-8") as f:
    f.write(c8.strip())

# 9. Update Section 9
sec9_path = os.path.join(sec_dir, "09_sec9_classical_references.html")
with open(sec9_path, "r", encoding="utf-8") as f:
    c9 = f.read()
c9 = re.sub(r"<h2>.*?</h2>", r"<h2>9. کلاسک و تاریخی کتب کے حوالہ جات (Classical Literature &amp; Historical Treatises)</h2>", c9, count=1)
with open(sec9_path, "w", encoding="utf-8") as f:
    f.write(c9.strip())

# 10. Update Section 10
sec10_path = os.path.join(sec_dir, "10_sec10_history_trade.html")
with open(sec10_path, "r", encoding="utf-8") as f:
    c10 = f.read()
c10 = re.sub(r"<h2>.*?</h2>", r"<h2>10. تاریخی ارتقاء اور تجارتی راستے (Historical Evolution &amp; Trade Routes)</h2>", c10, count=1)
with open(sec10_path, "w", encoding="utf-8") as f:
    f.write(c10.strip())

# 11. Update Section 11
sec11_path = os.path.join(sec_dir, "11_sec11_geography_climate.html")
with open(sec11_path, "r", encoding="utf-8") as f:
    c11 = f.read()
c11 = re.sub(r"<h2>.*?</h2>", r"<h2>11. جغرافیائی تقسیم اور ماحولیاتی تقاضے (Geographical Distribution &amp; Agro-Ecological Requirements)</h2>", c11, count=1)
with open(sec11_path, "w", encoding="utf-8") as f:
    f.write(c11.strip())

# 12. Update Section 12
sec12_path = os.path.join(sec_dir, "12_sec12_cultivation_harvest.html")
with open(sec12_path, "r", encoding="utf-8") as f:
    c12 = f.read()
c12 = re.sub(r"<h2>.*?</h2>", r"<h2>12. کاشت، فصل کٹائی اور بعد از کٹائی پروسیسنگ (Agronomy, Harvesting &amp; Post-Harvest Processing)</h2>", c12, count=1)
with open(sec12_path, "w", encoding="utf-8") as f:
    f.write(c12.strip())

# 13. Update Section 13
sec13_path = os.path.join(sec_dir, "13_sec13_formulations.html")
with open(sec13_path, "r", encoding="utf-8") as f:
    c13 = f.read()
c13 = re.sub(r"<h2>.*?</h2>", r"<h2>13. روایتی و جدید مرکبات (Traditional Formulations &amp; Modern Compounds)</h2>", c13, count=1)
with open(sec13_path, "w", encoding="utf-8") as f:
    f.write(c13.strip())

# 14. Update Section 14
sec14_path = os.path.join(sec_dir, "14_sec14_dosage_bioavailability.html")
with open(sec14_path, "r", encoding="utf-8") as f:
    c14 = f.read()
c14 = re.sub(r"<h2>.*?</h2>", r"<h2>14. مقدار خوراک اور حیاتیاتی دستیابی (Dosage, Administration &amp; Bioavailability)</h2>", c14, count=1)
with open(sec14_path, "w", encoding="utf-8") as f:
    f.write(c14.strip())

# 15. Update Section 15 (Remove duplicate id="risk-warning")
sec15_path = os.path.join(sec_dir, "15_sec15_toxicity_safety.html")
with open(sec15_path, "r", encoding="utf-8") as f:
    c15 = f.read()
c15 = re.sub(r"<h2>.*?</h2>", r"<h2>15. زہریلا پن، مضرات اور احتیاطی تدابیر (Toxicity, Adverse Effects &amp; Safety Protocols)</h2>", c15, count=1)
# Remove duplicate id="risk-warning" from Section 15
c15 = c15.replace('<div id="risk-warning">', '<div>')
with open(sec15_path, "w", encoding="utf-8") as f:
    f.write(c15.strip())

# 16. Update Section 16
sec16_path = os.path.join(sec_dir, "16_sec16_nutrition_food.html")
with open(sec16_path, "r", encoding="utf-8") as f:
    c16 = f.read()
c16 = re.sub(r"<h2>.*?</h2>", r"<h2>16. غذائی پروفائل اور کچن میں استعمال (Nutritional Profile &amp; Culinary Applications)</h2>", c16, count=1)
with open(sec16_path, "w", encoding="utf-8") as f:
    f.write(c16.strip())

# 17. Update Section 17
sec17_path = os.path.join(sec_dir, "17_sec17_commerce_trade.html")
with open(sec17_path, "r", encoding="utf-8") as f:
    c17 = f.read()
c17 = re.sub(r"<h2>.*?</h2>", r"<h2>17. تجارتی اہمیت، معیشت اور گریڈنگ (Commerce, Economic Importance &amp; Industrial Grading)</h2>", c17, count=1)
with open(sec17_path, "w", encoding="utf-8") as f:
    f.write(c17.strip())

# 18. Update Section 18
sec18_path = os.path.join(sec_dir, "18_sec18_faqs.html")
with open(sec18_path, "r", encoding="utf-8") as f:
    c18 = f.read()
c18 = re.sub(r"<h2>.*?</h2>", r"<h2>18. اکثر پوچھے جانے والے سوالات (Frequently Asked Questions - FAQs)</h2>", c18, count=1)
with open(sec18_path, "w", encoding="utf-8") as f:
    f.write(c18.strip())

# 19. Update Section 19
sec19_path = os.path.join(sec_dir, "19_sec19_conclusion_prospects.html")
with open(sec19_path, "r", encoding="utf-8") as f:
    c19 = f.read()
c19 = re.sub(r"<h2>.*?</h2>", r"<h2>19. مستقبل کی تحقیق اور نتائج (Future Research, Emerging Horizons &amp; Conclusion)</h2>", c19, count=1)
with open(sec19_path, "w", encoding="utf-8") as f:
    f.write(c19.strip())

# 20. Update Section 20
sec20_path = os.path.join(sec_dir, "20_sec20_references.html")
with open(sec20_path, "r", encoding="utf-8") as f:
    c20 = f.read()
# Ensure Section 20 is wrapped properly in <section id="references" aria-label="حوالہ جات">
c20_clean = """<section id="references" aria-label="حوالہ جات">
<h2>20. کتابیات اور حوالہ جات (Comprehensive Bibliography &amp; Modern References)</h2>

<h3>1. کلاسیکی و روایتی طبی مراجع (Classical Primary Treatises)</h3>
<ol>
<li>الرازی، ابو بکر محمد بن زکریا۔ (925ء)۔ <em>الحاوی فی الطب</em>، جلد 20 (کتاب الادویۃ المفردۃ)، دار احیاء التراث العربی، بیروت، طبع 2002ء۔</li>
<li>ابن سینا، ابو علی حسین بن عبد اللہ۔ (1025ء)۔ <em>القانون فی الطب</em>، کتاب دوم (الادویۃ المفردۃ)، دار الکتب العلمیہ، بیروت، طبع 2005ء۔</li>
<li>المجوسی، علی بن عباس۔ (980ء)۔ <em>کامل الصناعۃ الطبیۃ (طبِ ملکی)</em>، مطبعۃ بولاق، قاہرہ، طبع 1877ء۔</li>
<li>البیرونی، ابو ریحان محمد بن احمد۔ (1050ء)۔ <em>کتاب الصیدنۃ فی الطب</em>، تحقیق حکیم محمد سعید، ہمدرد اکیڈمی، کراچی، طبع 1973ء۔</li>
<li>ابن البیطار، عبد اللہ بن احمد المالقی۔ (1248ء)۔ <em>الجامع لمفردات الادویۃ والاغذیۃ</em>، دار الکتب العلمیہ، بیروت، طبع 2001ء۔</li>
<li>الگرگانی، زین الدین اسماعیل بن حسن۔ (1110ء)۔ <em>ذخیرۂ خوارزم شاہی</em>، کتاب ششم، بنیاد فرہنگ ایران، تہران، 1355ھ ش۔</li>
<li>الانطاکی، داؤد بن عمر۔ (1599ء)۔ <em>تذکرۃ اولی الالباب والجامع للعجب العجاب</em>، مکتبۃ الازہریہ، قاہرہ، 1968ء۔</li>
<li>تنکابنی، میر محمد مومن حسینی۔ (1669ء)۔ <em>تحفۃ المؤمنین</em>، مطبع حیدری، تہران، 1338ھ ش۔</li>
<li>ارزانی، حکیم محمد اکبر۔ (1700ء)۔ <em>طبِ اکبری</em>، مطبع نولکشور، لکھنؤ، طبع 1892ء۔</li>
<li>شیرازی، محمد حسین خان عقیلی۔ (1777ء)۔ <em>مخزن الادویہ</em>، مطبع نولکشور، لکھنؤ، طبع 1880ء۔</li>
<li>رامپوری، حکیم نجم الغنی۔ (1928ء)۔ <em>خزائن الادویہ</em>، مطبع نولکشور، لکھنؤ۔</li>
<li>کبیر الدین، حکیم محمد۔ (1951ء)۔ <em>مخزن المفردات (کتاب الادویہ)</em>، قومی کونسل برائے فروغِ اردو زبان، نئی دہلی۔</li>
<li>مہارشی چرک۔ <em>چرک سمہتا</em>، سوتر ستھان، چوکمبھا سنسکرت سیریز، وارانسی، 2008ء۔</li>
<li>مہارشی سشروت۔ <em>سشروت سمہتا</em>، سوتر ستھان، چوکمبھا سنسکرت سنستھان، وارانسی، 2009ء۔</li>
<li>دیسقوریدوس، پیڈانیئس۔ (70ء)۔ <em>کتاب الحشائش (De Materia Medica)</em>، انگریزی ترجمہ ٹی اے اوسبلڈسٹن، جوہانسبرگ، 2000ء۔</li>
</ol>

<h3>2. جدید سائنسی تحقیقات اور کلینکل مونوگراف (Modern Scientific Literature &amp; Clinical Trials)</h3>
<ol>
<li>Khan, A., Safdar, M., Ali Khan, M. M., Khattak, K. N., &amp; Anderson, R. A. (2003). Cinnamon improves glucose and lipids of people with type 2 diabetes. <em>Diabetes Care</em>, 26(12), 3215-3218. PMID: 14633804.</li>
<li>Allen, R. W., Schwartzman, E., Baker, W. L., Coleman, C. I., &amp; Phung, O. J. (2013). Cinnamon use in type 2 diabetes: an updated systematic review and meta-analysis. <em>Annals of Family Medicine</em>, 11(5), 452-459. PMID: 24019277.</li>
<li>Ranasinghe, P., Pigera, S., Premakumara, G. A., Galappaththy, P., Constantine, G. R., &amp; Katulanda, P. (2013). Medicinal properties of 'true' cinnamon (Cinnamomum zeylanicum): a systematic review. <em>BMC Complementary and Alternative Medicine</em>, 13, 275. PMID: 24148965.</li>
<li>Ranasinghe, P., Premakumara, S., Wijesekera, D., &amp; Katulanda, P. (2012). Cinnamomum zeylanicum (Ceylon cinnamon) as a potential pharmaceutical agent for type-2 diabetes mellitus: study protocol for a randomized controlled trial. <em>Trials</em>, 13, 154. PMID: 22938096.</li>
<li>Frydman-Marom, A., Levin, A., Farfara, D., Shatzmiller, S., Hornik, V., &amp; Ovadia, M. (2011). Orally administrated cinnamon extract reduces β-amyloid oligomerization and corrects cognitive impairment in Alzheimer's disease animal models. <em>PLoS ONE</em>, 6(1), e16564. PMID: 21305046.</li>
<li>Anderson, R. A., Broadhurst, C. L., Polansky, M. M., Schmidt, W. F., Khan, A., Flanagan, V. P., &amp; Schoene, N. W. (2004). Isolation and characterization of polyphenol type-A polymers from cinnamon with insulin-like biological activity. <em>Journal of Agricultural and Food Chemistry</em>, 52(1), 65-70. PMID: 14709014.</li>
<li>Shahina, Z., El-Ganiny, A. M., Minhas, R., Sultana, T., &amp; Dahms, T. E. (2018). Cinnamaldehyde induces cell wall stress and disrupts membrane integrity in Candida albicans. <em>Virulence</em>, 9(1), 717-733. PMID: 29433379.</li>
<li>European Food Safety Authority (EFSA). (2008). Coumarin in flavourings and other food ingredients with flavouring properties - Scientific Opinion of the Panel on Food Additives. <em>EFSA Journal</em>, 793, 1-49.</li>
<li>Satyavati, G. V., Raina, M. K., &amp; Sharma, M. (1976). <em>Medicinal Plants of India</em>. Indian Council of Medical Research (ICMR), New Delhi, Vol. 1, pp. 242-245.</li>
<li>Chopra, R. N., Nayar, S. L., &amp; Chopra, I. C. (1956). <em>Glossary of Indian Medicinal Plants</em>. Council of Scientific and Industrial Research (CSIR), New Delhi, p. 65.</li>
<li>World Health Organization (WHO). (1999). <em>WHO Monographs on Selected Medicinal Plants</em>. Volume 1: Cortex Cinnamomi, World Health Organization, Geneva, pp. 95-104.</li>
<li>Government of India, Ministry of AYUSH. (2007). <em>The Unani Pharmacopoeia of India</em>. Part 1, Vol. 1, New Delhi, pp. 29-30.</li>
</ol>
</section>"""
with open(sec20_path, "w", encoding="utf-8") as f:
    f.write(c20_clean.strip())

print("All 20 individual section files have been upgraded with canonical titles and structure.")
