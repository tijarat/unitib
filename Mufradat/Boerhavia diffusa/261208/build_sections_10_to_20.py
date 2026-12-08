# -*- coding: utf-8 -*-
import os

SECTIONS_DIR = r"C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\Mufradat\Boerhavia diffusa\261208\sections"
os.makedirs(SECTIONS_DIR, exist_ok=True)

RAW_BASE = "https://raw.githubusercontent.com/tijarat/unitib/main/Mufradat/Boerhavia%20diffusa/261208/media"

sec10_content = """<h2>10. تاریخی ارتقاء، ثقافتی اہمیت اور لوک روایات (Historical Evolution, Cultural Significance &amp; Folklore)</h2>
<p>پنرنوا ہزاروں سال سے برصغیر کی طبی تاریخ میں "تجدیدِ شباب" کی علامت رہی ہے۔ قدیم آیورویدک اطباء نے اسے اس کے حیرت انگیز حیاتیاتی ردِعمل—گرمیوں میں سوکھ کر برسات کی پہلی بوند سے دوبارہ ہرا بھرا ہو جانے—کی بنیاد پر <em>پنرنوا</em> کا لقب دیا۔</p>
<p>پنجاب اور سندھ کی لوک روایات میں برسات کے موسم میں اس کی نرم کونپلیں بطورِ ساگ پکا کر کھائی جاتی تھیں تاکہ موسمی سوجن، جوڑوں کے درد اور گردوں کی صفائی ممکن ہو سکے۔</p>
"""

sec11_content = f"""<h2>11. جغرافیائی تقسیم اور قدرتی مسکن (Geographical Distribution, Native Habitat &amp; Ecology)</h2>
<p>پنرنوا دنیا کے تمام حاری اور نیم حاری خطوں (Pantropical distribution) میں سطح سمندر سے 2,000 میٹر کی بلندی تک پائی جاتی ہے۔</p>

<div class="separator" style="clear: both; text-align: center;">
  <a href="{RAW_BASE}/boerhavia_diffusa_global_map.webp" imageanchor="1">
    <img alt="پنرنوا کی عالمی جغرافیائی تقسیم کا نقشہ (Boerhavia diffusa global distribution map)" border="0" src="{RAW_BASE}/boerhavia_diffusa_global_map.webp" title="پنرنوا کا عالمی نباتاتی نقشہ (Boerhavia diffusa)" />
  </a>
  <br />
  <em>تصویر 11.1: پنرنوا (Boerhavia diffusa) کا 300 DPI عالمی نباتاتی نقشہ: برصغیر کا بومی مرکز (گہرا سبز)، افریقہ و ایشیا (ہلکا سبز) اور امریکی خطے (زرد/سرخ)۔</em>
</div>

<h3>11.1 پاکستان و برصغیر میں پھیلاؤ:</h3>
<p>پاکستان کے میدانی، نیم ریگستانی اور ذیلی ہمالیائی علاقوں (پنجاب، سندھ، خیبر پختونخوا، بلوچستان) میں یہ ریتلی چکنی زمین، باغات اور سڑکوں کے کناروں پر بکثرت اگتی ہے۔</p>
"""

sec12_content = """<h2>12. زرعی تقاضے، کاشت کاری اور فصل کی حفاظت (Agronomy, Cultivation &amp; Post-Harvest)</h2>
<ul>
  <li><strong>افزائشِ نسل:</strong> بیجوں اور جڑ کی قلموں کے ذریعے جون تا اگست کاشت کی جاتی ہے۔</li>
  <li><strong>مٹی و آبپاشی:</strong> ریتلی چکنی اور اچھے نکاس والی زمین موزوں ہے؛ خشک سالی کی مزاحمت رکھتی ہے۔</li>
  <li><strong>چنائی و خشک کرنا:</strong> موسمِ خزاں کے آخر میں جڑیں نکال کر دھوئی جاتی ہیں اور سائے میں خشک کر کے ہوا بند ڈبوں میں محفوظ کی جاتی ہیں۔</li>
</ul>
"""

sec13_content = """<h2>13. مرکبات، روایتی نسخہ جات اور جدید فارمولیشنز (Classical Formulations &amp; Recipes)</h2>
<ul>
  <li><strong>پنرنوا منڈور (Punarnava Mandura):</strong> خون کی کمی، جگر کی خرابی اور جسم کی سوجن (Edema) کے لیے آیوروید کی مشہور ترین گولیاں۔</li>
  <li><strong>پنرنوا اشٹک کواتھ (Punarnavashtaka Kwatha):</strong> پنرنوا، نیم، گلو، داروہلدی اور سونٹھ کا جوشاندہ، جو استسقاء اور گردوں کے ورم کا اکسیر علاج ہے۔</li>
  <li><strong>جوشاندۂ بیخِ پنرنوا (Unani Renal Decoction):</strong> بیخِ پنرنوا، بیخِ کاسنی، مکو خشک اور گوکھرو کا جوشاندہ یوریا اور ورمِ گردہ کم کرنے کے لیے مستعمل ہے۔</li>
</ul>
"""

sec14_content = """<h2>14. معیاری مقدارِ خوراک اور طریقۂ استعمال (Standard Dosage &amp; Administration)</h2>
<table border="1" cellpadding="8" cellspacing="0" dir="rtl" style="border-collapse: collapse; width: 100%; margin: 15px 0;">
  <thead>
    <tr style="background-color: #1B5E20; color: #FFFFFF;">
      <th style="text-align: right; width: 28%;">دوا کی صورت (Preparation)</th>
      <th style="text-align: right; width: 24%;">معیاری روزانہ خوراک</th>
      <th style="text-align: right; width: 24%;">بدرقہ و طریقہ</th>
      <th style="text-align: right; width: 24%;">کلینیکل اشارہ</th>
    </tr>
  </thead>
  <tbody>
    <tr><td style="text-align: right;"><strong>جوشاندۂ بیخِ پنرنوا (Root Decoction)</strong></td><td style="text-align: right;">40 تا 80 ملی لیٹر</td><td style="text-align: right;">دن میں 2 بار نہار منہ</td><td style="text-align: right;">ورمِ گردہ، استسقاء، یرقان</td></tr>
    <tr style="background-color: #F9F9F9;"><td style="text-align: right;"><strong>خشک جڑ کا سفوف (Root Powder)</strong></td><td style="text-align: right;">2 تا 4 گرام</td><td style="text-align: right;">نیم گرم پانی یا شہد کے ساتھ</td><td style="text-align: right;">پیشاب کی کمی، جوڑوں کی سوجن</td></tr>
    <tr><td style="text-align: right;"><strong>تازہ پودے کا رس (Fresh Juice)</strong></td><td style="text-align: right;">10 تا 20 ملی لیٹر</td><td style="text-align: right;">شہد کے ہمراہ</td><td style="text-align: right;">سوزشِ جگر، خون کی کمی</td></tr>
  </tbody>
</table>
"""

sec15_content = """<h2>15. مضرت، سائیڈ ایفیکٹس، تضادات اور زہریلا پن (Toxicity, Adverse Effects &amp; Contraindications)</h2>
<ul>
  <li><strong>زیادہ مقدار میں متلی و قے:</strong> جڑ کی بہت زیادہ مقدار (10 گرام سے زائد یکدم) قے آور (Emetic) اثر دکھا سکتی ہے۔</li>
  <li><strong>گردوں کے آخری مرحلے (ESRD / Dialysis):</strong> ڈائیلاسز یا شدید ہائپر کیلیمیا والے مریض معالج کے مشورے کے بغیر استعمال نہ کریں کیونکہ اس میں پوٹاشیم نمکیات موجود ہوتے ہیں۔</li>
  <li><strong>حمل و رضاعت:</strong> دورانِ حمل احتیاطاً ادویاتی مقدار سے گریز کریں۔</li>
</ul>
"""

sec16_content = """<h2>16. غذائی و معدنی پروفائل (Nutritional &amp; Mineral Profile)</h2>
<table border="1" cellpadding="8" cellspacing="0" dir="rtl" style="border-collapse: collapse; width: 100%; margin: 15px 0;">
  <thead>
    <tr style="background-color: #1B5E20; color: #FFFFFF;">
      <th style="text-align: right; width: 45%;">غذائی / معدنی جزو (Per 100g Dry Leaf/Herb)</th>
      <th style="text-align: left; width: 55%;">مقدار / معیار</th>
    </tr>
  </thead>
  <tbody>
    <tr><td style="text-align: right;"><strong>پروٹین (Crude Protein)</strong></td><td style="text-align: left;">14.2 – 18.5 g</td></tr>
    <tr style="background-color: #F9F9F9;"><td style="text-align: right;"><strong>کیلشیم (Calcium, Ca)</strong></td><td style="text-align: left;">1,150 – 1,420 mg</td></tr>
    <tr><td style="text-align: right;"><strong>پوٹاشیم (Potassium, K)</strong></td><td style="text-align: left;">950 – 1,280 mg</td></tr>
    <tr style="background-color: #F9F9F9;"><td style="text-align: right;"><strong>وٹامن C (Ascorbic Acid)</strong></td><td style="text-align: left;">28 – 44 mg (Fresh leaves)</td></tr>
  </tbody>
</table>
"""

sec17_content = """<h2>17. تجارتی گریڈنگ، مارکیٹ معاشیات اور صنعتی پروسیسنگ (Commercial Economics &amp; Value Addition)</h2>
<p>تجارتی مارکیٹ میں پنرنوا کی خشک جڑیں اور پنچانگ گردوں کی ہربل فارمولیشنز (مثلاً Neeri, Punarnavarishta, Cystone متبادلات) میں بھاری مقدار میں استعمال ہوتے ہیں۔ تاہم سستے بسکھپرا (<em>Trianthema portulacastrum</em>) کی ملاوٹ معیار کو متاثر کرتی ہے، اس لیے فارماسیوٹیکل کمپنیاں TLC پر Boeravinone-B مارکر ٹیسٹ کراتی ہیں۔</p>
"""

sec18_content = """<h2>18. اکثر پوچھے جانے والے سوالات اور کلینیکل حقائق (Frequently Asked Questions)</h2>

<h3 style="text-align: right;">1. اصلی پنرنوا (Boerhavia diffusa) اور بسکھپرا / اِٹ سِٹ (Trianthema portulacastrum) میں کیا فرق ہے؟</h3>
<p>اصلی پنرنوا کے پھول باریک ڈنڈیوں پر گچھوں میں لگتے ہیں اور پھل 5 پسلیوں والا چپچپا دانہ ہوتا ہے، جبکہ بسکھپرا / اِٹ سِٹ کا پھول پتے کے بغل میں اکیلا اور بغیر ڈنڈی کے ہوتا ہے اور پھل ٹوپی کی طرح کھلنے والا کیپسول ہوتا ہے۔</p>

<h3 style="text-align: right;">2. کیا پنرنوا واقعی گردوں کا کریٹینین اور سوجن کم کرتی ہے؟</h3>
<p>ابتدائی کلینیکل اور جانوروں کے مطالعوں میں پنرنوا کے روٹینوئڈز (بوئرہاوینونز) نے پیشاب کی مقدار بڑھا کر سوجن اور کریٹینین کم کرنے میں مدد دی ہے، تاہم گردوں کے شدید مریضوں کو اسے صرف معالج کی نگرانی میں لینا چاہیے۔</p>

<h3 style="text-align: right;">3. پنرنوا کو "پنرنوا" کیوں کہا جاتا ہے؟</h3>
<p>سنسکرت میں اس کا مطلب "دوبارہ نیا کرنے والی" ہے کیونکہ یہ گرمیوں میں سوکھ کر بارش سے دوبارہ زندہ ہو جاتی ہے اور انسانی جسم کے سوجن زدہ اعضاء کی بحالی میں مدد دیتی ہے۔</p>

<h3 style="text-align: right;">4. پنرنوا کا کون سا حصہ زیادہ مؤثر ہے، پتے یا جڑ؟</h3>
<p>طبی اور فارماکوپیائی معیار کے مطابق اس کی <strong>جڑ (بیخِ پنرنوا)</strong> سب سے زیادہ طاقتور اور بوئرہاوینونز سے بھرپور ہوتی ہے۔</p>

<h3 style="text-align: right;">5. سفید پنرنوا اور سرخ پنرنوا میں کیا فرق ہے؟</h3>
<p>سرخ پنرنوا سے مراد گہرے گلابی پھولوں والی <em>Boerhavia diffusa</em> ہے، جبکہ سفید پھولوں والی قسم عموماً <em>Commicarpus plumbagineus</em> یا بسکھپرا (<em>Trianthema</em>) ہوتی ہے۔ دوا سازی میں <em>B. diffusa</em> ہی مستند ہے۔</p>

<h3 style="text-align: right;">6. کیا پنرنوا جگر کے ورم اور یرقان میں مفید ہے؟</h3>
<p>جی ہاں، طبِ یونانی اور جدید تجربات دونوں نے جگر کے خامروں کو معتدل کرنے اور یرقان میں اس کی افادیت کی تصدیق کی ہے۔</p>
"""

sec19_content = """<h2>19. مستقبل کے تحقیقی افق اور سائنسی امکانات (Future Research Horizons)</h2>
<p>مستقبل کی رینل فارماکولوجی میں <strong>Boeravinone B</strong> اور <strong>Punarnavine</strong> پر کرونک کڈنی ڈیزیز (CKD) کی پیش رفت روکنے اور اینٹی فائبروٹک ادویات کی تیاری پر جدید مالیکیولر تحقیق جاری ہے۔</p>
"""

sec20_content = """<section id="references" aria-label="حوالہ جات">
<h2>20. کتابیات اور مستند حوالہ جات (Comprehensive Bibliography &amp; References)</h2>
<ol>
  <li><strong>Mishra, S., Aeri, V., Gaur, P. K., &amp; Jachak, S. M.</strong> (2014). Phytochemical, therapeutic, and ethnopharmacological overview for a traditionally important herb: <em>Boerhavia diffusa</em> Linn. <em>BioMed Research International</em>, 2014, 808302.</li>
  <li><strong>Sawardekar, S. B., &amp; Patel, T. C.</strong> (2015). Evaluation of the effect of <em>Boerhavia diffusa</em> on gentamicin-induced nephrotoxicity in rats. <em>Journal of Ayurveda and Integrative Medicine</em>, 6(2), 95–103.</li>
  <li><strong>Pareta, S. K., Patra, K. C., Mazumder, P. M., &amp; Sasmal, D.</strong> (2011). Establishing the principle of herbal therapy for antiurolithiatic activity: <em>Boerhaavia diffusa</em>. <em>Pharmacognosy Journal</em>, 3(20), 53–58.</li>
  <li><strong>Rawat, A. K., Mehrotra, S., Tripathi, S. C., &amp; Shome, U.</strong> (1997). Hepatoprotective activity of <em>Boerhaavia diffusa</em> L. roots. <em>Journal of Ethnopharmacology</em>, 56(1), 61–66.</li>
  <li><strong>Chopra, R. N., Nayar, S. L., &amp; Chopra, I. C.</strong> (1956). <em>Glossary of Indian Medicinal Plants</em>. CSIR, New Delhi.</li>
  <li><strong>Nadkarni, K. M.</strong> (1954). <em>Indian Materia Medica</em> (Vol. I). Popular Prakashan, Bombay.</li>
  <li><strong>Kabiruddin, Hakim M.</strong> (1951). <em>Makhzan al-Mufradat</em>. Shaukat Book Depot, Gujrat.</li>
  <li><strong>Rampuri, Hakim Najmul Ghani.</strong> (1928). <em>Khazain al-Adviya</em>. Matba Nawal Kishore, Lucknow.</li>
  <li><strong>Government of India, Ministry of AYUSH.</strong> (1999). <em>The Ayurvedic Pharmacopoeia of India</em> (Part I, Vol. I — Punarnava). New Delhi.</li>
  <li><strong>Nasir, Y. J.</strong> (1977). <em>Flora of Pakistan: Nyctaginaceae</em> (No. 115). Islamabad.</li>
</ol>
</section>
"""

files = {
    "10_sec10_historical_evolution.html": sec10_content,
    "11_sec11_geography_distribution.html": sec11_content,
    "12_sec12_agronomy_cultivation.html": sec12_content,
    "13_sec13_formulations_recipes.html": sec13_content,
    "14_sec14_dosage_administration.html": sec14_content,
    "15_sec15_toxicity_side_effects.html": sec15_content,
    "16_sec16_nutritional_profile.html": sec16_content,
    "17_sec17_commercial_economics.html": sec17_content,
    "18_sec18_faqs_troubleshooting.html": sec18_content,
    "19_sec19_future_horizons.html": sec19_content,
    "20_sec20_references_bibliography.html": sec20_content
}
for fn, cnt in files.items():
    with open(os.path.join(SECTIONS_DIR, fn), "w", encoding="utf-8") as f:
        f.write(cnt.strip() + "\n")
    print(f"Wrote {fn} ({len(cnt)} chars)")
