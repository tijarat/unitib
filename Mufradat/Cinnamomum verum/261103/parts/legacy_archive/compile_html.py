# -*- coding: utf-8 -*-
import os
import sys

base_dir = r"C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\Mufradat\Cinnamomum verum\261103"
parts_dir = os.path.join(base_dir, "parts")
sys.path.append(parts_dir)

import sec1_2
import sec3
import sec4
import sec5
import sec6
import sec7_8
import sec9_10
import sec11
import sec12_15
import sec16_20

header = """<!--
BLOGGER POST TITLE:
دارچینی (Cinnamomum verum): مکمل طبی و سائنسی مونوگراف

BLOGGER SEARCH DESCRIPTION:
دارچینی (Cinnamomum verum) کے یونانی و آیورویدک مزاج، سائنسی و طبی فوائد، کیمیائی اجزاء، ذیابیطس ریسرچ، خوراک اور احتیاطی تدابیر پر تحقیقی مونوگراف۔
-->

<main>
  <div id="risk-warning" dir="rtl" lang="ur" style="background-color: #fff3cd; color: #856404; border-right: 5px solid #ffeeba; padding: 18px 22px; margin-bottom: 25px; border-radius: 6px; box-shadow: 0 2px 8px rgba(0,0,0,0.05); font-family: 'Jameel Noori Nastaleeq', 'Noto Nastaliq Urdu', serif;">
    <h2 style="margin-top: 0; color: #856404; font-size: 1.35rem;">طبی و تحقیقی انتباہ (Health &amp; Research Disclaimer)</h2>
    <p style="font-size: 1.1rem; line-height: 1.8; margin-bottom: 0;">یہ مونوگراف طبِ یونانی، آیوروید، جدید فارماکولوجی اور پیئر ریویوڈ کلینیکل ٹرائلز کے عمیق جائزے کی روشنی میں محض تعلیمی، تدریسی اور تحقیقی مقاصد کے لیے تیار کیا گیا ہے۔ دارچینی ایک طاقتور فعال حیاتیاتی دوا و غذا ہے۔ ذیابیطس ٹائپ-2 یا بلڈ پریشر کی ایلوپیتھک ادویات استعمال کرنے والے افراد، حاملہ خواتین اور جگر یا معدے کے امراض میں مبتلا مریض دارچینی کو بطور معالجہ استعمال کرنے سے قبل مستند حکیم، ماہر آیوروید یا رجسٹرڈ معالج سے انفرادی مشاورت لازمی حاصل کریں۔ بغیر تصدیق کے سستی چینی کیسیا (Cassia) کا طویل المدتی استعمال کیومارین کی زہریلی مقدار کے باعث جگر کے لیے نقصان دہ ہو سکتا ہے۔</p>
  </div>

  <article>
    <section dir="rtl" lang="ur" class="article-body" style="font-family: 'Jameel Noori Nastaleeq', 'Noto Nastaliq Urdu', serif;">
      <header class="article-meta" style="border-bottom: 1px solid #e9ecef; padding-bottom: 12px; margin-bottom: 20px;">
        <p style="color: #6c757d; font-size: 0.95rem; margin-bottom: 0;"><strong>آخری تحقیقی و علمی جائزہ:</strong> <time datetime="2026-11-03">3 نومبر 2026</time> | <strong>تحقیقی ٹیم:</strong> شعبہ نباتیات و مفردات، Unitb.com</p>
      </header>

      <div class="separator" style="clear: both; text-align: center; margin: 25px 0;">
        <img alt="دارچینی کا درخت، سرسبز شاخ، پتے اور اندرونی چھال کے لچھے" 
             fetchpriority="high" 
             height="540" 
             loading="eager" 
             src="https://upload.wikimedia.org/wikipedia/commons/thumb/d/de/Cinnamomum_verum_spices.jpg/640px-Cinnamomum_verum_spices.jpg" 
             title="دارچینی (Cinnamomum verum) — اندرونی چھال اور نباتاتی ماخذ" 
             width="960" 
             style="display: block; max-width: 100%; height: auto; margin: 0 auto; border-radius: 8px; box-shadow: 0 4px 12px rgba(0,0,0,0.12);" />
      </div>
"""

footer = """
    </section>
  </article>
</main>
"""

full_html = (
    header + 
    sec1_2.HTML_SEC1_2 + 
    sec3.HTML_SEC3 + 
    sec4.HTML_SEC4 + 
    sec5.HTML_SEC5 + 
    sec6.HTML_SEC6 + 
    sec7_8.HTML_SEC7_8 + 
    sec9_10.HTML_SEC9_10 + 
    sec11.HTML_SEC11 + 
    sec12_15.HTML_SEC12_15 + 
    sec16_20.HTML_SEC16_20 + 
    footer
)

out_path = os.path.join(base_dir, "Cinnamomum_verum_Urdu_Monograph.html")
with open(out_path, "w", encoding="utf-8") as f:
    f.write(full_html)

print("Full HTML monograph compiled successfully!")
print("File size:", os.path.getsize(out_path), "bytes")
