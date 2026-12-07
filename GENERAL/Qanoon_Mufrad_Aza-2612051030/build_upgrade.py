# -*- coding: utf-8 -*-
"""
UniTib.com — Upgrade Engine for simple-organopathic-law.html
Topic: قانونِ مفرد اعضاء (Simple Organopathic Law / Qanoon Mufrad Aza)
Target: 3,000–3,500 words, Quick Summary Table, 6-Tahreekat Matrix,
        5 Sabir Multani / Duniyapuri Books Cited, Internal Links,
        7 FAQs + FAQPage JSON-LD, Zero-<style> Blogger HTML + RTL DOCX
"""

import os
import re
import docx
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
import win32com.client

BASE_DIR = r"C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\GENERAL\Qanoon_Mufrad_Aza-2612051030"
STAMP = "2612051030"
SLUG = "simple-organopathic-law"
HERO_IMG = "https://blogger.googleusercontent.com/img/a/AVvXsEjxs2bREkzsAt67KAZG9mriLClKXUh6CtmvCaUXxMUFYH7o4EPH4ChhHiFGNCcv9TXMP-yvVJ1F0itHmuML5PtoREJw01bNZnDwSiYntU866A5gDozJQ2SpOuLSj_SCfVT1aMY1HCWn7wl2Tbxf9_vR8RH0y3JWp2RTSOEf0j-aL5yN1PnnICdUUsDf-pQ=rw"
DIAGRAM_ARCHIVE_URL = "https://archive.org/download/qanoon-mufrad-aza-261205/qanoon_mufrad_aza_6_tahreekat_diagram.png"
DIAGRAM_LOCAL = os.path.join(BASE_DIR, "images", "qanoon_mufrad_aza_6_tahreekat_diagram.png")

TITLE_STR = "قانونِ مفرد اعضاء - Simple Organopathic Law | UniTib"
SEARCH_DESC = "قانون مفرد اعضاء (نظریہ مفرد اعضاء) کی مکمل وضاحت: اعصابی، عضلاتی اور غدی تحریکات، شش درجات، تشخیصِ نبض و قارورہ، کتبِ صابر ملتانی اور سوالات۔"
LABELS_STR = "قانون مفرد اعضاء, نظریہ مفرد اعضاء, صابر ملتانی, طب صابر, اعصاب عضلات غدد, Simple Organopathic Law, Qanoon Mufrad Aza, طب یونانی"

HTML_BODY = f"""<!--
BLOGGER POST TITLE:
{TITLE_STR}

BLOGGER SEARCH DESCRIPTION:
{SEARCH_DESC}

BLOGGER LABELS / TAGS:
{LABELS_STR}

SLUG:
{SLUG}.html
-->

<main>
  <div id="risk-warning" dir="rtl" lang="ur">
    <h2>طبی و تعلیمی احتیاطی وضاحت (Medical &amp; Educational Disclaimer)</h2>
    <p>یہ مضمون قانونِ مفرد اعضاء کے نظریاتی، تاریخی اور تدریسی اصولوں کا علمی تعارف ہے۔ اس میں بیان کردہ اعضائی، مزاجی اور علاجی تصورات اسی طبی مکتبِ فکر کی نمائندگی کرتے ہیں اور کسی فرد کی ذاتی تشخیص، نسخے یا ہنگامی علاج کا متبادل نہیں۔ خود تشخیص یا خود ادویاتی سے گریز کریں اور کسی بھی مرض، مسلسل علامات یا غذا و دوا میں تبدیلی کے لیے مستند معالج یا فاضل طب والجراحت (FTJ) سے بالمشافہ مشورہ حاصل کریں۔</p>
  </div>

  <article>
    <section dir="rtl" lang="ur">
      <header class="article-meta">
        <p><strong>آخری تحقیقی و مواد کا جائزہ:</strong> <time datetime="2026-12-05">5 دسمبر 2026</time> | <strong>مرتب و ناشر:</strong> UniTib.com</p>
      </header>

      <div class="separator" style="clear: both; text-align: center;">
        <a href="{HERO_IMG}" imageanchor="1">
          <img alt="قانون مفرد اعضاء میں اعصاب، عضلات اور غدد کے بنیادی تصور کی وضاحت" border="0" decoding="async" fetchpriority="high" height="435" loading="eager" src="{HERO_IMG}" title="قانونِ مفرد اعضاء - Simple Organopathic Law" width="512" />
        </a>
        <br />
        <em>تصویر: قانونِ مفرد اعضاء—اعصاب، عضلات اور غدد کی فعلی نسبتوں پر مبنی ایک روایتی طبی نظریہ۔</em>
      </div>

      <p><strong>قانونِ مفرد اعضاء</strong>، جسے نظریۂ مفرد اعضاء، طبِ صابر یا انگریزی میں <em>Simple Organopathic Law</em> بھی کہا جاتا ہے، برصغیر کی روایتی طبی فکر میں پیش کیا گیا ایک منظم تشخیصی و علاجی نظریہ ہے جس کی تدوین حکیم دوست محمد صابر ملتانی سے منسوب ہے۔ اس نظریے میں انسانی جسم کے تمام افعال کو تین بنیادی فعلی مراکز—اعصابی نظام (دماغ و اعصاب)، عضلاتی نظام (قلب و عضلات) اور غدی نظام (جگر و غدد)—اور ان میں پیدا ہونے والی تحریک، تسکین اور تحلیل کی کیفیت کے ذریعے سمجھا جاتا ہے۔</p>

      <p>اس نظریاتی مکتب میں صحت کو ان تینوں نظاموں کے متوازن باہمی ربط اور بیماری کو کسی ایک نظام میں غیر طبعی تحریک یا دباؤ کے نتیجے کے طور پر بیان کیا جاتا ہے۔ معالج علامات، مزاج، نبض، قارورہ، غذا اور موسم کو مدنظر رکھ کر غالب فعلی کیفیت متعین کرتا ہے۔</p>

      <h2>1. قانونِ مفرد اعضاء کا فوری خلاصہ اور کلیدی نکات (Quick Overview)</h2>
      <table>
        <thead>
          <tr>
            <th>بنیادی پہلو (Key Aspect)</th>
            <th>مستند تفصیل (Summary Details)</th>
          </tr>
        </thead>
        <tbody>
          <tr>
            <td><strong>بانی و مدون</strong></td>
            <td>حکیم دوست محمد صابر ملتانی (<a href="https://www.unitib.com/p/hakeem-sabir-multani.html">سوانح و خدمات</a>)</td>
          </tr>
          <tr>
            <td><strong>تین بنیادی نظام</strong></td>
            <td>اعصابی (دماغ و اعصاب)، عضلاتی (قلب و عضلات)، غدی (جگر و غدد)</td>
          </tr>
          <tr>
            <td><strong>تین بنیادی کیفیات</strong></td>
            <td>رطوبت (اعصابی)، خشکی/ریاح (عضلاتی)، حرارت (غدی)</td>
          </tr>
          <tr>
            <td><strong>فعلی درجات</strong></td>
            <td>تحریک (غلبہ/تیزی)، تسکین (سستی/دباؤ)، تحلیل (اخراج/صرف)</td>
          </tr>
          <tr>
            <td><strong>بنیادی مصادر و کتب</strong></td>
            <td>کلیات تحقیقات صابر ملتانی (حصہ اول و دوم)، تحقیقات المجربات، کلیات قانون مفرد اعضاء</td>
          </tr>
          <tr>
            <td><strong>تشخیصی ذرائع</strong></td>
            <td>نبض شناسی، قارورہ (پیشاب کا معائنہ)، علامات، غذا اور موسمی اثرات</td>
          </tr>
        </tbody>
      </table>

      <h2>2. قانونِ مفرد اعضاء کیا ہے اور اس کا تاریخی پس منظر؟</h2>
      <p>حکیم دوست محمد صابر ملتانی نے طبِ قدیم (طبِ یونانی) میں بیان ہونے والی کیفیاتِ اربعہ (حرارت، برودت، رطوبت، یبوست)، امزجہ اور اخلاطِ اربعہ کو انسانی جسم کے فعلی مراکز کے ساتھ مربوط کر کے قانونِ مفرد اعضاء کی منظم صورت پیش کی۔ ان کی بنیادی تصانیف، بالخصوص <a href="https://archive.org/details/kulyat-tahqeeqat-sabir-multani-part-1" rel="noopener noreferrer" target="_blank">کلیات تحقیقات صابر ملتانی (حصہ اول)</a> اور <a href="https://archive.org/details/20230824_20230824_1513" rel="noopener noreferrer" target="_blank">حصہ دوم</a> میں تشخیص، اغذیہ، ادویہ اور اعضائی افعال کے باہمی تعلق کی تفصیلی بنیاد ملتی ہے۔</p>

      <p>بعد ازاں ان کے ممتاز شاگردوں اور شارحین، خصوصاً حکیم محمد شریف دنیا پوری نے <a href="https://archive.org/details/20200705_20200705_1445" rel="noopener noreferrer" target="_blank">کلیاتِ قانون مفرد اعضاء</a> کے ذریعے اس نظام کو تدریسی، نصابی اور علمی ترتیب دی۔ اس تجدیدی کوشش کا مقصد قدیم یونانی اصطلاحات کو ختم کرنا نہیں تھا بلکہ انہیں ایک ایسی قابلِ فہم فعلی ترتیب میں ڈھالنا تھا جسے طالب علم اور معالج عملی تشخیص و علاج میں سہولت سے برت سکیں۔</p>

      <p>اسی لیے قانونِ مفرد اعضاء کے لٹریچر میں مزاج و اخلاط کی روایتی زبان کے ساتھ خلیہ، نسیج، اعصاب، عضلات اور غدد جیسی جسمانی اصطلاحات بھی ملتی ہیں۔ البتہ ان اصطلاحات کے درمیان قائم کی گئی تطبیق کو جدید علمِ تشریح و فعلیات کا متبادل سمجھنے کے بجائے اس مکتبِ فکر کی اپنی نظریاتی تعبیر کے طور پر سمجھنا زیادہ درست ہے۔</p>

      <h2>3. مفرد عضو سے کیا مراد ہے؟</h2>
      <p>عام بول چال میں عضو سے مراد دل، دماغ یا جگر جیسا کوئی مکمل مرکب جسمانی حصہ لیا جاتا ہے، لیکن قانونِ مفرد اعضاء میں “مفرد عضو” ایک وسیع فعلی اور نسیجی نسبت رکھتا ہے۔ اس نظریے کے مطابق اعصابی، عضلاتی اور غدی بافتیں جسم کے مختلف مرکب اعضاء میں پھیلی ہوتی ہیں اور ان کے افعال باہم مربوط رہتے ہیں۔</p>

      <p>اس مکتب میں دماغ کو اعصابی نظام، قلب کو عضلاتی نظام اور جگر کو غدی نظام کا مرکزی نمائندہ قرار دیا جاتا ہے۔ جب کسی مرض کی تشخیص کی جاتی ہے تو توجہ صرف ایک ظاہری مقام پر نہیں بلکہ پورے جسم میں غالب فعلی تحریک پر مرکوز کی جاتی ہے۔</p>

      <h2>4. تین بنیادی فعلی نظام اور ان کی نسبتیں</h2>
      <table>
        <thead>
          <tr>
            <th>فعلی نظام (System)</th>
            <th>مرکزی عضو (Core Organ)</th>
            <th>غالب کیفیت و خلط</th>
            <th>نظریے میں بنیادی افعال</th>
          </tr>
        </thead>
        <tbody>
          <tr>
            <td><strong>اعصابی نظام (Nervous)</strong></td>
            <td>دماغ اور اعصاب</td>
            <td>رطوبت و برودت (بلغم)</td>
            <td>احساس، ادراک، عصبی پیغام رسانی اور رطوبتی توازن</td>
          </tr>
          <tr>
            <td><strong>عضلاتی نظام (Muscular)</strong></td>
            <td>قلب اور عضلات</td>
            <td>خشکی و ریاح (سوداء)</td>
            <td>حرکت، انقباض و انبساط، دورانِ خون اور جسمانی ساخت کا استحکام</td>
          </tr>
          <tr>
            <td><strong>غدی نظام (Glandular)</strong></td>
            <td>جگر اور غدد</td>
            <td>حرارت (صفراء و دم)</td>
            <td>افرازِ رطوبات، تغذیہ، استحالہ (Metabolism) اور حرارتِ غریزیہ</td>
          </tr>
        </tbody>
      </table>

      <p>جدول میں دی گئی تقسیم نظریۂ مفرد اعضاء کی تدریسی تلخیص ہے۔ عملی طور پر جسم کے نظام ایک دوسرے سے الگ تھلگ کام نہیں کرتے؛ ایک نظام کی تحریک یا کمی لازماً باقی دو نظاموں کو متاثر کرتی ہے۔</p>

      <h2>5. تحریک، تسکین اور تحلیل کا اصول</h2>
      <p>قانونِ مفرد اعضاء میں جسمانی فعل کی تبدیلی کو سمجھانے کے لیے تین بنیادی اصطلاحات استعمال ہوتی ہیں:</p>
      <ul>
        <li><strong>تحریک (Stimulation / Hyper-activity):</strong> کسی فعلی نظام کی سرگرمی، حساسیت یا غلبے میں غیر طبعی اضافہ۔</li>
        <li><strong>تسکین (Depression / Hypo-activity):</strong> کسی نظام کے فعل میں کمی، سستی یا دباؤ کی کیفیت جو دوسرے نظام کی تحریک کے مقابل پیدا ہوتی ہے۔</li>
        <li><strong>تحلیل (Dissolution / Catabolism):</strong> مواد یا توانائی کے صرف ہونے، تحلیل ہونے یا بتدریج اخراج سے متعلق کیفیت۔</li>
      </ul>

      <p>اس اصول کے تحت جب ایک نظام میں تحریک پیدا ہوتی ہے تو اس سے اگلے یا متصل نظام میں تسکین یا تحلیل کی نسبت ظاہر ہو سکتی ہے۔ چنانچہ معالج صرف ایک سطحی علامت دیکھ کر دوا تجویز نہیں کرتا بلکہ پوری ترتیب کو سمجھ کر اصل محرک نظام کی نشان دہی کرتا ہے۔</p>

      <p>حکیم صابر ملتانیؒ کے مطابق تحریک، تسکین اور تحلیل کا یہ دائروی ربط انسانی جسم میں توازن برقرار رکھنے کا قدرتی میکانزم ہے۔ مثال کے طور پر اگر اعصابی نظام میں شدید رطوبتی تحریک پیدا ہو جائے تو عضلاتی نظام میں تسکین اور غدی نظام میں تحلیل یا کمزوری کی علامات ابھر سکتی ہیں۔ اس باہمی تعلق کو سمجھے بغیر محض عارضی علامت دبانے سے مرض کی اصل جڑ برقرار رہتی ہے۔</p>

      <p>جدید فزیالوجی کے نقطۂ نظر سے موازنہ کرتے وقت یہ احتیاط ضروری ہے کہ ان اصطلاحات کو براہِ راست جدید ہارمونل یا اعصابی پیتھالوجی کا لفظی متبادل نہ سمجھا جائے۔ تاہم، تدریسی طور پر یہ تینوں کیفیات جسم کے اندرونی ردِعمل، استحالاتی رفتار اور اخراجی نظام کی فعلی کیفیت کو سمجھنے کا ایک منظم روایتی فریم ورک فراہم کرتی ہیں۔</p>

      <h2>6. شش تحریکات: قانونِ مفرد اعضاء کے 6 بنیادی درجات</h2>
      <p>تین بنیادی نظاموں (اعصابی، عضلاتی، غدی) کے باہمی امتزاج اور ترتیب سے کل چھ تحریکات (شش تحریکات) وجود میں آتی ہیں۔ یہی چھ تحریکات اس نظام میں مزاجی تبدیلی، بیماری کے ارتقاء اور <a href="https://books.sulemani.com.pk/kutab-nazrya-mufrid-aza/hakeem-hazrat-dost-muhammad-sabir-multani/tehqiqat-almujarbat/" rel="nofollow noopener noreferrer" target="_blank">تحقیقات المجربات</a> میں درج فارماکوپیا کا اصل محور ہیں۔</p>

      <div class="separator" style="clear: both; text-align: center;">
        <a href="{DIAGRAM_ARCHIVE_URL}" imageanchor="1">
          <img alt="قانون مفرد اعضاء کے تین نظام اور شش تحریکات کا وضاحتی خاکہ" border="0" loading="lazy" src="{DIAGRAM_ARCHIVE_URL}" title="Qanoon-e-Mufrad Aza 6 Tahreekat Diagram" />
        </a>
        <br />
        <em>تصویر: قانونِ مفرد اعضاء کے تین بنیادی نظاموں اور چھ فعلی تحریکات (شش تحریکات) کا تدریسی خاکہ۔</em>
      </div>

      <table>
        <thead>
          <tr>
            <th>شمار و تحریک (State)</th>
            <th>مزاجی کیفیت (Temperament)</th>
            <th>متاثرہ یا غالب نظام</th>
            <th>عمومی علاماتی رجحان</th>
          </tr>
        </thead>
        <tbody>
          <tr>
            <td><strong>1. اعصابی عضلاتی تحریک</strong></td>
            <td>تر سرد (رطوبت غالب، برودت)</td>
            <td>اعصاب میں تیزی، عضلات میں مدد</td>
            <td>رطوبات کی کثرت، سفید قارورہ، سردی کا احساس (<a href="https://www.unitib.com/2025/01/blog-post_23.html">مفصل تشریح پڑھیں</a>)</td>
          </tr>
          <tr>
            <td><strong>2. اعصابی غدی تحریک</strong></td>
            <td>تر گرم (رطوبت مائل بہ حرارت)</td>
            <td>اعصاب غالب، غدد کی طرف میلان</td>
            <td>رطوبات میں گرمی، پسینہ یا نرم اخراجات، بلغمی و دموی علامات</td>
          </tr>
          <tr>
            <td><strong>3. عضلاتی اعصابی تحریک</strong></td>
            <td>خشک سرد (یبوست غالب، برودت)</td>
            <td>عضلات میں سختی، اعصاب میں دباؤ</td>
            <td>قبض، ریاح، خشکی، جوڑوں یا عضلات میں کھنچاؤ</td>
          </tr>
          <tr>
            <td><strong>4. عضلاتی غدی تحریک</strong></td>
            <td>خشک گرم (یبوست مائل بہ حرارت)</td>
            <td>قلب و عضلات کی تیزی مع حرارت</td>
            <td>تیزیِ نبض، خشکیِ جلد، سوداوی و صفراوی امتزاج</td>
          </tr>
          <tr>
            <td><strong>5. غدی عضلاتی تحریک</strong></td>
            <td>گرم خشک (حرارت غالب، یبوست)</td>
            <td>جگر و غدد کی تیز تحریک</td>
            <td>جلن، تیزابیت، پیلا قارورہ، صفراوی حدت (<a href="https://www.unitib.com/2025/06/kidney-remedy.html">گرم خشک مزاج اور گردے</a>)</td>
          </tr>
          <tr>
            <td><strong>6. غدی اعصابی تحریک</strong></td>
            <td>گرم تر (حرارت مائل بہ رطوبت)</td>
            <td>غدد کی گرمی مع رطوبتی تحلیل</td>
            <td>دموی کیفیت، حرارت کے ساتھ پسینہ اور رطوبتی اخراج</td>
          </tr>
        </tbody>
      </table>

      <h2>7. کیفیات، امزجہ، اخلاط اور رطوبت و حرارت سے تعلق</h2>
      <p>طبِ یونانی میں حرارت، برودت، رطوبت اور یبوست بنیادی کیفیات ہیں جن کے باہمی امتزاج سے امزجہ وجود میں آتے ہیں۔ قانونِ مفرد اعضاء نے ان کلاسیکی تصورات کو اعصابی، عضلاتی اور غدی افعال کے ساتھ اس طرح مربوط کیا کہ مزاج محض ایک ساکت وصف نہ رہے بلکہ غذا، موسم، عمر اور اعضائی فعل کے ساتھ بدلتی ہوئی متحرک کیفیت کے طور پر سمجھا جائے۔</p>

      <p>تدریسی طور پر رطوبتی غلبے کو اعصابی کیفیت، حرارتی غلبے کو غدی کیفیت اور خشکی یا ریاحی غلبے کو عضلاتی کیفیت سے نسبت دی جاتی ہے۔ بعض متون میں اخلاطِ اربعہ (بلغم، سوداء، صفراء، دم) کو انہی فعلی تحریکات کی مادی نمائندگی کے طور پر بیان کیا گیا ہے، جسے لفظی جسمانی یکسانیت کے بجائے نظریاتی تطبیق کے طور پر سمجھنا چاہیے۔</p>

      <h2>8. موسم، غذا اور تدریجی اصلاحِ مزاج کا اصول</h2>
      <p>قانونِ مفرد اعضاء میں بیرونی ماحول، موسم اور غذا کے اثرات کو بنیادی اہمیت دی جاتی ہے۔ سردی، گرمی، خشکی اور نمی کی تبدیلی انسان کی موجودہ علامات کو بڑھا یا کم کر سکتی ہے، اسی طرح غذا کی نوعیت اور وقت بھی اعضائی تحریک کو رخ دیتے ہیں۔</p>

      <p>اس مکتب کا ایک اہم تدریسی اصول یہ ہے کہ کسی بگڑے ہوئے مزاج کو یکدم انتہائی مخالف کیفیت کی طرف موڑنے کے بجائے تدریج کے ساتھ اگلی موافق کیفیت کی طرف منتقل کیا جاتا ہے۔ مثال کے طور پر اگر کسی فرد میں گرم خشک کیفیت غالب ہو تو مناسب رہنمائی میں بتدریج گرم تر یا تر سمت میں اعتدال پیدا کرنے کی مثال دی جاتی ہے۔ تاہم عملی غذا یا دوا ہمیشہ مریض کی عمر، طاقت اور دیگر بیماریوں کو دیکھ کر طے کی جاتی ہے۔</p>

      <h2>9. تشخیص کا عمومی طریقۂ فکر (نبض، قارورہ اور علامات)</h2>
      <p>اس نظریے میں تشخیص کا مقصد محض مرض کا روایتی نام رکھنا نہیں بلکہ یہ سمجھنا ہے کہ اس وقت کون سا فعلی نظام تحریک میں ہے اور کون سا تسکین یا تحلیل میں۔ اس غرض کے لیے معالج علامات کی ترتیب، نبض کی رفتار و مقام، قارورہ (پیشاب کا رنگ و قوام)، بھوک، پیاس، نیند اور موسمی اثرپذیری کا جائزہ لیتا ہے۔</p>

      <p>یہی وجہ ہے کہ اس اصول کے مطابق ایک ہی نام کی بیماری والے دو مختلف افراد کے لیے یکساں تدبیر ضروری نہیں ہوتی، جبکہ بظاہر مختلف شکایات کے پیچھے ایک جیسی غالب تحریک کارفرما ہو سکتی ہے۔ اس باریک تشخیص کے لیے باقاعدہ تدریس، مطالعہ اور عملی مشاہدہ ناگزیر ہے۔</p>

      <h3>9.1 نبض شناسی کے بنیادی پیمانے</h3>
      <p>قانونِ مفرد اعضاء میں نبض کو جسم کی اندرونی تحریک کا سب سے اہم آئینہ سمجھا جاتا ہے۔ معالج نبض کی گہرائی (سطحی یا عمیق)، رفتار (سریع یا بطیء)، قوام (نرم یا سخت) اور حجم کو محسوس کر کے اندازہ لگاتا ہے کہ اعصابی، عضلاتی یا غدی نظام میں سے کون سا نظام غالب ہے۔</p>
      <p>تدریسی کتب میں بیان کیا جاتا ہے کہ اعصابی تحریک میں نبض عموماً گہری، نرم اور سست یا درمیانی رفتار کی حامل ہوتی ہے، عضلاتی تحریک میں نبض سخت اور مشرف محسوس کی جاتی ہے، جبکہ غدی تحریک میں نبض تیز، بھری ہوئی اور حرارت کے احساس کے ساتھ چلتی ہے۔ تاہم نبض کا حتمی نتیجہ ہمیشہ قارورہ اور دیگر علامات کے ساتھ ملا کر اخذ کیا جاتا ہے۔</p>

      <h3>9.2 قارورہ (پیشاب کا معائنہ) اور جسمانی علامات</h3>
      <p>قارورہ یعنی پیشاب کے رنگ، مقدار، قوام اور رسوب کا مشاہدہ اس مکتبِ فکر میں تشخیص کا دوسرا بڑا ستون ہے۔ سفید یا پانی جیسا بکثرت پیشاب عموماً اعصابی رطوبتی غلبے کی علامت سمجھا جاتا ہے، گدلا یا سرخی مائل کم مقدار پیشاب عضلاتی خشکی سے جوڑا جاتا ہے، جبکہ زرد یا تیز پیلے رنگ کا پیشاب غدی حرارت کی طرف اشارہ کرتا ہے۔</p>

      <h2>10. علاجی اصول، فارماکوپیا اور ذمہ دارانہ استعمال</h2>
      <p>علاجی سطح پر قانونِ مفرد اعضاء میں غذا، تدبیر اور مفرد یا مرکب ادویہ (جیسے ملینات، مسہلات اور <a href="https://www.unitib.com/2025/01/blog-post.html">محرکات مثلاً اعصابی عضلاتی محرک</a>) کے ذریعے غالب غیر طبعی کیفیت کو اعتدال پر لانے کی کوشش کی جاتی ہے۔ یہ مضمون صرف نظریاتی اصولوں کی وضاحت کرتا ہے، کسی مرض کے لیے ذاتی نسخہ یا خوراک تجویز نہیں کرتا۔</p>

      <p>قانونِ مفرد اعضاء کے فارماکوپیا میں ادویہ کو ان کے درجۂ اثر کے لحاظ سے پانچ اہم زمروں—ملین (نرم کرنے والی)، مسہل (اخراج کرنے والی)، محرک (نظام کو متحرک کرنے والی)، اکسیر اور تریاق—میں تقسیم کیا جاتا ہے۔ ان مرکبات کی ترتیب اور اجزاء کی تفصیل <a href="https://books.sulemani.com.pk/kutab-nazrya-mufrid-aza/hakeem-hazrat-dost-muhammad-sabir-multani/tehqiqat-almujarbat/" rel="nofollow noopener noreferrer" target="_blank">تحقیقات المجربات</a> اور <a href="https://archive.org/details/20200705_20200705_1445" rel="noopener noreferrer" target="_blank">کلیاتِ قانون مفرد اعضاء</a> میں تفصیل سے بیان ہوئی ہے۔</p>

      <p>روایتی غذائیں اور جڑی بوٹیاں بھی جسم پر قوی اثرات رکھتی ہیں اور حمل، جگر یا گردے کے امراض یا پہلے سے جاری انگریزی ادویات کے ساتھ تعامل کر سکتی ہیں۔ عالمی ادارۂ صحت (WHO) کی روایتی طب کی حکمتِ عملی بھی حفاظت، معیار اور مستند تربیت کو لازمی قرار دیتی ہے۔ سینے میں شدید درد، سانس کی اچانک دشواری، بے ہوشی، فالج کی علامات یا مسلسل خون بہنے کی صورت میں فوری قریبی اسپتال سے رجوع کریں۔</p>

      <h2>11. قانونِ مفرد اعضاء کے بارے میں عام غلط فہمیاں اور علمی حقائق</h2>
      <ul>
        <li><strong>غلط فہمی 1: قانونِ مفرد اعضاء طبِ یونانی کے خلاف کوئی الگ نظام ہے۔</strong><br /><strong>حقیقت:</strong> حکیم صابر ملتانیؒ نے طبِ یونانی کی بنیادی کیفیات اور اخلاط ہی کو تین فعلی مراکز کی صورت میں منظم کیا، نہ کہ قدیم طب کی اساس کو رد کیا۔</li>
        <li><strong>غلط فہمی 2: صرف ایک علامت یا رنگ دیکھ کر تحریک کا حتمی فیصلہ ہو جاتا ہے۔</strong><br /><strong>حقیقت:</strong> اس مکتب کی مستند کتب کے مطابق نبض، قارورہ، غذا، موسم اور مجموعی علامات کے بغیر محض ایک نشانی پر فیصلہ کرنا غیر علمی ہے۔</li>
        <li><strong>غلط فہمی 3: ہر شخص خود کتاب پڑھ کر اپنا علاج شروع کر سکتا ہے۔</strong><br /><strong>حقیقت:</strong> تحریک، تسکین اور تحلیل میں تمیز اور ادویات کے درجات کا تعین باقاعدہ طبی تربیت اور معالج کے مشاہدے کا متقاضی ہے۔</li>
        <li><strong>غلط فہمی 4: قانونِ مفرد اعضاء کی اصطلاحات جدید اناٹومی کا مکمل متبادل ہیں۔</strong><br /><strong>حقیقت:</strong> دماغ، قلب اور جگر کی یہ تقسیم ایک نظریاتی و تشخیصی نقشہ ہے جسے جدید بائیو میڈیکل تشریح کے ہم معنی قرار دینے کے بجائے روایتی مکتب کے سیاق میں سمجھنا چاہیے۔</li>
      </ul>

      <h3>11.1 قانونِ مفرد اعضاء کا علمی و تدریسی مقام</h3>
      <p>برصغیر کی بیسویں صدی کی طبی تاریخ میں قانونِ مفرد اعضاء اس لحاظ سے ایک نمایاں فکری باب ہے کہ اس نے قدیم مزاجی زبان اور عصری جسمانی اصطلاحات کو ایک منظم تدریسی سانچے میں ڈھالا۔ طبِ یونانی اور طبِ صابر کے طلبہ کے لیے اس کا مطالعہ اس لیے اہم ہے کہ یہ مرض کو محض علامات کا مجموعہ سمجھنے کے بجائے جسم کے باہمی فعلی توازن کے تناظر میں دیکھنے کا شعور دیتا ہے۔</p>
      <p>کسی بھی روایتی طبی نظریے کی پیشکش میں دو باتیں بنیادی اہمیت رکھتی ہیں: اول یہ کہ ہر اصطلاح کو اسی کے مستند مصادر—جیسے <a href="https://archive.org/details/kulyat-tahqeeqat-sabir-multani-part-1" rel="noopener noreferrer" target="_blank">کلیات تحقیقات صابر ملتانی</a>—سے سمجھا جائے، اور دوم یہ کہ عملی علاج میں مریض کی حفاظت اور جدید طبی معیارات کو ہمیشہ مقدم رکھا جائے۔</p>

      <h2>12. یونی تب پر متعلقہ تحقیقی مضامین (Related UniTib Research)</h2>
      <p>قانونِ مفرد اعضاء اور اس سے جڑی تحریکات و ادویہ کو گہرائی سے سمجھنے کے لیے یونی تب کے درج ذیل مستند صفحات کا مطالعہ کریں:</p>
      <ul>
        <li><a href="https://www.unitib.com/p/hakeem-sabir-multani.html">حکیم دوست محمد صابر ملتانی: سوانح، علمی خدمات اور نظریۂ مفرد اعضاء</a></li>
        <li><a href="https://www.unitib.com/2025/01/blog-post_23.html">اعصابی عضلاتی تحریک: علامات، نبض، قارورہ اور نظریاتی تشریح</a></li>
        <li><a href="https://www.unitib.com/2025/01/blog-post.html">اعصابی عضلاتی محرک: اجزاء، تیاری اور اصولِ استعمال</a></li>
        <li><a href="https://www.unitib.com/2025/06/kidney-remedy.html">گرم خشک (صفراوی) مزاج اور گردوں کی حفاظت کا تحقیقی جائزہ</a></li>
      </ul>

      <h2>13. اکثر پوچھے جانے والے سوالات (Frequently Asked Questions)</h2>
      <h3>1. قانونِ مفرد اعضاء کے بانی کون ہیں؟</h3>
      <p>قانونِ مفرد اعضاء کے بانی و مدون برصغیر کے معروف طبیب حکیم انقلاب دوست محمد صابر ملتانیؒ ہیں، جنہوں نے بیسویں صدی میں کیفیات و اخلاط کو اعصابی، عضلاتی اور غدی نظاموں کے تحت منظم کیا۔</p>

      <h3>2. قانونِ مفرد اعضاء میں کل کتنی تحریکات ہوتی ہیں؟</h3>
      <p>اس نظام میں تین بنیادی مراکز (اعصاب، عضلات، غدد) کے باہمی ربط سے کل چھ تحریکات (شش تحریکات) بیان کی جاتی ہیں: اعصابی عضلاتی، اعصابی غدی، عضلاتی اعصابی، عضلاتی غدی، غدی عضلاتی اور غدی اعصابی۔</p>

      <h3>3. قانونِ مفرد اعضاء میں مفرد عضو سے کیا مراد ہے؟</h3>
      <p>اس نظریے میں مفرد عضو سے مراد جسم کا کوئی ایک ظاہری حصہ نہیں بلکہ اعصابی، عضلاتی یا غدی بافتوں کا وہ غالب فعلی نظام ہے جو پورے جسم کے افعال اور کیفیات پر اثر انداز ہوتا ہے۔</p>

      <h3>4. طبِ یونانی اور قانونِ مفرد اعضاء میں کیا تعلق ہے؟</h3>
      <p>قانونِ مفرد اعضاء طبِ یونانی ہی کی ایک تجدیدی تعبیر ہے جو قدیم کیفیاتِ اربعہ (حرارت، برودت، رطوبت، یبوست) اور اخلاط کو عصری فعلی نظاموں سے مربوط کر کے تشخیص کو آسان بناتی ہے۔</p>

      <h3>5. قانونِ مفرد اعضاء میں تشخیص کیسے کی جاتی ہے؟</h3>
      <p>معالج مریض کی علامات، نبض کی حرکت و کیفیت، قارورہ (پیشاب کے رنگ و قوام)، بھوک، نیند، موسمی اثرات اور غذائی عادات کے مجموعی جائزے سے غالب تحریک کی نشان دہی کرتا ہے۔</p>

      <h3>6. قانونِ مفرد اعضاء سیکھنے کے لیے مستند کتب کون سی ہیں؟</h3>
      <p>اس فن کی بنیادی اور مستند کتب میں حکیم صابر ملتانی کی کلیات تحقیقات صابر ملتانی (حصہ اول و دوم)، تحقیقات المجربات، اور حکیم محمد شریف دنیا پوری کی کلیاتِ قانون مفرد اعضاء شامل ہیں۔</p>

      <h3>7. کیا قانونِ مفرد اعضاء کی ادویات بغیر معالج کے استعمال کی جا سکتی ہیں؟</h3>
      <p>نہیں، کیونکہ تحریک، تسکین اور تحلیل کی درست تشخیص کیے بغیر غلط مزاج کی دوا یا محرک استعمال کرنے سے علامات بگڑ سکتی ہیں؛ اس لیے مستند طبیب کا مشورہ ضروری ہے۔</p>

      <section id="references" aria-label="حوالہ جات">
        <h2>14. حوالہ جات و مستند مصادر (References)</h2>
        <ol>
          <li>صابر ملتانی، حکیم دوست محمد۔ <a href="https://archive.org/details/kulyat-tahqeeqat-sabir-multani-part-1" rel="noopener noreferrer" target="_blank"><em>کلیات تحقیقات صابر ملتانی، حصہ اول</em></a>۔ مرکزی دفتر نظریہ مفرد اعضاء، لاہور۔</li>
          <li>صابر ملتانی، حکیم دوست محمد۔ <a href="https://archive.org/details/20230824_20230824_1513" rel="noopener noreferrer" target="_blank"><em>کلیات تحقیقات صابر ملتانی، حصہ دوم</em></a>۔</li>
          <li>صابر ملتانی، حکیم دوست محمد۔ <a href="https://books.sulemani.com.pk/kutab-nazrya-mufrid-aza/hakeem-hazrat-dost-muhammad-sabir-multani/tehqiqat-almujarbat/" rel="nofollow noopener noreferrer" target="_blank"><em>تحقیقات المجربات</em></a>۔ مرکزی دفتر نظریہ مفرد اعضاء، لاہور۔</li>
          <li>دنیا پوری، حکیم محمد شریف۔ <a href="https://archive.org/details/20200705_20200705_1445" rel="noopener noreferrer" target="_blank"><em>کلیات قانون مفرد اعضاء</em></a>۔ قانونِ مفرد اعضاء کی شرح و تدریس پر مبنی کتاب۔</li>
          <li><a href="https://www.unitib.com/p/hakeem-sabir-multani.html">حکیم دوست محمد صابر ملتانی: سوانح اور طبی خدمات</a>۔ UniTib۔</li>
          <li>World Health Organization. <a href="https://www.who.int/publications/i/item/9789240113176" rel="noopener noreferrer" target="_blank"><em>Global Traditional Medicine Strategy 2025–2034</em></a>۔ 2025۔</li>
        </ol>
      </section>
    </section>
  </article>

  <aside dir="rtl" id="about-author" lang="ur">
    <img alt="مصنف جی ایم لطیف زادے" decoding="async" height="120" loading="lazy" src="https://blogger.googleusercontent.com/img/a/AVvXsEg40W5idMwde4rOV7YAfqdAJZzv1_2sHWZXBpuYu3YLihwO8Gkm9wezyj4qhxoVehoBTX6fshXVrzvHXfUqYrCcwSm2t1pJlzToHd0oVj_XAlDa2wPNyWxprqDbVb0D-sgqIGXdxnc2NNFMvmh8KP9cDOrPapFwbPHZbx_-BmuFaVH09GHsVzo7PRyqI3g=rw" width="120" />
    <div>
      <p><strong>مصنف کے بارے میں</strong></p>
      <h3><a href="https://www.unitib.com/p/gm-latifzadeh.html" rel="author">لطیف زادے</a></h3>
      <p>جی ایم لطیف زادے، UniTib کے شریک بانی اور مصنف ہیں۔ وہ ہیلتھ سرٹ ایجوکیشن سے قدرتی طب و جڑی بوٹیوں اور کلینیکل غذائیت کی پیشہ ورانہ اسناد رکھتے ہیں، جبکہ شانتی مکان آیورویدک ویلنس سنٹر سے آیورویدک ادویاتی پودوں کی تربیت بھی حاصل کر چکے ہیں۔ ان کی پیشہ ورانہ دلچسپی نیچروپیتھی، جڑی بوٹیوں، غذائیت اور آیورویدک ادویاتی پودوں کے ذمہ دارانہ اور تعلیمی مطالعے پر مرکوز ہے۔</p>
    </div>
  </aside>
</main>

<script type="application/ld+json">
{{
  "@context": "https://schema.org",
  "@graph": [
    {{
      "@type": "WebPage",
      "@id": "https://www.unitib.com/2025/11/simple-organopathic-law.html#webpage",
      "url": "https://www.unitib.com/2025/11/simple-organopathic-law.html",
      "name": "{TITLE_STR}",
      "description": "{SEARCH_DESC}",
      "inLanguage": "ur",
      "datePublished": "2025-11-18T00:00:00+05:00",
      "dateModified": "2026-12-05T10:30:00+05:00",
      "lastReviewed": "2026-12-05",
      "primaryImageOfPage": {{
        "@id": "https://www.unitib.com/2025/11/simple-organopathic-law.html#primaryimage"
      }},
      "mainEntity": {{
        "@id": "https://www.unitib.com/2025/11/simple-organopathic-law.html#article"
      }},
      "isPartOf": {{
        "@id": "https://www.unitib.com/#website"
      }}
    }},
    {{
      "@type": "Article",
      "@id": "https://www.unitib.com/2025/11/simple-organopathic-law.html#article",
      "mainEntityOfPage": {{
        "@id": "https://www.unitib.com/2025/11/simple-organopathic-law.html#webpage"
      }},
      "headline": "قانونِ مفرد اعضاء: اعصاب، عضلات، غدد، شش تحریکات اور مزاج کا روایتی طبی نظریہ",
      "alternativeHeadline": "Simple Organopathic Law: Complete Guide to Qanoon Mufrad Aza",
      "description": "{SEARCH_DESC}",
      "inLanguage": "ur",
      "datePublished": "2025-11-18T00:00:00+05:00",
      "dateModified": "2026-12-05T10:30:00+05:00",
      "articleSection": "طب یونانی اور قانون مفرد اعضاء",
      "keywords": [
        "قانون مفرد اعضاء",
        "نظریہ مفرد اعضاء",
        "حکیم دوست محمد صابر ملتانی",
        "طب صابر",
        "شش تحریکات",
        "اعصاب عضلات غدد",
        "امزجہ اور اخلاط",
        "Simple Organopathic Law",
        "Qanoon Mufrad Aza"
      ],
      "image": {{
        "@id": "https://www.unitib.com/2025/11/simple-organopathic-law.html#primaryimage"
      }},
      "author": {{
        "@id": "https://www.unitib.com/p/gm-latifzadeh.html#person"
      }},
      "publisher": {{
        "@id": "https://www.unitib.com/#organization"
      }},
      "about": {{
        "@id": "https://www.unitib.com/2025/11/simple-organopathic-law.html#definedterm"
      }},
      "citation": [
        "https://archive.org/details/kulyat-tahqeeqat-sabir-multani-part-1",
        "https://archive.org/details/20230824_20230824_1513",
        "https://books.sulemani.com.pk/kutab-nazrya-mufrid-aza/hakeem-hazrat-dost-muhammad-sabir-multani/tehqiqat-almujarbat/",
        "https://archive.org/details/20200705_20200705_1445",
        "https://www.who.int/publications/i/item/9789240113176"
      ]
    }},
    {{
      "@type": "FAQPage",
      "@id": "https://www.unitib.com/2025/11/simple-organopathic-law.html#faq",
      "mainEntity": [
        {{
          "@type": "Question",
          "name": "قانونِ مفرد اعضاء کے بانی کون ہیں؟",
          "acceptedAnswer": {{
            "@type": "Answer",
            "text": "قانونِ مفرد اعضاء کے بانی و مدون برصغیر کے معروف طبیب حکیم انقلاب دوست محمد صابر ملتانیؒ ہیں، جنہوں نے بیسویں صدی میں کیفیات و اخلاط کو اعصابی، عضلاتی اور غدی نظاموں کے تحت منظم کیا۔"
          }}
        }},
        {{
          "@type": "Question",
          "name": "قانونِ مفرد اعضاء میں کل کتنی تحریکات ہوتی ہیں؟",
          "acceptedAnswer": {{
            "@type": "Answer",
            "text": "اس نظام میں تین بنیادی مراکز (اعصاب، عضلات، غدد) کے باہمی ربط سے کل چھ تحریکات (شش تحریکات) بیان کی جاتی ہیں: اعصابی عضلاتی، اعصابی غدی، عضلاتی اعصابی، عضلاتی غدی، غدی عضلاتی اور غدی اعصابی۔"
          }}
        }},
        {{
          "@type": "Question",
          "name": "قانونِ مفرد اعضاء میں مفرد عضو سے کیا مراد ہے؟",
          "acceptedAnswer": {{
            "@type": "Answer",
            "text": "اس نظریے میں مفرد عضو سے مراد جسم کا کوئی ایک ظاہری حصہ نہیں بلکہ اعصابی، عضلاتی یا غدی بافتوں کا وہ غالب فعلی نظام ہے جو پورے جسم کے افعال اور کیفیات پر اثر انداز ہوتا ہے۔"
          }}
        }},
        {{
          "@type": "Question",
          "name": "طبِ یونانی اور قانونِ مفرد اعضاء میں کیا تعلق ہے؟",
          "acceptedAnswer": {{
            "@type": "Answer",
            "text": "قانونِ مفرد اعضاء طبِ یونانی ہی کی ایک تجدیدی تعبیر ہے جو قدیم کیفیاتِ اربعہ (حرارت، برودت، رطوبت، یبوست) اور اخلاط کو عصری فعلی نظاموں سے مربوط کر کے تشخیص کو آسان بناتی ہے۔"
          }}
        }},
        {{
          "@type": "Question",
          "name": "قانونِ مفرد اعضاء میں تشخیص کیسے کی جاتی ہے؟",
          "acceptedAnswer": {{
            "@type": "Answer",
            "text": "معالج مریض کی علامات، نبض کی حرکت و کیفیت، قارورہ (پیشاب کے رنگ و قوام)، بھوک، نیند، موسمی اثرات اور غذائی عادات کے مجموعی جائزے سے غالب تحریک کی نشان دہی کرتا ہے۔"
          }}
        }},
        {{
          "@type": "Question",
          "name": "قانونِ مفرد اعضاء سیکھنے کے لیے مستند کتب کون سی ہیں؟",
          "acceptedAnswer": {{
            "@type": "Answer",
            "text": "اس فن کی بنیادی اور مستند کتب میں حکیم صابر ملتانی کی کلیات تحقیقات صابر ملتانی (حصہ اول و دوم)، تحقیقات المجربات، اور حکیم محمد شریف دنیا پوری کی کلیاتِ قانون مفرد اعضاء شامل ہیں۔"
          }}
        }},
        {{
          "@type": "Question",
          "name": "کیا قانونِ مفرد اعضاء کی ادویات بغیر معالج کے استعمال کی جا سکتی ہیں؟",
          "acceptedAnswer": {{
            "@type": "Answer",
            "text": "نہیں، کیونکہ تحریک، تسکین اور تحلیل کی درست تشخیص کیے بغیر غلط مزاج کی دوا یا محرک استعمال کرنے سے علامات بگڑ سکتی ہیں؛ اس لیے مستند طبیب کا مشورہ ضروری ہے۔"
          }}
        }}
      ]
    }},
    {{
      "@type": "DefinedTerm",
      "@id": "https://www.unitib.com/2025/11/simple-organopathic-law.html#definedterm",
      "name": "قانون مفرد اعضاء",
      "alternateName": ["نظریہ مفرد اعضاء", "طب صابر", "Qanoon Mufrad Aza", "Simple Organopathic Law"],
      "description": "حکیم دوست محمد صابر ملتانی سے منسوب ایک روایتی طبی نظریہ جو جسمانی افعال کو اعصابی، عضلاتی اور غدی نظاموں اور ان کی فعلی کیفیات کے ذریعے بیان کرتا ہے۔",
      "inDefinedTermSet": "طب یونانی اور قانون مفرد اعضاء"
    }},
    {{
      "@type": "ImageObject",
      "@id": "https://www.unitib.com/2025/11/simple-organopathic-law.html#primaryimage",
      "url": "{HERO_IMG}",
      "contentUrl": "{HERO_IMG}",
      "width": 512,
      "height": 435,
      "caption": "قانون مفرد اعضاء کے بنیادی تصورات"
    }},
    {{
      "@type": "Person",
      "@id": "https://www.unitib.com/p/gm-latifzadeh.html#person",
      "name": "GM Latifzadeh",
      "alternateName": "Latifzadeh",
      "url": "https://www.unitib.com/p/gm-latifzadeh.html",
      "image": "https://blogger.googleusercontent.com/img/a/AVvXsEg40W5idMwde4rOV7YAfqdAJZzv1_2sHWZXBpuYu3YLihwO8Gkm9wezyj4qhxoVehoBTX6fshXVrzvHXfUqYrCcwSm2t1pJlzToHd0oVj_XAlDa2wPNyWxprqDbVb0D-sgqIGXdxnc2NNFMvmh8KP9cDOrPapFwbPHZbx_-BmuFaVH09GHsVzo7PRyqI3g=rw",
      "jobTitle": "Natural Health Author and UniTib Co-founder",
      "sameAs": [
        "https://www.linkedin.com/in/ghulam-latifzadeh-5472b823b/"
      ]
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

html_p1 = os.path.join(BASE_DIR, f"{STAMP}.html")
html_p2 = os.path.join(BASE_DIR, "UniTib_Qanoon_Mufrad_Aza_Blogger_HTML.html")
for p in [html_p1, html_p2]:
    with open(p, "w", encoding="utf-8") as f:
        f.write(HTML_BODY.strip() + "\n")

# Build DOCX
def is_predominantly_english(text):
    clean = re.sub(r'[\s\d\W_]+', '', text)
    if not clean:
        return False
    return (len(re.findall(r'[a-zA-Z]', clean)) / len(clean)) > 0.55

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

def apply_p_fmt(p, alignment="justify", line_dxa=240, before=0, after=4, keep_next=False):
    pPr = p._p.get_or_add_pPr()
    if alignment == "right":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif alignment == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif alignment == "left":
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pPr.append(parse_xml(f'<w:spacing {nsdecls("w")} w:before="{int(before*20)}" w:after="{int(after*20)}" w:line="{line_dxa}" w:lineRule="auto"/>'))
    if keep_next:
        pPr.append(parse_xml(f'<w:keepNext {nsdecls("w")}/>'))

def process_inline(p, elem, size=14, bold=False, italic=False, color=(33,33,33)):
    for item in elem.contents:
        if isinstance(item, str):
            t = str(item)
            if not t: continue
            for tok in re.split(r'([A-Za-z0-9\s\.,;:/\-\(\)\[\]–—%&<>="]+)', t):
                if not tok: continue
                r = p.add_run(tok)
                if is_predominantly_english(tok):
                    set_run_font(r, "Calibri", size-2, bold, italic, color, False)
                else:
                    set_run_font(r, "Jameel Noori Nastaleeq", size, bold, italic, color, True)
        else:
            tn = item.name.lower() if item.name else ""
            if tn == "br": continue
            process_inline(p, item, size, bold or tn in ["strong","b","th"], italic or tn in ["em","i"], (27,94,32) if tn=="a" else color)

def add_heading_bilingual(p, text, pt=18, color=(27,94,32)):
    m = re.search(r'\((.*?)\)', text)
    if m:
        ep = m.group(0)
        up = text.replace(ep, "").strip()
        ru = p.add_run(up + " ")
        set_run_font(ru, "Jameel Noori Nastaleeq", pt, True, False, color, True)
        re_run = p.add_run(ep)
        set_run_font(re_run, "Calibri", pt-4, True, False, (70,70,70), False)
    else:
        r = p.add_run(text)
        set_run_font(r, "Jameel Noori Nastaleeq", pt, True, False, color, True)

doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Inches(8.27), Inches(11.69)
sec.top_margin = sec.bottom_margin = sec.left_margin = sec.right_margin = Inches(0.75)
sec.different_first_page_header_footer = True
sec._sectPr.append(parse_xml(f'<w:bidi {nsdecls("w")}/>'))

# Header / Footer
hp = sec.header.paragraphs[0]
apply_p_fmt(hp, "justify", 240, 0, 4)
hp._p.get_or_add_pPr().append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="4" w:color="2E7D32"/></w:pBdr>'))
set_run_font(hp.add_run("UniTib.Com"), "Calibri", 10, True, False, (46,125,50), False)
hp.add_run("\t\t")
set_run_font(hp.add_run("قانونِ مفرد اعضاء (Simple Organopathic Law)"), "Jameel Noori Nastaleeq", 12, True, False, (46,125,50), True)

fp = sec.footer.paragraphs[0]
apply_p_fmt(fp, "justify", 240, 4, 0)
set_run_font(fp.add_run("UniTib.com — علمی و طبی تحقیقی سیریز"), "Jameel Noori Nastaleeq", 10, False, False, (100,100,100), True)
fp.add_run("\t\t")
set_run_font(fp.add_run("صفحہ "), "Jameel Noori Nastaleeq", 10, False, False, (100,100,100), True)
fp._p.append(parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls('w')))

# Title
pt_main = doc.add_paragraph()
apply_p_fmt(pt_main, "center", 240, 6, 4)
add_heading_bilingual(pt_main, "قانونِ مفرد اعضاء (Simple Organopathic Law)", 22, (27,94,32))

soup = BeautifulSoup(HTML_BODY, "html.parser")
main_tag = soup.find("main")
target_tags = ["h2", "h3", "p", "table", "ul", "ol", "div"]
elems = []
for ch in main_tag.descendants:
    if ch.name in target_tags:
        if ch.name == "div" and "separator" not in ch.get("class", []): continue
        if ch.parent.name in ["p","li","td","th"] and ch.name == "p": continue
        if ch not in elems: elems.append(ch)

for el in elems:
    tn = el.name.lower()
    if tn == "h2":
        p = doc.add_paragraph()
        apply_p_fmt(p, "right", 240, 10, 4, True)
        add_heading_bilingual(p, el.get_text().strip(), 17, (27,94,32))
    elif tn == "h3":
        p = doc.add_paragraph()
        apply_p_fmt(p, "right", 240, 8, 3, True)
        add_heading_bilingual(p, el.get_text().strip(), 15, (46,125,50))
    elif tn == "p":
        if not el.get_text().strip(): continue
        p = doc.add_paragraph()
        apply_p_fmt(p, "justify", 240, 0, 4)
        process_inline(p, el, 14)
    elif tn in ["ul", "ol"]:
        for li in el.find_all("li", recursive=False):
            p = doc.add_paragraph()
            apply_p_fmt(p, "justify", 240, 0, 3)
            set_run_font(p.add_run("•  "), "Calibri", 14, True, False, (27,94,32), False)
            process_inline(p, li, 14)
    elif tn == "table":
        rows = el.find_all("tr")
        if not rows: continue
        cols = max(len(r.find_all(["th","td"])) for r in rows)
        tbl = doc.add_table(rows=len(rows), cols=cols)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl._tbl.tblPr.append(parse_xml(f'<w:bidiVisual {nsdecls("w")}/>'))
        for ri, row in enumerate(rows):
            cells = row.find_all(["th","td"])
            is_h = (ri == 0 and bool(row.find("th")))
            for ci, cell in enumerate(cells):
                dc = tbl.cell(ri, ci)
                dc._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{"1B5E20" if is_h else ("F1F8E9" if ri%2==1 else "FFFFFF")}"/>'))
                pc = dc.paragraphs[0]
                pc.text = ""
                al = "left" if is_predominantly_english(cell.get_text().strip()) else "right"
                apply_p_fmt(pc, al, 240, 1, 1)
                process_inline(pc, cell, 12 if is_h else 11, is_h, False, (255,255,255) if is_h else (33,33,33))
        doc.add_paragraph()
    elif tn == "div" and "separator" in el.get("class", []):
        img = el.find("img")
        if img and "qanoon_mufrad_aza_6_tahreekat_diagram.png" in img.get("src", "") and os.path.exists(DIAGRAM_LOCAL):
            p = doc.add_paragraph()
            apply_p_fmt(p, "center", 240, 6, 2)
            p.add_run().add_picture(DIAGRAM_LOCAL, width=Inches(6.2))
        em = el.find("em")
        if em:
            pc = doc.add_paragraph()
            apply_p_fmt(pc, "center", 240, 1, 6)
            process_inline(pc, em, 11, False, True, (100,100,100))

docx_p1 = os.path.join(BASE_DIR, f"{STAMP}.docx")
docx_p2 = os.path.join(BASE_DIR, "UniTib_Qanoon_Mufrad_Aza_Urdu_Article.docx")
doc.save(docx_p1)
doc.save(docx_p2)

# Word COM pass
try:
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    for dp in [docx_p1, docx_p2]:
        dcom = word.Documents.Open(os.path.abspath(dp))
        for p in dcom.Paragraphs:
            p.ReadingOrder = 0
            p.LineSpacingRule = 0
            if p.Alignment == 0: p.Alignment = 3
        dcom.Save()
        dcom.Close()
    word.Quit()
except Exception as e:
    print("COM note:", e)

# Audit Parity & SEO Info
html_words = len(soup.get_text().split())
docx_words = sum(len(p.text.replace("•", "").strip().split()) for p in doc.paragraphs) + sum(len(c.text.split()) for t in doc.tables for r in t.rows for c in r.cells)
parity = min(html_words, docx_words) / max(html_words, docx_words) * 100.0

info_txt = f"""1. Suggested Slug: simple-organopathic-law.html (EXISTING URL — UPGRADE IN PLACE)
2. Keywords Comma Separated (<200 chars): {LABELS_STR}
3. Title ({len(TITLE_STR)} chars): {TITLE_STR}
4. Search Description ({len(SEARCH_DESC)} chars): {SEARCH_DESC}
5. Word Count Report: HTML = {html_words} words | DOCX = {docx_words} words | Parity = {parity:.2f}%
6. Style Tags Count: {len(soup.find_all('style'))} (Target: 0)
7. SEO Keyword Counts:
   a. قانونِ مفرد اعضاء / قانون مفرد اعضاء : {soup.get_text().count('مفرد اعضاء')}
   b. صابر ملتانی : {soup.get_text().count('صابر ملتانی')}
   c. اعصابی : {soup.get_text().count('اعصابی')}
   d. عضلاتی : {soup.get_text().count('عضلاتی')}
   e. غدی : {soup.get_text().count('غدی')}
8. Images URL:
   - Hero (Existing Blogger): {HERO_IMG}
   - 6-Tahreekat Diagram (Upload to Archive.org): {DIAGRAM_ARCHIVE_URL}
"""
with open(os.path.join(BASE_DIR, f"{STAMP}.txt"), "w", encoding="utf-8") as f:
    f.write(info_txt)

snippets = """=== READY-TO-PASTE INBOUND INTERNAL LINKS TO simple-organopathic-law.html ===

1. Paste inside https://www.unitib.com/2025/01/blog-post_23.html (اعصابی عضلاتی تحریک):
<p>مزید تفصیل کے لیے <a href="https://www.unitib.com/2025/11/simple-organopathic-law.html">قانونِ مفرد اعضاء (Simple Organopathic Law)</a> کے بنیادی اصول اور شش تحریکات کا مکمل تعارف ملاحظہ فرمائیں۔</p>

2. Paste inside https://www.unitib.com/p/hakeem-sabir-multani.html (حکیم دوست محمد صابر ملتانی):
<p>حکیم صابر ملتانیؒ کے پیش کردہ طبی نظام کی مکمل علمی و تشخیصی تفصیل جاننے کے لیے <a href="https://www.unitib.com/2025/11/simple-organopathic-law.html">قانونِ مفرد اعضاء</a> کا جامع مضمون پڑھیں۔</p>

3. Paste inside https://www.unitib.com/2025/01/blog-post.html (اعصابی عضلاتی محرک):
<p>اس مرکب کے نظریاتی پس منظر کے لیے <a href="https://www.unitib.com/2025/11/simple-organopathic-law.html">قانونِ مفرد اعضاء کے بنیادی اصول</a> ملاحظہ کریں۔</p>
"""
with open(os.path.join(BASE_DIR, "Internal_Link_Snippets.txt"), "w", encoding="utf-8") as f:
    f.write(snippets)

print(f"HTML Words: {html_words} | DOCX Words: {docx_words} | Parity: {parity:.2f}%")
print("Style tags:", len(soup.find_all('style')))
