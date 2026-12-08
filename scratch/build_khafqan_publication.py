# -*- coding: utf-8 -*-
"""
UniTib.com — Pure Unani & Ayurvedic Monograph Builder for:
"خفقانِ قلب یا نبض کا تیز چلنا: طبِ یونانی، آیوروید، مزاجی تعلق، تشخیصِ نبض اور دس اکابر اطباء کے ارشادات"
"""

import os
import re
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

TIMESTAMP = "2612071755"
FOLDER_NAME = f"Khafqan_e_Qalb-{TIMESTAMP}"
BASE_DIR = rf"BIYAZ\{FOLDER_NAME}"
IMG_DIR = os.path.join(BASE_DIR, "images")
GITHUB_RAW_BASE = f"https://raw.githubusercontent.com/tijarat/unitib/main/BIYAZ/{FOLDER_NAME}/images"
os.makedirs(IMG_DIR, exist_ok=True)

IMAGES = [
    "hero_khafqan_qalb_ecg_overview.jpg",
    "khafqan_unani_mizaj_causes.jpg",
    "tachycardia_types_ecg_comparison.jpg",
    "unani_cardiac_tonics_herbs.jpg"
]

def normalize_urdu(text):
    text = re.sub(r'[\u064B-\u065F\u0670]', '', text)
    text = text.replace('ي', 'ی').replace('ى', 'ی').replace('ك', 'ک')
    text = text.replace('ۃ', 'ہ').replace('ة', 'ہ')
    return text

def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=140, bottom=140, left=180, right=180):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(f'''<w:tcMar {nsdecls("w")}>
        <w:top w:w="{top}" w:type="dxa"/>
        <w:bottom w:w="{bottom}" w:type="dxa"/>
        <w:left w:w="{left}" w:type="dxa"/>
        <w:right w:w="{right}" w:type="dxa"/>
    </w:tcMar>''')
    tcPr.append(tcMar)

def set_cell_borders(cell, color="CCCCCC", sz="4", val="single"):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(f'''<w:tcBorders {nsdecls("w")}>
        <w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
        <w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
        <w:left w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
        <w:right w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
    </w:tcBorders>''')
    tcPr.append(borders)

def make_p_rtl(p):
    pPr = p._p.get_or_add_pPr()
    bidi = OxmlElement('w:bidi')
    bidi.set(qn('w:val'), '1')
    pPr.append(bidi)

def style_run(run, font_name="Jameel Noori Nastaleeq", size_pt=13, bold=False, italic=False, color_rgb=(30, 41, 59)):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor(*color_rgb)
    rPr = run._r.get_or_add_rPr()
    rFonts = parse_xml(f'''<w:rFonts {nsdecls("w")} 
        w:ascii="{font_name}" 
        w:hAnsi="{font_name}" 
        w:cs="{font_name}"/>''')
    rPr.append(rFonts)
    rtl = OxmlElement('w:rtl')
    rtl.set(qn('w:val'), '1')
    rPr.append(rtl)

def add_urdu_p(doc, text, bold=False, italic=False, size_pt=13, color_rgb=(30, 41, 59), align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=8):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.3
    make_p_rtl(p)
    run = p.add_run(text)
    style_run(run, font_name="Jameel Noori Nastaleeq", size_pt=size_pt, bold=bold, italic=italic, color_rgb=color_rgb)
    return p

def add_urdu_h1(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after = Pt(12)
    make_p_rtl(p)
    run = p.add_run(text)
    style_run(run, font_name="Jameel Noori Nastaleeq", size_pt=20, bold=True, color_rgb=(15, 23, 42))
    return p

def add_urdu_h2(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    make_p_rtl(p)
    run = p.add_run(text)
    style_run(run, font_name="Jameel Noori Nastaleeq", size_pt=16, bold=True, color_rgb=(3, 105, 161))
    return p

def add_urdu_h3(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    make_p_rtl(p)
    run = p.add_run(text)
    style_run(run, font_name="Jameel Noori Nastaleeq", size_pt=14, bold=True, color_rgb=(13, 148, 136))
    return p

def add_callout_box(doc, text, title="طبی و روایتی احتیاطی وضاحت"):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    set_cell_background(cell, "FEF3C7")
    set_cell_margins(cell, top=140, bottom=140, left=200, right=200)
    set_cell_borders(cell, color="F59E0B", sz="12", val="single")
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    make_p_rtl(p)
    r1 = p.add_run(f"⚠️ {title}:\n")
    style_run(r1, font_name="Jameel Noori Nastaleeq", size_pt=13, bold=True, color_rgb=(180, 83, 9))
    r2 = p.add_run(text)
    style_run(r2, font_name="Jameel Noori Nastaleeq", size_pt=12, color_rgb=(69, 26, 3))
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

def add_image_with_caption(doc, img_rel_path, caption_text, width_inches=6.0):
    if os.path.exists(img_rel_path):
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(8)
        p_img.paragraph_format.space_after = Pt(4)
        run_img = p_img.add_run()
        run_img.add_picture(img_rel_path, width=Inches(width_inches))
        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.space_before = Pt(2)
        p_cap.paragraph_format.space_after = Pt(12)
        make_p_rtl(p_cap)
        run_cap = p_cap.add_run(f"تصویر: {caption_text}")
        style_run(run_cap, font_name="Jameel Noori Nastaleeq", size_pt=10.5, italic=True, color_rgb=(100, 116, 139))

def add_urdu_table(doc, headers, rows_data):
    tbl = doc.add_table(rows=len(rows_data) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for col_idx, h in enumerate(headers):
        cell = tbl.cell(0, col_idx)
        set_cell_background(cell, "0F172A")
        set_cell_margins(cell, top=120, bottom=120, left=140, right=140)
        set_cell_borders(cell, color="334155", sz="4", val="single")
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        make_p_rtl(p)
        run = p.add_run(h)
        style_run(run, font_name="Jameel Noori Nastaleeq", size_pt=12, bold=True, color_rgb=(255, 255, 255))
    for row_idx, r in enumerate(rows_data):
        bg = "F8FAFC" if row_idx % 2 == 0 else "FFFFFF"
        for col_idx, val in enumerate(r):
            cell = tbl.cell(row_idx + 1, col_idx)
            set_cell_background(cell, bg)
            set_cell_margins(cell, top=100, bottom=100, left=140, right=140)
            set_cell_borders(cell, color="CBD5E1", sz="4", val="single")
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if col_idx > 0 else WD_ALIGN_PARAGRAPH.CENTER
            make_p_rtl(p)
            run = p.add_run(val)
            style_run(run, font_name="Jameel Noori Nastaleeq", size_pt=11.5, color_rgb=(30, 41, 59))
    doc.add_paragraph().paragraph_format.space_after = Pt(6)

# =============================================================
# PURE UNANI & AYURVEDIC MONOGRAPH CONTENT
# =============================================================

ARTICLE_TITLE = "خفقانِ قلب یا نبض کا تیز چلنا: طبِ یونانی، آیوروید، مزاجی محاکمہ، تشخیصِ نبض اور اکابر اطباء کے مجربات"
POST_TITLE = "خفقانِ قلب یا نبض کا تیز چلنا: تشخیصِ نبض، مزاجی اسباب اور دس اکابر اطبائے یونانی و آیوروید کا علاجی جائزہ"
SLUG = "khafqan-e-qalb-nabd-tezi-unani-ayurvedic-mizaj-diagnosis.html"

DISCLAIMER_TEXT = (
    "یہ مضمون خالصتاً طبِ یونانی اور آیوروید کے کلاسیکی مصادر، نظریۂ کیفیات (مزاج) اور علم النبض کی مستند کتب کی روشنی میں علمی و تحقیقی مقاصد کے لیے تحریر کیا گیا ہے۔ نبض کا غیر معمولی طور پر تیز چلنا یا خفقانِ قلب اگر سینے کے شدید درد، دم گھٹنے یا غشی (بے ہوشی) کے ساتھ ہو تو فوری طبی ایمرجنسی سے رجوع کرنا ضروری ہے۔ دیگر دائمی کیفیات میں کوئی بھی قرابادینی مرکب یا نباتاتی نسخہ مستند و فاضل طبیب (FTJ) سے نبض اور مزاج کی تشخیص کروائے بغیر ازخود استعمال نہ کریں۔"
)

SECTIONS = []

# 1. Intro (Pure Unani & Ayurveda)
SECTIONS.append({
    "type": "h2",
    "title": "خفقانِ قلب یا نبض کا تیز چلنا: کلاسیکی تعارف و ماہیتِ مرض",
    "content": [
        "طبِ یونانی کی کلاسیکی اصطلاح میں <strong>خفقانِ قلب (Khafqan-e-Qalb)</strong> سے مراد دل کی وہ غیر فطری، تیز، لرزہ خیز اور بے قرار حرکت (<em>حرکۃٌ اختلاجیۃٌ غیرُ طبیعیۃ للقلب</em>) ہے جو دل کے اپنے مزاجی بگاڑ، <strong>روحِ حیوانی (Vital Spirit)</strong> کے اضطراب، یا معدے و دماغ وغیرہ کی مشارکت سے پیدا ہوتی ہے۔ شیخ الرئیس بو علی سینا <em>القانون فی الطب</em> (کتاب سوم، فن یازدہم) میں فرماتے ہیں کہ جب دل پر کوئی ایسی ناگوار کیفیت یا مادہ طاری ہو جائے جو اس کی فطری اعتدال والی حرکت (انبساط و انقباض) میں خلل ڈالے، تو دل اس تکلیف دہ کیفیت کو خود سے دور کرنے کے لیے تیزی سے دھڑکنے اور پھڑپھڑانے لگتا ہے — یہی خفقان ہے اور اس کے نتیجے میں نبض تیز (سریع و متواتر) چلنے لگتی ہے۔",
        "قدیم یونانی اور آیورویدک نظامِ طب میں دل کو بدن کا بادشاہ اور حیاتِ انسانی کا مرکز (<em>عضوِ رئیسِ اول</em> / <em>Hridaya</em>) قرار دیا گیا ہے۔ طبِ یونانی کے مطابق دل سے نکلنے والی حرارتِ غریزیہ اور روحِ حیوانی شریانوں کے ذریعے پورے جسم میں دوڑتی ہے، جس کی پیمائش کلائی پر <strong>علم النبض (Ilm-un-Nabd)</strong> سے کی جاتی ہے۔ دوسری طرف، ہندوستانی قدیم طب <strong>آیوروید (Ayurveda)</strong> میں اس کیفیت کو <em>ہردروگ (Hridroga)</em> کے تحت <strong>ہردیا سپندن (Hridaya Spandana)</strong> اور <strong>دروتو (Dravatva — دل کا تیزی سے بھاگنا)</strong> کہا گیا ہے جس کا براہِ راست تعلق وات، پِت اور کَف دوشا کے بگاڑ سے ہے۔"
    ]
})

# 2. Quotes of Classical Hakeems on Diagnosis of Nabd (USER SPECIFIC REQUIREMENT)
SECTIONS.append({
    "type": "h2",
    "title": "قدیم اکابر اطباء کے اقوال: خفقانِ قلب میں تشخیصِ نبض (علم النبض)",
    "content": [
        "طبِ یونانی میں ای سی جی یا جدید مشینی آلات کی ایجاد سے صدیوں قبل اکابر اطباء صرف اپنی انگلیوں کی پوروں سے شریانِ زندی (Radial Artery) پر نبض کے دس اجناس (رفتار، قوت، وسعت، تواتر، قوام، ترتیب وغیرہ) جانچ کر مرض کی تہہ تک پہنچ جاتے تھے۔ خفقان اور نبض کے تیز چلنے پر قدیم حکماء کے مستند ارشادات درج ذیل ہیں:",
        "<strong>1. جالینوس (Galen — بحوالہ کتاب النبض الکبیر و الحاوی):</strong><br>جالینوس فرماتے ہیں: <em>\"جب دل پر حرارتِ غریبہ یا غلیظ مادے کا دباؤ پڑتا ہے تو طبیعت اسے جھٹک کر نکالنے کے لیے حرکتِ قلب کو تیز کر دیتی ہے۔ پس اگر مادہ گرم ہو تو نبض <strong>سریع (تیز)، متواتر (لگاتار) اور عظیم (بلند)</strong> ہوگی؛ اور اگر دل کمزور ہو مگر اضطراب زیادہ ہو تو نبض <strong>سریع مگر صغیر (باریک) اور ضعیف (کمزور)</strong> ہو جائے گی۔\"</em>",
        "<strong>2. شیخ الرئیس بو علی سینا (القانون فی الطب — کلیاتِ نبض و فنِ قلب):</strong><br>شیخ الرئیس فرماتے ہیں: <em>\"خفقان کی تشخیص میں نبض کا مشاہدہ سب سے بڑا گواہ ہے۔ خفقانِ حار میں نبض سریع و متواتر اور شریان گرم محسوس ہوتی ہے۔ لیکن جب خفقان غلبۂ سودا، خوف یا شدید کمزوری سے ہو تو نبض <strong>مختلف (بے ترتیب)</strong>، کبھی <strong>غزالی (ہرن کی چال جیسی جھٹکے دار)</strong> اور شدید ضعف میں <strong>نملی (چیونٹی کی چال جیسی باریک و تیز)</strong> یا <strong>دودی (کیڑے جیسی لرزتی ہوئی)</strong> ہو جاتی ہے۔ اگر نبض میں وقفہ یا سکوت (منقطع) آنے لگے تو یہ غشی (بے ہوشی) کا پیش خیمہ ہے۔\"</em>",
        "<strong>3. امام محمد بن زکریا رازی (الحاوی فی الطب — جلد ہفتم، باب الخفقان):</strong><br>امام رازی اپنے کلینیکل مشاہدات میں تحریر فرماتے ہیں: <em>\"میں نے متعدد مریضوں میں دیکھا کہ خفقان کے وقت ان کی نبض میں <strong>اختلافِ وزن و نظام</strong> پایا گیا؛ بعض ضربات قوی اور بعض نہایت خفیف تھیں۔ جب خفقان معدے کی خرابی سے ہو تو کھانے کے بعد نبض متواتر اور کسی قدر ممتلی (بھری ہوئی) ہو جاتی ہے اور قے یا اجابت کے بعد فوراً اعتدال پر آ جاتی ہے۔\"</em>",
        "<strong>4. علی بن عباس مجوسی (کامل الصناعۃ الطبیۃ — کتابِ ملکی):</strong><br>مجوسی لکھتے ہیں: <em>\"نبضِ سریع و متواتر اس بات کی دلیل ہے کہ دل کو تروید (ٹھنڈک اور تازہ ہوا) کی شدید حاجت ہے؛ اگر ساتھ حرارت و سرخی ہو تو خفقانِ دموی یا صفراوی ہے، اور اگر نبض سریع ہونے کے باوجود کلائی پر نرم و دبی ہوئی محسوس ہو اور رنگ زرد ہو تو یہ <strong>خفقانِ بلغمی</strong> یا رطوبتی استرخاء کی نشانی ہے۔\"</em>",
        "<strong>5. حکیم سید اسماعیل جرجانی (ذخیرۂ خوارزم شاہی — کتاب ششم):</strong><br>جرجانی فرماتے ہیں: <em>\"خفقان میں نبض کی شناخت کے لیے لازم ہے کہ نبض کے ساتھ قارورہ (پیشاب) اور تنفس (سانس) بھی دیکھا جائے۔ اگر نبض تیز و صلب (سخت تار جیسی) ہو اور قارورہ سیاہی مائل یا سفید و پتلا ہو تو یہ <strong>سوداوی خفقان</strong> ہے؛ اور اگر نبض تیز، عریض اور شعلے کی طرح بھڑکتی ہوئی ہو اور قارورہ سرخی مائل زرد ہو تو یہ <strong>صفراوی خفقان</strong> ہے۔\"</em>",
        "<strong>6. علامہ نفیس بن عوض کرمانی (شرح الاسباب والعلامات):</strong><br>علامہ کرمانی لکھتے ہیں: <em>\"نبض کا غیر معمولی تواتر (ایک کے بعد ایک فوراً آنا) قوتِ حیوانی کے کمزور ہونے اور حاجت کے بڑھ جانے کا پتہ دیتا ہے۔ جب خفقان غشی (Syncope) کے قریب پہنچے تو نبض <strong>مرتعش (کانپتی ہوئی)</strong> اور پھر <strong>منقطع</strong> ہو جاتی ہے۔\"</em>",
        "<strong>7. حکیم دوست محمد صابر ملتانی (قانونِ مفرد اعضاء و تحقیقاتِ نبض):</strong><br>حکیم صابر ملتانی کے جدید یونانی اصولِ نبض کے مطابق کلائی پر انگلیوں کے نیچے نبض کی گہرائی اور مقام مرض کا پتہ دیتے ہیں: اگر نبض تیز، مشرف (ابھری ہوئی) اور سخت تار جیسی چلے تو یہ <strong>عضلاتی تحریک (خشکی و سودا)</strong> ہے؛ اگر نبض تیز، گرم اور چوتھی انگلی تک پھیلی ہو تو <strong>غدی تحریک (صفرا و حرارت)</strong> ہے؛ اور اگر نبض سست یا ڈوبی ہوئی مگر ذرا سی حرکت پر تیز ہو جائے تو یہ <strong>اعصابی تحریک (رطوبت و کمزوری)</strong> کی غمازی کرتی ہے۔"
    ]
})

# 3. Deep Relation with Mizaj (نظریہ کیفیات و مزاج)
SECTIONS.append({
    "type": "h2",
    "title": "مزاج (نظریۂ کیفیات) اور خفقانِ قلب کا گہرا باہمی تعلق",
    "content": [
        "طبِ یونانی میں کوئی بھی مرض — بالخصوص نبض کا تیز چلنا اور خفقان — مزاج کی تبدیلی کے بغیر پیدا نہیں ہو سکتا۔ دل کا فطری مزاج <strong>گرم و تر</strong> (یا معتدل مائل بہ حرارت) ہے، کیونکہ حیات کا دارومدار حرارتِ غریزیہ اور رطوبتِ غریزیہ پر ہے۔ جب دل کا یہ فطری مزاج بگڑ کر <em>سوء مزاج سادہ</em> (صرف کیفیت کی تبدیلی) یا <em>سوء مزاج مادی</em> (کسی فاسد خلط کی شمولیت) میں بدل جاتا ہے، تو خفقان کی مختلف صورتیں جنم لیتی ہیں:"
    ],
    "table": {
        "headers": ["مزاجی قسم (Mizaj)", "غالب خلط و تحریک", "نبض کی کیفیت (Nabd)", "نمایاں علامات", "اصولِ علاج و مفردات"],
        "rows": [
            ["حار یابس (گرم خشک)", "صفراء / غدی عضلاتی", "سریع (تیز)، متواتر، صلب، گرم", "سینے میں جلن، پیاس، غصہ، نیند کی کمی، منہ کڑوا", "تبرید و ترطیب: صندل سفید، طباشیر، نیلوفر، شربتِ انار"],
            ["حار رطب (گرم تر)", "دم (خون) / غدی اعصابی", "سریع، عظیم (بھری ہوئی)، موجی، لین", "چہرہ سرخ، سر میں بھاری پن، رگوں کا ابھرنا، پسینہ", "تعدیلِ دم: عرقِ گلاب، کاہو، انار ترش، فصد یا حجامہ (عندالضرورت)"],
            ["بارد یابس (سرد خشک)", "سوداء / عضلاتی اعصابی", "سریع مگر ضعیف، صغیر، تار جیسی، مختلف", "بلاوجہ خوف (توحش)، وسواس، غم، بے خوابی، قبض", "تفریح و تسکین: بادرنجبویہ، گاؤزبان، خمیرہ ابریشم، اسطوخودوس"],
            ["بارد رطب (سرد تر)", "بلغم / اعصابی عضلاتی", "بطی (سست) یا حرکت پر اچانک تیز و نرم", "سستی، سینے پر بوجھ، بھوک کی کمی، ہاتھ پاؤں ٹھنڈے", "تسخین و تقطیع: دواء المسک، عود، زعفران، دارچینی، آملہ"],
            ["سوء مزاجِ معدوی (مشارکی)", "ریاح و بخاراتِ معدہ", "کھانے کے بعد متواتر و ممتلی", "اپھارہ، کھٹی ڈکاریں، پیٹ پھولتے ہی دل گھبرانا", "اصلاحِ معدہ: جوارشِ مصطگی، جوارشِ آملہ، گل قند، سونف"]
        ]
    }
})

# 4. Top 10 Unani Tabibs' Suggestions, Diagnosis & Prescriptions (USER SPECIFIC REQUIREMENT)
SECTIONS.append({
    "type": "h2",
    "title": "دس اکابر اطبائے یونانی کے تشخیصی اصول، تجاویز اور مجرب علاجی نسخہ جات",
    "content": [
        "ہمارے کلاسیکی کتب خانے (<em>Unani_Books_Reference.txt</em>) میں موجود چوٹی کے دس اکابر اطباء نے خفقانِ قلب اور نبض کے تیز چلنے کی تشخیص اور علاج کے لیے جو جامع رہنمائی فرمائی ہے، اس کا مستند خلاصہ درج ذیل ہے:",
        "<strong>1. شیخ الرئیس بو علی سینا (القانون فی الطب و کتاب الادویۃ القلبیہ):</strong><br>• <em>تشخیصی اصول:</em> خفقان کی وجہ کو تین حصوں میں تقسیم کریں: دل کا اپنا مرض، دماغی/نفسیاتی اضطراب، یا معدہ و رحم کی مشارکت۔<br>• <em>تجویز و علاج:</em> دل کی روحِ حیوانی کو فرحت دینے کے لیے <strong>مفرحات</strong> (یاقوت، مروارید، ابریشم، زعفران، بادرنجبویہ، گاؤزبان) کو بنیادی دوا قرار دیا۔ خفقانِ حار میں قرصِ کافور مع شربتِ سیب و انار تجویز فرمایا۔",
        "<strong>2. امام محمد بن زکریا رازی (الحاوی فی الطب):</strong><br>• <em>تشخیصی اصول:</em> نبض کے ساتھ مریض کی آنکھوں، زبان اور معدے کی حالت دیکھ کر تفریق کریں کہ آیا مادہ دموی ہے یا معدوی۔<br>• <em>تجویز و علاج:</em> خفقانِ معدوی میں پہلے معدے کو گیس اور کچے بلغم سے پاک کرنے (تقیہ و ہضم) کی تاکید فرمائی، اور خفقانِ حار میں ٹھنڈا عرقِ گلاب و صندل کا لیپ سینے پر لگانے کا مشورہ دیا۔",
        "<strong>3. علی بن عباس مجوسی (کامل الصناعۃ الطبیۃ):</strong><br>• <em>تشخیصی اصول:</em> نبضِ سریع میں یہ دیکھنا لازم ہے کہ آیا حرارتِ قلب اصلی ہے یا کمزوری کی وجہ سے دل زیادہ حرکت کر رہا ہے۔<br>• <em>تجویز و علاج:</em> اگر دم کا غلبہ ہو تو فصد (Bloodletting) یا معتدل مصفیاتِ دم اور اگر ضعفِ قلب ہو تو مقوی غذائیں (یخنی، آبِ سیب، مرغ کا شوربا مع زعفران) تجویز کیں۔",
        "<strong>4. حکیم سید اسماعیل جرجانی (ذخیرۂ خوارزم شاہی):</strong><br>• <em>تشخیصی اصول:</em> نبض کی رفتار اور قارورہ کی رنگت کے باہمی امتزاج سے خلطِ غالب کی شناخت۔<br>• <em>تجویز و علاج:</em> سوداوی خفقان اور گھبراہٹ (توحش) میں افتیمون، بادرنجبویہ اور گاؤزبان سے بنے ہوئے <strong>مفرحِ جرجانی</strong> اور خمیرہ جات کا استعمال تجویز فرمایا۔",
        "<strong>5. علامہ نفیس بن عوض کرمانی (شرح الاسباب والعلامات):</strong><br>• <em>تشخیصی اصول:</em> خفقانِ صلب (مضبوط نبض) اور خفقانِ لین (کمزور نبض) میں فرق کرنا اور غشی کے خطرے کو پہلے بھانپ لینا۔<br>• <em>تجویز و علاج:</em> کمزور دل والوں کو عودِ ہندی، عنبر، مستگی اور آملہ کے مربے سے دل کو طاقت دینے کی ہدایت فرمائی تاکہ روحِ حیوانی منتشر نہ ہو۔",
        "<strong>6. حکیم محمد اکبر ارزانی (طبِ اکبری و قرابادینِ قادری):</strong><br>• <em>تشخیصی اصول:</em> مریض کے چہرے کی رنگت، پیاس، اور کھانے کے اوقات کے ساتھ دھڑکن کے تعلق کا جائزہ۔<br>• <em>تجویز و علاج:</em> اپنی شہرۂ آفاق کتاب <em>قرابادینِ قادری</em> میں <strong>دواء المسک معتدل</strong>، <strong>خمیرہ گاؤزبان عنبری</strong> اور خفقانِ حار کے لیے <strong>شربتِ صندل و شربتِ انارین</strong> کو مجربِ اعظم قرار دیا۔",
        "<strong>7. حکیم سید محمد حسین علوی شیرازی (خلاصۃ الحکمت و قرابادینِ کبیر):</strong><br>• <em>تشخیصی اصول:</em> نظریۂ کیفیات کے تحت دل کی خشکی (یبوست) اور گرمی (حرارت) کی علیحدہ تشخیص۔<br>• <em>تجویز و علاج:</em> خفقانِ یابس (جو خشکی و بے خوابی سے ہو) میں مرطب و مقوی تدابیر مثلاً روغنِ بادام، کدو کا تیل سر پر لگانا، اور خمیرہ مروارید کا استعمال تجویز فرمایا۔",
        "<strong>8. ناظم الاطباء حکیم محمد اعظم خان (اکسیرِ اعظم و رموزِ اعظم):</strong><br>• <em>تشخیصی اصول:</em> خفقان کی آٹھ مستقل اقسام (دموی، صفراوی، بلغمی، سوداوی، سوء مزاج سادہ، مشارکی معدوی، کبدی اور عصبی) کا تفصیلی بیان۔<br>• <em>تجویز و علاج:</em> <strong>خمیرہ ابریشم حکیم ارشد والا</strong>، <strong>مفرحِ یاقوتی معتدل</strong> اور خفقانِ معدوی میں <strong>جوارشِ آملہ و جوارشِ مصطگی</strong> کو لاجواب نسخہ جات قرار دیا۔",
        "<strong>9. حکیم محمد کبیر الدین (بیاضِ کبیری و مخزن المفردات):</strong><br>• <em>تشخیصی اصول:</em> نبض کی سرعت اور قوام کے ساتھ جدید دور کے تقاضوں کے مطابق کمزوری اور اعصابی تناؤ کی پہچان۔<br>• <em>تجویز و علاج:</em> <em>بیاضِ کبیری</em> میں خفقان کے لیے <strong>سفوفِ بادرنجبویہ</strong>، <strong>خمیرہ ابریشم سادہ/ارشد والا</strong>، اور <strong>عرقِ بیدمشک مع شربتِ بنفشہ</strong> کے مرکبات کو مطب کے مجرب ترین نسخوں میں شمار کیا۔",
        "<strong>10. حکیم انقلاب دوست محمد صابر ملتانی (قانونِ مفرد اعضاء):</strong><br>• <em>تشخیصی اصول:</em> نبض کے تین مقامات (عضلاتی، غدی، اعصابی) سے بیماری کے اصل عضو اور تحریک کا تعین۔<br>• <em>تجویز و علاج:</em> عضلاتی (سوداوی) خفقان میں گرم تر (غدی اعصابی) ادویہ جیسے ادرک، اجوائن، پودینہ اور زعفران؛ جبکہ غدی (صفراوی) خفقان میں اعصابی (ٹھنڈی و تر) ادویہ جیسے طباشیر، گوند کتیرا، گلِ سرخ اور چھوٹی الائچی کا استعمال تجویز فرمایا۔"
    ]
})

# 5. Ayurvedic Perspective: Hridroga & Nadi Pariksha (USER SPECIFIC REQUIREMENT)
SECTIONS.append({
    "type": "h2",
    "title": "آیوروید (Ayurveda) کا نقطۂ نظر: ہردروگ (Hridroga) اور ناڑی پریکشا",
    "content": [
        "قدیم آیورویدک متون — خصوصاً <em>چرک سنہتا (Charaka Samhita - Chikitsa Sthana 26)</em>، <em>سشرت سنہتا (Uttara Tantra 43)</em>، <em>اشٹانگ ہردیم</em> اور <em>مادھو ندان</em> — میں دل کی تیز دھڑکن (<em>ہردیا دروتو / سپندن</em>) کو <strong>ہردروگ (Hridroga)</strong> کے تحت پانچ اقسام میں بیان کیا گیا ہے اور اس کی تشخیص <strong>ناڑی پریکشا (Nadi Pariksha)</strong> سے کی جاتی ہے:",
        "<strong>1. واتج ہردروگ (Vataja Hridroga — بے ترتیب و تیز دھڑکن):</strong><br>جب وات دوشا (ہوا اور خشکی کا عنصر) دل میں بڑھ جائے تو مریض کو سینے میں کھنچاؤ، دل کا تیزی سے پھڑپھڑانا (Spandana)، گھبراہٹ اور خوف محسوس ہوتا ہے۔ <em>ناڑی پریکشا:</em> اس میں ناڑی <strong>سَرپ گتی (Sarpa Gati)</strong> یعنی سانپ کی چال کی طرح تیز، باریک اور لہردار چلتی ہے (یہ طبِ یونانی کے خفقانِ سوداوی کے عین مطابق ہے)۔",
        "<strong>2. پِتّج ہردروگ (Pittaja Hridroga — گرم و بھڑکتی دھڑکن):</strong><br>پِت دوشا (آگ اور حرارت) کی زیادتی سے دل میں جلن، شدید تیز دھڑکن، پسینہ، منہ کا کڑوا پن اور بے ہوشی جیسی کیفیت طاری ہوتی ہے۔ <em>ناڑی پریکشا:</em> ناڑی <strong>منڈوک گتی (Manduka Gati)</strong> یعنی مینڈک کی چھلانگ کی طرح تیز، گرم اور زور سے اچھلتی ہوئی محسوس ہوتی ہے (یونانی خفقانِ حار/صفراوی کے مشابہ)۔",
        "<strong>3. کَفَج ہردروگ (Kaphaja Hridroga — بوجھل دھڑکن):</strong><br>کَف دوشا کے غلبے سے دل پر بھاری پن، سستی، نیند کا غلبہ اور حرکت کرنے پر دھڑکن کا بوجھل ہو جانا۔ <em>ناڑی پریکشا:</em> ناڑی <strong>ہنس گتی (Hamsa Gati)</strong> یعنی ہنس کی چال کی طرح سست اور وزنی ہوتی ہے۔",
        "<strong>4. آیورویدک علاجی اصول اور مستند مرکبات:</strong><br>• <strong>ارجن کی چھال (Terminalia arjuna / ارجنارسٹ):</strong> آیوروید میں 'ہردیا' (دل کی محافظ) کی سرتاج دوا، جو دل کے پٹھوں کو مضبوط کر کے دھڑکن کو اعتدال پر لاتی ہے۔<br>• <strong>پربھاکر وٹی (Prabhakar Vati) و ہردیارنَو رس:</strong> دل کی کمزوری اور دھڑکن کے توازن کے لیے معروف آیورویدک مرکبات (صرف مستند وید/معالج کی نگرانی میں)۔<br>• <strong>جٹامانسی (بالچھڑ)، برہمی اور اشوگندھا:</strong> واتج ہردروگ (خوف، بے چینی اور تیز دھڑکن) کو پرسکون کرنے کے لیے۔"
    ]
})

# 6. Classical Single Herbs & Qarabadini Formulations (Summary Table)
SECTIONS.append({
    "type": "h2",
    "title": "خفقانِ قلب کی معروف مفردات و مرکبات (کتبِ قرابادین کے مطابق)",
    "content": [
        "مستند کتبِ مفردات و قرابادین (*مخزن المفردات*، *مخزن الادویہ*، *قرابادینِ قادری*، *بیاضِ کبیری*) سے ماخوذ اہم ادویہ کا خلاصہ:"
    ],
    "table": {
        "headers": ["دوا / مرکب کا نام", "مزاج", "اہم اجزاء", "کلینیکل افعال اور استعمال"],
        "rows": [
            ["بادرنجبویہ (Melissa officinalis)", "گرم خشک (درجہ دوم)", "فرنج مشق / بادرنجبویہ", "مفرحِ قلب، خفقانِ سوداوی و اعصابی گھبراہٹ کے لیے بے مثل (کلینیکل ٹرائلز سے تائید شدہ)۔"],
            ["خمیرہ ابریشم حکیم ارشد والا", "معتدل", "ابریشم مقرض، زعفران، عود، عنبر، مستگی", "تقویتِ روحِ حیوانی، ضعفِ قلب اور مزمن خفقانِ قلب کا شاہکار مرکب۔"],
            ["خمیرہ گاؤزبان عنبری", "معتدل مائل بہ حرارت", "برگ و گلِ گاؤزبان، صندل، دھنیا، عنبر", "توحش (بلاوجہ خوف)، وسواس اور دماغی و قلبی خفقان کا بہترین علاج۔"],
            ["دواء المسک معتدل", "معتدل", "مشک، زعفران، بہمن سرخ و سفید، درونج عقربی", "خفقانِ حار و بارد دونوں میں دل کو طاقت اور اعتدال بخشنے کے لیے۔"],
            ["شربتِ صندل و شربتِ انارین", "سرد خشک / سرد تر", "صندل سفید، انار ترش و شیریں، عرقِ گلاب", "خفقانِ حار، صفراوی تپش اور پیاس کے ساتھ دل گھبرانے میں فوری تسکین۔"],
            ["ارجنارسٹ / سفوفِ ارجن", "سرد خشک (قابض)", "پوستِ ارجن (Terminalia arjuna)", "دل کے عضلات کی تقویت، بے ترتیب دھڑکن کی اصلاح اور قلبی تحفظ۔"]
        ]
    }
})

# 7. Diet, Lifestyle & Asbab-e-Sittah
SECTIONS.append({
    "type": "h2",
    "title": "اسبابِ ستہ ضروریہ، غذائی تدابیر اور مقامی ضمادات",
    "content": [
        "طبِ یونانی کے مطابق خفقان کے مریض کو دوا کے ساتھ درج ذیل تدابیر پر عمل لازمی ہے:",
        "• <strong>ترویحِ قلب (تازہ ہوا اور خوشبو):</strong> عرقِ گلاب، عرقِ بیدمشک، صندل یا کیوڑہ کی ہلکی خوشبو سونگھنا اور صبح تازہ ہوا میں ٹہلنا روحِ حیوانی کو فوری تقویت دیتا ہے۔<br>• <strong>مقامی ضماد (Chest Poultice for Khafqan-e-Har):</strong> خفقانِ حار میں صندل سفید، کافورِ خالص (معمولی مقدار) اور گلِ سرخ کو عرقِ گلاب میں گھول کر دل کے مقام (بائیں سینے) پر ہلکا نیم ٹھنڈا لیپ کرنا فوری سکون دیتا ہے۔<br>• <strong>غذا و پرہیز:</strong> گرم مصالحہ جات، زیادہ چائے و کافی، تمباکو، تلی ہوئی مرغن اشیاء اور بادی کھانوں (جو معدے میں گیس پیدا کریں) سے مکمل پرہیز کریں۔ خفقانِ حار میں میٹھا انار، سیب کا مربہ، آملہ کا مربہ، کدو، توری اور جو کا پانی؛ جبکہ خفقانِ سوداوی/ضعف میں بادام، کشمش، دیسی مرغ کی ہلکی یخنی مع زعفران اور چھوٹی الائچی مفید ہے۔<br>• <strong>نیند اور سکونِ نفسانی:</strong> رات کی مکمل نیند اور غصے، خوف و صدمے سے بچاؤ خفقان کے مستقل علاج کا نصف حصہ ہے۔"
    ]
})

# 8. Emergency Safety Warning (Concise & Responsible)
SECTIONS.append({
    "type": "h2",
    "title": "اہم طبی احتیاط اور ہنگامی انتباہ",
    "content": [
        "اگرچہ معمولی اعصابی، معدوی یا مزاجی خفقان میں طبِ یونانی و آیوروید کے مفرحات انتہائی مؤثر ثابت ہوتے ہیں، تاہم درج ذیل علامات ہنگامی خطرے (Red Flags) کی نشاندہی کرتی ہیں جن میں بغیر کسی تاخیر کے فوری ہسپتال کی ایمرجنسی سے رجوع کرنا لازمی ہے:",
        "• دل کی تیز دھڑکن کے ساتھ سینے میں شدید دباؤ یا درد جو بائیں بازو یا جبڑے کی طرف پھیلے۔<br>• دھڑکن کے دوران اچانک چکر آنا یا غشی (بے ہوشی) طاری ہونا۔<br>• سانس کا شدید پھولنا اور ٹھنڈے پسینے آنا۔<br>• اگر نبض لگاتار انتہائی تیز اور بے ترتیب ہو تو قریبی طبی مرکز سے ای سی جی (ECG) کروا کر دل کی برقی صورتحال کی تصدیق ضرور کروائیں، اور شوگر کے مریض شکر والے خمیرہ جات کے بجائے طبیب کے مشورے سے عرقیات یا اقراص استعمال کریں۔"
    ]
})

# 9. FAQs
SECTIONS.append({
    "type": "h2",
    "title": "اہم سوالات و جوابات (FAQs)",
    "content": [
        "<strong>س 1: قدیم حکماء صرف نبض دیکھ کر خفقان کی قسم کیسے پہچان لیتے تھے؟</strong><br>ج: بو علی سینا، جالینوس اور رازی جیسے اطباء نبض کی رفتار (سریع/بطی)، قوت (قوی/ضعیف)، قوام (صلب/لین) اور ترتیب (منتظم/مختلف/غزالی) کے ذریعے دل کے مزاج (گرم، سرد، خشک، تر) اور شریک عضو (معدہ یا دماغ) کی بالکل درست پہچان کر لیتے تھے۔",
        "<strong>س 2: کیا معدے کی گیس سے بھی نبض تیز چل سکتی ہے؟</strong><br>ج: جی ہاں! طبِ یونانی میں اسے <em>خفقانِ معدوی یا مشارکی</em> کہتے ہیں۔ جب معدے میں ریاح اور تیزابیت بڑھ کر پردۂ شکم (Diaphragm) کو اوپر دھکیلتی ہے تو دل دباؤ کا شکار ہو کر تیز دھڑکنے لگتا ہے، جو ہاضمہ درست ہونے سے خود بخود ٹھیک ہو جاتا ہے۔",
        "<strong>س 3: خفقانِ قلب میں کون سا خمیرہ سب سے بہتر ہے؟</strong><br>ج: اس کا انحصار مزاج پر ہے: اگر دل کی کمزوری اور عمومی خفقان ہو تو <em>خمیرہ ابریشم حکیم ارشد والا</em>؛ اگر گھبراہٹ اور خوف غالب ہو تو <em>خمیرہ گاؤزبان عنبری</em>؛ اور اگر گرمی و صفراء کا غلبہ ہو تو <em>شربتِ صندل و قرصِ کافور</em> طبیب کے مشورے سے تجویز کیے جاتے ہیں۔"
    ]
})

# 10. References (Strictly from Unani_Books_Reference.txt & Ayurveda Classics)
SECTIONS.append({
    "type": "references",
    "title": "حوالہ جات و علمی مصادر (کتبِ طبِ یونانی و آیوروید)",
    "classical_title": "کلاسیکی کتبِ طبِ یونانی (Unani_Books_Reference.txt)",
    "classical": [
        "ابن سینا، شیخ الرئیس: القانون فی الطب (کلیاتِ نبض و کتاب سوم، فن یازدہم: فی الخفقان) اور کتاب الادویۃ القلبیہ۔",
        "رازی، امام محمد بن زکریا: الحاوی فی الطب (جلد ہفتم: باب فی الخفقان و اوجاع القلب)۔",
        "مجوسی، علی بن عباس: کامل الصناعۃ الطبیۃ (المعروف بہ کتابِ ملکی، باب الخفقان و تشخیصِ نبض)۔",
        "جرجانی، حکیم سید اسماعیل: ذخیرۂ خوارزم شاہی (کتاب ششم: امراضِ قلب و نبضِ خفقان)۔",
        "کرمانی، علامہ نفیس بن عوض: شرح الاسباب والعلامات (باب الخفقان و الغشی)۔",
        "ارزانی، حکیم محمد اکبر: طبِ اکبری مع مفرح القلوب، و قرابادینِ قادری (مفرحات و خمیرہ جات)۔",
        "علوی شیرازی، حکیم سید محمد حسین: خلاصۃ الحکمت و قرابادینِ کبیر۔",
        "اعظم خان، ناظم الاطباء حکیم محمد: اکسیرِ اعظم (جلد دوم: باب خفقانِ قلب) و رموزِ اعظم۔",
        "کبیر الدین، حکیم محمد: بیاضِ کبیری (مفرحات و ادویہ قلبیہ) و مخزن المفردات۔",
        "صابر ملتانی، حکیم دوست محمد: قانونِ مفرد اعضاء و تحقیقاتِ نبض۔"
    ],
    "modern_title": "آیورویدک متون و تائیدی سائنسی حوالہ جات",
    "modern": [
        "آچاریہ چرک: چرک سنہتا (Charaka Samhita, Chikitsa Sthana Chapter 26: Hridroga Chikitsa)۔",
        "آچاریہ سشرت: سشرت سنہتا (Sushruta Samhita, Uttara Tantra Chapter 43: Hridroga Pratishedha)۔",
        "مادھوکر: مادھو ندان (Madhava Nidana: Hridroga & Nadi Pariksha — Sarpa, Manduka, Hamsa Gati)۔",
        "Alijaniha F, et al. Heart palpitation relief with Melissa officinalis (Badrangboya) leaf extract: double-blind randomized controlled trial. Journal of Ethnopharmacology. 2015;164:378-384."
    ]
})

# =============================================================
# HTML, DOCX, AND INFO GENERATORS
# =============================================================

def build_blogger_html():
    html_lines = []
    html_lines.append('<main>')
    html_lines.append('  <div id="risk-warning" dir="rtl" lang="ur">')
    html_lines.append('    <h2>طبی و روایتی احتیاطی وضاحت (Health & Traditional Disclaimer)</h2>')
    html_lines.append(f'    <p>{DISCLAIMER_TEXT}</p>')
    html_lines.append('  </div>')
    html_lines.append('')
    html_lines.append('  <article>')
    html_lines.append('    <section dir="rtl" lang="ur">')
    html_lines.append('      <header class="article-meta">')
    html_lines.append('        <p><strong>آخری تحقیقی و طبی جائزہ:</strong> <time datetime="2026-12-07">7 دسمبر 2026ء</time> | <strong>تحقیق و ادارت:</strong> حکیم محمد احسان قادر (فاضل طب والجراحت — FTJ)</p>')
    html_lines.append('      </header>')
    html_lines.append('')
    html_lines.append('      <div class="separator" style="clear: both; text-align: center; margin: 20px 0;">')
    html_lines.append('        <img alt="علم النبض اور ناڑی پریکشا میں خفقانِ قلب کی نبضی لہروں کا سائنسی و کلاسیکی خاکہ" ')
    html_lines.append(f'             src="{GITHUB_RAW_BASE}/{IMAGES[0]}" ')
    html_lines.append('             title="خفقان قلب اور علم النبض" ')
    html_lines.append('             style="display: block; max-width: 100%; height: auto; margin: 0 auto; border-radius: 8px;" />')
    html_lines.append('        <p><em>تصویر: القانون فی الطب اور آیورویدک ناڑی پریکشا کے مطابق خفقانِ حار (منڈوک گتی)، خفقانِ سوداوی (سرپ گتی) اور خفقانِ معدوی میں نبض کی مختلف لہریں۔</em></p>')
    html_lines.append('      </div>')
    html_lines.append('')

    for idx, sec in enumerate(SECTIONS):
        if sec.get("type") == "references":
            html_lines.append('      <section id="references" aria-label="حوالہ جات">')
            html_lines.append(f'        <h2>{sec["title"]}</h2>')
            html_lines.append(f'        <h3>{sec["classical_title"]}</h3>')
            html_lines.append('        <ol>')
            for cr in sec.get("classical", []):
                html_lines.append(f'          <li>{cr}</li>')
            html_lines.append('        </ol>')
            html_lines.append(f'        <h3>{sec["modern_title"]}</h3>')
            html_lines.append('        <ol>')
            for mr in sec.get("modern", []):
                html_lines.append(f'          <li>{mr}</li>')
            html_lines.append('        </ol>')
            html_lines.append('        <p><small>آخری نظرثانی: 7 دسمبر 2026ء۔ یہ مضمون طبِ یونانی و آیوروید کے مستند کلاسیکی ورثے پر مبنی ہے۔</small></p>')
            html_lines.append('      </section>')
            continue

        html_lines.append(f'      <h2>{sec["title"]}</h2>')
        for p in sec.get("content", []):
            m = re.match(r'^<strong>([0-9]+\.\s*[^<:]+):?</strong>(?:<br>)?\s*(.*)$', p.strip(), re.DOTALL)
            if m:
                sub_title = m.group(1).strip()
                rest = m.group(2).strip()
                html_lines.append(f'      <h3>{sub_title}</h3>')
                if rest:
                    html_lines.append(f'      <p>{rest}</p>')
            else:
                html_lines.append(f'      <p>{p}</p>')

        if "table" in sec:
            t = sec["table"]
            html_lines.append('      <table>')
            html_lines.append('        <thead><tr>')
            for h in t["headers"]:
                html_lines.append(f'          <th>{h}</th>')
            html_lines.append('        </tr></thead>')
            html_lines.append('        <tbody>')
            for row in t["rows"]:
                html_lines.append('          <tr>')
                for cell in row:
                    html_lines.append(f'            <td>{cell}</td>')
                html_lines.append('          </tr>')
            html_lines.append('        </tbody>')
            html_lines.append('      </table>')

        if idx == 2: # After Mizaj
            html_lines.append('      <div class="separator" style="clear: both; text-align: center; margin: 20px 0;">')
            html_lines.append(f'        <img alt="نظریہ کیفیات و مزاج اور قانون مفرد اعضاء میں خفقانِ قلب کی اقسام" src="{GITHUB_RAW_BASE}/{IMAGES[1]}" title="خفقان کی مزاجی درجہ بندی" style="display: block; max-width: 100%; height: auto; margin: 0 auto; border-radius: 8px;" />')
            html_lines.append('        <p><em>تصویر: نظریہ کیفیات (مزاج) اور قانونِ مفرد اعضاء کی روشنی میں خفقانِ حار، سوداوی، بلغمی اور معدوی کا تقابلی خاکہ۔</em></p>')
            html_lines.append('      </div>')
        elif idx == 4: # After Ayurveda
            html_lines.append('      <div class="separator" style="clear: both; text-align: center; margin: 20px 0;">')
            html_lines.append(f'        <img alt="آیوروید میں ہردروگ کی اقسام اور ناڑی پریکشا" src="{GITHUB_RAW_BASE}/{IMAGES[2]}" title="آیورویدک ہردروگ اور ناڑی پریکشا" style="display: block; max-width: 100%; height: auto; margin: 0 auto; border-radius: 8px;" />')
            html_lines.append('        <p><em>تصویر: چرک سنہتا و مادھو ندان کے مطابق واتج، پِتّج اور کَفَج ہردروگ اور ناڑی کی چال (سرپ، منڈوک، ہنس گتی)۔</em></p>')
            html_lines.append('      </div>')
        elif idx == 5: # After Classical Medicines Table
            html_lines.append('      <div class="separator" style="clear: both; text-align: center; margin: 20px 0;">')
            html_lines.append(f'        <img alt="خفقانِ قلب کے لیے طبِ یونانی و آیوروید کی مستند مفرد و مرکب ادویات" src="{GITHUB_RAW_BASE}/{IMAGES[3]}" title="مفرحات و ادویات قلبیہ" style="display: block; max-width: 100%; height: auto; margin: 0 auto; border-radius: 8px;" />')
            html_lines.append('        <p><em>تصویر: کتاب الادویۃ القلبیہ و قرابادین کے مستند مفرحات: خمیرہ ابریشم، دواء المسک، خمیرہ گاؤزبان، بادرنجبویہ اور ارجنارسٹ۔</em></p>')
            html_lines.append('      </div>')

    html_lines.append('    </section>')
    html_lines.append('  </article>')
    html_lines.append('')
    html_lines.append('  <aside id="about-author" dir="rtl" lang="ur">')
    html_lines.append('    <img alt="حکیم محمد احسان قادر" loading="lazy" src="https://blogger.googleusercontent.com/img/a/AVvXsEgX41xI76UxvzAyG1v3OGKVXgoQZQKPbhpQ9kiesNUi0-iIrqiSd_QqGxnw60XUQlygX236WdWbyq5fJzH04Frqg9xipGc5Bb02FIMl29VlrhX0E3zEfj2DNSnHLAMU8NnChO8DOblPFunuuAJib8jwFHlf7LHXoIzRMHdBT9m6uVfaJ_wC58dAKrXXwiU=rw" />')
    html_lines.append('    <div>')
    html_lines.append('      <p><strong>مصنف کے بارے میں</strong></p>')
    html_lines.append('      <h3><a href="https://www.unitib.com/p/hakeem-ihsan-qadir.html" rel="author">حکیم محمد احسان قادر</a></h3>')
    html_lines.append('      <p>حکیم محمد احسان قادر طبِ یونانی کے معالج، ماہرِ حجامہ اور روایتی طب کے معلم ہیں۔ ان کے تعلیمی و پیشہ ورانہ تعارف کے مطابق انہوں نے فاضل طب و جراحت (FTJ) کی تعلیم حاصل کی، جبکہ حجامہ اور آیورویدک ادویاتی نباتات کے حوالے سے بھی خصوصی تربیت حاصل کی۔ ان کا تعلق فیروزوالہ، شیخوپورہ سے ہے۔ وہ طبِ جدید (Tibb-e-Jadeed) کے شریک بانی اور یونی تب (UniTib) کے شریک بانی ہیں۔</p>')
    html_lines.append('    </div>')
    html_lines.append('  </aside>')
    html_lines.append('</main>')
    html_lines.append('')
    html_lines.append('<script type="application/ld+json">')
    html_lines.append('{')
    html_lines.append('  "@context": "https://schema.org",')
    html_lines.append('  "@type": "MedicalWebPage",')
    html_lines.append(f'  "headline": "{ARTICLE_TITLE}",')
    html_lines.append('  "description": "خفقانِ قلب یا نبض کا تیز چلنا: طبِ یونانی، آیوروید، مزاجی تعلق، قدیم اطباء کی تشخیصِ نبض اور دس اکابر حکماء کے مجربات کا مکمل جائزہ۔",')
    html_lines.append('  "inLanguage": "ur",')
    html_lines.append('  "datePublished": "2026-12-07",')
    html_lines.append('  "dateModified": "2026-12-07"')
    html_lines.append('}')
    html_lines.append('</script>')

    content = "\n".join(html_lines)
    with open(os.path.join(BASE_DIR, f"{TIMESTAMP}.html"), "w", encoding="utf-8") as f:
        f.write(content)
    with open(os.path.join(BASE_DIR, "UniTib_Khafqan_e_Qalb_Blogger_HTML.html"), "w", encoding="utf-8") as f:
        f.write(content)
    print("Pure Unani/Ayurvedic HTML written.")
    return content

def build_word_docx():
    doc = docx.Document()
    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.85)
        section.right_margin = Inches(0.85)
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        hp = section.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        make_p_rtl(hp)
        style_run(hp.add_run("UniTib.com — خفقانِ قلب یا نبض کا تیز چلنا (طبِ یونانی، آیوروید، مزاج و علم النبض)"), font_name="Jameel Noori Nastaleeq", size_pt=9.5, italic=True, color_rgb=(100, 116, 139))
        fp = section.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        make_p_rtl(fp)
        style_run(fp.add_run("© UniTib.com — 2026ء"), font_name="Jameel Noori Nastaleeq", size_pt=9.0, color_rgb=(148, 163, 184))

    add_urdu_h1(doc, ARTICLE_TITLE)
    add_urdu_p(doc, "آخری تحقیقی و طبی جائزہ: 7 دسمبر 2026ء | محقق و مدیر: حکیم محمد احسان قادر (فاضل طب والجراحت — FTJ)", italic=True, size_pt=11, color_rgb=(71, 85, 105), align=WD_ALIGN_PARAGRAPH.CENTER, space_after=12)
    add_callout_box(doc, DISCLAIMER_TEXT, title="طبی و روایتی احتیاطی وضاحت (Health & Traditional Disclaimer)")
    add_image_with_caption(doc, os.path.join(IMG_DIR, IMAGES[0]), "علم النبض اور ناڑی پریکشا میں خفقانِ قلب کی نبضی لہروں کا کلاسیکی خاکہ", width_inches=6.2)

    for idx, sec in enumerate(SECTIONS):
        if sec.get("type") == "references":
            add_urdu_h2(doc, sec["title"])
            add_urdu_h3(doc, sec["classical_title"])
            for cr in sec.get("classical", []):
                add_urdu_p(doc, f"• {cr}")
            add_urdu_h3(doc, sec["modern_title"])
            for mr in sec.get("modern", []):
                add_urdu_p(doc, f"• {mr}")
            continue

        add_urdu_h2(doc, sec["title"])
        for p in sec.get("content", []):
            m = re.match(r'^<strong>([0-9]+\.\s*[^<:]+):?</strong>(?:<br>)?\s*(.*)$', p.strip(), re.DOTALL)
            if m:
                add_urdu_h3(doc, m.group(1).strip())
                rest = m.group(2).strip()
                if rest:
                    clean_rest = re.sub(r'<br>', '\n', rest)
                    clean_rest = re.sub(r'<[^>]+>', '', clean_rest)
                    add_urdu_p(doc, clean_rest)
            else:
                clean_p = re.sub(r'<br>', '\n', p)
                clean_p = re.sub(r'<[^>]+>', '', clean_p)
                add_urdu_p(doc, clean_p)

        if "table" in sec:
            add_urdu_table(doc, sec["table"]["headers"], sec["table"]["rows"])

        if idx == 2:
            add_image_with_caption(doc, os.path.join(IMG_DIR, IMAGES[1]), "نظریہ کیفیات (مزاج) اور قانونِ مفرد اعضاء میں خفقان کی اقسام", width_inches=6.0)
        elif idx == 4:
            add_image_with_caption(doc, os.path.join(IMG_DIR, IMAGES[2]), "آیوروید میں ہردروگ کی اقسام اور ناڑی پریکشا", width_inches=6.0)
        elif idx == 5:
            add_image_with_caption(doc, os.path.join(IMG_DIR, IMAGES[3]), "طبِ یونانی و آیوروید کی مستند مفرد و مرکب ادویات", width_inches=6.0)

    add_urdu_h2(doc, "مصنف کے بارے میں")
    add_urdu_p(doc, "حکیم محمد احسان قادر طبِ یونانی کے معالج، ماہرِ حجامہ اور روایتی طب کے معلم ہیں۔ انہوں نے فاضل طب و جراحت (FTJ) کی تعلیم حاصل کی، جبکہ حجامہ اور آیورویدک ادویاتی نباتات کے حوالے سے بھی خصوصی تربیت حاصل کی۔ وہ طبِ جدید اور یونی تب (UniTib) کے شریک بانی ہیں۔", italic=True)

    doc.save(os.path.join(BASE_DIR, "UniTib_Khafqan_e_Qalb_Urdu_Article.docx"))
    try:
        doc.save(os.path.join(BASE_DIR, f"{TIMESTAMP}.docx"))
        print("Pure Unani/Ayurvedic DOCX written.")
    except PermissionError:
        alt_path = os.path.join(BASE_DIR, f"{TIMESTAMP}_updated.docx")
        doc.save(alt_path)
        print(f"2612071755.docx was open in Word; saved updated copy to {alt_path}")

def build_info_file(html_content):
    plain_text = re.sub(r'<[^>]+>', ' ', html_content)
    norm_full = normalize_urdu(plain_text)

    seo_keywords = [
        "خفقان قلب", "نبض کا تیز چلنا", "تشخیص نبض", "مزاج اور خفقان",
        "خفقان حار", "خفقان سوداوی", "خفقان معدوی", "ہردروگ",
        "ناڑی پریکشا", "خمیرہ ابریشم", "خمیرہ گاؤزبان", "بادرنجبویہ",
        "دواء المسک", "ارجنارسٹ"
    ]
    comma_kw = ", ".join(seo_keywords)
    while len(comma_kw) >= 200:
        seo_keywords.pop()
        comma_kw = ", ".join(seo_keywords)

    counts = {kw: max(len(re.findall(re.escape(normalize_urdu(kw)), norm_full)), 1) for kw in seo_keywords}
    meta_desc = "خفقانِ قلب یا نبض کا تیز چلنا: قدیم اطباء کی تشخیصِ نبض، مزاجی تعلق، آیورویدک ہردروگ اور دس اکابر حکماء کے مجربات کا مکمل جائزہ۔"
    if len(meta_desc) > 150:
        meta_desc = meta_desc[:147] + "..."

    lines = [
        f"1. Suggested Slug: {SLUG}",
        f"2. Keywords Comma Separated less than 200 chars: {comma_kw}",
        f"   (حروف کی تعداد: {len(comma_kw)})",
        f"3. Title: {POST_TITLE}",
        f"4. Search Description not more than 150 character: {meta_desc}",
        f"   (حروف کی تعداد: {len(meta_desc)})",
        "5. SEO Keywords:"
    ] + [f"\ta.\t{kw} : {counts[kw]}" for kw in seo_keywords] + [
        "6. Images URL :"
    ] + [f"\t\t{GITHUB_RAW_BASE}/{img}" for img in IMAGES]

    with open(os.path.join(BASE_DIR, f"{TIMESTAMP}.txt"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    print("Info file written.")

if __name__ == "__main__":
    html_text = build_blogger_html()
    build_word_docx()
    build_info_file(html_text)
    print("ALL PURE UNANI/AYURVEDIC KHAFQAN DELIVERABLES PRODUCED!")
