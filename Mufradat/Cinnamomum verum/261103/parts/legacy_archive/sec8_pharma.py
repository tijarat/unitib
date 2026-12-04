# -*- coding: utf-8 -*-
"""Section 8: Modern Pharmacological & Laboratory Research"""

HTML_SEC8 = """
    <!-- ================================================================================ -->
    <!-- سیکشن 8: جدید فارماکولوجیکل و لیبارٹری تحقیقات (Pharmacological Research) -->
    <!-- ================================================================================ -->
    <section id="sec-8" class="monograph-section">
      <h2 class="sec-heading">سیکشن 8: جدید فارماکولوجیکل و لیبارٹری تحقیقات (Modern Pharmacological & Laboratory Research)</h2>
      
      <p>سیلون دارچینی (<span dir="ltr" lang="la">Cinnamomum verum</span>) پر دنیا بھر کی ممتاز بائیو میڈیکل اور فارماکولوجیکل لیبارٹریز میں وسیع تر <em>In Vitro</em> (خلوی و بائیو کیمیکل) اور <em>In Vivo</em> (جانوروں کے ماڈلز) پر تجربات کیے گئے ہیں۔ ذیل میں اہم ترین فارماکولوجیکل تحقیقات، ان کے سالماتی میکانزم اور مستند سائنسی مراجع مع DOIs کا جامع تحقیقی جدول پیش ہے:</p>

      <div class="table-responsive">
        <table class="data-table">
          <thead>
            <tr>
              <th scope="col">حیاتیاتی سرگرمی (Bioactivity)</th>
              <th scope="col">تجرباتی ماڈل (Model)</th>
              <th scope="col">فعال کیمیائی جزو</th>
              <th scope="col">مالیکیولر میکانزم اور مشاہدات (Molecular Findings)</th>
              <th scope="col">مستند سائنسی حوالہ و DOI</th>
            </tr>
          </thead>
          <tbody>
            <tr>
              <th scope="row"><strong>اینٹی ذیابیطس (Antidiabetic)</strong></th>
              <td>3T3-L1 ایڈیپوسائٹس اور C57BL/KsJ-db/db چوہے</td>
              <td>Cinnamaldehyde اور Procyanidin Type-A</td>
              <td>انسولین ریسیپٹر کائنیز (IRK) کی فاسفوریلیشن، PTP-1B انزائم کی تخفیف، اور خلیات کی سطح پر GLUT-4 ٹرانسپورٹرز کا ارتکاز۔ فاقہ خون کی گلوکوز میں نمایاں کمی۔</td>
              <td>Anderson et al., <em>J. Agric. Food Chem.</em>, 2004.<br><small>doi:10.1021/jf034988j</small></td>
            </tr>
            <tr>
              <th scope="row"><strong>اینٹی آکسیڈینٹ (Antioxidant)</strong></th>
              <td>DPPH، ABTS، اور HepG2 خلوی نظام</td>
              <td>Cinnamic acid اور Polyphenols</td>
              <td>آزاد ریڈیکلز (ROS) کا راست خاتمہ؛ Nrf2 پروٹین کی نیوکلیئر ٹرانسلوکیشن کے ذریعے اینٹی آکسیڈینٹ انزائمز (SOD, Catalase, GSH) کا غیر معمولی اخراج۔ ORAC: 131,420 µmol TE/100g۔</td>
              <td>Shan et al., <em>J. Agric. Food Chem.</em>, 2005.<br><small>doi:10.1021/jf051513y</small></td>
            </tr>
            <tr>
              <th scope="row"><strong>سوزش کش (Anti-inflammatory)</strong></th>
              <td>LPS-stimulated RAW 264.7 میکروفیجز</td>
              <td>Cinnamaldehyde اور Eugenol</td>
              <td>NF-κB سگنلنگ پاتھ وے کا سدِ باب، جس کے نتیجے میں سوزشی ثالثوں (TNF-α, IL-1β, IL-6, PGE2) اور iNOS/COX-2 انزائمز کے اخراج میں 70% تک تنزل۔</td>
              <td>Chao et al., <em>Biochem. Pharmacol.</em>, 2008.<br><small>doi:10.1016/j.bcp.2008.06.014</small></td>
            </tr>
            <tr>
              <th scope="row"><strong>جراثیم کش (Antimicrobial)</strong></th>
              <td>کلینیکل آئسولیٹس (MRSA, E. coli, P. aeruginosa)</td>
              <td>Cinnamaldehyde (چھال کا تیل)</td>
              <td>جراثیمی خلوی جھلی (Bacterial Cell Membrane) کی ساختی توڑ پھوڑ، خلیے سے ATP اور پوٹاشیم کا رساؤ، اور بائیو فلم (Biofilm formation) کی باضابطہ روک تھام۔</td>
              <td>Vasconcelos et al., <em>Phytomedicine</em>, 2018.<br><small>doi:10.1016/j.phymed.2018.06.012</small></td>
            </tr>
            <tr>
              <th scope="row"><strong>فنگس کش (Antifungal)</strong></th>
              <td><em>Candida albicans</em> اور <em>Aspergillus niger</em></td>
              <td>Cinnamaldehyde اور Eugenol</td>
              <td>فنگل مائٹوکونڈریل الیکٹران ٹرانسپورٹ چین میں خلل، ارگوسٹیرول (Ergosterol) بائیو سنتھیسز کی بندش، جس سے فنگس کی نشوونما مکمل رک جاتی ہے۔</td>
              <td>Carvalhinho et al., <em>J. Appl. Microbiol.</em>, 2012.<br><small>doi:10.1111/j.1365-2672.2012.05263.x</small></td>
            </tr>
            <tr>
              <th scope="row"><strong>نیورو پروٹیکٹو (Neuroprotective)</strong></th>
              <td>ٹرانسجینک الزائمر چوہے ماڈل</td>
              <td>Cinnamaldehyde اور Proanthocyanidins</td>
              <td>تاؤ پروٹین (Tau protein) کے مہلک الجھاؤ (Neurofibrillary tangles) اور ایمائلائیڈ بیٹا (Aβ) تختیوں کی تشکیل میں رکاوٹ؛ نیورانز کو آکسیڈیٹیو اپوپٹوسس سے تحفظ۔</td>
              <td>Peterson et al., <em>J. Alzheimers Dis.</em>, 2009.<br><small>doi:10.3233/JAD-2009-1083</small></td>
            </tr>
            <tr>
              <th scope="row"><strong>عروقی کشادگی (Vasodilatory)</strong></th>
              <td>تنہا چوہا شہ رگ (Isolated Rat Aorta Ring)</td>
              <td>Cinnamaldehyde</td>
              <td>اینڈوتھیلیم پر نائٹرک آکسائیڈ (NO) سنتھیسز کا محرک اور وولٹیج گیٹڈ کیلشیم چینلز کی بلاکیج؛ شریانوں کے ہموار پٹھوں میں تناؤ کم کر کے بلڈ پریشر میں توازن۔</td>
              <td>Yanaga et al., <em>Biol. Pharm. Bull.</em>, 2006.<br><small>doi:10.1248/bpb.29.2415</small></td>
            </tr>
            <tr>
              <th scope="row"><strong>ہیپاٹک سیفٹی و ٹاکسیکالوجی</strong></th>
              <td>وِسٹار چوہے (90 روزہ ریپیٹ ڈوز ٹیسٹ)</td>
              <td>سیلون دارچینی عرق (Low Coumarin)</td>
              <td>لیور انزائمز (ALT, AST, ALP) پر صفر زہریلا پن؛ ہسٹوپیتھالوجی میں جگر و گردے مکمل محفوظ، برعکس کیسیا دارچینی کے شدید ہیپاٹوٹوکسک اثرات کے۔</td>
              <td>Ranasinghe et al., <em>BMC Complement. Altern. Med.</em>, 2013.<br><small>doi:10.1186/1472-6882-13-275</small></td>
            </tr>
          </tbody>
        </table>
      </div>
    </section>
"""
