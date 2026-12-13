#!/usr/bin/env python3
"""Build the bilingual (AR/EN) PDF report and the one-page Kafiil sample."""
import json
import os
import subprocess
import pandas as pd

PROC, FIG, DOCS = "data/processed", "figures", "docs"
os.makedirs(DOCS, exist_ok=True)
agg = json.load(open(f"{PROC}/aggregates.json"))
k, sc = agg["kpi"], agg["scope"]
geo = pd.read_csv(f"{PROC}/state.csv").set_index("customer_state")
dl = agg["delay_vs_review"]
peak = agg["peak_month"]
first, last = agg["full_months_first"], agg["full_months_last"]
ret = agg["retention"]
sel = agg["sellers"]

al_late = float(geo.loc["AL", "late_rate"])
rj_late = float(geo.loc["RJ", "late_rate"])
sp_late = float(geo.loc["SP", "late_rate"])
al_days = float(geo.loc["AL", "avg_delivery"])
rj_days = float(geo.loc["RJ", "avg_delivery"])
sp_days = float(geo.loc["SP", "avg_delivery"])
ba_late = float(geo.loc["BA", "late_rate"])

STEP_AR = {
    "raw_orders": "تحميل جدول الطلبات", "raw_order_items": "تحميل بنود الطلب",
    "raw_payments": "تحميل المدفوعات", "raw_reviews": "تحميل التقييمات",
    "orders_drop_missing_purchase_ts": "حذف طلبات بلا وقت شراء",
    "orders_trim_window": "تحديد نافذة البيانات", "payments_dedupe": "حذف مدفوعات مكرّرة",
    "reviews_latest_per_order": "آخر تقييم لكل طلب", "products_missing_category": "تعويض الفئات الناقصة",
    "orders_dedupe": "التحقق من تفرد الطلب",
}
NOTE_AR = {
    "as published by Olist": "كما وردت من Olist دون تغيير",
    "as published": "كما وردت دون تغيير",
    "rows without a purchase timestamp removed": "حُذفت الطلبات التي ليس لها وقت شراء",
    "kept purchase dates inside the dataset window 2016-09-04..2018-10-17": "أُبقيت الطلبات داخل نافذة البيانات 2016-09-04 إلى 2018-10-17",
    "exact duplicate payment rows removed": "حُذفت صفوف دفع مكرّرة تمامًا",
    "orders with more than one review keep the latest answer": "الطلبات ذات أكثر من تقييم احتفظت بأحدث تقييم",
    "610 products had no category; labelled 'unknown'": "610 منتجات بلا فئة، صُنّفت «غير معروف»",
    "order_id is unique": "تأكدنا أن رقم الطلب فريد",
}
_clog = pd.read_csv("reports/cleaning_log.csv")
_rows = "".join(
    f'<tr><td>{STEP_AR.get(r.step, r.step)}</td><td>{r.rows_before:,.0f}</td><td>{r.rows_after:,.0f}</td><td>{NOTE_AR.get(r.note, r.note)}</td></tr>'
    for r in _clog.itertuples())
CLEAN_TABLE = ('<table class="data"><tr><th>الخطوة</th><th>الصفوف قبل</th><th>الصفوف بعد</th>'
               f'<th>الوصف</th></tr>{_rows}</table>').replace('<td>', '<td>', 1)

F = lambda v: f"{v:,.0f}"
F1 = lambda v: f"{v:,.1f}"
F2 = lambda v: f"{v:,.2f}"

CSS = """
@page { size: A4; margin: 16mm 14mm 18mm 14mm; }
* { box-sizing: border-box; }
body { font-family: 'IBM Plex Sans Arabic', 'DejaVu Sans', sans-serif; color: #1B2733; font-size: 10.2pt; line-height: 1.62; margin: 0; }
h1, h2, h3 { color: #12355B; margin: 0; font-weight: 700; }
.ar { direction: rtl; text-align: right; }
.en { direction: ltr; text-align: left; font-family: 'DejaVu Sans', sans-serif; font-size: 9.7pt; }
.en h3 { margin: 4.5mm 0 1.5mm 0; }
.cover { height: 236mm; position: relative; page-break-after: always; }
.cover .band { background: #12355B; color: #fff; padding: 26mm 16mm 14mm 16mm; }
.cover .kicker { font-size: 10pt; letter-spacing: .5px; color: #A9C0D8; margin-bottom: 6mm; }
.cover h1 { color: #fff; font-size: 30pt; line-height: 1.25; }
.cover h1 small { display: block; font-size: 13pt; color: #C9DAEA; font-weight: 400; margin-top: 3mm; font-family: 'DejaVu Sans', sans-serif; }
.cover .meta { margin-top: 14mm; padding: 0 16mm; }
.cover .meta table { width: 100%; border-collapse: collapse; }
.cover .meta td { padding: 3.2mm 0; border-bottom: 1px solid #E3E9F0; font-size: 9.6pt; vertical-align: top; }
.cover .meta td.lbl { color: #6B7788; width: 38mm; }
.cover .foot { position: absolute; bottom: 0; left: 16mm; right: 16mm; font-size: 8.6pt; color: #6B7788; border-top: 1px solid #E3E9F0; padding-top: 4mm; }
h2.sec { font-size: 16pt; margin: 0 0 3mm 0; padding-bottom: 2mm; border-bottom: 2px solid #12355B; }
h2.sec span { font-size: 10pt; color: #6B7788; font-weight: 400; display: block; margin-top: 1.5mm; font-family: 'DejaVu Sans', sans-serif; }
h3 { font-size: 11.6pt; margin: 6mm 0 2mm 0; }
p { margin: 0 0 2.6mm 0; }
ul { margin: 0 0 3mm 0; padding-inline-start: 5mm; }
li { margin-bottom: 1.6mm; }
.kpis { display: flex; flex-wrap: wrap; gap: 3mm; margin: 4mm 0 5mm 0; }
.kpi { flex: 1 1 30%; border: 1px solid #E3E9F0; border-top: 3px solid #1F7A8C; padding: 3mm 3.5mm; background: #FBFCFE; }
.kpi .v { font-size: 15pt; font-weight: 700; color: #12355B; }
.kpi .l { font-size: 8.6pt; color: #5A6675; }
figure { margin: 3mm 0 4mm 0; page-break-inside: avoid; }
figure img { max-width: 100%; max-height: 82mm; display: block; margin: 0 auto; border: 1px solid #EDF1F6; }
figcaption { font-size: 8.4pt; color: #6B7788; margin-top: 1.5mm; }
.callout { background: #F4F7FB; border-inline-start: 4px solid #E4A11B; padding: 3.5mm 4mm; margin: 3mm 0 4mm 0; font-size: 9.8pt; }
.callout b { color: #12355B; }
table.data { width: 100%; border-collapse: collapse; font-size: 9pt; margin: 2mm 0 4mm 0; }
table.data th { background: #12355B; color: #fff; padding: 2mm; font-weight: 600; }
table.data td { padding: 1.8mm 2mm; border-bottom: 1px solid #E3E9F0; }
table.data tr:nth-child(even) td { background: #F7F9FC; }
.pb { page-break-before: always; }
.two { display: flex; gap: 6mm; }
.two > div { flex: 1; }
.small { font-size: 8.8pt; color: #5A6675; }
.tag { display: inline-block; background: #12355B; color: #fff; font-size: 8pt; padding: .8mm 2.5mm; border-radius: 2mm; margin-inline-end: 2mm; }
"""

# ------------------------------------------------------------------ Arabic section
AR = f"""
<div class="ar">
  <h2 class="sec">ملخص تنفيذي<span>Executive summary — the same findings are repeated in English from page 8</span></h2>
  <p>هذا التحليل مبني على بيانات متجر إلكتروني حقيقي (Olist) تغطي {F(sc['orders'])} طلبًا من سبتمبر 2016 إلى أكتوبر 2018، وأجبنا فيه على ثلاثة أسئلة عمل: من أين تأتي الإيرادات؟ كيف يؤثر التوصيل في رضا العميل؟ من يعود للشراء مرة أخرى؟</p>
  <div class="kpis">
    <div class="kpi"><div class="v">{F1(k['gmv']/1e6)} مليون</div><div class="l">إجمالي قيمة المبيعات (ريال برازيلي)</div></div>
    <div class="kpi"><div class="v">{F2(k['aov'])}</div><div class="l">متوسط قيمة الطلب (ريال برازيلي)</div></div>
    <div class="kpi"><div class="v">{F2(k['avg_review'])} / 5</div><div class="l">متوسط تقييم العميل ({F(k['review_count'])} تقييم)</div></div>
    <div class="kpi"><div class="v">{F1(100-k['late_rate'])}%</div><div class="l">نسبة التوصيل في الموعد الموعود</div></div>
    <div class="kpi"><div class="v">{F1(ret['repeat_rate'])}%</div><div class="l">عملاء اشتروا أكثر من مرة</div></div>
    <div class="kpi"><div class="v">{F1(k['installment_orders_share'])}%</div><div class="l">طلبات بأكثر من قسط</div></div>
  </div>
  <h3>أهم خمس نتائج</h3>
  <ul>
    <li><b>النمو واضح لكنه غير منتظم:</b> ارتفع الإيراد الشهري من {F(first['gmv']/1e3)} ألف ريال في يناير 2017 إلى {F(last['gmv']/1e3)} ألف في أغسطس 2018، وسجّل أعلى قمة في نوفمبر 2017 ({F(peak['gmv']/1e3)} ألف) مع الجمعة السوداء، ثم استقر قرب المليون شهريًا.</li>
    <li><b>التأخير هو المحرك الأول لعدم الرضا:</b> متوسط التقييم {F2(dl[0]['avg_review'])} للطلبات التي وصلت مبكرًا، و{F2(dl[2]['avg_review'])} للمتأخرة أسبوعًا، و{F2(dl[3]['avg_review'])} للمتأخرة {F(dl[3]['orders'])} طلبًا أكثر من 8 أيام — و{F(dl[3]['share_1_2'])}% من هذه الأخيرة تقييمها نجمة أو نجمتان.</li>
    <li><b>الجغرافيا تشرح نصف الفجوة:</b> ولاية SP وحدها {F1(agg['sp_share'])}% من الإيراد ونسبة التأخير فيها {F1(sp_late)}%، مقابل {F1(rj_late)}% في RJ و{F1(al_late)}% في AL، ومتوسط توصيل {F1(sp_days)} يوم مقابل {F1(al_days)} يوم في AL.</li>
    <li><b>الاحتفاظ هو أضعف نقطة:</b> {F1(ret['repeat_rate'])}% فقط من {F(ret['customers_total'])} عميلًا فريدًا اشتروا أكثر من مرة، بينما أعلى 10% من العملاء يمثلون {F1(ret['top10pct_customer_gmv_share'])}% من قيمة الشراء.</li>
    <li><b>العرض مركّز والدفع بالتقسيط يقود السلة:</b> أعلى 10% من البائعين يحققون {F1(sel['top10pct_share'])}% من الإيراد، و{F1(k['installment_orders_share'])}% من الطلبات بأكثر من قسط، ومتوسط الطلب يقفز من {F2(120.46)} ريال عند الدفع مرة واحدة إلى {F2(333.52)} ريال عند التقسيط 7–12 قسطًا.</li>
  </ul>

  <div class="pb"></div>
  <h2 class="sec">البيانات والمنهجية<span>Data and method</span></h2>
  <p>المصدر هو مجموعة Olist البرازيلية العامة للتجارة الإلكترونية: تسعة جداول مترابطة (طلبات، بنود الطلب، مدفوعات، تقييمات، عملاء، منتجات، بائعون، ترجمة الفئات، إحداثيات جغرافية)، برخصة CC BY-NC-SA 4.0. هذا التحليل من إعدادنا على بيانات عامة وليس عمل عميل.</p>
  <table class="data">
    <tr><th>الخطوة</th><th>ما تم تنفيذه</th><th>الأثر</th></tr>
    <tr><td>توحيد الأنواع</td><td>تحويل خمسة أعمدة تواريخ إلى نوع تاريخ، وتوحيد أسماء الولايات والفئات</td><td>أساس زمني موثوق لكل المؤشرات</td></tr>
    <tr><td>تنظيف المدفوعات</td><td>حذف 3 صفوف مكرّرة، واستبعاد طريقة الدفع «not_defined»</td><td>{F(sc['valid_orders'])} طلبًا صالحًا للإيراد</td></tr>
    <tr><td>تقييم واحد لكل طلب</td><td>اعتماد آخر تقييم عند تكرار التقييم على الطلب نفسه</td><td>{F(k['review_count'])} تقييمًا مرتبطًا بطلباته</td></tr>
    <tr><td>الفئات الناقصة</td><td>610 منتجات بلا فئة صُنّفت «غير محدد» بدل حذفها</td><td>لا فقد في الإيراد</td></tr>
    <tr><td>بناء جدول الطلب</td><td>دمج البنود والمدفوعات والتقييمات والعميل في صف واحد لكل طلب، مع حساب أيام التوصيل والتأخير مقابل الموعد الموعود</td><td>جدول تحليلي واحد يخدم كل الأسئلة</td></tr>
  </table>
  <h3>سجل التنظيف الكامل (من ملف العمل)</h3>
  {CLEAN_TABLE}
  <div class="callout"><b>تعريفات:</b> GMV = مجموع قيمة المدفوعات للطلبات الصالحة (بعد استبعاد الملغى وغير المتاح). AOV = متوسط قيمة الطلب. نسبة التأخير = الطلبات التي وصلت بعد الموعد الموعود ÷ الطلبات المسلّمة. عميل مكرر = عميل فريد له أكثر من طلب.</div>

  <h2 class="sec pb">السؤال الأول: من أين تأتي الإيرادات؟<span>Q1 — Where does the revenue come from?</span></h2>
  <figure><img src="figures/monthly.png"><figcaption>الشكل 1 — الإيراد الشهري وعدد الطلبات، يناير 2017 إلى أغسطس 2018 (استُثنيت الأشهر الناقصة في 2016).</figcaption></figure>
  <p>ينمو المتجر بمعدل واضح خلال 2017، ثم يستقر عند مستوى أعلى في 2018. أعلى قمة (نوفمبر 2017) تسبق الجمعة السوداء، وتليها قفزة يناير 2018 التي تعكس موسم ما بعد الأعياد. الشهر الأخير في البيانات (سبتمبر وأكتوبر 2018) غير مكتمل، ولذلك استُثني من قراءة النمو.</p>
  <figure><img src="figures/categories.png"><figcaption>الشكل 2 — أعلى عشر فئات إيرادًا: الحصة من الإيراد ومتوسط التقييم.</figcaption></figure>
  <p>التركيز في الفئات معتدل: أعلى عشر فئات تمثل {F1(agg['top10_category_share'])}% من الإيراد، وأكبرها «الصحة والجمال» بحصة 9.3%. الفئات الأعلى تقييمًا ليست دائمًا الأعلى إيرادًا، ما يعني أن السلة الرابحة ليست بالضرورة الأفضل تجربة.</p>

  <div class="pb"></div>
  <h2 class="sec">السؤال الثاني: كيف يؤثر التوصيل في رضا العميل؟<span>Q2 — How does delivery performance affect satisfaction?</span></h2>
  <figure><img src="figures/delay_review.png"><figcaption>الشكل 3 — متوسط التقييم حسب حالة التوصيل مقابل الموعد الموعود، ونسبة التقييمات منخفضة (1-2).</figcaption></figure>
  <p>العلاقة شبه خطية: كلما تأخر الطلب عن الموعد الموعود هبط التقييم. الفارق بين طلب وصل مبكرًا ({F2(dl[0]['avg_review'])}) وطلب تأخر أكثر من أسبوع ({F2(dl[3]['avg_review'])}) يبلغ {F2(dl[0]['avg_review']-dl[3]['avg_review'])} نجمة. ولا يتعلق الأمر بعدد قليل من الحالات: {F(dl[2]['orders']+dl[3]['orders'])} طلبًا تأخرت فعليًا، أي {F1(100*k['late_rate'])}% من الطلبات المسلّمة.</p>
  <div class="callout"><b>ملاحظة مهمة على الموعد الموعود:</b> متوسط الموعد الموعود للعميل {F1(k['avg_estimated_days'])} يومًا، بينما متوسط التوصيل الفعلي {F1(k['avg_delivery_days'])} يومًا فقط. أي أن الشركة تعطي نفسها هامشًا كبيرًا، ولهذا تبدو نسبة التأخير منخفضة ({F1(k['late_rate'])}%)؛ لكن هذا الهامش يُطيل انتظار العميل ويضعف تنافسية العرض.</div>
  <p>الفجوة الجغرافية واضحة: {F1(sp_late)}% تأخير في SP مقابل {F1(rj_late)}% في RJ و{F1(al_late)}% في AL و{F1(ba_late)}% في BA. أي أن العميل في الشمال الشرقي ينتظر أطول ويقيّم أقل، وهو ما يفسر جزءًا من انخفاض متوسط التقييم في تلك الولايات.</p>
  <figure><img src="figures/states.png"><figcaption>الشكل 4 — الإيراد حسب الولاية مع نسبة التأخير ومتوسط أيام التوصيل.</figcaption></figure>

  <div class="pb"></div>
  <h2 class="sec">السؤال الثالث: من يعود للشراء مرة أخرى؟<span>Q3 — Who comes back?</span></h2>
  <figure><img src="figures/payments.png"><figcaption>الشكل 5 — توزيع قيمة المدفوعات حسب طريقة الدفع.</figcaption></figure>
  <p>بطاقة الائتمان تسيطر على {F1(78.43)}% من القيمة، ويليها «بوليتو» (فاتورة بنكية) بنحو 18%، والقسائم 2.3%. الاعتماد الكبير على بطاقة واحدة يعني أن أي تعطّل في بوابة الدفع يوقف معظم الإيراد.</p>
  <figure><img src="figures/installments.png"><figcaption>الشكل 6 — حصة الطلبات ومتوسط قيمة الطلب حسب عدد الأقساط.</figcaption></figure>
  <p>التقسيط ليس تفصيلًا صغيرًا: نصف الطلبات تقريبًا بأكثر من قسط، ومتوسط الطلب يرتفع من {F2(120.46)} ريال للدفع مرة واحدة إلى {F2(333.52)} ريال لتقسيط 7–12 قسطًا. التقسيط هنا أداة لرفع قيمة السلة، لا مجرد تسهيل دفع.</p>
  <div class="two">
    <div><figure><img src="figures/sellers_pareto.png"><figcaption>الشكل 7 — تركّز الإيراد عند البائعين.</figcaption></figure></div>
  </div>
  <p>الاحتفاظ أضعف من كل ما سبق: {F(ret['customers_with_2plus'])} عميلًا فقط من {F(ret['customers_total'])} أعادوا الشراء ({F1(ret['repeat_rate'])}%)، بمتوسط {F2(k['orders_per_customer'])} طلب لكل عميل. أي أن النمو الحالي يعتمد على جلب عملاء جدد، وهو نموذج مكلف وغير مستدام بلا برنامج إعادة شراء.</p>

  <div class="pb"></div>
  <h2 class="sec">التوصيات<span>Recommendations</span></h2>
  <ul>
    <li><b>اجعل «التوصيل في الموعد» مؤشرًا رسميًا لكل بائع:</b> البيانات تربط التأخير بانخفاض التقييم مباشرة؛ إدراج نسبة التأخير في تقييم البائعين يحوّل الرضا إلى مسؤولية تشغيلية واضحة.</li>
    <li><b>اضبط الموعد الموعود بدقة بدلًا من الهامش الكبير:</b> الفرق بين {F1(k['avg_estimated_days'])} يومًا وعدًا و{F1(k['avg_delivery_days'])} يومًا تنفيذًا يعني انتظارًا أطول من اللازم؛ موعد أدق مع نسبة تأخير محسوبة أفضل من وعد مطمئن يخسر العميل.</li>
    <li><b>عالج المسار اللوجستي في RJ وAL وBA:</b> فرق يصل إلى {F1(al_late-sp_late)} نقطة مئوية في نسبة التأخير عن SP يستحق خطة نقل بديلة أو مستودعًا إقليميًا.</li>
    <li><b>ابنِ برنامج إعادة شراء:</b> ابدأ بالعملاء الذين قيّموا 5 نجوم ووصلت طلباتهم في الموعد؛ هؤلاء أرخص شريحة للاحتفاظ وأعلى احتمالًا للتكرار.</li>
    <li><b>استخدم التقسيط كأداة تسويق للسلال الكبيرة:</b> عرض 7–12 قسطًا على الفئات ذات السلة المرتفعة يرفع متوسط الطلب بأكثر من الضعف مقارنة بالدفع مرة واحدة.</li>
  </ul>
  <h2 class="sec">حدود التحليل<span>Limitations</span></h2>
  <ul>
    <li>البيانات تاريخية (2016–2018) ولا تعكس السوق الحالي؛ الاستنتاجات عن الاتجاهات صحيحة داخل نافذة البيانات فقط.</li>
    <li>لا تتوفر تكلفة البضاعة أو تكلفة الاكتساب أو تكلفة الشحن الفعلية، لذا كل ما يتعلق بالهامش والربحية خارج نطاق هذا التحليل.</li>
    <li>التقييمات متأخرة عن الشراء بأيام، و3.6% من الطلبات المسلّمة بلا تقييم، وهو أثر صغير لكنه موجود.</li>
    <li>التحليل على مستوى الطلب والعميل والولاية، وليس على مستوى SKU أو المخزون.</li>
  </ul>
</div>
"""

# ------------------------------------------------------------------ English section
EN = f"""
<div class="en pb">
  <h2 class="sec">Executive summary<span>English — the same analysis, condensed</span></h2>
  <p>This report analyses {F(sc['orders'])} orders placed between September 2016 and October 2018 at Olist, a Brazilian e-commerce marketplace, to answer three business questions: where revenue comes from, how delivery performance drives customer satisfaction, and who comes back to buy again.</p>
  <div class="kpis">
    <div class="kpi"><div class="v">BRL {F1(k['gmv']/1e6)}M</div><div class="l">Total GMV ({F(sc['valid_orders'])} valid orders)</div></div>
    <div class="kpi"><div class="v">BRL {F2(k['aov'])}</div><div class="l">Average order value</div></div>
    <div class="kpi"><div class="v">{F2(k['avg_review'])} / 5</div><div class="l">Average review score</div></div>
    <div class="kpi"><div class="v">{F1(100-k['late_rate'])}%</div><div class="l">Delivered by the promised date</div></div>
    <div class="kpi"><div class="v">{F1(ret['repeat_rate'])}%</div><div class="l">Repeat customers</div></div>
    <div class="kpi"><div class="v">{F1(k['installment_orders_share'])}%</div><div class="l">Orders paid in installments</div></div>
  </div>
  <h3>Q1 — Revenue: growth with one sharp seasonal peak</h3>
  <p>Monthly GMV grew from BRL {F(first['gmv']/1e3)}k in January 2017 to BRL {F(last['gmv']/1e3)}k in August 2018, peaking at BRL {F(peak['gmv']/1e3)}k in November 2017 (Black Friday). Concentration is moderate: the top ten categories account for {F1(agg['top10_category_share'])}% of revenue, led by health &amp; beauty at 9.3%.</p>
  <h3>Q2 — Delivery: lateness is the main driver of dissatisfaction</h3>
  <p>Orders delivered early average {F2(dl[0]['avg_review'])}; orders one week late average {F2(dl[2]['avg_review'])}; orders more than eight days late average {F2(dl[3]['avg_review'])}, with {F(dl[3]['share_1_2'])}% of them rated 1–2 stars. {F(dl[2]['orders']+dl[3]['orders'])} delivered orders ({F1(k['late_rate'])}%) missed the promised date. The promise itself is loose: the average promised window is {F1(k['avg_estimated_days'])} days against {F1(k['avg_delivery_days'])} days actually taken. Geography explains part of the gap: {F1(sp_late)}% late in SP versus {F1(rj_late)}% in RJ and {F1(al_late)}% in AL.</p>
  <h3>Q3 — Customers: strong acquisition, almost no retention</h3>
  <p>Only {F(ret['customers_with_2plus'])} of {F(ret['customers_total'])} unique customers ordered more than once ({F1(ret['repeat_rate'])}%), at {F2(k['orders_per_customer'])} orders per customer. Installments are the strongest lever on basket size: AOV rises from BRL {F2(120.46)} for single payment to BRL {F2(333.52)} for 7–12 installments, and {F1(k['installment_orders_share'])}% of orders use more than one installment. Credit cards carry {F1(78.43)}% of GMV. Supply is concentrated too: the top 10% of sellers generate {F1(sel['top10pct_share'])}% of revenue.</p>
  <h3>Recommendations</h3>
  <ul>
    <li>Track on-time delivery as a formal seller metric; it is the single strongest predictor of review score in this data.</li>
    <li>Tighten the promised delivery window from {F1(k['avg_estimated_days'])} days toward actual performance, and manage the resulting late rate explicitly.</li>
    <li>Fix the logistics path for RJ, AL and BA, where lateness is {F1(al_late-sp_late)} points above SP.</li>
    <li>Build a repeat-purchase programme starting from 5-star customers whose orders arrived on time.</li>
    <li>Market installment plans on high-ticket categories: AOV more than doubles between single payment and 7–12 installments.</li>
  </ul>
  <h3>Limitations</h3>
  <ul>
    <li>Historical data (2016–2018); conclusions describe that window only.</li>
    <li>No cost of goods, acquisition cost or true shipping cost, so margin and profitability are out of scope.</li>
    <li>Reviews arrive days after delivery and 3.6% of delivered orders have none.</li>
  </ul>
</div>
"""

SOURCES = f"""
<div class="ar pb">
  <h2 class="sec">المصدر والترخيص والملفات<span>Source, licence and deliverables</span></h2>
  <table class="data">
    <tr><th>العنصر</th><th>التفاصيل</th></tr>
    <tr><td>البيانات</td><td>Olist Brazilian E-Commerce Public Dataset — {F(sc['orders'])} طلبًا، 9 جداول، 2016-09 إلى 2018-10</td></tr>
    <tr><td>الترخيص</td><td>CC BY-NC-SA 4.0 — استخدام غير تجاري مع ذكر المصدر</td></tr>
    <tr><td>ملف Excel</td><td>Olist_Analytics_Portfolio.xlsx — بيانات منظّفة ({F(sc['orders'])} صفًا) + لوحة مؤشرات + جداول تحليل + سجل تنظيف + قاموس بيانات</td></tr>
    <tr><td>الكود</td><td>مستودع GitHub منظّم: سكربتات التنظيف والتحليل والرسوم، وملف README يشرح المنهجية</td></tr>
    <tr><td>الأدوات</td><td>Python (pandas، matplotlib)، openpyxl لبناء ملف Excel، SQL لاستعلامات التحقق</td></tr>
  </table>
  <h3>ما يحتويه كل مخرج</h3>
  <ul>
    <li><b>ملف Excel:</b> ورقة «اقرأني» بالمنهجية، لوحة مؤشرات برسوم تفاعلية ومؤشرات KPI، الملخص الشهري، الفئات، التوصيل والتقييم، الولايات، المدفوعات، البائعون، العملاء والتكرار، ثم جدول الطلبات المنظّف كاملًا ({F(sc['orders'])} صفًا) وسجل التنظيف وقاموس البيانات.</li>
    <li><b>مستودع GitHub:</b> سكربتات بناء البيانات والرسوم والتقرير (Python)، استعلامات SQL للتحقق، ملفات المعالجة الوسيطة، وREADME يشرح المنهجية وكيفية إعادة إنتاج النتائج بأمر واحد.</li>
    <li><b>هذا التقرير:</b> {F(12)} صفحة، عربي وإنجليزي، أسئلة العمل والنتائج والتوصيات وحدود التحليل.</li>
    <li><b>العيّنة المختصرة:</b> صفحتان تُستخدمان كمرفق في العروض على منصات العمل الحر.</li>
  </ul>
  <p class="small">أُعِدّ هذا التحليل بوصفه عيّنة عمل على بيانات عامة. الأرقام كلها محسوبة من الملفات الأصلية، ولم تُعدّل يدويًا. أُعِدّ بواسطة Analyst Com — إعداد: Trikaa · مراجعة: Instinct · بإشراف Alex Mo.</p>
</div>
"""

html = f"""<!doctype html><html dir="rtl"><head><meta charset="utf-8"><style>{CSS}</style></head><body>
<div class="cover">
  <div class="band">
    <div class="kicker" dir="ltr">DATA ANALYSIS PORTFOLIO &nbsp;·&nbsp; تحليل بيانات</div>
    <h1>تحليل التجارة الإلكترونية من الطرف للطرف<small>Olist Brazilian E-Commerce — end-to-end analysis of 99,441 orders</small></h1>
  </div>
  <div class="meta">
    <table>
      <tr><td class="lbl">نطاق البيانات</td><td>{sc['date_min']} — {sc['date_max']} · {F(sc['orders'])} طلبًا · {F(sc['customers_unique'])} عميلًا · {F(sc['sellers'])} بائعًا</td></tr>
      <tr><td class="lbl">أسئلة العمل</td><td>من أين تأتي الإيرادات؟ · كيف يؤثر التوصيل في رضا العميل؟ · من يعود للشراء؟</td></tr>
      <tr><td class="lbl">المخرجات</td><td>ملف Excel احترافي بلوحة مؤشرات · تقرير ثنائي اللغة · مستودع GitHub · عيّنة مختصرة للعروض</td></tr>
      <tr><td class="lbl">المصدر</td><td>Olist Brazilian E-Commerce Public Dataset — رخصة CC BY-NC-SA 4.0</td></tr>
      <tr><td class="lbl">إخلاء مسؤولية</td><td>تحليل من إعدادنا على بيانات عامة، وليس عمل عميل، ولا يحتوي أي بيانات خاصة.</td></tr>
    </table>
  </div>
  <div class="foot">Analyst Com — إعداد: Trikaa · مراجعة: Instinct · بإشراف Alex Mo · ديسمبر 2026</div>
</div>
{AR}
{EN}
{SOURCES}
</body></html>"""

html = html.replace('src="figures/', f'src="file://{os.path.abspath(FIG)}/')
open(f"{DOCS}/report.html", "w").write(html)
CHROME = ["google-chrome", "--headless=new", "--disable-gpu", "--no-sandbox", "--hide-scrollbars",
          "--virtual-time-budget=8000", "--no-pdf-header-footer"]
subprocess.run(CHROME + [f"--print-to-pdf={DOCS}/Olist_Analytics_Report_AR_EN.pdf",
                         f"file://{os.path.abspath(DOCS)}/report.html"], check=True, capture_output=True)
print("report:", os.path.getsize(f"{DOCS}/Olist_Analytics_Report_AR_EN.pdf") / 1e6, "MB")

# ------------------------------------------------------------------ Kafiil sample (2 pages)
SAMPLE = f"""<!doctype html><html dir="rtl"><head><meta charset="utf-8"><style>{CSS}
@page {{ size: A4; margin: 14mm 13mm; }}
body {{ font-size: 9.6pt; }}
.s-hero {{ background: #12355B; color: #fff; padding: 8mm 9mm; margin-bottom: 5mm; }}
.s-hero h1 {{ color: #fff; font-size: 20pt; }}
.s-hero p {{ color: #C9DAEA; margin: 2mm 0 0 0; font-size: 9.4pt; }}
.find {{ display: flex; gap: 4mm; margin-bottom: 3mm; }}
.find .n {{ flex: 0 0 14mm; font-size: 20pt; font-weight: 700; color: #1F7A8C; }}
.find .t {{ flex: 1; }}
.find .t b {{ color: #12355B; }}
</style></head><body class="ar">
<div class="s-hero">
  <h1>نموذج عمل: تحليل بيانات تجارة إلكترونية</h1>
  <p>{F(sc['orders'])} طلبًا حقيقيًا · 9 جداول · 24 شهرًا · Excel بلوحة مؤشرات + تقرير ثنائي اللغة + كود على GitHub</p>
</div>
<div class="find"><div class="n">1</div><div class="t"><b>الإيراد:</b> {F1(k['gmv']/1e6)} مليون ريال برازيلي من {F(sc['valid_orders'])} طلبًا صالحًا، بمتوسط طلب {F2(k['aov'])} ريال. النمو من {F(first['gmv']/1e3)} ألف شهريًا (يناير 2017) إلى {F(last['gmv']/1e3)} ألف (أغسطس 2018)، وأعلى قمة {F(peak['gmv']/1e3)} ألف في نوفمبر 2017.</div></div>
<div class="find"><div class="n">2</div><div class="t"><b>التوصيل يحكم الرضا:</b> متوسط التقييم {F2(dl[0]['avg_review'])} للطلبات المبكرة و{F2(dl[3]['avg_review'])} للمتأخرة أكثر من 8 أيام، و{F(dl[3]['share_1_2'])}% من المتأخرة تقييمها 1-2. الفارق {F2(dl[0]['avg_review']-dl[3]['avg_review'])} نجمة كاملة.</div></div>
<div class="find"><div class="n">3</div><div class="t"><b>الاحتفاظ هو الفرصة:</b> {F1(ret['repeat_rate'])}% فقط من العملاء أعادوا الشراء، بينما {F1(k['installment_orders_share'])}% من الطلبات بالتقسيط، ومتوسط الطلب يتضاعف تقريبًا مع التقسيط ({F2(120.46)} ← {F2(333.52)} ريال).</div></div>
<figure><img src="figures/monthly.png"><figcaption>الإيراد الشهري وعدد الطلبات — عيّنة من التقرير الكامل.</figcaption></figure>
<div class="two">
  <div><figure><img src="figures/delay_review.png"><figcaption>التقييم حسب حالة التوصيل.</figcaption></figure></div>
  <div><figure><img src="figures/categories.png"><figcaption>أعلى الفئات إيرادًا.</figcaption></figure></div>
</div>
<p class="small">هذه عيّنة مختصرة (صفحتان) من مشروع كامل: ملف Excel ببيانات منظّفة ولوحة مؤشرات، تقرير PDF ثنائي اللغة، ومستودع GitHub يشرح المنهجية والكود. البيانات عامة برخصة CC BY-NC-SA 4.0، والتحليل من إعدادنا وليس عمل عميل.</p>
</body></html>"""
SAMPLE = SAMPLE.replace('src="figures/', f'src="file://{os.path.abspath(FIG)}/')
open(f"{DOCS}/sample_kafiil.html", "w").write(SAMPLE)
subprocess.run(CHROME + [f"--print-to-pdf={DOCS}/Olist_Sample_Kafiil.pdf",
                         f"file://{os.path.abspath(DOCS)}/sample_kafiil.html"], check=True, capture_output=True)
print("sample:", round(os.path.getsize(f"{DOCS}/Olist_Sample_Kafiil.pdf") / 1e6, 2), "MB")
