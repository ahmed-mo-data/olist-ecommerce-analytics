#!/usr/bin/env python3
"""Build the deliverable Excel workbook: cleaned data, analysis tables, dashboard."""
import json
import os
import sys
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference, Series
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

PROC, REP = "data/processed", "reports"
PREVIEW = "--preview" in sys.argv
OUT = "reports/preview_dashboard.xlsx" if PREVIEW else "reports/Olist_Analytics_Portfolio.xlsx"

NAVY = "12355B"
TEAL = "1F7A8C"
AMBER = "E4A11B"
LIGHT = "EEF2F7"
WHITE = "FFFFFF"
GREY_TXT = "44505F"

F_TITLE = Font(name="Arial", size=20, bold=True, color=WHITE)
F_SUB = Font(name="Arial", size=11, color=WHITE)
F_H = Font(name="Arial", size=11, bold=True, color=WHITE)
F_B = Font(name="Arial", size=11, color="1B2733")
F_KPI = Font(name="Arial", size=22, bold=True, color=NAVY)
F_KPIL = Font(name="Arial", size=10, color=GREY_TXT)
F_SEC = Font(name="Arial", size=13, bold=True, color=NAVY)
FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_LIGHT = PatternFill("solid", fgColor=LIGHT)
FILL_TEAL = PatternFill("solid", fgColor=TEAL)
THIN = Side(style="thin", color="D5DCE6")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
RTL = Alignment(horizontal="right", vertical="center", readingOrder=2, wrap_text=True)
CTR = Alignment(horizontal="center", vertical="center", wrap_text=True)

agg = json.load(open(f"{PROC}/aggregates.json"))
monthly = pd.read_csv(f"{PROC}/monthly.csv")
cat = pd.read_csv(f"{PROC}/category.csv")
delay = pd.read_csv(f"{PROC}/delay_vs_review.csv")
geo = pd.read_csv(f"{PROC}/state.csv")
pay = pd.read_csv(f"{PROC}/payment_mix.csv")
inst = pd.read_csv(f"{PROC}/installments.csv")
sellers = pd.read_csv(f"{PROC}/sellers.csv")
cohort = pd.read_csv(f"{PROC}/cohorts.csv")
clog = pd.read_csv(f"{REP}/cleaning_log.csv")
fact = pd.read_csv(f"{PROC}/orders_fact.csv", parse_dates=[
    "order_purchase_timestamp", "order_approved_at", "order_delivered_carrier_date",
    "order_delivered_customer_date", "order_estimated_delivery_date"])

k = agg["kpi"]
sc = agg["scope"]

wb = Workbook()

# ------------------------------------------------------------------ helpers
def sheet(name, tab_color=None):
    ws = wb.create_sheet(name)
    ws.sheet_view.rightToLeft = True
    ws.sheet_view.showGridLines = False
    if tab_color:
        ws.sheet_properties.tabColor = tab_color
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    return ws


def banner(ws, title, subtitle, last_col=10):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    c = ws.cell(row=1, column=1, value=title)
    c.font, c.alignment, c.fill = F_TITLE, CTR, FILL_NAVY
    ws.row_dimensions[1].height = 34
    c2 = ws.cell(row=2, column=1, value=subtitle)
    c2.font, c2.alignment, c2.fill = F_SUB, CTR, FILL_NAVY
    ws.row_dimensions[2].height = 20


def table(ws, df, start_row, widths=None, fmts=None, header_row=True, banded=True):
    """Write a DataFrame starting at (start_row, 1). fmts: {col: number_format}"""
    fmts = fmts or {}
    for j, col in enumerate(df.columns, start=1):
        if header_row:
            c = ws.cell(row=start_row, column=j, value=str(col))
            c.font, c.fill, c.alignment, c.border = F_H, FILL_NAVY, CTR, BOX
    for i, row in enumerate(df.itertuples(index=False), start=start_row + 1):
        for j, col in enumerate(df.columns, start=1):
            v = row[j - 1]
            if isinstance(v, float) and pd.isna(v):
                v = None
            c = ws.cell(row=i, column=j, value=v)
            c.font, c.border = F_B, BOX
            c.alignment = Alignment(horizontal="center" if not isinstance(v, str) else "right", vertical="center")
            if col in fmts:
                c.number_format = fmts[col]
            if banded and (i - start_row) % 2 == 0:
                c.fill = FILL_LIGHT
    if widths:
        for j, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(j)].width = w
    return start_row + len(df) + 1


def style_chart(ch, title, height=8.6, width=17.5):
    ch.title = title
    ch.height, ch.width = height, width
    ch.style = 2
    try:
        ch.y_axis.majorGridlines = None
    except Exception:
        pass


# ------------------------------------------------------------------ 1. Read me
ws = wb.active
ws.title = "اقرأني"
ws.sheet_view.rightToLeft = True
ws.sheet_view.showGridLines = False
ws.sheet_properties.tabColor = NAVY
banner(ws, "تحليل بيانات التجارة الإلكترونية — Olist البرازيل",
       "ملف تحليلي احترافي: بيانات منظّفة، جداول تحليل، لوحة مؤشرات، وتوثيق كامل للخطوات", 8)
ws.column_dimensions["A"].width = 4
ws.column_dimensions["B"].width = 26
ws.column_dimensions["C"].width = 100

readme = [
    ("الغرض", "تحليل أداء متجر إلكتروني حقيقي (Olist) على مدى سنتين: أين تأتي الإيرادات، كيف يؤثر التوصيل في رضا العميل، ومن يعود للشراء مرة أخرى. الملف مبني ليكون عيّنة عمل، وكل رقم فيه محسوب من البيانات نفسها."),
    ("مصدر البيانات", "Olist Brazilian E-Commerce Public Dataset — بيانات عامة لـ99,441 طلبًا من 2016-09 إلى 2018-10، 9 جداول مرتبطة (طلبات، بنود، مدفوعات، تقييمات، عملاء، منتجات، بائعون، ترجمة الفئات، إحداثيات)."),
    ("الترخيص", "CC BY-NC-SA 4.0 — استخدام غير تجاري مع ذكر المصدر. هذا التحليل من إعدادنا على بيانات عامة، وليس عمل عميل."),
    ("حجم البيانات", f"{sc['orders']:,} طلبًا · {sc['valid_orders']:,} طلبًا صالحًا للإيراد · {sc['customers_unique']:,} عميلًا فريدًا · {sc['sellers']:,} بائعًا · {sc['products']:,} منتجًا · {sc['categories']} فئة."),
    ("منهجية التنظيف", "توحيد أنواع التواريخ الخمسة، حذف التكرار في المدفوعات، اعتماد آخر تقييم لكل طلب، تعويض 610 منتجات بلا فئة بـ«غير محدد»، بناء جدول طلب واحد يدمج البنود والمدفوعات والتقييمات، وحساب أيام التوصيل والتأخير مقابل الموعد الموعود. التفاصيل في ورقة «سجل التنظيف»."),
    ("تعريفات مهمة", "GMV = مجموع قيمة المدفوعات لكل طلب صالح (بعد استبعاد الملغى وغير المتاح). AOV = متوسط قيمة الطلب. نسبة التأخير = الطلبات التي وصلت بعد الموعد الموعود ÷ الطلبات المسلّمة. عميل مكرر = عميل فريد له أكثر من طلب."),
    ("محتوى الملف", "لوحة المؤشرات · ملخص شهري · الفئات · التوصيل والتقييم · الولايات · المدفوعات · البائعون · العملاء والتكرار · الطلبات النظيفة (بيانات كاملة) · سجل التنظيف · قاموس البيانات."),
    ("حدود التحليل", "البيانات تاريخية (2016–2018) وبالريال البرازيلي، ولا تحتوي تكلفة البضاعة أو تكلفة الاكتساب، فالأرباح غير محسوبة. التقييمات متأخرة عن الشراء بأيام، و3.6% من الطلبات بلا تقييم."),
    ("من أعدّه", "تحليل بيانات من إعداد فريق Analyst Com — إعداد: Trikaa · مراجعة: Instinct · بإشراف Alex Mo."),
]
r = 4
for label, text in readme:
    ws.cell(row=r, column=2, value=label).font = Font(name="Arial", size=11, bold=True, color=NAVY)
    ws.cell(row=r, column=2).alignment = RTL
    ws.cell(row=r, column=2).fill = FILL_LIGHT
    c = ws.cell(row=r, column=3, value=text)
    c.font, c.alignment, c.border = F_B, RTL, BOX
    import math as _m
    _lines = _m.ceil(len(text) / 60) + text.count("\n")
    ws.row_dimensions[r].height = max(34, 15.5 * _lines + 10)
    r += 1

ws.print_area = "A1:C12"
ws.page_setup.orientation = "portrait"
ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr.fitToPage = True

# ------------------------------------------------------------------ 2. Dashboard
d = sheet("لوحة المؤشرات", TEAL)
d.page_setup.fitToHeight = 1   # the dashboard prints as one landscape page
banner(d, "لوحة مؤشرات أداء المتجر", f"{sc['date_min']} إلى {sc['date_max']} · {sc['valid_orders']:,} طلبًا صالحًا · العملة: ريال برازيلي (BRL)", 14)
for col in range(1, 15):
    d.column_dimensions[get_column_letter(col)].width = 12
d.column_dimensions["A"].width = 3

cards = [
    ("إجمالي قيمة المبيعات GMV", f"{k['gmv']/1e6:,.2f} مليون", "ريال برازيلي"),
    ("متوسط قيمة الطلب AOV", f"{k['aov']:,.2f}", "ريال برازيلي"),
    ("متوسط تقييم العميل", f"{k['avg_review']:.2f}", f"من 5 · {k['review_count']:,} تقييم"),
    ("نسبة التوصيل في الموعد", f"{100-k['late_rate']:.1f}%", f"متوسط التوصيل {k['avg_delivery_days']:.1f} يوم"),
    ("عملاء عائدون للشراء", f"{k['repeat_customer_rate']:.1f}%", f"{agg['retention']['customers_with_2plus']:,} من {agg['retention']['customers_total']:,}"),
    ("طلبات بالتقسيط", f"{k['installment_orders_share']:.1f}%", "أكثر من قسط واحد"),
]
col = 2
for label, value, note_txt in cards:
    d.merge_cells(start_row=4, start_column=col, end_row=4, end_column=col + 1)
    d.merge_cells(start_row=5, start_column=col, end_row=5, end_column=col + 1)
    d.merge_cells(start_row=6, start_column=col, end_row=6, end_column=col + 1)
    c = d.cell(row=4, column=col, value=label)
    c.font, c.alignment, c.fill = F_KPIL, CTR, FILL_LIGHT
    v = d.cell(row=5, column=col, value=value)
    v.font, v.alignment, v.fill = F_KPI, CTR, FILL_LIGHT
    n = d.cell(row=6, column=col, value=note_txt)
    n.font, n.alignment, n.fill = F_KPIL, CTR, FILL_LIGHT
    col += 2
d.row_dimensions[4].height = 22
d.row_dimensions[5].height = 30
d.row_dimensions[6].height = 18

# ---- chart source data on a hidden sheet
cd = wb.create_sheet("_chartdata")
cd.sheet_state = "hidden"

m = monthly[monthly["purchase_month"].between("2017-01", "2018-08")][["purchase_month", "gmv"]].copy()
m["gmv_k"] = (m["gmv"] / 1000).round(1)
table(cd, m[["purchase_month", "gmv_k"]].rename(columns={"purchase_month": "الشهر", "gmv_k": "الإيراد (ألف)"}), 1)
m_end = 1 + len(m)

top = cat.head(10)[["category_ar", "revenue"]].copy()
top["rev_k"] = (top["revenue"] / 1000).round(1)
top = top.iloc[::-1]
table(cd, top[["category_ar", "rev_k"]].rename(columns={"category_ar": "الفئة", "rev_k": "الإيراد (ألف)"}), m_end + 2)
c_start = m_end + 2
c_end = c_start + len(top)

dly = delay.copy()
dl_lbl = {"early_7plus": "أسرع من الموعد", "on_time": "في الموعد", "late_1_7": "متأخر 1-7 أيام", "late_8plus": "متأخر 8+ أيام"}
dly["الحالة"] = dly["delay_bucket"].map(dl_lbl)
table(cd, dly[["الحالة", "avg_review"]].rename(columns={"avg_review": "متوسط التقييم"}), c_end + 2)
d_start = c_end + 2
d_end = d_start + len(dly)

st = geo.head(8)[["customer_state", "gmv"]].copy()
st["gmv_k"] = (st["gmv"] / 1000).round(1)
table(cd, st[["customer_state", "gmv_k"]].rename(columns={"customer_state": "الولاية", "gmv_k": "الإيراد (ألف)"}), d_end + 2)
s_start = d_end + 2
s_end = s_start + len(st)

pay_lbl = {"credit_card": "بطاقة ائتمان", "boleto": "بوليتو", "voucher": "قسيمة", "debit_card": "بطاقة خصم"}
py = pay.copy()
py["الطريقة"] = py["payment_main_type"].map(pay_lbl)
table(cd, py[["الطريقة", "gmv_share_pct"]].rename(columns={"gmv_share_pct": "الحصة %"}), s_end + 2)
p_start = s_end + 2
p_end = p_start + len(py)

table(cd, inst.rename(columns={"inst_bucket": "الأقساط", "share_pct": "حصة الطلبات %"})[["الأقساط", "حصة الطلبات %"]], p_end + 2)
i_start = p_end + 2
i_end = i_start + len(inst)

def add(kind, anchor, title, src, s, e, color=NAVY, pct=False):
    if kind == "line":
        ch = LineChart()
        ch.add_data(Reference(cd, min_col=2, min_row=s, max_row=e), titles_from_data=True)
        ch.series[0].graphicalProperties.line.width = 24000
        ch.series[0].graphicalProperties.line.solidFill = TEAL
    elif kind == "bar":
        ch = BarChart()
        ch.type = "bar"
        ch.add_data(Reference(cd, min_col=2, min_row=s, max_row=e), titles_from_data=True)
        ch.series[0].graphicalProperties.solidFill = color
    elif kind == "col":
        ch = BarChart()
        ch.type = "col"
        ch.add_data(Reference(cd, min_col=2, min_row=s, max_row=e), titles_from_data=True)
        ch.series[0].graphicalProperties.solidFill = color
    else:
        ch = PieChart()
        ch.add_data(Reference(cd, min_col=2, min_row=s, max_row=e), titles_from_data=True)
        ch.dataLabels = DataLabelList()
        ch.dataLabels.showPercent = True
        ch.dataLabels.showVal = False
        ch.dataLabels.showSerName = False
        ch.dataLabels.showCatName = False
        ch.dataLabels.showLegendKey = False
    ch.set_categories(Reference(cd, min_col=1, min_row=s + 1, max_row=e))
    if kind in ("line", "col"):
        ch.x_axis.tickLblSkip = 3
        ch.x_axis.tickMarkSkip = 3
        ch.x_axis.delete = False
    ch.title = title
    ch.height, ch.width = 7.4, 13.2
    ch.style = 2
    ch.legend = None if kind in ("bar", "col") else ch.legend
    d.add_chart(ch, anchor)

add("line", "B8", "الإيرادات الشهرية (ألف ريال برازيلي)", m, 1, m_end)
add("col", "H8", "متوسط التقييم حسب حالة التوصيل (من 5)", dly, d_start, d_end, AMBER)
add("bar", "B24", "أعلى 10 فئات إيرادًا (ألف ريال)", top, c_start, c_end)
add("col", "H24", "الإيراد حسب الولاية (ألف ريال)", st, s_start, s_end)
add("pie", "B40", "توزيع قيمة المدفوعات حسب طريقة الدفع", py, p_start, p_end)
add("col", "H40", "حصة الطلبات حسب عدد الأقساط", inst, i_start, i_end, TEAL)

ins_row = 56
d.merge_cells(start_row=ins_row, start_column=2, end_row=ins_row, end_column=13)
c = d.cell(row=ins_row, column=2, value="أهم 5 نتائج من التحليل")
c.font, c.alignment, c.fill = F_SEC, CTR, FILL_LIGHT
d.row_dimensions[ins_row].height = 24
insights = [
    f"الإيراد ينمو من {agg['full_months_first']['gmv']/1e3:,.0f} ألف ريال في يناير 2017 إلى {agg['full_months_last']['gmv']/1e3:,.0f} ألف في أغسطس 2018، وأعلى شهر هو نوفمبر 2017 ({agg['peak_month']['gmv']/1e3:,.0f} ألف) بسبب الجمعة السوداء.",
    f"التأخير هو المحرك الأول لعدم الرضا: الطلبات المتأخرة 8 أيام أو أكثر متوسط تقييمها {agg['delay_vs_review'][3]['avg_review']:.2f} و{agg['delay_vs_review'][3]['share_1_2']:.0f}% منها تقييم 1-2، مقابل {agg['delay_vs_review'][0]['avg_review']:.2f} للطلبات التي وصلت مبكرًا.",
    f"ولاية SP وحدها {agg['sp_share']:.0f}% من الإيراد ونسبة التأخير فيها {geo.loc[geo['customer_state']=='SP','late_rate'].iloc[0]:.1f}%، مقابل {geo.loc[geo['customer_state']=='RJ','late_rate'].iloc[0]:.1f}% في RJ و{geo.loc[geo['customer_state']=='AL','late_rate'].iloc[0]:.1f}% في AL.",
    f"الاحتفاظ ضعيف: {agg['retention']['repeat_rate']:.1f}% فقط من العملاء اشتروا أكثر من مرة، مع أن {k['installment_orders_share']:.0f}% من الطلبات بالتقسيط — فرصة واضحة لبرامج إعادة الشراء.",
    f"تركّز عالٍ في العرض والطلب: {agg['sellers']['top10pct_share']:.0f}% من الإيراد عند 10% من البائعين، وأعلى 10% من العملاء يمثلون {agg['retention']['top10pct_customer_gmv_share']:.0f}% من قيمة الشراء.",
]
r = ins_row + 1
for t in insights:
    d.merge_cells(start_row=r, start_column=2, end_row=r + 1, end_column=13)
    c = d.cell(row=r, column=2, value="• " + t)
    c.font, c.alignment = Font(name="Arial", size=10.5, color="1B2733"), RTL
    d.row_dimensions[r].height = 18
    d.row_dimensions[r + 1].height = 18
    r += 2

# ------------------------------------------------------------------ 3. Monthly
ws = sheet("ملخص شهري", NAVY)
banner(ws, "الملخص الشهري", "الإيراد والطلبات ومتوسط الطلب ونسبة النمو شهريًا", 6)
mm = monthly.copy()
mm["gmv_share_pct"] = (mm["gmv"] / mm["gmv"].sum() * 100).round(2)
mm = mm.rename(columns={
    "purchase_month": "الشهر", "orders": "الطلبات", "gmv": "GMV (BRL)", "aov": "متوسط الطلب",
    "freight": "قيمة الشحن", "mom_growth_pct": "نمو شهري %", "gmv_share_pct": "حصة الإيراد %"})
end = table(ws, mm, 4, widths=[12, 12, 16, 14, 14, 14, 14],
            fmts={"GMV (BRL)": "#,##0.00", "متوسط الطلب": "#,##0.00", "قيمة الشحن": "#,##0.00",
                  "نمو شهري %": '0.0"%"', "حصة الإيراد %": '0.00"%"'})
ch = LineChart()
ch.add_data(Reference(ws, min_col=3, min_row=4, max_row=3 + len(mm)), titles_from_data=True)
ch.set_categories(Reference(ws, min_col=1, min_row=5, max_row=3 + len(mm)))
style_chart(ch, "الإيراد الشهري (BRL)", height=9, width=20)
ws.add_chart(ch, f"A{end + 2}")

# ------------------------------------------------------------------ 4. Categories
ws = sheet("الفئات", TEAL)
banner(ws, "أداء الفئات", f"{agg['category_count']} فئة — أعلى 10 فئات = {agg['top10_category_share']:.1f}% من الإيراد", 9)
cc = cat.rename(columns={
    "category_ar": "الفئة (عربي)", "product_category_name_english": "الفئة (إنجليزي)",
    "revenue": "الإيراد (BRL)", "items": "عدد البنود", "orders": "عدد الطلبات",
    "avg_review": "متوسط التقييم", "late_rate": "نسبة التأخير %", "avg_delivery": "أيام التوصيل",
    "n": "طلبات مسلّمة", "revenue_share_pct": "حصة الإيراد %"})
end = table(ws, cc, 4, widths=[20, 26, 15, 11, 12, 12, 14, 13, 12, 14],
            fmts={"الإيراد (BRL)": "#,##0", "متوسط التقييم": "0.00", "نسبة التأخير %": '0.0"%"',
                  "أيام التوصيل": "0.0", "حصة الإيراد %": '0.00"%"'})
ws.freeze_panes = "A5"
ws.auto_filter.ref = f"A4:J{3 + len(cc)}"
ch = BarChart()
ch.type = "bar"
ch.add_data(Reference(ws, min_col=3, min_row=4, max_row=14), titles_from_data=True)
ch.set_categories(Reference(ws, min_col=1, min_row=5, max_row=14))
style_chart(ch, "أعلى 10 فئات إيرادًا", height=9, width=20)
ws.add_chart(ch, f"A{end + 2}")

# ------------------------------------------------------------------ 5. Delivery vs reviews
ws = sheet("التوصيل والتقييم", AMBER)
banner(ws, "التوصيل وتقييم العميل", "كل رقم هنا محسوب على الطلبات المسلّمة فقط", 8)
dl = delay.copy()
dl["الحالة"] = dl["delay_bucket"].map(dl_lbl)
dl = dl.rename(columns={"الحالة": "حالة التوصيل", "orders": "عدد الطلبات", "avg_review": "متوسط التقييم",
                        "share_1_2": "نسبة تقييم 1-2 %", "share_5": "نسبة تقييم 5 %", "avg_delay": "متوسط التأخير (يوم)"})
end = table(ws, dl, 4, widths=[22, 14, 14, 16, 14, 18],
            fmts={"متوسط التقييم": "0.00", "نسبة تقييم 1-2 %": '0.0"%"', "نسبة تقييم 5 %": '0.0"%"',
                  "متوسط التأخير (يوم)": "0.0"})
# delivery time distribution
bins = [0, 3, 7, 14, 30, 1000]
labels = ["0-3 أيام", "4-7 أيام", "8-14 يومًا", "15-30 يومًا", "أكثر من 30"]
dist = pd.cut(fact.loc[fact["is_delivered"] == 1, "delivery_days"], bins=bins, labels=labels, right=True)
dv = dist.value_counts().reindex(labels).reset_index()
dv.columns = ["مدة التوصيل", "عدد الطلبات"]
dv["الحصة %"] = (dv["عدد الطلبات"] / dv["عدد الطلبات"].sum() * 100).round(2)
ws.cell(row=end + 1, column=1, value="توزيع مدة التوصيل (من الشراء إلى الاستلام)").font = F_SEC
end2 = table(ws, dv, end + 3, widths=[22, 14, 14], fmts={"الحصة %": '0.00"%"'})
ch = BarChart()
ch.type = "col"
ch.add_data(Reference(ws, min_col=2, min_row=end + 3, max_row=end2 - 1), titles_from_data=True)
ch.set_categories(Reference(ws, min_col=1, min_row=end + 4, max_row=end2 - 1))
style_chart(ch, "توزيع مدة التوصيل", height=8.5, width=18)
ws.add_chart(ch, f"A{end2 + 2}")

# ------------------------------------------------------------------ 6. States
ws = sheet("الولايات", NAVY)
banner(ws, "الأداء الجغرافي", "الإيراد والتوصيل والتقييم حسب ولاية العميل", 8)
gg = geo.rename(columns={"customer_state": "الولاية", "orders": "الطلبات", "gmv": "الإيراد (BRL)",
                         "avg_delivery": "أيام التوصيل", "late_rate": "نسبة التأخير %",
                         "avg_review": "متوسط التقييم", "customers": "العملاء", "gmv_share_pct": "حصة الإيراد %"})
end = table(ws, gg, 4, widths=[10, 12, 16, 13, 14, 14, 12, 14],
            fmts={"الإيراد (BRL)": "#,##0", "أيام التوصيل": "0.0", "نسبة التأخير %": '0.0"%"',
                  "متوسط التقييم": "0.00", "حصة الإيراد %": '0.00"%"'})
ws.freeze_panes = "A5"
ws.auto_filter.ref = f"A4:H{3 + len(gg)}"
ws.conditional_formatting.add(f"E5:E{3 + len(gg)}",
    ColorScaleRule(start_type="min", start_color="C6EFCE", mid_type="percentile", mid_value=50,
                   mid_color="FFEB9C", end_type="max", end_color="F4B6AE"))
ws.conditional_formatting.add(f"F5:F{3 + len(gg)}",
    ColorScaleRule(start_type="min", start_color="C6EFCE", mid_type="percentile", mid_value=50,
                   mid_color="FFEB9C", end_type="max", end_color="F4B6AE"))

# ------------------------------------------------------------------ 7. Payments
ws = sheet("المدفوعات", TEAL)
banner(ws, "المدفوعات والتقسيط", "طريقة الدفع الرئيسية لكل طلب، وعدد الأقساط", 6)
pp = pay.rename(columns={"payment_main_type": "طريقة الدفع", "orders": "الطلبات", "gmv": "القيمة (BRL)",
                         "aov": "متوسط الطلب", "gmv_share_pct": "حصة القيمة %"})
pp["طريقة الدفع"] = pp["طريقة الدفع"].map(pay_lbl)
end = table(ws, pp, 4, widths=[22, 12, 16, 14, 15],
            fmts={"القيمة (BRL)": "#,##0", "متوسط الطلب": "#,##0.00", "حصة القيمة %": '0.00"%"'})
ii = inst.rename(columns={"inst_bucket": "عدد الأقساط", "orders": "الطلبات", "aov": "متوسط الطلب", "share_pct": "حصة الطلبات %"})
ws.cell(row=end + 1, column=1, value="عدد الأقساط وتأثيره على قيمة الطلب").font = F_SEC
end2 = table(ws, ii, end + 3, widths=[22, 12, 14, 15], fmts={"متوسط الطلب": "#,##0.00", "حصة الطلبات %": '0.00"%"'})
ch = BarChart()
ch.type = "col"
ch.add_data(Reference(ws, min_col=2, min_row=end + 3, max_row=end2 - 1), titles_from_data=True)
ch.set_categories(Reference(ws, min_col=1, min_row=end + 4, max_row=end2 - 1))
style_chart(ch, "حصة الطلبات حسب عدد الأقساط", height=8, width=18)
ws.add_chart(ch, f"A{end2 + 2}")

# ------------------------------------------------------------------ 8. Sellers
ws = sheet("البائعون", AMBER)
banner(ws, "تركّز البائعين", f"{agg['sellers']['active']:,} بائعًا نشطًا — أعلى 1% منهم = {agg['sellers']['top1_pct_share']:.0f}% من الإيراد", 5)
dec = []
for q in range(1, 11):
    lo = int(len(sellers) * (q - 1) / 10)
    hi = int(len(sellers) * q / 10)
    part = sellers.iloc[lo:hi]
    dec.append({"شريحة البائعين": f"الشريحة {q} (الأعلى {10*(q-1)+1}-{10*q}%)",
                "الإيراد (BRL)": round(part["revenue"].sum(), 2),
                "حصة الإيراد %": round(part["revenue"].sum() / sellers["revenue"].sum() * 100, 2),
                "عدد البائعين": len(part)})
dec_df = pd.DataFrame(dec)
end = table(ws, dec_df, 4, widths=[26, 18, 16, 14], fmts={"الإيراد (BRL)": "#,##0", "حصة الإيراد %": '0.00"%"'})
ch = BarChart()
ch.type = "col"
ch.add_data(Reference(ws, min_col=3, min_row=4, max_row=end - 1), titles_from_data=True)
ch.set_categories(Reference(ws, min_col=1, min_row=5, max_row=end - 1))
style_chart(ch, "حصة الإيراد لكل شريحة من البائعين (مرتبة تنازليًا)", height=8.5, width=18)
ws.add_chart(ch, f"A{end + 2}")

# ------------------------------------------------------------------ 9. Customers
ws = sheet("العملاء والتكرار", TEAL)
banner(ws, "العملاء والاحتفاظ", f"معدل الشراء المتكرر {agg['retention']['repeat_rate']:.2f}% — أعلى 10% من العملاء = {agg['retention']['top10pct_customer_gmv_share']:.0f}% من الإيراد", 6)
coh = cohort.rename(columns={"cohort_month": "شهر أول شراء", "customer_unique_id": "عملاء عائدون",
                             "cohort_size": "حجم الدفعة", "repeat_pct": "نسبة العائدين %"})
end = table(ws, coh, 4, widths=[18, 16, 14, 16], fmts={"نسبة العائدين %": '0.00"%"'})
ch = LineChart()
ch.add_data(Reference(ws, min_col=4, min_row=4, max_row=end - 1), titles_from_data=True)
ch.set_categories(Reference(ws, min_col=1, min_row=5, max_row=end - 1))
style_chart(ch, "نسبة العملاء العائدين حسب دفعة أول شراء", height=8.5, width=18)
ws.add_chart(ch, f"A{end + 2}")

# ------------------------------------------------------------------ 10. Clean orders
if not PREVIEW:
  ws = sheet("الطلبات النظيفة", "8A94A6")
  banner(ws, "جدول الطلبات المنظّف", f"{len(fact):,} صفًا × {len(fact.columns)} عمودًا — أساس كل التحليلات في هذا الملف", 12)
  cols = ["order_id", "customer_unique_id", "customer_state", "order_status", "order_purchase_timestamp",
          "order_delivered_customer_date", "order_estimated_delivery_date", "n_items", "product_revenue",
          "freight_total", "payment_total", "max_installments", "payment_main_type", "review_score",
          "delivery_days", "delay_days", "is_late", "delay_bucket", "is_repeat_purchase", "cohort_month"]
  f2 = fact[cols].copy()
  f2["is_late"] = f2["is_late"].map({1.0: "نعم", 0.0: "لا"})
  hdr_row = 4
  for j, col in enumerate(f2.columns, start=1):
      c = ws.cell(row=hdr_row, column=j, value=col)
      c.font, c.fill, c.alignment, c.border = F_H, FILL_NAVY, CTR, BOX
  fmts = {"order_purchase_timestamp": "yyyy-mm-dd hh:mm", "order_delivered_customer_date": "yyyy-mm-dd hh:mm",
          "order_estimated_delivery_date": "yyyy-mm-dd", "product_revenue": "#,##0.00",
          "freight_total": "#,##0.00", "payment_total": "#,##0.00", "delivery_days": "0.0", "delay_days": "0.0"}
  for i, row in enumerate(f2.itertuples(index=False), start=hdr_row + 1):
      for j, col in enumerate(f2.columns, start=1):
          v = row[j - 1]
          if isinstance(v, float) and pd.isna(v):
              v = None
          c = ws.cell(row=i, column=j, value=v)
          if col in fmts:
              c.number_format = fmts[col]
  ws.freeze_panes = "B5"
  ws.auto_filter.ref = f"A4:T{3 + len(f2)}"
  widths = [34, 34, 10, 12, 17, 17, 17, 9, 13, 12, 13, 12, 14, 10, 11, 10, 8, 12, 12, 11]
  for j, w in enumerate(widths, start=1):
      ws.column_dimensions[get_column_letter(j)].width = w

# ------------------------------------------------------------------ 11. Cleaning log
ws = sheet("سجل التنظيف", "8A94A6")
banner(ws, "سجل التنظيف والتوثيق", "كل خطوة على البيانات: قبل، بعد، والسبب", 4)
cl = clog.rename(columns={"step": "الخطوة", "rows_before": "الصفوف قبل", "rows_after": "الصفوف بعد", "note": "الوصف"})
table(ws, cl, 4, widths=[34, 13, 13, 60], fmts={"الصفوف قبل": "#,##0", "الصفوف بعد": "#,##0"})

# ------------------------------------------------------------------ 12. Data dictionary
ws = sheet("قاموس البيانات", "8A94A6")
banner(ws, "قاموس البيانات", "شرح كل عمود في جدول الطلبات النظيف", 4)
dd = pd.DataFrame([
    ("order_id", "معرّف الطلب", "فريد لكل طلب"),
    ("customer_unique_id", "معرّف العميل الحقيقي", "يُستخدم لقياس الشراء المتكرر (customer_id يتغير مع كل طلب)"),
    ("customer_state", "ولاية العميل", "رمز الولاية البرازيلية"),
    ("order_status", "حالة الطلب", "delivered / shipped / canceled ..."),
    ("order_purchase_timestamp", "وقت الشراء", "بداية كل التحليلات الزمنية"),
    ("order_delivered_customer_date", "وقت الاستلام", "فارغ إذا لم يُسلَّم"),
    ("order_estimated_delivery_date", "الموعد الموعود للعميل", "أساس قياس التأخير"),
    ("n_items / n_products / n_sellers", "عدد البنود/المنتجات/البائعين", "من جدول بنود الطلب"),
    ("product_revenue", "قيمة المنتجات", "مجموع أسعار البنود"),
    ("freight_total", "قيمة الشحن", "مجموع الشحن للبنود"),
    ("payment_total", "إجمالي المدفوع", "مجموع المدفوعات — يُستخدم كـGMV"),
    ("max_installments", "أقصى عدد أقساط", "من جدول المدفوعات"),
    ("payment_main_type", "طريقة الدفع الرئيسية", "النوع الأعلى قيمة في الطلب"),
    ("review_score", "تقييم العميل", "1 إلى 5 (آخر تقييم للطلب)"),
    ("delivery_days", "أيام التوصيل", "من الشراء إلى الاستلام"),
    ("delay_days", "أيام التأخير", "موجب = متأخر عن الموعد الموعود"),
    ("is_late", "متأخر؟", "1 إذا تجاوز الموعد الموعود"),
    ("delay_bucket", "فئة التأخير", "early_7plus / on_time / late_1_7 / late_8plus"),
    ("is_repeat_purchase", "شراء متكرر؟", "1 إذا لم يكن أول طلب للعميل"),
    ("cohort_month", "شهر أول شراء", "لتحليل الدفعات (cohorts)"),
], columns=["العمود", "المعنى", "ملاحظات"])
table(ws, dd, 4, widths=[30, 30, 60])

wb.save(OUT)
print("saved", OUT, round(os.path.getsize(OUT) / 1e6, 2), "MB")
print("sheets:", wb.sheetnames)
