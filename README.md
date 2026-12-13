# Olist E-Commerce Analytics — تحليل التجارة الإلكترونية من الطرف للطرف

An end-to-end analysis of the public **Olist Brazilian E-Commerce** dataset: 99,441 orders,
2016-09 to 2018-10. The project answers three business questions, ships a cleaned dataset, an
Excel workbook with a dashboard, a bilingual (Arabic / English) PDF report, and the SQL used to
check every number.

تحليل كامل لمجموعة **Olist** البرازيلية العامة: 99,441 طلبًا بين سبتمبر 2016 وأكتوبر 2018.
المشروع يجيب على ثلاثة أسئلة عمل، ويخرج بجدول طلبات منظّف، وملف Excel بلوحة مؤشرات، وتقرير PDF
بالعربية والإنجليزية، واستعلامات SQL للتحقق من كل رقم.

> This is our own analysis of public data. It is not a client project and contains no private data.
> هذا تحليل من إعدادنا على بيانات عامة، وليس عمل عميل، ولا يحتوي أي بيانات خاصة.

---

## The three questions | الأسئلة الثلاثة

1. **Where does the revenue come from?** من أين تأتي الإيرادات؟
2. **How does delivery affect customer satisfaction?** كيف يؤثر التوصيل في رضا العميل؟
3. **Who comes back to buy again?** من يعود للشراء مرة أخرى؟

## Headline findings | أهم النتائج

| # | Finding | النتيجة | Evidence |
|---|---------|---------|----------|
| 1 | Revenue grew from BRL 137k (Jan 2017) to BRL 997k (Aug 2018); peak BRL 1.17M in Nov 2017 | الإيراد نما من 137 ألف إلى 997 ألف ريال، والذروة 1.17 مليون في نوفمبر 2017 | `figures/monthly.png` |
| 2 | Late delivery is the single strongest driver of bad reviews: 4.32 stars when early, 3.18 when 1-7 days late, 1.73 when 8+ days late | التأخير أقوى عامل في تقييم العميل: 4.32 نجمة عند التوصيل المبكر و1.73 عند التأخير 8 أيام أو أكثر | `figures/delay_review.png` |
| 3 | Geography splits the experience: 5.9% late in SP vs 23.9% in AL; AL waits 24.5 days on average vs 8.8 in SP | الفجوة الجغرافية: 5.9% تأخير في SP مقابل 23.9% في AL، ومتوسط انتظار 24.5 يومًا مقابل 8.8 | `figures/states.png` |
| 4 | Only 3.1% of customers order twice; top 10% of customers hold 38.5% of revenue | 3.1% فقط يعيدون الشراء، وأعلى 10% من العملاء يمثلون 38.5% من الإيراد | `figures/payments.png` |
| 5 | Installments are how people pay: 51.5% of orders use more than one installment, and average order value rises from BRL 120 (single payment) to BRL 419 (13+) | التقسيط هو وسيلة الدفع: 51.5% من الطلبات بأكثر من قسط، ومتوسط قيمة الطلب يرتفع من 120 إلى 419 ريالًا | `figures/installments.png` |
| 6 | Revenue is concentrated: top 10 categories = 62.4% of GMV, top 10% of sellers = 67.4% | التركّز: أعلى 10 فئات = 62.4% من الإيراد، وأعلى 10% من البائعين = 67.4% | `figures/categories.png`, `figures/sellers_pareto.png` |

## Repository structure | هيكل المستودع

```
├── src/
│   ├── download_data.py    # fetch the 8 Olist CSVs (idempotent)
│   ├── build_dataset.py    # cleaning + all aggregates -> data/processed/
│   ├── make_figures.py     # the 7 charts (Arabic labels via arabic-reshaper + bidi)
│   ├── build_excel.py      # the dashboard workbook -> reports/*.xlsx
│   └── build_report.py     # HTML -> PDF via headless Chrome -> docs/*.pdf
├── sql/queries.sql         # the SQL behind every headline number
├── data/raw/               # source CSVs (git-ignored, see download_data.py)
├── data/processed/         # cleaned order fact table + aggregates (git-ignored, rebuildable)
├── figures/                # chart PNGs used by the report and the Excel dashboard
├── reports/                # Excel workbook, cleaning log, KPI summary
├── docs/                   # the bilingual PDF report + the 2-page offer sample
└── assets/fonts/           # IBM Plex Sans Arabic (OFL) for the charts and the PDF
```

## Reproduce | إعادة الإنتاج

```bash
pip install -r requirements.txt
python src/download_data.py      # ~62 MB into data/raw/
python src/build_dataset.py      # ~10 s  -> data/processed/
python src/make_figures.py       # ~5 s   -> figures/
python src/build_excel.py        # ~2 min -> reports/Olist_Analytics_Portfolio.xlsx
python src/build_report.py       # ~10 s  -> docs/*.pdf   (needs google-chrome)
```

Everything is deterministic: no manual edits, no hard-coded numbers. Every figure in the report is
read from `data/processed/aggregates.json`, which `build_dataset.py` regenerates from the raw CSVs.

كل شيء قابل للتكرار: لا تعديل يدوي ولا أرقام مكتوبة بخط اليد. كل رقم في التقرير يُقرأ من
`aggregates.json` الذي يُبنى من الملفات الأصلية.

## Data & licence | البيانات والترخيص

* **Dataset:** [Brazilian E-Commerce Public Dataset by Olist](https://www.kaggle.com/datasets/olistbr/brazilian-ecommerce) — 9 relational tables, 99,441 orders, 2016-09-04 → 2018-10-17.
* **Licence:** CC BY-NC-SA 4.0 — non-commercial use, attribution required, share-alike. The dataset is **not** included in this repository; `src/download_data.py` fetches it.
* **Code:** MIT (see `LICENSE`).
* **Scope note:** the geolocation table is excluded (it is a ~1M-row zip-prefix lookup and adds nothing to these three questions).

## Deliverables | المخرجات

| File | What it is |
|------|------------|
| `reports/Olist_Analytics_Portfolio.xlsx` | 12-sheet workbook: read-me, KPI dashboard, monthly, categories, delivery, states, payments, sellers, customers, the full cleaned order table, cleaning log, data dictionary |
| `docs/Olist_Analytics_Report_AR_EN.pdf` | 11-page bilingual report: methodology, three questions, recommendations, limitations, sources |
| `docs/Olist_Sample_Kafiil.pdf` | 2-page offer sample: dashboard, three findings, links |
| `reports/cleaning_log.csv` | every cleaning step with row counts before and after |
| `sql/queries.sql` | the SQL behind each headline number |

---

**Analyst Com** — إعداد: Trikaa · مراجعة: Instinct · بإشراف Alex Mo · ديسمبر 2026
