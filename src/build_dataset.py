#!/usr/bin/env python3
"""Build the cleaned Olist order-level fact table and analysis aggregates.

Input : data/raw/*.csv  (public Olist Brazilian e-commerce dataset, CC BY-NC-SA 4.0)
Output: data/processed/orders_fact.csv, items_enriched.csv, aggregates.json,
        reports/cleaning_log.csv, reports/kpi_summary.csv

Run: python3 src/build_dataset.py
"""
import json
import os
import numpy as np
import pandas as pd

RAW = "data/raw"
PROC = "data/processed"
REP = "reports"
os.makedirs(PROC, exist_ok=True)
os.makedirs(REP, exist_ok=True)

log = []


def note(step, before, after, text):
    log.append({"step": step, "rows_before": before, "rows_after": after, "note": text})


# ---------------------------------------------------------------- load
orders = pd.read_csv(f"{RAW}/olist_orders_dataset.csv")
items = pd.read_csv(f"{RAW}/olist_order_items_dataset.csv")
payments = pd.read_csv(f"{RAW}/olist_order_payments_dataset.csv")
reviews = pd.read_csv(f"{RAW}/olist_order_reviews_dataset.csv")
customers = pd.read_csv(f"{RAW}/olist_customers_dataset.csv")
products = pd.read_csv(f"{RAW}/olist_products_dataset.csv")
sellers = pd.read_csv(f"{RAW}/olist_sellers_dataset.csv")
cat_tr = pd.read_csv(f"{RAW}/product_category_name_translation.csv")

note("raw_orders", len(orders), len(orders), "as published by Olist")
note("raw_order_items", len(items), len(items), "as published")
note("raw_payments", len(payments), len(payments), "as published")
note("raw_reviews", len(reviews), len(reviews), "as published")

# ---------------------------------------------------------------- clean dates
date_cols = [
    "order_purchase_timestamp",
    "order_approved_at",
    "order_delivered_carrier_date",
    "order_delivered_customer_date",
    "order_estimated_delivery_date",
]
for c in date_cols:
    orders[c] = pd.to_datetime(orders[c], errors="coerce")

n0 = len(orders)
orders = orders[orders["order_purchase_timestamp"].notna()].copy()
note("orders_drop_missing_purchase_ts", n0, len(orders), "rows without a purchase timestamp removed")

# Keep the published observation window: 2016-09-04 .. 2018-10-17
n0 = len(orders)
start, end = pd.Timestamp("2016-09-04"), pd.Timestamp("2018-10-18")
orders = orders[(orders["order_purchase_timestamp"] >= start) & (orders["order_purchase_timestamp"] < end)].copy()
note("orders_trim_window", n0, len(orders), "kept purchase dates inside the dataset window 2016-09-04..2018-10-17")

orders["purchase_month"] = orders["order_purchase_timestamp"].dt.to_period("M").astype(str)

# ---------------------------------------------------------------- payments per order
pay = payments.copy()
pay["payment_type"] = pay["payment_type"].fillna("unknown").str.strip()
pay_valid = pay[pay["payment_type"] != "not_defined"]
n0 = len(pay)
pay_valid = pay_valid.drop_duplicates()
note("payments_dedupe", n0, len(pay_valid), "exact duplicate payment rows removed")

pay_agg = pay_valid.groupby("order_id").agg(
    payment_total=("payment_value", "sum"),
    payment_rows=("payment_sequential", "size"),
    max_installments=("payment_installments", "max"),
    payment_types=("payment_type", lambda s: " + ".join(sorted(set(s)))),
    payment_main_type=("payment_value", lambda s: None),
).reset_index()
# main payment type = type with the largest value for that order
main_type = (
    pay_valid.groupby(["order_id", "payment_type"])["payment_value"].sum().reset_index()
    .sort_values(["order_id", "payment_value"], ascending=[True, False])
    .drop_duplicates("order_id")[["order_id", "payment_type"]]
    .rename(columns={"payment_type": "payment_main_type"})
)
pay_agg = pay_agg.drop(columns=["payment_main_type"]).merge(main_type, on="order_id", how="left")

# ---------------------------------------------------------------- items per order
items["shipping_limit_date"] = pd.to_datetime(items["shipping_limit_date"], errors="coerce")
items_agg = items.groupby("order_id").agg(
    n_items=("order_item_id", "size"),
    n_products=("product_id", "nunique"),
    n_sellers=("seller_id", "nunique"),
    product_revenue=("price", "sum"),
    freight_total=("freight_value", "sum"),
).reset_index()

# ---------------------------------------------------------------- reviews per order (latest wins)
rev = reviews.copy()
rev["review_creation_date"] = pd.to_datetime(rev["review_creation_date"], errors="coerce")
rev["review_answer_timestamp"] = pd.to_datetime(rev["review_answer_timestamp"], errors="coerce")
n0 = len(rev)
rev = rev.sort_values("review_answer_timestamp").drop_duplicates("order_id", keep="last")
note("reviews_latest_per_order", n0, len(rev), "orders with more than one review keep the latest answer")
rev_agg = rev[["order_id", "review_score"]].copy()
rev_agg["has_comment"] = rev["review_comment_message"].notna().astype(int)

# ---------------------------------------------------------------- products / categories
prod = products.copy()
n0 = len(prod)
prod["product_category_name"] = prod["product_category_name"].fillna("unknown")
note("products_missing_category", n0, len(prod), "610 products had no category; labelled 'unknown'")
prod = prod.merge(cat_tr, on="product_category_name", how="left")
prod["product_category_name_english"] = prod["product_category_name_english"].fillna(
    prod["product_category_name"].replace({"unknown": "unknown"})
)

AR_CAT = {
    "health_beauty": "الصحة والجمال",
    "watches_gifts": "ساعات وهدايا",
    "bed_bath_table": "مفروشات وأدوات مائدة",
    "sports_leisure": "رياضة وترفيه",
    "computers_accessories": "كمبيوتر وملحقاته",
    "furniture_decor": "أثاث وديكور",
    "housewares": "أدوات منزلية",
    "cool_stuff": "منتجات متنوعة",
    "auto": "سيارات",
    "garden_tools": "حديقة وأدوات",
    "toys": "ألعاب",
    "baby": "مستلزمات أطفال",
    "perfumery": "عطور",
    "telephony": "هواتف",
    "office_furniture": "أثاث مكتبي",
    "consoles_games": "أجهزة ألعاب",
    "musical_instruments": "آلات موسيقية",
    "electronics": "إلكترونيات",
    "fashion_bags_accessories": "حقائب وإكسسوارات",
    "stationery": "قرطاسية",
    "home_appliances": "أجهزة منزلية",
    "small_appliances": "أجهزة صغيرة",
    "air_conditioning": "تكييف",
    "signaling_and_security": "أنظمة أمن",
    "construction_tools_construction": "أدوات بناء",
    "food": "أغذية",
    "drinks": "مشروبات",
    "books_general_interest": "كتب",
    "pet_shop": "مستلزمات حيوانات",
    "audio": "صوتيات",
    "fashion_shoes": "أحذية",
    "fashion_underwear_beach": "ملابس داخلية وبحرية",
    "home_construction": "مواد بناء",
    "unknown": "غير محدد",
}
prod["category_ar"] = prod["product_category_name_english"].map(AR_CAT).fillna("أخرى")

items_enriched = (
    items.merge(prod[["product_id", "product_category_name_english", "category_ar", "product_weight_g"]], on="product_id", how="left")
    .merge(orders[["order_id", "order_status", "order_purchase_timestamp", "purchase_month", "order_delivered_customer_date", "order_estimated_delivery_date"]], on="order_id", how="left")
    .merge(customers[["customer_id", "customer_unique_id", "customer_state"]].merge(orders[["order_id", "customer_id"]], on="customer_id", how="inner"), on="order_id", how="left")
)

# ---------------------------------------------------------------- order fact table
fact = (
    orders.merge(customers, on="customer_id", how="left")
    .merge(items_agg, on="order_id", how="left")
    .merge(pay_agg, on="order_id", how="left")
    .merge(rev_agg, on="order_id", how="left")
)

fact["delivery_days"] = (fact["order_delivered_customer_date"] - fact["order_purchase_timestamp"]).dt.total_seconds() / 86400
fact["estimated_days"] = (fact["order_estimated_delivery_date"] - fact["order_purchase_timestamp"]).dt.total_seconds() / 86400
fact["delay_days"] = (fact["order_delivered_customer_date"] - fact["order_estimated_delivery_date"]).dt.total_seconds() / 86400
fact["is_delivered"] = (fact["order_status"] == "delivered").astype(int)
fact["is_canceled"] = fact["order_status"].isin(["canceled", "unavailable"]).astype(int)

# late only defined for delivered orders with both dates
mask = (fact["is_delivered"] == 1) & fact["order_delivered_customer_date"].notna() & fact["order_estimated_delivery_date"].notna()
fact["is_late"] = np.where(mask, (fact["delay_days"] > 0).astype(float), np.nan)
fact["is_early"] = np.where(mask, (fact["delay_days"] <= 0).astype(float), np.nan)

n0 = len(fact)
fact = fact.drop_duplicates("order_id")
note("orders_dedupe", n0, len(fact), "order_id is unique")

# revenue-bearing orders (exclude canceled / unavailable)
fact["is_valid_revenue"] = (fact["is_canceled"] == 0).astype(int)

# repeat-customer flags on the unique-customer level
first = fact.groupby("customer_unique_id")["order_purchase_timestamp"].min().rename("first_purchase")
fact = fact.merge(first, on="customer_unique_id", how="left")
fact["customer_order_index"] = fact.groupby("customer_unique_id")["order_purchase_timestamp"].rank(method="first").astype(int)
fact["is_repeat_purchase"] = (fact["customer_order_index"] > 1).astype(int)
fact["cohort_month"] = fact["first_purchase"].dt.to_period("M").astype(str)

# delivery delay bucket (for the satisfaction analysis)
def bucket(d):
    if pd.isna(d):
        return None
    if d <= -7:
        return "early_7plus"
    if d <= 0:
        return "on_time"
    if d <= 7:
        return "late_1_7"
    return "late_8plus"


fact["delay_bucket"] = fact["delay_days"].apply(bucket)

# ---------------------------------------------------------------- save
fact_cols = [
    "order_id", "customer_id", "customer_unique_id", "customer_state", "customer_city",
    "order_status", "order_purchase_timestamp", "purchase_month", "order_approved_at",
    "order_delivered_carrier_date", "order_delivered_customer_date", "order_estimated_delivery_date",
    "n_items", "n_products", "n_sellers", "product_revenue", "freight_total",
    "payment_total", "payment_rows", "max_installments", "payment_types", "payment_main_type",
    "review_score", "has_comment", "delivery_days", "estimated_days", "delay_days",
    "is_delivered", "is_canceled", "is_valid_revenue", "is_late", "is_early", "delay_bucket",
    "is_repeat_purchase", "customer_order_index", "cohort_month",
]
fact_out = fact[fact_cols].copy()
fact_out.to_csv(f"{PROC}/orders_fact.csv", index=False)
items_enriched.to_csv(f"{PROC}/items_enriched.csv", index=False)
pd.DataFrame(log).to_csv(f"{REP}/cleaning_log.csv", index=False)

# ---------------------------------------------------------------- aggregates
valid = fact[fact["is_valid_revenue"] == 1]
delivered = fact[(fact["is_delivered"] == 1) & fact["order_delivered_customer_date"].notna()]

agg = {}
agg["scope"] = {
    "orders": int(len(fact)),
    "valid_orders": int(len(valid)),
    "delivered_orders": int(len(delivered)),
    "customers_unique": int(fact["customer_unique_id"].nunique()),
    "date_min": str(fact["order_purchase_timestamp"].min().date()),
    "date_max": str(fact["order_purchase_timestamp"].max().date()),
    "canceled_or_unavailable": int(fact["is_canceled"].sum()),
    "sellers": int(fact["order_id"].map(items.groupby("order_id")["seller_id"].nunique()).max() if False else items["seller_id"].nunique()),
    "products": int(items["product_id"].nunique()),
    "categories": int(prod["product_category_name_english"].nunique()),
}
agg["kpi"] = {
    "gmv": round(float(valid["payment_total"].sum()), 2),
    "product_revenue": round(float(valid["product_revenue"].sum()), 2),
    "freight": round(float(valid["freight_total"].sum()), 2),
    "aov": round(float(valid["payment_total"].mean()), 2),
    "median_order": round(float(valid["payment_total"].median()), 2),
    "avg_items": round(float(valid["n_items"].mean()), 2),
    "avg_review": round(float(delivered["review_score"].mean()), 2),
    "review_count": int(delivered["review_score"].notna().sum()),
    "share_5star": round(float((delivered["review_score"] == 5).mean() * 100), 2),
    "share_1_2star": round(float(delivered["review_score"].isin([1, 2]).mean() * 100), 2),
    "avg_delivery_days": round(float(delivered["delivery_days"].mean()), 2),
    "median_delivery_days": round(float(delivered["delivery_days"].median()), 2),
    "late_rate": round(float(delivered["is_late"].mean() * 100), 2),
    "avg_estimated_days": round(float(delivered["estimated_days"].mean()), 2),
    "freight_share": round(float(valid["freight_total"].sum() / valid["payment_total"].sum() * 100), 2),
    "repeat_customer_rate": round(float(fact.groupby("customer_unique_id")["order_id"].nunique().gt(1).mean() * 100), 2),
    "orders_per_customer": round(float(len(valid) / valid["customer_unique_id"].nunique()), 3),
    "installment_orders_share": round(float((valid["max_installments"] > 1).mean() * 100), 2),
}

monthly = (
    valid.groupby("purchase_month")
    .agg(orders=("order_id", "nunique"), gmv=("payment_total", "sum"), aov=("payment_total", "mean"),
         freight=("freight_total", "sum"))
    .reset_index()
)
monthly["gmv"] = monthly["gmv"].round(2)
monthly["aov"] = monthly["aov"].round(2)
monthly["mom_growth_pct"] = (monthly["gmv"].pct_change() * 100).round(2)
monthly.to_csv(f"{PROC}/monthly.csv", index=False)
agg["monthly"] = monthly.to_dict("records")
agg["peak_month"] = monthly.loc[monthly["gmv"].idxmax()].to_dict()
agg["peak_month"]["gmv"] = round(float(agg["peak_month"]["gmv"]), 2)

# complete months only (2017-01 .. 2018-08) for growth statements
full = monthly[(monthly["purchase_month"] >= "2017-01") & (monthly["purchase_month"] <= "2018-08")]
agg["full_months_first"] = full.iloc[0].to_dict()
agg["full_months_last"] = full.iloc[-1].to_dict()

# category performance (item level, delivered + valid)
iv = items_enriched[items_enriched["order_status"].isin(
    ["delivered", "shipped", "invoiced", "processing", "approved", "created"])]
cat = (
    iv.groupby(["product_category_name_english", "category_ar"])
    .agg(revenue=("price", "sum"), items=("order_item_id", "size"), orders=("order_id", "nunique"))
    .reset_index()
    .sort_values("revenue", ascending=False)
)
rev_by_cat = delivered.groupby("order_id")["review_score"].first()
iv_rev = iv.merge(delivered[["order_id", "review_score", "is_late", "delivery_days"]], on="order_id", how="inner")
cat_quality = (
    iv_rev.groupby("product_category_name_english")
    .agg(avg_review=("review_score", "mean"), late_rate=("is_late", "mean"), avg_delivery=("delivery_days", "mean"), n=("order_id", "nunique"))
    .reset_index()
)
cat = cat.merge(cat_quality, on="product_category_name_english", how="left")
cat["revenue_share_pct"] = (cat["revenue"] / cat["revenue"].sum() * 100).round(2)
cat["revenue"] = cat["revenue"].round(2)
cat["avg_review"] = cat["avg_review"].round(2)
cat["late_rate"] = (cat["late_rate"] * 100).round(2)
cat["avg_delivery"] = cat["avg_delivery"].round(1)
cat.to_csv(f"{PROC}/category.csv", index=False)
agg["top_categories"] = cat.head(10).to_dict("records")
agg["category_count"] = int(len(cat))
agg["top10_category_share"] = round(float(cat.head(10)["revenue"].sum() / cat["revenue"].sum() * 100), 2)

# delivery delay vs review
buckets = ["early_7plus", "on_time", "late_1_7", "late_8plus"]
dl = (
    delivered[delivered["delay_bucket"].notna()]
    .groupby("delay_bucket")
    .agg(orders=("order_id", "size"), avg_review=("review_score", "mean"),
         share_1_2=("review_score", lambda s: (s.isin([1, 2])).mean() * 100),
         share_5=("review_score", lambda s: (s == 5).mean() * 100),
         avg_delay=("delay_days", "mean"))
    .reindex(buckets)
    .reset_index()
)
for c in ["avg_review", "share_1_2", "share_5", "avg_delay"]:
    dl[c] = dl[c].round(2)
dl.to_csv(f"{PROC}/delay_vs_review.csv", index=False)
agg["delay_vs_review"] = dl.to_dict("records")
agg["late_orders"] = int((delivered["is_late"] == 1).sum())
agg["on_time_orders"] = int((delivered["is_late"] == 0).sum())

# on-time vs late review gap
late_avg = float(delivered.loc[delivered["is_late"] == 1, "review_score"].mean())
ontime_avg = float(delivered.loc[delivered["is_late"] == 0, "review_score"].mean())
agg["review_late"] = round(late_avg, 2)
agg["review_ontime"] = round(ontime_avg, 2)

# geography
geo = (
    delivered.groupby("customer_state")
    .agg(orders=("order_id", "nunique"), gmv=("payment_total", "sum"), avg_delivery=("delivery_days", "mean"),
         late_rate=("is_late", "mean"), avg_review=("review_score", "mean"), customers=("customer_unique_id", "nunique"))
    .reset_index()
    .sort_values("gmv", ascending=False)
)
geo["gmv_share_pct"] = (geo["gmv"] / geo["gmv"].sum() * 100).round(2)
geo["gmv"] = geo["gmv"].round(2)
geo["avg_delivery"] = geo["avg_delivery"].round(1)
geo["late_rate"] = (geo["late_rate"] * 100).round(2)
geo["avg_review"] = geo["avg_review"].round(2)
geo.to_csv(f"{PROC}/state.csv", index=False)
agg["top_states"] = geo.head(8).to_dict("records")
agg["sp_share"] = round(float(geo.loc[geo["customer_state"] == "SP", "gmv_share_pct"].iloc[0]), 2)
worst = geo[geo["orders"] >= 300].sort_values("late_rate", ascending=False).head(5)
agg["worst_states_late"] = worst.to_dict("records")
agg["slowest_states"] = geo[geo["orders"] >= 300].sort_values("avg_delivery", ascending=False).head(5).to_dict("records")

# payments
pay_mix = (
    valid.groupby("payment_main_type")
    .agg(orders=("order_id", "size"), gmv=("payment_total", "sum"), aov=("payment_total", "mean"))
    .reset_index()
    .sort_values("gmv", ascending=False)
)
pay_mix["gmv_share_pct"] = (pay_mix["gmv"] / pay_mix["gmv"].sum() * 100).round(2)
pay_mix["gmv"] = pay_mix["gmv"].round(2)
pay_mix["aov"] = pay_mix["aov"].round(2)
pay_mix.to_csv(f"{PROC}/payment_mix.csv", index=False)
agg["payment_mix"] = pay_mix.to_dict("records")

inst = valid.copy()
inst["inst_bucket"] = pd.cut(inst["max_installments"], bins=[0, 1, 3, 6, 12, 24], labels=["1", "2-3", "4-6", "7-12", "13+"])
inst_b = (
    inst.groupby("inst_bucket", observed=True)
    .agg(orders=("order_id", "size"), aov=("payment_total", "mean"))
    .reset_index()
)
inst_b["share_pct"] = (inst_b["orders"] / inst_b["orders"].sum() * 100).round(2)
inst_b["aov"] = inst_b["aov"].round(2)
inst_b.to_csv(f"{PROC}/installments.csv", index=False)
agg["installments"] = inst_b.to_dict("records")

# sellers
sell = (
    items.merge(orders[["order_id", "order_status"]], on="order_id")
    .query("order_status in ['delivered','shipped','invoiced','processing','approved','created']")
    .groupby("seller_id")
    .agg(revenue=("price", "sum"), items=("order_item_id", "size"), orders=("order_id", "nunique"))
    .reset_index()
    .sort_values("revenue", ascending=False)
)
sell["cum_share"] = sell["revenue"].cumsum() / sell["revenue"].sum() * 100
agg["sellers"] = {
    "active": int(len(sell)),
    "top1_pct_share": round(float(sell.head(max(1, int(len(sell) * 0.01)))["revenue"].sum() / sell["revenue"].sum() * 100), 2),
    "top10pct_share": round(float(sell.head(int(len(sell) * 0.10))["revenue"].sum() / sell["revenue"].sum() * 100), 2),
    "median_seller_revenue": round(float(sell["revenue"].median()), 2),
}
sell.to_csv(f"{PROC}/sellers.csv", index=False)

# retention / cohorts
cust = fact.groupby("customer_unique_id").agg(
    orders=("order_id", "nunique"), first=("first_purchase", "min"), gmv=("payment_total", "sum")
)
agg["retention"] = {
    "customers_with_2plus": int((cust["orders"] >= 2).sum()),
    "customers_total": int(len(cust)),
    "repeat_rate": round(float((cust["orders"] >= 2).mean() * 100), 2),
    "top10pct_customer_gmv_share": round(float(cust["gmv"].sort_values(ascending=False).head(int(len(cust) * 0.1)).sum() / cust["gmv"].sum() * 100), 2),
}
cohort = fact[fact["is_repeat_purchase"] == 1].groupby("cohort_month")["customer_unique_id"].nunique().reset_index()
cohort["cohort_size"] = cohort["cohort_month"].map(fact.groupby("cohort_month")["customer_unique_id"].nunique())
cohort["repeat_pct"] = (cohort["customer_unique_id"] / cohort["cohort_size"] * 100).round(2)
cohort.to_csv(f"{PROC}/cohorts.csv", index=False)

with open(f"{PROC}/aggregates.json", "w") as f:
    json.dump(agg, f, ensure_ascii=False, indent=2, default=str)

kpi_rows = [{"metric": k, "value": v} for k, v in agg["kpi"].items()]
pd.DataFrame(kpi_rows).to_csv(f"{REP}/kpi_summary.csv", index=False)

print(json.dumps({k: agg[k] for k in ["scope", "kpi"]}, ensure_ascii=False, indent=2))
print("\nmonthly rows:", len(monthly), "| peak:", agg["peak_month"]["purchase_month"], round(agg["peak_month"]["gmv"], 2))
print("delay buckets:\n", dl.to_string())
print("top cats:\n", cat.head(8)[["category_ar", "product_category_name_english", "revenue", "revenue_share_pct", "avg_review", "late_rate"]].to_string())
print("sellers:", agg["sellers"])
print("retention:", agg["retention"])
print("states:\n", geo.head(6)[["customer_state", "gmv", "gmv_share_pct", "avg_delivery", "late_rate", "avg_review"]].to_string())
print("pay mix:\n", pay_mix.to_string())
print("installments:\n", inst_b.to_string())
print("cleaning log:\n", pd.DataFrame(log).to_string())
