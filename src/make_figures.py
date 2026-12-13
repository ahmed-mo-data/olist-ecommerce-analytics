#!/usr/bin/env python3
"""Generate the report and dashboard figures (bilingual labels: Arabic + English)."""
import json
import os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager as fm
from matplotlib.ticker import FuncFormatter
import numpy as np
import pandas as pd
import arabic_reshaper
from bidi.algorithm import get_display

PROC, FIG = "data/processed", "figures"
os.makedirs(FIG, exist_ok=True)

AR_FONT = "assets/fonts/IBMPlexSansArabic-Regular.ttf"
AR_BOLD = "assets/fonts/IBMPlexSansArabic-Bold.ttf"
fm.fontManager.addfont(AR_FONT)
fm.fontManager.addfont(AR_BOLD)
ar_prop = fm.FontProperties(fname=AR_FONT)
ar_bold = fm.FontProperties(fname=AR_BOLD)
EN = "DejaVu Sans"

NAVY, TEAL, AMBER, RED, GREY, LIGHT = "#12355B", "#1F7A8C", "#E4A11B", "#B03A2E", "#8A94A6", "#E8EDF3"

plt.rcParams.update({
    "font.family": EN,
    "axes.edgecolor": "#C9D2DE",
    "axes.labelcolor": "#33404F",
    "text.color": "#1B2733",
    "xtick.color": "#5A6675",
    "ytick.color": "#5A6675",
    "axes.grid": True,
    "grid.color": "#E3E9F0",
    "grid.linewidth": 0.8,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.facecolor": "white",
})


def ar(t):
    return get_display(arabic_reshaper.reshape(t))


def titles(ax, ar_title, en_title, ar_size=15, en_size=10.5):
    ax.set_title(ar(ar_title), fontproperties=ar_bold, fontsize=ar_size, color=NAVY, pad=26, loc="right")
    ax.annotate(en_title, xy=(1, 1.015), xycoords="axes fraction", ha="right", va="bottom",
                fontsize=en_size, color="#5A6675", family=EN)


def sar(x, pos=None):
    return f"{x/1000:,.0f}k"


agg = json.load(open(f"{PROC}/aggregates.json"))
monthly = pd.read_csv(f"{PROC}/monthly.csv")
cat = pd.read_csv(f"{PROC}/category.csv")
delay = pd.read_csv(f"{PROC}/delay_vs_review.csv")
geo = pd.read_csv(f"{PROC}/state.csv")
pay = pd.read_csv(f"{PROC}/payment_mix.csv")
inst = pd.read_csv(f"{PROC}/installments.csv")
sellers = pd.read_csv(f"{PROC}/sellers.csv")

# ------------------------------------------------------------------ 1 monthly
m = monthly[monthly["purchase_month"].between("2017-01", "2018-08")].copy()
fig, ax = plt.subplots(figsize=(10, 4.6), dpi=200)
ax.bar(range(len(m)), m["orders"], color=LIGHT, label="Orders", width=0.62)
ax.set_ylabel("Orders", fontsize=9)
ax.set_xticks(range(len(m)))
ax.set_xticklabels([p[2:] for p in m["purchase_month"]], rotation=0, fontsize=8)
ax2 = ax.twinx()
ax2.plot(range(len(m)), m["gmv"], color=TEAL, lw=2.6, marker="o", ms=4, label="GMV (BRL)")
ax2.set_ylabel("GMV (BRL)", fontsize=9)
ax2.yaxis.set_major_formatter(FuncFormatter(sar))
ax2.grid(False)
peak_i = int(m["gmv"].idxmax() - m.index[0]) if False else int(np.argmax(m["gmv"].values))
ax2.annotate(f"Nov 2017 peak\nBRL {m['gmv'].values[peak_i]:,.0f}",
             xy=(peak_i, m["gmv"].values[peak_i]), xytext=(peak_i - 6.4, m["gmv"].values[peak_i] * 0.93),
             fontsize=8.5, color=NAVY, bbox=dict(facecolor="white", alpha=0.9, edgecolor="#D5DCE6", pad=3),
             arrowprops=dict(arrowstyle="-", color=GREY, lw=0.9))
titles(ax, "الإيرادات الشهرية وعدد الطلبات (يناير 2017 – أغسطس 2018)",
       "Monthly GMV (line) and order count (bars), Jan 2017 – Aug 2018")
fig.tight_layout()
fig.savefig(f"{FIG}/monthly.png", bbox_inches="tight")
plt.close(fig)

# ------------------------------------------------------------------ 2 delay vs review
lbl_ar = {"early_7plus": "أسرع من الموعد\nبـ7 أيام أو أكثر", "on_time": "في الموعد\n(0 إلى -7 أيام)",
          "late_1_7": "متأخر\n1–7 أيام", "late_8plus": "متأخر\n8 أيام أو أكثر"}
fig, ax = plt.subplots(figsize=(9, 4.4), dpi=200)
x = np.arange(len(delay))
colors = [TEAL, "#3E9E8F", AMBER, RED]
bars = ax.bar(x, delay["avg_review"], color=colors, width=0.6)
for i, r in delay.iterrows():
    ax.text(i, r["avg_review"] + 0.06, f'{r["avg_review"]:.2f}', ha="center", fontsize=10, color=NAVY, fontweight="bold")
    ax.text(i, 0.28, f'1-2★: {r["share_1_2"]:.0f}%', ha="center", fontsize=9, color="#33404F",
            bbox=dict(facecolor="white", alpha=0.9, edgecolor="none", pad=2))
ax.set_ylim(0, 5)
ax.set_ylabel("Average review score (1–5)", fontsize=9)
ax.set_xticks(x)
ax.set_xticklabels([ar(lbl_ar[b]) for b in delay["delay_bucket"]], fontproperties=ar_prop, fontsize=9)
for t in ax.get_xticklabels():
    t.set_fontproperties(ar_prop)
titles(ax, "أثر التأخير في التوصيل على تقييم العميل", "Average review score by delivery delay vs. the promised date")
fig.tight_layout()
fig.savefig(f"{FIG}/delay_review.png", bbox_inches="tight")
plt.close(fig)

# ------------------------------------------------------------------ 3 categories
top = cat.head(10).iloc[::-1]
fig, ax = plt.subplots(figsize=(9.2, 4.8), dpi=200)
bars = ax.barh(range(len(top)), top["revenue"] / 1000, color=NAVY, height=0.62)
bars[-1].set_color(TEAL)
for i, r in enumerate(top.itertuples()):
    ax.text(r.revenue / 1000 + 12, i, f'{r.revenue_share_pct:.1f}%  ·  ★{r.avg_review:.2f}',
            va="center", fontsize=8.5, color="#44505F")
ax.set_yticks(range(len(top)))
ax.set_yticklabels([ar(c) for c in top["category_ar"]], fontproperties=ar_prop, fontsize=9)
for t in ax.get_yticklabels():
    t.set_fontproperties(ar_prop)
ax.set_xlabel("Revenue (thousand BRL)", fontsize=9)
ax.set_xlim(0, top["revenue"].max() / 1000 * 1.30)
ax.grid(axis="y", visible=False)
titles(ax, "أعلى 10 فئات إيرادًا (حصة الإيراد ومتوسط التقييم)",
       "Top 10 product categories by revenue — share of revenue and average review score")
fig.tight_layout()
fig.savefig(f"{FIG}/categories.png", bbox_inches="tight")
plt.close(fig)

# ------------------------------------------------------------------ 4 states
g = geo.head(8).copy()
fig, ax = plt.subplots(figsize=(9.6, 4.4), dpi=200)
ax.bar(g["customer_state"], g["gmv"] / 1000, color=[TEAL if s == "SP" else NAVY for s in g["customer_state"]], width=0.62)
for i, r in enumerate(g.itertuples()):
    ax.text(i, r.gmv / 1000 + 40, f'{r.gmv_share_pct:.1f}%', ha="center", fontsize=8.5, color=NAVY, fontweight="bold")
    ax.text(i, 60, f'تأخير {r.late_rate:.0f}%\n{r.avg_delivery:.0f} يوم', ha="center", fontsize=7.8,
            color="white", fontproperties=ar_prop)
ax.set_ylabel("Revenue (thousand BRL)", fontsize=9)
ax.set_xlabel("Customer state", fontsize=9)
ax.yaxis.set_major_formatter(FuncFormatter(sar))
titles(ax, "الإيراد حسب الولاية: التركّز ونسبة التأخير",
       "Revenue by customer state (top 8) — labels show late-delivery rate and average delivery days")
fig.tight_layout()
fig.savefig(f"{FIG}/states.png", bbox_inches="tight")
plt.close(fig)

# ------------------------------------------------------------------ 5 payment mix
fig, ax = plt.subplots(figsize=(6.6, 4.2), dpi=200)
names = {"credit_card": "بطاقة ائتمان", "boleto": "بوليتو (فاتورة بنكية)", "voucher": "قسيمة", "debit_card": "بطاقة خصم"}
vals = pay["gmv_share_pct"].values
labels = [ar(names.get(p, p)) for p in pay["payment_main_type"]]
w, _, at = ax.pie(vals, colors=[NAVY, TEAL, AMBER, GREY], startangle=90, counterclock=False,
                  wedgeprops=dict(width=0.42, edgecolor="white", linewidth=2),
                  autopct=lambda p: f"{p:.0f}%" if p > 3 else "", pctdistance=0.79,
                  textprops=dict(color="white", fontsize=9, fontweight="bold"))
ax.legend(w, [f"{l}  {v:.0f}%" for l, v in zip(labels, vals)], loc="center left",
          bbox_to_anchor=(1.0, 0.5), frameon=False, prop=ar_prop, fontsize=9)
ax.text(0, 0.08, "GMV", ha="center", fontsize=11, color=NAVY, fontweight="bold")
ax.text(0, -0.14, "100%", ha="center", fontsize=10, color="#5A6675")
ax.set_title(ar("توزيع قيمة المدفوعات حسب طريقة الدفع"), fontproperties=ar_bold, fontsize=13, color=NAVY, pad=18)
fig.tight_layout()
fig.savefig(f"{FIG}/payments.png", bbox_inches="tight")
plt.close(fig)

# ------------------------------------------------------------------ 6 installments
fig, ax = plt.subplots(figsize=(8.4, 4.0), dpi=200)
x = np.arange(len(inst))
ax.bar(x, inst["share_pct"], color=NAVY, width=0.55, label="حصة الطلبات")
ax.set_ylabel("Share of orders (%)", fontsize=9)
ax.set_xticks(x)
ax.set_xticklabels([ar(f"{b} قسط") for b in inst["inst_bucket"]], fontproperties=ar_prop, fontsize=9)
for t in ax.get_xticklabels():
    t.set_fontproperties(ar_prop)
ax2 = ax.twinx()
ax2.plot(x, inst["aov"], color=AMBER, lw=2.4, marker="o", ms=6)
ax2.set_ylabel("Average order value (BRL)", fontsize=9)
ax2.grid(False)
for i, r in enumerate(inst.itertuples()):
    ax.text(i, r.share_pct - 2.4, f'{r.share_pct:.0f}%', ha="center", va="top", fontsize=9.2,
            color="white", fontweight="bold")
    last = (i == len(inst) - 1)
    ax2.annotate(f'BRL {r.aov:.0f}', xy=(i, r.aov),
                 xytext=(-13 if last else 13, 0), textcoords="offset points",
                 ha="right" if last else "left", va="center", fontsize=8.5, color="#7A5500", zorder=6,
                 bbox=dict(boxstyle="round,pad=0.18", fc="white", ec="none", alpha=0.92))
ax.set_ylim(0, max(inst["share_pct"]) * 1.35)
ax2.set_ylim(0, max(inst["aov"]) * 1.35)
titles(ax, "عدد الأقساط: حصة الطلبات ومتوسط قيمة الطلب",
       "Installment plan: share of orders (bars) and average order value (line)")
fig.tight_layout()
fig.savefig(f"{FIG}/installments.png", bbox_inches="tight")
plt.close(fig)

# ------------------------------------------------------------------ 7 seller pareto
s = sellers.copy()
s["rank_pct"] = np.arange(1, len(s) + 1) / len(s) * 100
fig, ax = plt.subplots(figsize=(8.6, 4.2), dpi=200)
ax.plot(s["rank_pct"], s["cum_share"], color=NAVY, lw=2.6)
ax.fill_between(s["rank_pct"], 0, s["cum_share"], color=LIGHT, alpha=0.7)
ax.axvline(10, color=RED, ls="--", lw=1.2)
ax.text(13, 34, ar("أعلى 10% من البائعين = 67% من الإيراد"), fontproperties=ar_prop, fontsize=9.5,
        color=RED, rotation=0, rotation_mode="anchor", ha="left", va="center")
ax.set_xlim(0, 100)
ax.set_ylim(0, 101)
ax.set_xlabel("Share of sellers, ranked by revenue (%)", fontsize=9)
ax.set_ylabel("Cumulative share of revenue (%)", fontsize=9)
titles(ax, "تركّز الإيراد عند البائعين (منحنى باريتو)", "Seller concentration: cumulative revenue share by seller rank")
fig.tight_layout()
fig.savefig(f"{FIG}/sellers_pareto.png", bbox_inches="tight")
plt.close(fig)

print("figures written:", sorted(os.listdir(FIG)))
