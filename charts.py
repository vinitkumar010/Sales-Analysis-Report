"""
Generates all charts for the sales analysis report using Matplotlib.
"""
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick

plt.rcParams["font.family"] = "DejaVu Sans"
plt.rcParams["axes.spines.top"] = False
plt.rcParams["axes.spines.right"] = False
plt.rcParams["axes.grid"] = True
plt.rcParams["grid.alpha"] = 0.3

DATA = "/home/claude/sales_analysis/data"
OUT = "/home/claude/sales_analysis/charts"

COLOR_PRIMARY = "#2563EB"
COLOR_ACCENT = "#F59E0B"
COLOR_GREEN = "#16A34A"
COLOR_RED = "#DC2626"
PALETTE = ["#2563EB", "#F59E0B", "#16A34A", "#DC2626", "#7C3AED", "#0891B2"]

# ------------------------------------------------------------------
# 1. MONTHLY REVENUE TREND
# ------------------------------------------------------------------
monthly = pd.read_csv(f"{DATA}/summary_monthly.csv")
fig, ax = plt.subplots(figsize=(11, 5))
ax.plot(monthly["month"], monthly["revenue"], color=COLOR_PRIMARY, linewidth=2, label="Monthly Revenue")
ax.plot(monthly["month"], monthly["revenue_3mo_avg"], color=COLOR_ACCENT, linewidth=2,
        linestyle="--", label="3-Month Rolling Avg")
ax.set_title("Monthly Revenue Trend (2023–2025)", fontsize=14, fontweight="bold", pad=12)
ax.set_ylabel("Revenue ($)")
ax.yaxis.set_major_formatter(mtick.FuncFormatter(lambda x, _: f"${x/1000:.0f}K"))
ax.set_xticks(range(0, len(monthly), 3))
ax.set_xticklabels(monthly["month"][::3], rotation=45, ha="right")
ax.legend(frameon=False)
fig.tight_layout()
fig.savefig(f"{OUT}/01_monthly_revenue_trend.png", dpi=150)
plt.close(fig)

# ------------------------------------------------------------------
# 2. REVENUE BY CATEGORY (bar)
# ------------------------------------------------------------------
category = pd.read_csv(f"{DATA}/summary_category.csv").sort_values("revenue", ascending=True)
fig, ax = plt.subplots(figsize=(10, 5))
bars = ax.barh(category["category"], category["revenue"], color=COLOR_PRIMARY)
ax.bar_label(bars, labels=[f"${v/1000:.0f}K" for v in category["revenue"]], padding=4, fontsize=9)
ax.set_title("Revenue by Product Category", fontsize=14, fontweight="bold", pad=12)
ax.set_xlabel("Revenue ($)")
ax.xaxis.set_major_formatter(mtick.FuncFormatter(lambda x, _: f"${x/1000:.0f}K"))
fig.tight_layout()
fig.savefig(f"{OUT}/02_revenue_by_category.png", dpi=150)
plt.close(fig)

# ------------------------------------------------------------------
# 3. TOP 10 PRODUCTS
# ------------------------------------------------------------------
top_products = pd.read_csv(f"{DATA}/summary_top_products.csv").sort_values("revenue", ascending=True)
fig, ax = plt.subplots(figsize=(10, 6))
bars = ax.barh(top_products["product_name"], top_products["revenue"], color=COLOR_GREEN)
ax.bar_label(bars, labels=[f"${v/1000:.0f}K" for v in top_products["revenue"]], padding=4, fontsize=9)
ax.set_title("Top 10 Products by Revenue", fontsize=14, fontweight="bold", pad=12)
ax.set_xlabel("Revenue ($)")
ax.xaxis.set_major_formatter(mtick.FuncFormatter(lambda x, _: f"${x/1000:.0f}K"))
fig.tight_layout()
fig.savefig(f"{OUT}/03_top_products.png", dpi=150)
plt.close(fig)

# ------------------------------------------------------------------
# 4. REGIONAL PERFORMANCE (revenue + margin combo)
# ------------------------------------------------------------------
regional = pd.read_csv(f"{DATA}/summary_regional.csv").sort_values("revenue", ascending=False)
fig, ax1 = plt.subplots(figsize=(10, 5))
x = range(len(regional))
bars = ax1.bar(x, regional["revenue"], color=COLOR_PRIMARY, width=0.6, label="Revenue")
ax1.set_xticks(x)
ax1.set_xticklabels(regional["region"])
ax1.set_ylabel("Revenue ($)")
ax1.yaxis.set_major_formatter(mtick.FuncFormatter(lambda x, _: f"${x/1000:.0f}K"))
ax1.bar_label(bars, labels=[f"${v/1000:.0f}K" for v in regional["revenue"]], padding=4, fontsize=9)

ax2 = ax1.twinx()
ax2.plot(x, regional["margin_pct"], color=COLOR_ACCENT, marker="o", linewidth=2, label="Margin %")
ax2.set_ylabel("Profit Margin (%)")
ax2.set_ylim(40, 50)

ax1.set_title("Revenue & Profit Margin by Region", fontsize=14, fontweight="bold", pad=12)
fig.legend(loc="upper center", bbox_to_anchor=(0.5, 0.02), ncol=2, frameon=False)
fig.tight_layout()
fig.savefig(f"{OUT}/04_regional_performance.png", dpi=150)
plt.close(fig)

# ------------------------------------------------------------------
# 5. CUSTOMER SEGMENT - PIE + RFM
# ------------------------------------------------------------------
segment = pd.read_csv(f"{DATA}/summary_segment.csv")
rfm = pd.read_csv(f"{DATA}/summary_rfm.csv")

fig, axes = plt.subplots(1, 2, figsize=(13, 5.5))

axes[0].pie(segment["revenue"], labels=segment["segment"], autopct="%1.1f%%",
            colors=PALETTE, startangle=90, textprops={"fontsize": 10},
            wedgeprops={"edgecolor": "white", "linewidth": 1.5})
axes[0].set_title("Revenue Share by Customer Segment", fontsize=13, fontweight="bold")

rfm_order = ["Champions", "Loyal Customers", "At Risk", "Lost / Low Value"]
rfm = rfm.set_index("segment").reindex(rfm_order).reset_index()
bars = axes[1].bar(rfm["segment"], rfm["customer_count"],
                    color=[COLOR_GREEN, COLOR_PRIMARY, COLOR_ACCENT, COLOR_RED])
axes[1].bar_label(bars, padding=3, fontsize=9)
axes[1].set_title("Customer Base by RFM Segment", fontsize=13, fontweight="bold")
axes[1].set_ylabel("Number of Customers")
axes[1].tick_params(axis="x", rotation=15)

fig.tight_layout()
fig.savefig(f"{OUT}/05_customer_segments.png", dpi=150)
plt.close(fig)

# ------------------------------------------------------------------
# 6. WEEKDAY PATTERN
# ------------------------------------------------------------------
weekday = pd.read_csv(f"{DATA}/summary_weekday.csv")
fig, ax = plt.subplots(figsize=(9, 5))
colors = [COLOR_PRIMARY] * 5 + [COLOR_ACCENT] * 2
bars = ax.bar(weekday["weekday"], weekday["revenue"], color=colors)
ax.bar_label(bars, labels=[f"${v/1000:.0f}K" for v in weekday["revenue"]], padding=4, fontsize=9)
ax.set_title("Revenue by Day of Week (Weekend Highlighted)", fontsize=14, fontweight="bold", pad=12)
ax.set_ylabel("Revenue ($)")
ax.yaxis.set_major_formatter(mtick.FuncFormatter(lambda x, _: f"${x/1000:.0f}K"))
ax.tick_params(axis="x", rotation=20)
fig.tight_layout()
fig.savefig(f"{OUT}/06_weekday_pattern.png", dpi=150)
plt.close(fig)

# ------------------------------------------------------------------
# 7. DISCOUNT EFFECTIVENESS
# ------------------------------------------------------------------
discount = pd.read_csv(f"{DATA}/summary_discount.csv")
fig, ax1 = plt.subplots(figsize=(9, 5))
x = range(len(discount))
bars = ax1.bar(x, discount["revenue"], color=COLOR_PRIMARY, width=0.5)
ax1.set_xticks(x)
ax1.set_xticklabels(discount["discount_tier"])
ax1.set_ylabel("Revenue ($)")
ax1.yaxis.set_major_formatter(mtick.FuncFormatter(lambda x, _: f"${x/1000:.0f}K"))
ax1.bar_label(bars, labels=[f"${v/1000:.0f}K" for v in discount["revenue"]], padding=4, fontsize=9)

ax2 = ax1.twinx()
ax2.plot(x, discount["margin_pct"], color=COLOR_RED, marker="o", linewidth=2)
ax2.set_ylabel("Profit Margin (%)", color=COLOR_RED)
ax2.tick_params(axis="y", labelcolor=COLOR_RED)

ax1.set_title("Discount Tier: Revenue vs. Profit Margin", fontsize=14, fontweight="bold", pad=12)
fig.tight_layout()
fig.savefig(f"{OUT}/07_discount_effectiveness.png", dpi=150)
plt.close(fig)

print("✓ 7 charts saved to charts/")
import os
for f in sorted(os.listdir(OUT)):
    print(" -", f)
