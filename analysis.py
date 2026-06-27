"""
Sales Analysis - Core Python/Pandas/NumPy Analysis
Reads from SQLite DB, performs analysis, exports summary tables for Excel + charts.
"""
import sqlite3
import numpy as np
import pandas as pd

pd.set_option("display.float_format", lambda x: f"{x:,.2f}")

DB_PATH = "/home/claude/sales_analysis/data/sales.db"
conn = sqlite3.connect(DB_PATH)

orders = pd.read_sql("SELECT * FROM orders", conn, parse_dates=["order_date"])
products = pd.read_sql("SELECT * FROM products", conn)
customers = pd.read_sql("SELECT * FROM customers", conn, parse_dates=["signup_date"])
stores = pd.read_sql("SELECT * FROM stores", conn)
conn.close()

# ------------------------------------------------------------------
# CLEANING
# ------------------------------------------------------------------
# Fill missing discount_pct (a handful of nulls injected) with 0 - treated as "no discount recorded"
orders["discount_pct"] = orders["discount_pct"].fillna(0)
orders["order_date"] = pd.to_datetime(orders["order_date"])
orders["year"] = orders["order_date"].dt.year
orders["month"] = orders["order_date"].dt.to_period("M").astype(str)
orders["weekday"] = orders["order_date"].dt.day_name()

# Merge for enriched dataset
df = (orders
      .merge(products, on="product_id", how="left")
      .merge(stores, on="store_id", how="left")
      .merge(customers, on="customer_id", how="left", suffixes=("", "_cust")))

print("=" * 60)
print("DATA OVERVIEW")
print("=" * 60)
print(f"Line items: {len(df):,}")
print(f"Unique orders: {df['order_id'].nunique():,}")
print(f"Date range: {df['order_date'].min().date()} -> {df['order_date'].max().date()}")
print(f"Total net sales: ${df['net_sales'].sum():,.2f}")
print(f"Total profit: ${df['profit'].sum():,.2f}")
print(f"Overall margin: {df['profit'].sum() / df['net_sales'].sum() * 100:.1f}%")

# ------------------------------------------------------------------
# 1. MONTHLY TREND (with NumPy rolling avg + YoY growth)
# ------------------------------------------------------------------
monthly = df.groupby("month").agg(
    revenue=("net_sales", "sum"),
    profit=("profit", "sum"),
    orders=("order_id", "nunique"),
).reset_index()
monthly["margin_pct"] = monthly["profit"] / monthly["revenue"] * 100
monthly["revenue_3mo_avg"] = monthly["revenue"].rolling(3).mean()
# YoY growth using NumPy shift logic (12 months back)
monthly["revenue_yoy_pct"] = monthly["revenue"].pct_change(periods=12) * 100

print("\n" + "=" * 60)
print("MONTHLY TREND (last 6 months)")
print("=" * 60)
print(monthly.tail(6).to_string(index=False))

# ------------------------------------------------------------------
# 2. CATEGORY PERFORMANCE
# ------------------------------------------------------------------
category_perf = df.groupby("category").agg(
    revenue=("net_sales", "sum"),
    profit=("profit", "sum"),
    units_sold=("quantity", "sum"),
    orders=("order_id", "nunique"),
).reset_index()
category_perf["margin_pct"] = category_perf["profit"] / category_perf["revenue"] * 100
category_perf["revenue_share_pct"] = category_perf["revenue"] / category_perf["revenue"].sum() * 100
category_perf = category_perf.sort_values("revenue", ascending=False)

print("\n" + "=" * 60)
print("CATEGORY PERFORMANCE")
print("=" * 60)
print(category_perf.to_string(index=False))

# ------------------------------------------------------------------
# 3. TOP PRODUCTS
# ------------------------------------------------------------------
top_products = df.groupby(["product_id", "product_name", "category"]).agg(
    revenue=("net_sales", "sum"),
    units_sold=("quantity", "sum"),
    profit=("profit", "sum"),
).reset_index().sort_values("revenue", ascending=False).head(10)

print("\n" + "=" * 60)
print("TOP 10 PRODUCTS BY REVENUE")
print("=" * 60)
print(top_products.drop(columns="product_id").to_string(index=False))

# ------------------------------------------------------------------
# 4. REGIONAL PERFORMANCE
# ------------------------------------------------------------------
regional = df.groupby("region").agg(
    revenue=("net_sales", "sum"),
    profit=("profit", "sum"),
    orders=("order_id", "nunique"),
).reset_index()
regional["margin_pct"] = regional["profit"] / regional["revenue"] * 100
regional = regional.sort_values("revenue", ascending=False)

print("\n" + "=" * 60)
print("REGIONAL PERFORMANCE")
print("=" * 60)
print(regional.to_string(index=False))

# ------------------------------------------------------------------
# 5. CUSTOMER SEGMENTS + RFM-LITE
# ------------------------------------------------------------------
segment_perf = df.groupby("segment").agg(
    customers=("customer_id", "nunique"),
    revenue=("net_sales", "sum"),
    orders=("order_id", "nunique"),
).reset_index()
segment_perf["avg_order_value"] = segment_perf["revenue"] / segment_perf["orders"]
segment_perf["revenue_per_customer"] = segment_perf["revenue"] / segment_perf["customers"]
segment_perf = segment_perf.sort_values("revenue", ascending=False)

print("\n" + "=" * 60)
print("CUSTOMER SEGMENT PERFORMANCE")
print("=" * 60)
print(segment_perf.to_string(index=False))

# Simple RFM scoring with NumPy
snapshot_date = df["order_date"].max() + pd.Timedelta(days=1)
rfm = df.groupby("customer_id").agg(
    last_purchase=("order_date", "max"),
    frequency=("order_id", "nunique"),
    monetary=("net_sales", "sum"),
).reset_index()
rfm["recency_days"] = (snapshot_date - rfm["last_purchase"]).dt.days

# Quintile scoring via NumPy percentile bins (1=worst, 5=best)
rfm["R_score"] = pd.qcut(rfm["recency_days"], 5, labels=[5, 4, 3, 2, 1]).astype(int)
rfm["F_score"] = pd.qcut(rfm["frequency"].rank(method="first"), 5, labels=[1, 2, 3, 4, 5]).astype(int)
rfm["M_score"] = pd.qcut(rfm["monetary"], 5, labels=[1, 2, 3, 4, 5]).astype(int)
rfm["RFM_score"] = rfm["R_score"] + rfm["F_score"] + rfm["M_score"]

def rfm_segment(score):
    if score >= 12:
        return "Champions"
    elif score >= 9:
        return "Loyal Customers"
    elif score >= 6:
        return "At Risk"
    else:
        return "Lost / Low Value"

rfm["customer_segment"] = rfm["RFM_score"].apply(rfm_segment)
rfm_summary = rfm["customer_segment"].value_counts().reset_index()
rfm_summary.columns = ["segment", "customer_count"]

print("\n" + "=" * 60)
print("RFM CUSTOMER SEGMENTATION")
print("=" * 60)
print(rfm_summary.to_string(index=False))

# ------------------------------------------------------------------
# 6. DISCOUNT / PROMO EFFECTIVENESS (NumPy correlation)
# ------------------------------------------------------------------
discount_bins = pd.cut(df["discount_pct"], bins=[-0.01, 0, 0.10, 0.25],
                        labels=["No Discount", "Low (1-10%)", "High (11-25%)"])
df["discount_tier"] = discount_bins
discount_analysis = df.groupby("discount_tier").agg(
    line_items=("order_id", "count"),
    revenue=("net_sales", "sum"),
    avg_qty=("quantity", "mean"),
    margin_pct=("profit", lambda x: x.sum() / df.loc[x.index, "net_sales"].sum() * 100),
).reset_index()

corr = np.corrcoef(df["discount_pct"], df["quantity"])[0, 1]
print("\n" + "=" * 60)
print("DISCOUNT EFFECTIVENESS")
print("=" * 60)
print(discount_analysis.to_string(index=False))
print(f"\nCorrelation (discount_pct vs quantity): {corr:.3f}")

# ------------------------------------------------------------------
# 7. WEEKDAY PATTERNS
# ------------------------------------------------------------------
weekday_order = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
weekday_perf = df.groupby("weekday").agg(
    revenue=("net_sales", "sum"),
    orders=("order_id", "nunique"),
).reindex(weekday_order).reset_index()
weekday_perf["avg_order_value"] = weekday_perf["revenue"] / weekday_perf["orders"]

print("\n" + "=" * 60)
print("WEEKDAY PATTERNS")
print("=" * 60)
print(weekday_perf.to_string(index=False))

# ------------------------------------------------------------------
# EXPORT SUMMARY TABLES FOR EXCEL REPORT & CHARTS
# ------------------------------------------------------------------
out = "/home/claude/sales_analysis/data"
monthly.to_csv(f"{out}/summary_monthly.csv", index=False)
category_perf.to_csv(f"{out}/summary_category.csv", index=False)
top_products.to_csv(f"{out}/summary_top_products.csv", index=False)
regional.to_csv(f"{out}/summary_regional.csv", index=False)
segment_perf.to_csv(f"{out}/summary_segment.csv", index=False)
rfm_summary.to_csv(f"{out}/summary_rfm.csv", index=False)
discount_analysis.to_csv(f"{out}/summary_discount.csv", index=False)
weekday_perf.to_csv(f"{out}/summary_weekday.csv", index=False)
rfm.to_csv(f"{out}/customer_rfm_detail.csv", index=False)

print("\n✓ All summary tables exported to data/ folder")
