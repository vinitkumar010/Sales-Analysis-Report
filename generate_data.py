"""
Generates a realistic retail sales dataset for analysis:
- orders.csv        : transaction-level sales data
- products.csv       : product catalog
- customers.csv       : customer master data
- stores.csv         : store/region master data
"""
import numpy as np
import pandas as pd
from datetime import datetime, timedelta

np.random.seed(42)

# ---------------------------------------------------------------
# 1. STORES
# ---------------------------------------------------------------
regions = ["North", "South", "East", "West", "Central"]
cities_by_region = {
    "North": ["Chicago", "Minneapolis", "Detroit"],
    "South": ["Dallas", "Houston", "Atlanta"],
    "East": ["New York", "Boston", "Philadelphia"],
    "West": ["Los Angeles", "San Francisco", "Seattle"],
    "Central": ["Kansas City", "Denver", "St. Louis"],
}

stores = []
store_id = 1
for region in regions:
    for city in cities_by_region[region]:
        stores.append({
            "store_id": store_id,
            "store_name": f"{city} Store",
            "city": city,
            "region": region,
        })
        store_id += 1
stores_df = pd.DataFrame(stores)

# ---------------------------------------------------------------
# 2. PRODUCTS
# ---------------------------------------------------------------
categories = {
    "Electronics": [("Wireless Earbuds", 49.99), ("Bluetooth Speaker", 39.99),
                     ("Smartwatch", 129.99), ("Laptop Stand", 24.99),
                     ("USB-C Hub", 19.99), ("Webcam HD", 34.99),
                     ("Power Bank 10000mAh", 22.99), ("Mechanical Keyboard", 59.99)],
    "Home & Kitchen": [("Air Fryer", 79.99), ("Coffee Maker", 44.99),
                        ("Blender", 34.99), ("Non-Stick Pan Set", 49.99),
                        ("Knife Set", 39.99), ("Electric Kettle", 24.99)],
    "Apparel": [("Men's T-Shirt", 14.99), ("Women's Hoodie", 29.99),
                ("Running Shoes", 64.99), ("Denim Jacket", 54.99),
                ("Yoga Pants", 24.99), ("Baseball Cap", 12.99)],
    "Sports & Outdoors": [("Yoga Mat", 19.99), ("Dumbbell Set", 49.99),
                           ("Camping Tent (2P)", 89.99), ("Water Bottle", 9.99),
                           ("Hiking Backpack", 59.99)],
    "Beauty & Personal Care": [("Electric Toothbrush", 29.99), ("Hair Dryer", 34.99),
                                ("Skincare Set", 44.99), ("Perfume", 39.99)],
    "Office Supplies": [("Notebook Pack", 9.99), ("Desk Organizer", 17.99),
                         ("Ergonomic Chair", 149.99), ("Standing Desk", 199.99)],
}

products = []
pid = 1
for cat, items in categories.items():
    for name, price in items:
        cost = round(price * np.random.uniform(0.45, 0.65), 2)
        products.append({
            "product_id": pid,
            "product_name": name,
            "category": cat,
            "unit_price": price,
            "unit_cost": cost,
        })
        pid += 1
products_df = pd.DataFrame(products)

# ---------------------------------------------------------------
# 3. CUSTOMERS
# ---------------------------------------------------------------
n_customers = 1200
segments = ["Consumer", "Small Business", "Corporate"]
segment_weights = [0.65, 0.25, 0.10]

first_names = ["James","Mary","John","Patricia","Robert","Jennifer","Michael","Linda",
               "William","Elizabeth","David","Barbara","Richard","Susan","Joseph","Jessica",
               "Thomas","Sarah","Charles","Karen","Christopher","Nancy","Daniel","Lisa",
               "Matthew","Betty","Anthony","Margaret","Mark","Sandra","Priya","Wei","Aiko",
               "Carlos","Fatima","Liam","Olivia","Noah","Emma","Sofia"]
last_names = ["Smith","Johnson","Williams","Brown","Jones","Garcia","Miller","Davis",
              "Rodriguez","Martinez","Hernandez","Lopez","Gonzalez","Wilson","Anderson",
              "Thomas","Taylor","Moore","Jackson","Martin","Lee","Perez","Thompson","White",
              "Harris","Sanchez","Clark","Ramirez","Lewis","Robinson","Walker","Young","King"]

customers = []
for cid in range(1, n_customers + 1):
    customers.append({
        "customer_id": cid,
        "customer_name": f"{np.random.choice(first_names)} {np.random.choice(last_names)}",
        "segment": np.random.choice(segments, p=segment_weights),
        "region": np.random.choice(regions),
        "signup_date": (datetime(2022, 1, 1) + timedelta(days=int(np.random.uniform(0, 1000)))).date(),
    })
customers_df = pd.DataFrame(customers)

# ---------------------------------------------------------------
# 4. ORDERS (transaction-level) with seasonality, growth trend, promos
# ---------------------------------------------------------------
start_date = datetime(2023, 1, 1)
end_date = datetime(2025, 12, 31)
date_range = pd.date_range(start_date, end_date, freq="D")

# Base daily order volume with weekly seasonality (weekends busier),
# yearly seasonality (Nov-Dec holiday peak, summer dip), and YoY growth trend.
def daily_order_volume(date):
    day_of_week_factor = 1.35 if date.weekday() >= 5 else 1.0
    month = date.month
    monthly_factor = {
        1: 0.85, 2: 0.85, 3: 0.95, 4: 1.0, 5: 1.0, 6: 0.9,
        7: 0.85, 8: 0.9, 9: 1.0, 10: 1.1, 11: 1.45, 12: 1.6
    }[month]
    years_since_start = (date.year - 2023) + (date.month - 1) / 12
    growth_factor = 1 + 0.18 * years_since_start  # ~18%/yr growth
    base = 14
    return base * day_of_week_factor * monthly_factor * growth_factor

order_rows = []
order_id = 100000

product_weights = products_df["unit_price"].apply(lambda p: 1 / p).values
product_weights = product_weights / product_weights.sum()  # cheaper items sell more often

for date in date_range:
    n_orders_today = np.random.poisson(daily_order_volume(date))
    for _ in range(n_orders_today):
        order_id += 1
        cust = customers_df.sample(1).iloc[0]
        store = stores_df[stores_df["region"] == cust["region"]].sample(1).iloc[0] \
            if np.random.rand() < 0.7 else stores_df.sample(1).iloc[0]

        n_items = np.random.choice([1, 2, 3, 4], p=[0.5, 0.3, 0.15, 0.05])
        chosen_products = products_df.sample(n=n_items, weights=product_weights, replace=False)

        # Holiday discount boost in Nov/Dec
        is_holiday_promo = date.month in (11, 12) and np.random.rand() < 0.4
        for _, prod in chosen_products.iterrows():
            qty = np.random.choice([1, 2, 3], p=[0.7, 0.2, 0.1])
            discount_pct = 0.0
            if is_holiday_promo:
                discount_pct = np.random.choice([0.10, 0.15, 0.20], p=[0.5, 0.3, 0.2])
            elif np.random.rand() < 0.08:
                discount_pct = np.random.choice([0.05, 0.10])

            unit_price = prod["unit_price"]
            gross = round(unit_price * qty, 2)
            discount_amt = round(gross * discount_pct, 2)
            net_sales = round(gross - discount_amt, 2)
            cost_total = round(prod["unit_cost"] * qty, 2)
            profit = round(net_sales - cost_total, 2)

            order_rows.append({
                "order_id": order_id,
                "order_date": date.date(),
                "customer_id": cust["customer_id"],
                "store_id": store["store_id"],
                "product_id": prod["product_id"],
                "quantity": qty,
                "unit_price": unit_price,
                "discount_pct": discount_pct,
                "gross_sales": gross,
                "discount_amount": discount_amt,
                "net_sales": net_sales,
                "cost_total": cost_total,
                "profit": profit,
            })

orders_df = pd.DataFrame(order_rows)

# Inject a small amount of realistic messiness: a few missing discounts, dup-safe
orders_df.loc[orders_df.sample(frac=0.001, random_state=1).index, "discount_pct"] = np.nan

print(f"Orders (line items): {len(orders_df):,}")
print(f"Unique orders: {orders_df['order_id'].nunique():,}")
print(f"Date range: {orders_df['order_date'].min()} to {orders_df['order_date'].max()}")
print(f"Total net sales: ${orders_df['net_sales'].sum():,.2f}")

# ---------------------------------------------------------------
# SAVE
# ---------------------------------------------------------------
out = "/home/claude/sales_analysis/data"
stores_df.to_csv(f"{out}/stores.csv", index=False)
products_df.to_csv(f"{out}/products.csv", index=False)
customers_df.to_csv(f"{out}/customers.csv", index=False)
orders_df.to_csv(f"{out}/orders.csv", index=False)
print("\nSaved: stores.csv, products.csv, customers.csv, orders.csv")
