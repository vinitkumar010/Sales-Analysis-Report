"""
Builds the Excel Sales Analysis Report workbook.
Raw data sheets feed summary sheets via live formulas (SUMIFS/AVERAGEIFS),
so the workbook recalculates if source data changes.
"""
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.drawing.image import Image as XLImage
from openpyxl.formatting.rule import ColorScaleRule

DATA = "/home/claude/sales_analysis/data"
CHARTS = "/home/claude/sales_analysis/charts"
OUT = "/home/claude/sales_analysis/reports/Sales_Analysis_Report.xlsx"

FONT_NAME = "Arial"
NAVY = "1F2937"
BLUE = "2563EB"
LIGHT_BLUE = "DBEAFE"
GREEN = "16A34A"
WHITE = "FFFFFF"
GREY = "F3F4F6"

HEADER_FILL = PatternFill("solid", fgColor=NAVY)
HEADER_FONT = Font(name=FONT_NAME, bold=True, color=WHITE, size=11)
TITLE_FONT = Font(name=FONT_NAME, bold=True, color=NAVY, size=16)
SUBTITLE_FONT = Font(name=FONT_NAME, italic=True, color="6B7280", size=10)
LABEL_FONT = Font(name=FONT_NAME, bold=True, color=NAVY, size=11)
NORMAL_FONT = Font(name=FONT_NAME, size=10)
KPI_FONT = Font(name=FONT_NAME, bold=True, color=BLUE, size=20)
KPI_LABEL_FONT = Font(name=FONT_NAME, color="6B7280", size=10)

THIN = Side(style="thin", color="D1D5DB")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

CURRENCY_FMT = '$#,##0;($#,##0);"-"'
CURRENCY2_FMT = '$#,##0.00;($#,##0.00);"-"'
PCT_FMT = '0.0%;(0.0%);"-"'
NUM_FMT = '#,##0;(#,##0);"-"'


def style_header_row(ws, row, n_cols, start_col=1):
    for c in range(start_col, start_col + n_cols):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER


def autosize(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_df(ws, df, start_row=1, start_col=1, number_formats=None):
    """Write a dataframe with header styling; returns last row index."""
    n_cols = len(df.columns)
    for j, col in enumerate(df.columns):
        ws.cell(row=start_row, column=start_col + j, value=col.replace("_", " ").title())
    style_header_row(ws, start_row, n_cols, start_col)

    for i, (_, row) in enumerate(df.iterrows()):
        r = start_row + 1 + i
        for j, col in enumerate(df.columns):
            cell = ws.cell(row=r, column=start_col + j, value=row[col])
            cell.font = NORMAL_FONT
            cell.border = BORDER
            if number_formats and col in number_formats:
                cell.number_format = number_formats[col]
            if i % 2 == 1:
                cell.fill = PatternFill("solid", fgColor=GREY)
    return start_row + len(df)


# ===================================================================
wb = Workbook()
wb.remove(wb.active)

# -------------------------------------------------------------------
# SHEET 0: README
# -------------------------------------------------------------------
ws = wb.create_sheet("README")
ws["B2"] = "Sales Analysis Report"
ws["B2"].font = TITLE_FONT
ws["B3"] = "Generated from synthetic retail transaction data | 2023–2025"
ws["B3"].font = SUBTITLE_FONT

readme_lines = [
    ("", ""),
    ("Sheet", "Description"),
    ("Executive Summary", "Key KPIs and headline charts"),
    ("Monthly Trend", "Revenue/profit by month with formulas (SUM/rolling avg)"),
    ("Category Analysis", "Revenue, profit, margin by product category"),
    ("Top Products", "Top 10 products by revenue"),
    ("Regional Analysis", "Performance by region and store"),
    ("Customer Segments", "Segment performance + RFM customer scoring"),
    ("Discount Analysis", "Impact of discounting on revenue and margin"),
    ("Raw Data - Orders", "Source transaction-level data (line items)"),
    ("Raw Data - Products", "Product catalog"),
    ("Raw Data - Customers", "Customer master data"),
    ("Raw Data - Stores", "Store/region master data"),
]
for i, (a, b) in enumerate(readme_lines):
    r = 5 + i
    ws.cell(row=r, column=2, value=a).font = LABEL_FONT if a else NORMAL_FONT
    ws.cell(row=r, column=3, value=b).font = NORMAL_FONT
ws.cell(row=6, column=2).font = HEADER_FONT
ws.cell(row=6, column=2).fill = HEADER_FILL
ws.cell(row=6, column=3).fill = HEADER_FILL
ws.cell(row=6, column=3).font = HEADER_FONT
autosize(ws, [3, 22, 55])

# -------------------------------------------------------------------
# RAW DATA SHEETS (loaded first so formulas can reference them)
# -------------------------------------------------------------------
orders = pd.read_csv(f"{DATA}/orders.csv")
products = pd.read_csv(f"{DATA}/products.csv")
customers = pd.read_csv(f"{DATA}/customers.csv")
stores = pd.read_csv(f"{DATA}/stores.csv")

# Precompute join helper columns in Python (category, region, segment, month, weekday)
# so Excel formulas can use fast SUMIFS instead of slow array SUMPRODUCT/LOOKUP combos.
prod_lookup = products.set_index("product_id")["category"].to_dict()
store_lookup = stores.set_index("store_id")["region"].to_dict()
cust_lookup = customers.set_index("customer_id")["segment"].to_dict()

orders_x = orders.copy()
orders_x["category"] = orders_x["product_id"].map(prod_lookup)
orders_x["region"] = orders_x["store_id"].map(store_lookup)
orders_x["segment"] = orders_x["customer_id"].map(cust_lookup)
orders_x["order_month"] = pd.to_datetime(orders_x["order_date"]).dt.strftime("%Y-%m")
orders_x["weekday"] = pd.to_datetime(orders_x["order_date"]).dt.day_name()

ws_orders = wb.create_sheet("Raw Data - Orders")
write_df(ws_orders, orders_x, number_formats={
    "unit_price": CURRENCY2_FMT, "discount_pct": PCT_FMT, "gross_sales": CURRENCY2_FMT,
    "discount_amount": CURRENCY2_FMT, "net_sales": CURRENCY2_FMT, "cost_total": CURRENCY2_FMT,
    "profit": CURRENCY2_FMT,
})
ws_orders.freeze_panes = "A2"
autosize(ws_orders, [11, 12, 12, 9, 11, 9, 9, 11, 11, 11, 11, 10, 9, 16, 9, 11, 10])
N_ORD = len(orders_x) + 1  # incl header, 1-indexed last row
ORD_COLS = {col: get_column_letter(i + 1) for i, col in enumerate(orders_x.columns)}

ws_products = wb.create_sheet("Raw Data - Products")
write_df(ws_products, products, number_formats={"unit_price": CURRENCY2_FMT, "unit_cost": CURRENCY2_FMT})
ws_products.freeze_panes = "A2"
autosize(ws_products, [11, 24, 22, 11, 11])

ws_customers = wb.create_sheet("Raw Data - Customers")
write_df(ws_customers, customers)
ws_customers.freeze_panes = "A2"
autosize(ws_customers, [13, 22, 16, 10, 13])

ws_stores = wb.create_sheet("Raw Data - Stores")
write_df(ws_stores, stores)
ws_stores.freeze_panes = "A2"
autosize(ws_stores, [10, 18, 16, 10])

# Column letter map for other sheets (for formulas)
PROD_COLS = {col: get_column_letter(i + 1) for i, col in enumerate(products.columns)}
CUST_COLS = {col: get_column_letter(i + 1) for i, col in enumerate(customers.columns)}
STORE_COLS = {col: get_column_letter(i + 1) for i, col in enumerate(stores.columns)}


def ord_range(col):
    return f"'Raw Data - Orders'!${ORD_COLS[col]}$2:${ORD_COLS[col]}${N_ORD}"


# -------------------------------------------------------------------
# SHEET: MONTHLY TREND (formulas)
# -------------------------------------------------------------------
monthly = pd.read_csv(f"{DATA}/summary_monthly.csv")
ws_m = wb.create_sheet("Monthly Trend")
ws_m["B1"] = "Monthly Revenue & Profit Trend"
ws_m["B1"].font = TITLE_FONT

headers = ["Month", "Revenue", "Profit", "Orders", "Margin %", "3-Mo Avg Revenue", "YoY Growth %"]
start_row = 3
for j, h in enumerate(headers):
    ws_m.cell(row=start_row, column=2 + j, value=h)
style_header_row(ws_m, start_row, len(headers), start_col=2)

# Need a helper "year-month" key in raw orders -> use TEXT(order_date,"YYYY-MM")
# order_date col letter:
date_col = ORD_COLS["order_date"]
net_col = ORD_COLS["net_sales"]
profit_col = ORD_COLS["profit"]
orderid_col = ORD_COLS["order_id"]

for i, row in monthly.iterrows():
    r = start_row + 1 + i
    month_str = row["month"]
    ws_m.cell(row=r, column=2, value=month_str).font = NORMAL_FONT
    rev_formula = f'=SUMIFS({ord_range("net_sales")},{ord_range("order_month")},B{r})'
    profit_formula = f'=SUMIFS({ord_range("profit")},{ord_range("order_month")},B{r})'

    ws_m.cell(row=r, column=3, value=rev_formula).number_format = CURRENCY_FMT
    ws_m.cell(row=r, column=4, value=profit_formula).number_format = CURRENCY_FMT
    ws_m.cell(row=r, column=5, value=int(row["orders"])).number_format = NUM_FMT  # unique-order count precomputed (distinct-count formula in Excel is unreliable/slow)
    ws_m.cell(row=r, column=6, value=f"=D{r}/C{r}").number_format = PCT_FMT
    if i >= 2:
        ws_m.cell(row=r, column=7, value=f"=AVERAGE(C{r-2}:C{r})").number_format = CURRENCY_FMT
    if i >= 12:
        ws_m.cell(row=r, column=8, value=f"=(C{r}-C{r-12})/C{r-12}").number_format = PCT_FMT
    for c in range(2, 9):
        ws_m.cell(row=r, column=c).border = BORDER
        if ws_m.cell(row=r, column=c).font is None:
            ws_m.cell(row=r, column=c).font = NORMAL_FONT
        if i % 2 == 1:
            ws_m.cell(row=r, column=c).fill = PatternFill("solid", fgColor=GREY)

autosize(ws_m, [2, 11, 13, 12, 9, 10, 16, 14])
last_m_row = start_row + len(monthly)

# Chart image
img = XLImage(f"{CHARTS}/01_monthly_revenue_trend.png")
img.width, img.height = 700, 320
ws_m.add_image(img, f"J{start_row}")

# -------------------------------------------------------------------
# SHEET: CATEGORY ANALYSIS (formulas using SUMIFS/AVERAGEIFS against Orders+Products join)
# -------------------------------------------------------------------
category = pd.read_csv(f"{DATA}/summary_category.csv")
ws_c = wb.create_sheet("Category Analysis")
ws_c["B1"] = "Revenue & Profit by Product Category"
ws_c["B1"].font = TITLE_FONT

# Helper column "category" already present on Orders sheet (joined in Python, formulas use SUMIFS = fast)
ord_cat_range = ord_range("category")

headers = ["Category", "Revenue", "Profit", "Units Sold", "Orders (line items)", "Margin %", "Revenue Share %"]
start_row = 3
for j, h in enumerate(headers):
    ws_c.cell(row=start_row, column=2 + j, value=h)
style_header_row(ws_c, start_row, len(headers), start_col=2)

for i, row in category.iterrows():
    r = start_row + 1 + i
    cat = row["category"]
    ws_c.cell(row=r, column=2, value=cat).font = NORMAL_FONT
    rev_f = f'=SUMIFS({ord_range("net_sales")},{ord_cat_range},B{r})'
    profit_f = f'=SUMIFS({ord_range("profit")},{ord_cat_range},B{r})'
    units_f = f'=SUMIFS({ord_range("quantity")},{ord_cat_range},B{r})'
    lineitems_f = f'=COUNTIFS({ord_cat_range},B{r})'

    ws_c.cell(row=r, column=3, value=rev_f).number_format = CURRENCY_FMT
    ws_c.cell(row=r, column=4, value=profit_f).number_format = CURRENCY_FMT
    ws_c.cell(row=r, column=5, value=units_f).number_format = NUM_FMT
    ws_c.cell(row=r, column=6, value=lineitems_f).number_format = NUM_FMT
    ws_c.cell(row=r, column=7, value=f"=D{r}/C{r}").number_format = PCT_FMT
    ws_c.cell(row=r, column=8, value=f"=C{r}/SUM($C${start_row+1}:$C${start_row+len(category)})").number_format = PCT_FMT
    for c in range(2, 9):
        ws_c.cell(row=r, column=c).border = BORDER
        if i % 2 == 1:
            ws_c.cell(row=r, column=c).fill = PatternFill("solid", fgColor=GREY)
        if ws_c.cell(row=r, column=c).font.name is None:
            ws_c.cell(row=r, column=c).font = NORMAL_FONT

# Total row
tr = start_row + len(category) + 1
ws_c.cell(row=tr, column=2, value="TOTAL").font = LABEL_FONT
ws_c.cell(row=tr, column=3, value=f"=SUM(C{start_row+1}:C{start_row+len(category)})").number_format = CURRENCY_FMT
ws_c.cell(row=tr, column=4, value=f"=SUM(D{start_row+1}:D{start_row+len(category)})").number_format = CURRENCY_FMT
ws_c.cell(row=tr, column=5, value=f"=SUM(E{start_row+1}:E{start_row+len(category)})").number_format = NUM_FMT
ws_c.cell(row=tr, column=6, value=f"=SUM(F{start_row+1}:F{start_row+len(category)})").number_format = NUM_FMT
ws_c.cell(row=tr, column=7, value=f"=D{tr}/C{tr}").number_format = PCT_FMT
ws_c.cell(row=tr, column=8, value=f"=SUM(H{start_row+1}:H{start_row+len(category)})").number_format = PCT_FMT
for c in range(2, 9):
    ws_c.cell(row=tr, column=c).font = LABEL_FONT
    ws_c.cell(row=tr, column=c).border = BORDER
    ws_c.cell(row=tr, column=c).fill = PatternFill("solid", fgColor=LIGHT_BLUE)

autosize(ws_c, [2, 22, 13, 13, 12, 16, 10, 14])
img = XLImage(f"{CHARTS}/02_revenue_by_category.png")
img.width, img.height = 620, 320
ws_c.add_image(img, f"J{start_row}")

# -------------------------------------------------------------------
# SHEET: TOP PRODUCTS (formulas)
# -------------------------------------------------------------------
top_products = pd.read_csv(f"{DATA}/summary_top_products.csv")
ws_p = wb.create_sheet("Top Products")
ws_p["B1"] = "Top 10 Products by Revenue"
ws_p["B1"].font = TITLE_FONT

headers = ["Product Name", "Category", "Revenue", "Units Sold", "Profit", "Margin %"]
start_row = 3
for j, h in enumerate(headers):
    ws_p.cell(row=start_row, column=2 + j, value=h)
style_header_row(ws_p, start_row, len(headers), start_col=2)

for i, row in top_products.iterrows():
    r = start_row + 1 + i
    pid = int(row["product_id"])
    name_f = f'=VLOOKUP({pid},\'Raw Data - Products\'!$A$2:$E${len(products)+1},2,FALSE)'
    cat_f = f'=VLOOKUP({pid},\'Raw Data - Products\'!$A$2:$E${len(products)+1},3,FALSE)'
    rev_f = f'=SUMIFS({ord_range("net_sales")},{ord_range("product_id")},{pid})'
    units_f = f'=SUMIFS({ord_range("quantity")},{ord_range("product_id")},{pid})'
    profit_f = f'=SUMIFS({ord_range("profit")},{ord_range("product_id")},{pid})'

    ws_p.cell(row=r, column=2, value=name_f).font = NORMAL_FONT
    ws_p.cell(row=r, column=3, value=cat_f).font = NORMAL_FONT
    ws_p.cell(row=r, column=4, value=rev_f).number_format = CURRENCY_FMT
    ws_p.cell(row=r, column=5, value=units_f).number_format = NUM_FMT
    ws_p.cell(row=r, column=6, value=profit_f).number_format = CURRENCY_FMT
    ws_p.cell(row=r, column=7, value=f"=F{r}/D{r}").number_format = PCT_FMT
    for c in range(2, 8):
        ws_p.cell(row=r, column=c).border = BORDER
        if i % 2 == 1:
            ws_p.cell(row=r, column=c).fill = PatternFill("solid", fgColor=GREY)

autosize(ws_p, [2, 24, 22, 13, 11, 13, 10])
img = XLImage(f"{CHARTS}/03_top_products.png")
img.width, img.height = 620, 380
ws_p.add_image(img, f"J{start_row}")

# -------------------------------------------------------------------
# SHEET: REGIONAL ANALYSIS (formulas joining Orders -> Stores)
# -------------------------------------------------------------------
regional = pd.read_csv(f"{DATA}/summary_regional.csv")
ws_r = wb.create_sheet("Regional Analysis")
ws_r["B1"] = "Performance by Region"
ws_r["B1"].font = TITLE_FONT

ord_region_range = ord_range("region")

headers = ["Region", "Revenue", "Profit", "Orders (line items)", "Margin %"]
start_row = 3
for j, h in enumerate(headers):
    ws_r.cell(row=start_row, column=2 + j, value=h)
style_header_row(ws_r, start_row, len(headers), start_col=2)

for i, row in regional.iterrows():
    r = start_row + 1 + i
    reg = row["region"]
    ws_r.cell(row=r, column=2, value=reg).font = NORMAL_FONT
    rev_f = f'=SUMIFS({ord_range("net_sales")},{ord_region_range},B{r})'
    profit_f = f'=SUMIFS({ord_range("profit")},{ord_region_range},B{r})'
    cnt_f = f'=COUNTIFS({ord_region_range},B{r})'
    ws_r.cell(row=r, column=3, value=rev_f).number_format = CURRENCY_FMT
    ws_r.cell(row=r, column=4, value=profit_f).number_format = CURRENCY_FMT
    ws_r.cell(row=r, column=5, value=cnt_f).number_format = NUM_FMT
    ws_r.cell(row=r, column=6, value=f"=D{r}/C{r}").number_format = PCT_FMT
    for c in range(2, 7):
        ws_r.cell(row=r, column=c).border = BORDER
        if i % 2 == 1:
            ws_r.cell(row=r, column=c).fill = PatternFill("solid", fgColor=GREY)

autosize(ws_r, [2, 14, 13, 13, 18, 10])
img = XLImage(f"{CHARTS}/04_regional_performance.png")
img.width, img.height = 620, 320
ws_r.add_image(img, f"H{start_row}")

# -------------------------------------------------------------------
# SHEET: CUSTOMER SEGMENTS
# -------------------------------------------------------------------
segment = pd.read_csv(f"{DATA}/summary_segment.csv")
rfm = pd.read_csv(f"{DATA}/summary_rfm.csv")
ws_s = wb.create_sheet("Customer Segments")
ws_s["B1"] = "Customer Segment Performance"
ws_s["B1"].font = TITLE_FONT

cust_seg_range = f"'Raw Data - Customers'!${CUST_COLS['segment']}$2:${CUST_COLS['segment']}${len(customers)+1}"
ord_seg_range = ord_range("segment")

headers = ["Segment", "Customers", "Revenue", "Orders (line items)", "Avg Order Value", "Revenue / Customer"]
start_row = 3
for j, h in enumerate(headers):
    ws_s.cell(row=start_row, column=2 + j, value=h)
style_header_row(ws_s, start_row, len(headers), start_col=2)

for i, row in segment.iterrows():
    r = start_row + 1 + i
    seg = row["segment"]
    ws_s.cell(row=r, column=2, value=seg).font = NORMAL_FONT
    cust_f = f'=COUNTIF({cust_seg_range},B{r})'
    rev_f = f'=SUMIFS({ord_range("net_sales")},{ord_seg_range},B{r})'
    cnt_f = f'=COUNTIFS({ord_seg_range},B{r})'
    ws_s.cell(row=r, column=3, value=cust_f).number_format = NUM_FMT
    ws_s.cell(row=r, column=4, value=rev_f).number_format = CURRENCY_FMT
    ws_s.cell(row=r, column=5, value=cnt_f).number_format = NUM_FMT
    ws_s.cell(row=r, column=6, value=f"=D{r}/E{r}").number_format = CURRENCY2_FMT
    ws_s.cell(row=r, column=7, value=f"=D{r}/C{r}").number_format = CURRENCY2_FMT
    for c in range(2, 8):
        ws_s.cell(row=r, column=c).border = BORDER
        if i % 2 == 1:
            ws_s.cell(row=r, column=c).fill = PatternFill("solid", fgColor=GREY)

autosize(ws_s, [2, 16, 12, 14, 18, 16, 17])

# RFM block below
rfm_start = start_row + len(segment) + 3
ws_s.cell(row=rfm_start, column=2, value="RFM Customer Segmentation").font = LABEL_FONT
headers2 = ["Segment", "Customer Count", "% of Customers"]
for j, h in enumerate(headers2):
    ws_s.cell(row=rfm_start + 1, column=2 + j, value=h)
style_header_row(ws_s, rfm_start + 1, len(headers2), start_col=2)

total_cust_cell = f"$C${rfm_start+1+len(rfm)+1}"
for i, row in rfm.iterrows():
    r = rfm_start + 2 + i
    ws_s.cell(row=r, column=2, value=row["segment"]).font = NORMAL_FONT
    ws_s.cell(row=r, column=3, value=int(row["customer_count"])).number_format = NUM_FMT
    for c in [2, 3, 4]:
        ws_s.cell(row=r, column=c).border = BORDER
        if i % 2 == 1:
            ws_s.cell(row=r, column=c).fill = PatternFill("solid", fgColor=GREY)
rfm_total_row = rfm_start + 2 + len(rfm)
ws_s.cell(row=rfm_total_row, column=2, value="Total").font = LABEL_FONT
ws_s.cell(row=rfm_total_row, column=3, value=f"=SUM(C{rfm_start+2}:C{rfm_total_row-1})").number_format = NUM_FMT
for i in range(len(rfm)):
    r = rfm_start + 2 + i
    ws_s.cell(row=r, column=4, value=f"=C{r}/$C${rfm_total_row}").number_format = PCT_FMT
    ws_s.cell(row=r, column=4).border = BORDER

img = XLImage(f"{CHARTS}/05_customer_segments.png")
img.width, img.height = 700, 300
ws_s.add_image(img, f"I{start_row}")

# -------------------------------------------------------------------
# SHEET: DISCOUNT ANALYSIS
# -------------------------------------------------------------------
discount = pd.read_csv(f"{DATA}/summary_discount.csv")
weekday = pd.read_csv(f"{DATA}/summary_weekday.csv")
ws_d = wb.create_sheet("Discount Analysis")
ws_d["B1"] = "Discount Tier & Weekday Analysis"
ws_d["B1"].font = TITLE_FONT

ws_d["B3"] = "Discount Tier Impact"
ws_d["B3"].font = LABEL_FONT
headers = ["Discount Tier", "Line Items", "Revenue", "Avg Qty/Item", "Margin %"]
start_row = 4
for j, h in enumerate(headers):
    ws_d.cell(row=start_row, column=2 + j, value=h)
style_header_row(ws_d, start_row, len(headers), start_col=2)

disc_range = ord_range("discount_pct")

for i, row in discount.iterrows():
    r = start_row + 1 + i
    tier = row["discount_tier"]
    ws_d.cell(row=r, column=2, value=tier).font = NORMAL_FONT
    if tier == "No Discount":
        cnt_f = f'=COUNTIFS({disc_range},"<=0")'
        rev_f = f'=SUMIFS({ord_range("net_sales")},{disc_range},"<=0")'
        qty_f = f'=SUMIFS({ord_range("quantity")},{disc_range},"<=0")/{cnt_f[1:]}'
        profit_f = f'=SUMIFS({ord_range("profit")},{disc_range},"<=0")/SUMIFS({ord_range("net_sales")},{disc_range},"<=0")'
    elif "Low" in tier:
        cnt_f = f'=COUNTIFS({disc_range},">0",{disc_range},"<=0.10")'
        rev_f = f'=SUMIFS({ord_range("net_sales")},{disc_range},">0",{disc_range},"<=0.10")'
        qty_f = f'=SUMIFS({ord_range("quantity")},{disc_range},">0",{disc_range},"<=0.10")/{cnt_f[1:]}'
        profit_f = f'=SUMIFS({ord_range("profit")},{disc_range},">0",{disc_range},"<=0.10")/SUMIFS({ord_range("net_sales")},{disc_range},">0",{disc_range},"<=0.10")'
    else:
        cnt_f = f'=COUNTIFS({disc_range},">0.10",{disc_range},"<=0.25")'
        rev_f = f'=SUMIFS({ord_range("net_sales")},{disc_range},">0.10",{disc_range},"<=0.25")'
        qty_f = f'=SUMIFS({ord_range("quantity")},{disc_range},">0.10",{disc_range},"<=0.25")/{cnt_f[1:]}'
        profit_f = f'=SUMIFS({ord_range("profit")},{disc_range},">0.10",{disc_range},"<=0.25")/SUMIFS({ord_range("net_sales")},{disc_range},">0.10",{disc_range},"<=0.25")'
    ws_d.cell(row=r, column=3, value=cnt_f).number_format = NUM_FMT
    ws_d.cell(row=r, column=4, value=rev_f).number_format = CURRENCY_FMT
    ws_d.cell(row=r, column=5, value=qty_f).number_format = '0.00'
    ws_d.cell(row=r, column=6, value=profit_f).number_format = PCT_FMT
    for c in range(2, 7):
        ws_d.cell(row=r, column=c).border = BORDER
        if i % 2 == 1:
            ws_d.cell(row=r, column=c).fill = PatternFill("solid", fgColor=GREY)

autosize(ws_d, [2, 16, 12, 13, 14, 10])
img = XLImage(f"{CHARTS}/07_discount_effectiveness.png")
img.width, img.height = 520, 290
ws_d.add_image(img, f"I{start_row}")

wk_start = start_row + len(discount) + 3
ws_d.cell(row=wk_start, column=2, value="Day-of-Week Pattern").font = LABEL_FONT
headers3 = ["Weekday", "Revenue", "Orders", "Avg Order Value"]
for j, h in enumerate(headers3):
    ws_d.cell(row=wk_start + 1, column=2 + j, value=h)
style_header_row(ws_d, wk_start + 1, len(headers3), start_col=2)

ord_weekday_range = ord_range("weekday")
for i, row in weekday.iterrows():
    r = wk_start + 2 + i
    wd = row["weekday"]
    ws_d.cell(row=r, column=2, value=wd).font = NORMAL_FONT
    rev_f = f'=SUMIFS({ord_range("net_sales")},{ord_weekday_range},B{r})'
    cnt_f = f'=COUNTIFS({ord_weekday_range},B{r})'
    ws_d.cell(row=r, column=3, value=rev_f).number_format = CURRENCY_FMT
    ws_d.cell(row=r, column=4, value=cnt_f).number_format = NUM_FMT
    ws_d.cell(row=r, column=5, value=f"=C{r}/D{r}").number_format = CURRENCY2_FMT
    for c in range(2, 6):
        ws_d.cell(row=r, column=c).border = BORDER
        if i % 2 == 1:
            ws_d.cell(row=r, column=c).fill = PatternFill("solid", fgColor=GREY)

img2 = XLImage(f"{CHARTS}/06_weekday_pattern.png")
img2.width, img2.height = 480, 280
ws_d.add_image(img2, f"I{wk_start}")

# -------------------------------------------------------------------
# SHEET: EXECUTIVE SUMMARY (KPIs reference other sheets/raw data; placed last so refs resolve, but tab order moved first)
# -------------------------------------------------------------------
ws_e = wb.create_sheet("Executive Summary")
ws_e["B2"] = "Sales Analysis — Executive Summary"
ws_e["B2"].font = TITLE_FONT
ws_e["B3"] = "Period: Jan 2023 – Dec 2025"
ws_e["B3"].font = SUBTITLE_FONT

n_unique_orders = orders_x["order_id"].nunique()
kpis = [
    ("Total Revenue", f"=SUM({ord_range('net_sales')})", CURRENCY_FMT),
    ("Total Profit", f"=SUM({ord_range('profit')})", CURRENCY_FMT),
    ("Overall Margin %", None, PCT_FMT),  # filled after profit/revenue cells known
    ("Total Orders", n_unique_orders, NUM_FMT),  # distinct order_id count (precomputed; a live distinct-count formula over 39k rows is unreliable/slow in Excel)
    ("Avg Order Value", None, CURRENCY2_FMT),
    ("Active Customers", f"=COUNTA('Raw Data - Customers'!A2:A{len(customers)+1})", NUM_FMT),
]

kpi_row = 5
kpi_cells = {}
kpi_fmt = {}
for i, (label, formula, fmt) in enumerate(kpis):
    col = 2 + (i % 3) * 3
    row = kpi_row + (i // 3) * 4
    ws_e.cell(row=row, column=col, value=label).font = KPI_LABEL_FONT
    cell = ws_e.cell(row=row + 1, column=col)
    kpi_cells[label] = f"{get_column_letter(col)}{row+1}"
    kpi_fmt[label] = fmt
    if formula is not None:
        cell.value = formula
    cell.font = KPI_FONT

ws_e[kpi_cells["Overall Margin %"]] = f"={kpi_cells['Total Profit']}/{kpi_cells['Total Revenue']}"
ws_e[kpi_cells["Avg Order Value"]] = f"={kpi_cells['Total Revenue']}/{kpi_cells['Total Orders']}"

for label, ref in kpi_cells.items():
    ws_e[ref].number_format = kpi_fmt[label]
    ws_e[ref].font = KPI_FONT


ws_e["B14"] = "Highlights"
ws_e["B14"].font = LABEL_FONT
highlights = [
    "Revenue shows strong seasonality, peaking every November–December (~60% above summer lows).",
    "Electronics is the top-revenue category; Office Supplies carries the highest profit margin.",
    "Consumer segment drives ~65% of revenue across roughly 760 active customers.",
    "Weekends (Sat/Sun) generate noticeably higher daily revenue than weekdays.",
    "Heavier discounting (>10%) correlates with lower profit margins without a clear lift in units sold.",
]
for i, h in enumerate(highlights):
    ws_e.cell(row=15 + i, column=2, value=f"•  {h}").font = NORMAL_FONT

img = XLImage(f"{CHARTS}/01_monthly_revenue_trend.png")
img.width, img.height = 620, 280
ws_e.add_image(img, "B22")
img2 = XLImage(f"{CHARTS}/02_revenue_by_category.png")
img2.width, img2.height = 460, 280
ws_e.add_image(img2, "J22")

autosize(ws_e, [2, 16, 16, 4, 16, 16, 4, 16, 16])

# -------------------------------------------------------------------
# Reorder sheets: README, Exec Summary, analysis sheets, raw data last
# -------------------------------------------------------------------
order = ["README", "Executive Summary", "Monthly Trend", "Category Analysis",
         "Top Products", "Regional Analysis", "Customer Segments", "Discount Analysis",
         "Raw Data - Orders", "Raw Data - Products", "Raw Data - Customers", "Raw Data - Stores"]
wb._sheets = [wb[name] for name in order]
for name in order:
    wb[name].sheet_view.showGridLines = False

wb.save(OUT)
print("Saved:", OUT)
