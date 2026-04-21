"""Script to generate test Excel spreadsheets for the excel data tool."""
import random
from datetime import date, timedelta
import openpyxl
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

random.seed(42)

# --- Shared reference data ---
REGIONS = ["North America", "Latin America", "Europe", "Asia Pacific", "Middle East & Africa"]
SUB_REGIONS = {
    "North America": ["US Northeast", "US Southeast", "US Midwest", "US West", "Canada"],
    "Latin America": ["Brazil", "Mexico", "Argentina", "Colombia", "Chile"],
    "Europe": ["UK", "Germany", "France", "Spain", "Italy"],
    "Asia Pacific": ["China", "Japan", "Australia", "India", "Southeast Asia"],
    "Middle East & Africa": ["UAE", "Saudi Arabia", "South Africa", "Nigeria", "Egypt"],
}
PRODUCTS = [
    "Wireless Headset", "Bluetooth Speaker", "USB-C Hub", "Portable Charger",
    "Screen Protector", "Desk Lamp", "Webcam HD", "Mechanical Keyboard",
    "Gel Pen Set", "Sticky Notes Pack", "Desk Organizer", "Stapler Kit",
    "Highlighter Set", "Label Maker", "File Folder Pack",
    "Hand Sanitizer", "Disinfectant Wipes", "Laundry Pods",
    "Storage Bins", "Drawer Dividers", "Shelf Liner",
    "Notebook A5", "Whiteboard Markers", "Binder Clips Set",
    "Cable Organizer", "Mouse Pad XL",
]
SKUS = {p: f"SKU-{abs(hash(p)) % 90000 + 10000}" for p in PRODUCTS}
CATEGORIES = {
    "Wireless Headset": "Electronics",
    "Bluetooth Speaker": "Electronics",
    "USB-C Hub": "Electronics",
    "Portable Charger": "Electronics",
    "Screen Protector": "Electronics",
    "Desk Lamp": "Office Furniture",
    "Webcam HD": "Electronics",
    "Mechanical Keyboard": "Electronics",
    "Gel Pen Set": "Office Supplies",
    "Sticky Notes Pack": "Office Supplies",
    "Desk Organizer": "Office Furniture",
    "Stapler Kit": "Office Supplies",
    "Highlighter Set": "Office Supplies",
    "Label Maker": "Office Supplies",
    "File Folder Pack": "Office Supplies",
    "Hand Sanitizer": "Cleaning & Hygiene",
    "Disinfectant Wipes": "Cleaning & Hygiene",
    "Laundry Pods": "Cleaning & Hygiene",
    "Storage Bins": "Home Organization",
    "Drawer Dividers": "Home Organization",
    "Shelf Liner": "Home Organization",
    "Notebook A5": "Office Supplies",
    "Whiteboard Markers": "Office Supplies",
    "Binder Clips Set": "Office Supplies",
    "Cable Organizer": "Electronics",
    "Mouse Pad XL": "Electronics",
}
CHANNELS = ["Office Supply Store", "Big Box Retail", "Online Marketplace", "E-Commerce", "Wholesale", "Club", "Specialty Retail"]
SALES_REPS = [f"Rep_{i:03d}" for i in range(1, 51)]
CURRENCIES = {"North America": "USD", "Latin America": "USD", "Europe": "EUR",
              "Asia Pacific": "USD", "Middle East & Africa": "USD"}
PROMOS = ["NONE", "BOGO", "10OFF", "SEASONAL", "ENDCAP", "DIGITAL", "LOYALTY"]

def rand_date(start_year=2022, end_year=2025):
    start = date(start_year, 1, 1)
    end = date(end_year, 12, 31)
    return start + timedelta(days=random.randint(0, (end - start).days))

def rand_month_date(start_year=2022, end_year=2025):
    year = random.randint(start_year, end_year)
    month = random.randint(1, 12)
    return date(year, month, 1)


# ============================================================
# 1. Revenue by Region
# ============================================================
def revenue_by_region_row():
    region = random.choice(REGIONS)
    sub_region = random.choice(SUB_REGIONS[region])
    product = random.choice(PRODUCTS)
    units = random.randint(50, 50000)
    list_price = round(random.uniform(1.5, 25.0), 2)
    discount_pct = round(random.uniform(0, 0.35), 3)
    net_price = round(list_price * (1 - discount_pct), 2)
    revenue = round(units * net_price, 2)
    cogs_pct = random.uniform(0.30, 0.55)
    cost = round(revenue * cogs_pct, 2)
    profit = round(revenue - cost, 2)
    d = rand_date()
    return [
        d.isoformat(),
        d.year,
        d.strftime("%B"),
        (d.month - 1) // 3 + 1,
        region,
        sub_region,
        product,
        SKUS[product],
        CATEGORIES[product],
        random.choice(CHANNELS),
        random.choice(SALES_REPS),
        units,
        list_price,
        round(discount_pct * 100, 1),
        net_price,
        revenue,
        cost,
        profit,
        round(profit / revenue * 100, 2) if revenue else 0,
        CURRENCIES[region],
        round(random.uniform(0.85, 1.15), 4),  # exchange rate
        random.choice(PROMOS),
        random.choice(["New", "Returning", "Key Account"]),  # customer type
        random.randint(1, 5),  # distribution tier
    ]

REVENUE_HEADERS = [
    "Date", "Year", "Month", "Quarter", "Region", "Sub-Region",
    "Product", "SKU", "Category", "Channel", "Sales_Rep",
    "Units_Sold", "List_Price", "Discount_Pct", "Net_Price",
    "Revenue", "COGS", "Gross_Profit", "Gross_Margin_Pct",
    "Currency", "Exchange_Rate", "Promo_Code", "Customer_Type", "Distribution_Tier",
]

def write_revenue_sheets(n, filename):
    if n >= 100_000:
        wb = Workbook(write_only=True)
        ws = wb.create_sheet("Revenue_By_Region")
        ws.append(REVENUE_HEADERS)
        for i in range(n):
            ws.append(revenue_by_region_row())
            if i % 100_000 == 0 and i > 0:
                print(f"  {i:,} rows written...")
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Revenue_By_Region"
        ws.append(REVENUE_HEADERS)
        for _ in range(n):
            ws.append(revenue_by_region_row())
    wb.save(filename)
    print(f"Wrote {filename} ({n:,} rows)")


# ============================================================
# 2. Product Growth
# ============================================================
BASE_REVENUE = {p: random.uniform(500_000, 10_000_000) for p in PRODUCTS}

def product_growth_row():
    product = random.choice(PRODUCTS)
    region = random.choice(REGIONS)
    year = random.randint(2022, 2024)
    quarter = random.randint(1, 4)
    base = BASE_REVENUE[product] * random.uniform(0.8, 1.2)
    growth_factor = random.uniform(-0.25, 0.45)
    revenue_prior = round(base, 2)
    revenue_current = round(base * (1 + growth_factor), 2)
    units_prior = int(revenue_prior / random.uniform(3.0, 8.0))
    units_current = int(revenue_current / random.uniform(3.0, 8.0))
    mktg_spend = round(random.uniform(10_000, 500_000), 2)
    return [
        product,
        SKUS[product],
        CATEGORIES[product],
        region,
        random.choice(list(SUB_REGIONS[region])),
        random.choice(CHANNELS),
        year,
        quarter,
        f"Q{quarter} {year}",
        revenue_prior,
        revenue_current,
        round(growth_factor * 100, 2),
        units_prior,
        units_current,
        round((units_current - units_prior) / units_prior * 100, 2) if units_prior else 0,
        round(random.uniform(1.5, 25.0), 2),  # list price
        round(random.uniform(0.5, 5.0), 2),   # promo discount
        mktg_spend,
        round(revenue_current / mktg_spend, 2) if mktg_spend else 0,  # revenue/mktg
        random.randint(1, 5),  # shelf placement score
        random.choice(["Premium", "Standard", "Value"]),  # price tier
        round(random.uniform(20, 80), 1),  # market share pct
        random.choice([True, False]),  # new product flag
        random.randint(1, 120),  # days since launch
        round(random.uniform(0, 1), 2),  # brand equity index
    ]

GROWTH_HEADERS = [
    "Product", "SKU", "Category", "Region", "Sub-Region", "Channel",
    "Year", "Quarter", "Period_Label",
    "Revenue_Prior", "Revenue_Current", "Revenue_Growth_Pct",
    "Units_Prior", "Units_Current", "Units_Growth_Pct",
    "List_Price", "Promo_Discount",
    "Marketing_Spend", "Revenue_Per_Marketing_Dollar",
    "Shelf_Placement_Score", "Price_Tier",
    "Market_Share_Pct", "Is_New_Product", "Days_Since_Launch", "Brand_Equity_Index",
]

def write_growth_sheets(n, filename):
    if n >= 100_000:
        wb = Workbook(write_only=True)
        ws = wb.create_sheet("Product_Growth")
        ws.append(GROWTH_HEADERS)
        for i in range(n):
            ws.append(product_growth_row())
            if i % 100_000 == 0 and i > 0:
                print(f"  {i:,} rows written...")
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Product_Growth"
        ws.append(GROWTH_HEADERS)
        for _ in range(n):
            ws.append(product_growth_row())
    wb.save(filename)
    print(f"Wrote {filename} ({n:,} rows)")


# ============================================================
# 3. Monthly Sales Anomalies
# ============================================================
MONTHLY_BASE = {(p, r): random.uniform(50_000, 2_000_000)
                for p in PRODUCTS for r in REGIONS}

def monthly_sales_row():
    product = random.choice(PRODUCTS)
    region = random.choice(REGIONS)
    d = rand_month_date()
    expected = MONTHLY_BASE[(product, region)] * random.uniform(0.9, 1.1)
    # Inject anomalies ~10% of the time
    is_anomaly = random.random() < 0.10
    if is_anomaly:
        anomaly_factor = random.choice([random.uniform(0.3, 0.6), random.uniform(1.5, 3.0)])
    else:
        anomaly_factor = random.uniform(0.85, 1.15)
    actual = round(expected * anomaly_factor, 2)
    expected = round(expected, 2)
    variance = round(actual - expected, 2)
    variance_pct = round((actual - expected) / expected * 100, 2) if expected else 0
    units = int(actual / random.uniform(3.0, 8.0))
    returns = int(units * random.uniform(0.01, 0.08))
    return [
        d.isoformat(),
        d.year,
        d.strftime("%B"),
        d.month,
        product,
        SKUS[product],
        CATEGORIES[product],
        region,
        random.choice(list(SUB_REGIONS[region])),
        random.choice(CHANNELS),
        actual,
        expected,
        variance,
        variance_pct,
        is_anomaly,
        units,
        returns,
        round(returns / units * 100, 2) if units else 0,
        round(random.uniform(0, 100), 1),  # weather index
        random.choice([True, False]),  # promo active
        random.randint(0, 100_000),  # inventory level (units)
        round(random.uniform(1.0, 30.0), 2),  # competitor avg price
        round(random.uniform(1.5, 25.0), 2),  # our price
        random.randint(1, 30),  # days out of stock
        round(random.uniform(0, 1), 2),  # supply chain disruption index
        random.choice(["Normal", "Holiday", "Back-to-School", "Summer", "Q4-Push"]),  # seasonal flag
    ]

ANOMALY_HEADERS = [
    "Date", "Year", "Month_Name", "Month_Num",
    "Product", "SKU", "Category", "Region", "Sub-Region", "Channel",
    "Actual_Revenue", "Expected_Revenue", "Variance", "Variance_Pct",
    "Is_Labeled_Anomaly",
    "Units_Sold", "Returns", "Return_Rate_Pct",
    "Weather_Index", "Promo_Active",
    "Inventory_Level_Units", "Competitor_Avg_Price", "Our_Price",
    "Days_Out_Of_Stock", "Supply_Chain_Disruption_Index", "Seasonal_Flag",
]

def write_anomaly_sheets(n, filename):
    if n >= 100_000:
        wb = Workbook(write_only=True)
        ws = wb.create_sheet("Monthly_Sales")
        ws.append(ANOMALY_HEADERS)
        for i in range(n):
            ws.append(monthly_sales_row())
            if i % 100_000 == 0 and i > 0:
                print(f"  {i:,} rows written...")
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Monthly_Sales"
        ws.append(ANOMALY_HEADERS)
        for _ in range(n):
            ws.append(monthly_sales_row())
    wb.save(filename)
    print(f"Wrote {filename} ({n:,} rows)")


if __name__ == "__main__":
    import os
    out = os.path.join(os.path.dirname(__file__), "test_data")
    os.makedirs(out, exist_ok=True)

    write_revenue_sheets(100,       f"{out}/revenue_by_region_100.xlsx")
    write_revenue_sheets(1_000,     f"{out}/revenue_by_region_1k.xlsx")
    write_revenue_sheets(10_000,    f"{out}/revenue_by_region_10k.xlsx")
    write_revenue_sheets(1_000_000, f"{out}/revenue_by_region_1m.xlsx")
    write_growth_sheets(100,        f"{out}/product_growth_100.xlsx")
    write_growth_sheets(1_000,      f"{out}/product_growth_1k.xlsx")
    write_growth_sheets(10_000,     f"{out}/product_growth_10k.xlsx")
    write_growth_sheets(1_000_000,  f"{out}/product_growth_1m.xlsx")
    write_anomaly_sheets(100,       f"{out}/monthly_sales_anomalies_100.xlsx")
    write_anomaly_sheets(1_000,     f"{out}/monthly_sales_anomalies_1k.xlsx")
    write_anomaly_sheets(10_000,    f"{out}/monthly_sales_anomalies_10k.xlsx")
    write_anomaly_sheets(1_000_000, f"{out}/monthly_sales_anomalies_1m.xlsx")

    print("\nDone! All 12 test files written to test_data/")
