
# ==========================================================
# QUEST 1: AUTOMATED REPORT PIPELINE
# Project: Weekly Store Sales Analysis
# ==========================================================

import pandas as pd
import matplotlib.pyplot as plt
import os

from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter


# STEP 1: DEFINE FILE PATHS

BASE_DIR = Path(__file__).resolve().parent

DATA_FILE = BASE_DIR / "data" / "store_sales_dataset.csv"
REPORT_FOLDER = BASE_DIR / "reports"

REPORT_FOLDER.mkdir(exist_ok=True)


print("\nAUTOMATED STORE SALES REPORT")
print("=" * 50)


# STEP 2: READ DATASET

df = pd.read_csv(DATA_FILE)

print("\nDataset loaded successfully!")
print("Total records:", len(df))


# STEP 3: DATA CLEANING

df["Order_Date"] = pd.to_datetime(
    df["Order_Date"], errors="coerce"
)

df = df.dropna(subset=["Order_Date", "Order_ID"])

df = df.drop_duplicates(subset=["Order_ID"])

df["Revenue"] = pd.to_numeric(
    df["Revenue"], errors="coerce"
).fillna(0)

df["Quantity"] = pd.to_numeric(
    df["Quantity"], errors="coerce"
).fillna(0)

print("Data cleaning completed!")


# STEP 4: CALCULATE BUSINESS KPIs

total_revenue = df["Revenue"].sum()

total_orders = df["Order_ID"].nunique()

total_customers = df["Customer_ID"].nunique()

total_quantity = df["Quantity"].sum()

cancelled_orders = (
    df["Order_Status"].str.lower() == "cancelled"
).sum()

cancellation_rate = (
    cancelled_orders / total_orders * 100
    if total_orders > 0 else 0
)


# STEP 5: CATEGORY ANALYSIS

category_sales = (
    df.groupby("Category")["Revenue"]
    .sum()
    .sort_values(ascending=False)
)


# STEP 6: TOP 5 PRODUCTS

top_products = (
    df.groupby("Product")["Revenue"]
    .sum()
    .sort_values(ascending=False)
    .head(5)
)


# STEP 7: MONTHLY REVENUE

monthly_sales = (
    df.set_index("Order_Date")["Revenue"]
    .resample("ME")
    .sum()
)


# STEP 8: WEEKLY REVENUE

weekly_sales = (
    df.set_index("Order_Date")["Revenue"]
    .resample("W-SUN")
    .sum()
)


# STEP 9: DISPLAY BUSINESS RESULTS

print("\nBUSINESS PERFORMANCE")
print("-" * 40)

print(f"Total Revenue: Rs. {total_revenue:,.2f}")
print(f"Total Orders: {total_orders}")
print(f"Total Customers: {total_customers}")
print(f"Total Quantity Sold: {total_quantity}")
print(f"Cancellation Rate: {cancellation_rate:.2f}%")

print("\nREVENUE BY CATEGORY")
print(category_sales)

print("\nTOP 5 PRODUCTS")
print(top_products)

print("\nMONTHLY REVENUE")
print(monthly_sales)

print("\nWEEKLY REVENUE")
print(weekly_sales)


# STEP 10: EXPORT DATA TO EXCEL

report_path = REPORT_FOLDER / "weekly_sales_report.xlsx"

with pd.ExcelWriter(report_path) as writer:

    df.to_excel(
        writer,
        sheet_name="Cleaned Data",
        index=False
    )

    category_sales.to_frame(
        name="Revenue"
    ).to_excel(
        writer,
        sheet_name="Category Analysis"
    )

    top_products.to_frame(
        name="Revenue"
    ).to_excel(
        writer,
        sheet_name="Top Products"
    )

    monthly_sales.to_frame(
        name="Revenue"
    ).to_excel(
        writer,
        sheet_name="Monthly Trends"
    )

    weekly_sales.to_frame(
        name="Revenue"
    ).to_excel(
        writer,
        sheet_name="Weekly Trends"
    )

    pd.DataFrame({
        "Metric": [
            "Total Revenue",
            "Total Orders",
            "Total Customers",
            "Total Quantity",
            "Cancellation Rate"
        ],
        "Value": [
            total_revenue,
            total_orders,
            total_customers,
            total_quantity,
            round(cancellation_rate, 2)
        ]
    }).to_excel(
        writer,
        sheet_name="KPI Summary",
        index=False
    )

print("\nExcel report generated!")


# STEP 11: GENERATE WEEKLY REVENUE CHART

plt.figure(figsize=(10, 5))

weekly_sales.plot(
    kind="line",
    marker="o",
    title="Weekly Store Revenue"
)

plt.xlabel("Week")
plt.ylabel("Revenue (Rs.)")
plt.grid(True)

plt.tight_layout()

plt.savefig(
    REPORT_FOLDER / "weekly_revenue.png"
)

plt.close()


# STEP 12: GENERATE CATEGORY SALES CHART

plt.figure(figsize=(9, 5))

category_sales.plot(
    kind="bar",
    title="Revenue by Category"
)

plt.xlabel("Category")
plt.ylabel("Revenue (Rs.)")
plt.xticks(rotation=30)

plt.tight_layout()

plt.savefig(
    REPORT_FOLDER / "category_sales.png"
)

plt.close()


# STEP 13: GENERATE TOP PRODUCTS CHART

plt.figure(figsize=(9, 5))

top_products.plot(
    kind="bar",
    title="Top 5 Products by Revenue"
)

plt.xlabel("Product")
plt.ylabel("Revenue (Rs.)")
plt.xticks(rotation=30)

plt.tight_layout()

plt.savefig(
    REPORT_FOLDER / "top_products.png"
)

plt.close()

print("\nAll three charts generated successfully!")


# STEP 14: CREATE PROFESSIONAL EXCEL DASHBOARD

wb = load_workbook(report_path)

# Create dashboard sheet

if "Dashboard" in wb.sheetnames:
    del wb["Dashboard"]

ws = wb.create_sheet("Dashboard", 0)


# DASHBOARD TITLE

ws.merge_cells("A1:L1")

ws["A1"] = "WEEKLY STORE SALES DASHBOARD"

ws["A1"].font = Font(
    size=18,
    bold=True,
    color="FFFFFF"
)

ws["A1"].fill = PatternFill(
    "solid",
    fgColor="1F4E78"
)

ws["A1"].alignment = Alignment(
    horizontal="center",
    vertical="center"
)

ws.row_dimensions[1].height = 35


# KPI CARDS

kpis = [
    ("Total Revenue", total_revenue),
    ("Total Orders", total_orders),
    ("Total Customers", total_customers),
    ("Cancellation Rate", cancellation_rate / 100)
]

for i, (name, value) in enumerate(kpis):

    col = i * 3 + 1

    heading = ws.cell(
        row=3,
        column=col,
        value=name
    )

    heading.font = Font(
        bold=True,
        color="FFFFFF"
    )

    heading.fill = PatternFill(
        "solid",
        fgColor="4472C4"
    )

    heading.alignment = Alignment(
        horizontal="center"
    )

    result = ws.cell(
        row=4,
        column=col,
        value=value
    )

    result.font = Font(
        bold=True,
        size=14
    )

    result.alignment = Alignment(
        horizontal="center"
    )

    if name == "Total Revenue":
        result.number_format = '"Rs. "#,##0.00'

    elif name == "Cancellation Rate":
        result.number_format = "0.00%"


# PREPARE WEEKLY DATA FOR EXCEL CHART

ws["A8"] = "Week"
ws["B8"] = "Revenue"

for row, (week, revenue) in enumerate(
    weekly_sales.items(),
    start=9
):

    ws.cell(
        row=row,
        column=1,
        value=week.strftime("%d-%m-%Y")
    )

    ws.cell(
        row=row,
        column=2,
        value=float(revenue)
    )


# WEEKLY REVENUE LINE CHART

chart = LineChart()

chart.title = "Weekly Revenue"

chart.style = 13

chart.y_axis.title = "Revenue (Rs.)"

chart.x_axis.title = "Week"

data = Reference(
    ws,
    min_col=2,
    min_row=8,
    max_row=8 + len(weekly_sales)
)

categories = Reference(
    ws,
    min_col=1,
    min_row=9,
    max_row=8 + len(weekly_sales)
)

# IMPORTANT: One column of data = one revenue series

chart.add_data(
    data,
    titles_from_data=True,
    from_rows=False
)

chart.set_categories(categories)

chart.legend.position = "b"

chart.height = 9
chart.width = 17

ws.add_chart(chart, "A16")


# CATEGORY SALES BAR CHART

category_chart = BarChart()

category_chart.type = "col"

category_chart.style = 10

category_chart.title = "Revenue by Category"

category_chart.y_axis.title = "Revenue (Rs.)"

category_chart.x_axis.title = "Category"

category_ws = wb["Category Analysis"]

data = Reference(
    category_ws,
    min_col=2,
    min_row=1,
    max_row=category_ws.max_row
)

categories = Reference(
    category_ws,
    min_col=1,
    min_row=2,
    max_row=category_ws.max_row
)

category_chart.add_data(
    data,
    titles_from_data=True
)

category_chart.set_categories(categories)

category_chart.height = 9
category_chart.width = 17

ws.add_chart(category_chart, "J16")


# TOP 5 PRODUCTS BAR CHART

product_chart = BarChart()

product_chart.type = "bar"

product_chart.style = 11

product_chart.title = "Top 5 Products by Revenue"

product_chart.x_axis.title = "Revenue (Rs.)"

product_chart.y_axis.title = "Product"

product_ws = wb["Top Products"]

data = Reference(
    product_ws,
    min_col=2,
    min_row=1,
    max_row=product_ws.max_row
)

categories = Reference(
    product_ws,
    min_col=1,
    min_row=2,
    max_row=product_ws.max_row
)

product_chart.add_data(
    data,
    titles_from_data=True
)

product_chart.set_categories(categories)

product_chart.height = 9
product_chart.width = 17

ws.add_chart(product_chart, "A34")


# DASHBOARD FORMATTING

for col in range(1, 13):

    ws.column_dimensions[
        get_column_letter(col)
    ].width = 18


# SAVE FINAL DASHBOARD

wb.save(report_path)


# FINAL SUCCESS MESSAGE

print("\n" + "=" * 50)

print("AUTOMATED REPORT PIPELINE COMPLETED!")

print("=" * 50)

print("\nGenerated Files:")

print("1. weekly_sales_report.xlsx")
print("2. weekly_revenue.png")
print("3. category_sales.png")
print("4. top_products.png")

print("\nReport Location:")
print(report_path)

print("\nProfessional Excel Dashboard created successfully!")

print("\nAll tasks completed!")
