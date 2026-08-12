import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import random

# Reproducible data
np.random.seed(42)
random.seed(42)

# Generate 5000 records
n = 5000

products = {
    "iPhone 15": ("Mobile", 65000, 58000),
    "Samsung S25": ("Mobile", 55000, 49000),
    "MacBook Air": ("Laptop", 95000, 87000),
    "Dell XPS": ("Laptop", 85000, 78000),
    "iPad": ("Tablet", 45000, 40000),
    "AirPods": ("Accessories", 12000, 9000),
    "Boat Earbuds": ("Accessories", 2500, 1500),
    "Gaming Mouse": ("Accessories", 3000, 1800),
}

cities = ["Pune", "Mumbai", "Nashik", "Nagpur", "Delhi", "Bangalore", "Hyderabad"]
payments = ["UPI", "Credit Card", "Debit Card", "Cash"]

customers = [f"Customer_{i}" for i in range(1, 501)]

start_date = datetime(2025, 1, 1)

rows = []

for i in range(n):
    product = random.choice(list(products.keys()))
    category, unit_price, cost_price = products[product]

    quantity = random.randint(1, 4)

    order_date = start_date + timedelta(days=random.randint(0, 550))

    rows.append({
        "Order_ID": 100000 + i,
        "Order_Date": order_date.strftime("%Y-%m-%d"),
        "Customer_Name": random.choice(customers),
        "City": random.choice(cities),
        "Product": product,
        "Category": category,
        "Quantity": quantity,
        "Unit_Price": unit_price,
        "Cost_Price": cost_price,
        "Payment_Method": random.choice(payments),
    })

df = pd.DataFrame(rows)

# Save dataset
df.to_csv("data/sales.csv", index=False)

print("Dataset created successfully!")
print(df.head())
print(f"Total records: {len(df)}")

# -----------------------------
# Load the dataset
# -----------------------------
df = pd.read_csv("data/sales.csv")

print("\nFirst 5 rows:")
print(df.head())

print("\nDataset information:")
print(df.info())

print("\nDataset shape:")
print(df.shape)

print("\nSummary statistics:")
print(df.describe())

# -----------------------------
# Create Revenue, Cost and Profit columns
# -----------------------------
df["Revenue"] = df["Quantity"] * df["Unit_Price"]
df["Cost"] = df["Quantity"] * df["Cost_Price"]
df["Profit"] = df["Revenue"] - df["Cost"]

print("\nRevenue, Cost and Profit:")
print(df[["Product", "Quantity", "Revenue", "Cost", "Profit"]].head())

# Save updated dataset
df.to_csv("data/sales.csv", index=False)

print("\nUpdated dataset saved successfully!")

# -----------------------------
# Business Analysis
# -----------------------------

print("\n===== BUSINESS ANALYSIS =====")

# 1. Total Revenue
total_revenue = df["Revenue"].sum()
print(f"\nTotal Revenue: ₹{total_revenue:,.0f}")

# 2. Total Profit
total_profit = df["Profit"].sum()
print(f"Total Profit: ₹{total_profit:,.0f}")

# 3. Revenue by Category
category_sales = (
    df.groupby("Category")["Revenue"]
      .sum()
      .sort_values(ascending=False)
)

print("\nRevenue by Category:")
print(category_sales)

# 4. Revenue by City
city_sales = (
    df.groupby("City")["Revenue"]
      .sum()
      .sort_values(ascending=False)
)

print("\nRevenue by City:")
print(city_sales)

# 5. Top 5 Best-Selling Products
top_products = (
    df.groupby("Product")["Revenue"]
      .sum()
      .sort_values(ascending=False)
      .head(5)
)

print("\nTop 5 Best-Selling Products:")
print(top_products)

# -----------------------------
# Data Cleaning
# -----------------------------

print("\n===== DATA CLEANING =====")

# Convert date column to datetime
df["Order_Date"] = pd.to_datetime(df["Order_Date"])

print("\nData types:")
print(df.dtypes)

# Check missing values
print("\nMissing values:")
print(df.isnull().sum())

# Remove duplicate rows
duplicates = df.duplicated().sum()
print(f"\nDuplicate rows before cleaning: {duplicates}")

df = df.drop_duplicates()

print(f"Rows after removing duplicates: {len(df)}")

# Check invalid quantities
invalid_quantity = df[df["Quantity"] <= 0]
print(f"\nInvalid quantity rows: {len(invalid_quantity)}")

# Remove invalid quantity records
df = df[df["Quantity"] > 0]

# Check invalid prices
invalid_price = df[df["Unit_Price"] <= 0]
print(f"Invalid price rows: {len(invalid_price)}")

# Remove invalid price records
df = df[df["Unit_Price"] > 0]

# Reset index
df = df.reset_index(drop=True)

print(f"\nFinal cleaned dataset shape: {df.shape}")

# Save cleaned dataset
df.to_csv("data/sales_cleaned.csv", index=False)

print("\nCleaned dataset saved as sales_cleaned.csv")

# -----------------------------
# Pivot Tables
# -----------------------------

print("\n===== PIVOT TABLE ANALYSIS =====")

# Extract month from date
df["Month"] = df["Order_Date"].dt.to_period("M")

# Monthly Revenue
monthly_revenue = df.pivot_table(
    values="Revenue",
    index="Month",
    aggfunc="sum"
)

print("\nMonthly Revenue:")
print(monthly_revenue)

# Category-wise Monthly Revenue
category_monthly = df.pivot_table(
    values="Revenue",
    index="Month",
    columns="Category",
    aggfunc="sum",
    fill_value=0
)

print("\nCategory-wise Monthly Revenue:")
print(category_monthly)

# City-wise Monthly Revenue
city_monthly = df.pivot_table(
    values="Revenue",
    index="Month",
    columns="City",
    aggfunc="sum",
    fill_value=0
)

print("\nCity-wise Monthly Revenue:")
print(city_monthly)

# Payment Method Revenue
payment_summary = df.pivot_table(
    values="Revenue",
    index="Payment_Method",
    aggfunc=["sum", "count"]
)

print("\nPayment Method Summary:")
print(payment_summary)

# Save pivot tables to Excel
with pd.ExcelWriter("reports/sales_pivot_dashboard.xlsx") as writer:
    monthly_revenue.to_excel(writer, sheet_name="Monthly Revenue")
    category_monthly.to_excel(writer, sheet_name="Category Revenue")
    city_monthly.to_excel(writer, sheet_name="City Revenue")
    payment_summary.to_excel(writer, sheet_name="Payment Summary")

print("\nPivot dashboard saved to reports/sales_pivot_dashboard.xlsx")

# -----------------------------
# Time-Series Analysis
# -----------------------------

print("\n===== TIME-SERIES ANALYSIS =====")

# Ensure data is sorted by date
df = df.sort_values("Order_Date")

# Monthly revenue trend
monthly_trend = (
    df.groupby(pd.Grouper(key="Order_Date", freq="M"))["Revenue"]
      .sum()
      .reset_index()
)

print("\nMonthly Revenue Trend:")
print(monthly_trend)

# Month-over-Month Growth
monthly_trend["Growth_Rate"] = (
    monthly_trend["Revenue"].pct_change() * 100
)

print("\nGrowth Rate (%):")
print(monthly_trend)

# 3-Month Moving Average
monthly_trend["Moving_Average_3M"] = (
    monthly_trend["Revenue"]
    .rolling(window=3)
    .mean()
)

print("\nMoving Average (3 Months):")
print(monthly_trend)

# Highest Revenue Month
best_month = monthly_trend.loc[
    monthly_trend["Revenue"].idxmax()
]

print("\nBest Revenue Month:")
print(best_month)

# Lowest Revenue Month
worst_month = monthly_trend.loc[
    monthly_trend["Revenue"].idxmin()
]

print("\nLowest Revenue Month:")
print(worst_month)

# Save trend analysis
monthly_trend.to_csv(
    "reports/monthly_trend_analysis.csv",
    index=False
)

print("\nTrend analysis saved successfully!")

import matplotlib.pyplot as plt

# -----------------------------
# Visualization Dashboard
# -----------------------------

print("\n===== VISUALIZATION DASHBOARD =====")

plt.style.use("ggplot")

# 1. Monthly Revenue Trend
plt.figure(figsize=(10,5))
plt.plot(monthly_trend["Order_Date"], monthly_trend["Revenue"], marker="o", linewidth=2)
plt.title("Monthly Revenue Trend")
plt.xlabel("Month")
plt.ylabel("Revenue")
plt.xticks(rotation=45)
plt.tight_layout()
plt.savefig("charts/monthly_revenue_trend.png")
plt.close()

# 2. Revenue by Category
plt.figure(figsize=(8,5))
category_sales.plot(kind="bar")
plt.title("Revenue by Category")
plt.xlabel("Category")
plt.ylabel("Revenue")
plt.xticks(rotation=45)
plt.tight_layout()
plt.savefig("charts/category_revenue.png")
plt.close()

# 3. Revenue by City
plt.figure(figsize=(8,5))
city_sales.plot(kind="bar")
plt.title("Revenue by City")
plt.xlabel("City")
plt.ylabel("Revenue")
plt.xticks(rotation=45)
plt.tight_layout()
plt.savefig("charts/city_revenue.png")
plt.close()

# 4. Top 5 Products
plt.figure(figsize=(8,5))
top_products.plot(kind="bar")
plt.title("Top 5 Best-Selling Products")
plt.xlabel("Product")
plt.ylabel("Revenue")
plt.xticks(rotation=30)
plt.tight_layout()
plt.savefig("charts/top_products.png")
plt.close()

print("\nCharts created successfully!")
print("Charts saved in charts/ folder")

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

# -----------------------------
# Excel Dashboard Automation
# -----------------------------

print("\n===== EXCEL DASHBOARD =====")

wb = Workbook()
ws = wb.active
ws.title = "Dashboard"

# Title
ws["A1"] = "E-Commerce Sales Dashboard"
ws["A1"].font = Font(size=16, bold=True)
ws["A1"].fill = PatternFill(
    start_color="4F81BD",
    end_color="4F81BD",
    fill_type="solid"
)

# KPI Section
ws["A3"] = "Total Revenue"
ws["B3"] = total_revenue

ws["A4"] = "Total Profit"
ws["B4"] = total_profit

ws["A5"] = "Total Orders"
ws["B5"] = len(df)

# Style KPI headers
header_fill = PatternFill(
    start_color="D9EAD3",
    end_color="D9EAD3",
    fill_type="solid"
)

for cell in ["A3", "A4", "A5"]:
    ws[cell].font = Font(bold=True)
    ws[cell].fill = header_fill

# Monthly Revenue Section
ws["A8"] = "Monthly Revenue"
ws["A8"].font = Font(bold=True)

ws.append(["Month", "Revenue"])

for month, revenue in monthly_revenue["Revenue"].items():
    ws.append([str(month), revenue])

# Auto-adjust column width
for column in ws.columns:
    max_length = 0
    column_letter = column[0].column_letter

    for cell in column:
        try:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))
        except:
            pass

    ws.column_dimensions[column_letter].width = max_length + 2

# Save workbook
wb.save("reports/ecommerce_dashboard.xlsx")

print("\nExcel dashboard created successfully!")
print("Saved: reports/ecommerce_dashboard.xlsx")

# -----------------------------
# Customer Analytics
# -----------------------------

print("\n===== CUSTOMER ANALYTICS =====")

# Top 10 Spending Customers
top_customers = (
    df.groupby("Customer_Name")["Revenue"]
      .sum()
      .sort_values(ascending=False)
      .head(10)
)

print("\nTop 10 Spending Customers:")
print(top_customers)

# Repeat Customers
repeat_customers = (
    df.groupby("Customer_Name")["Order_ID"]
      .count()
)

repeat_customers = repeat_customers[repeat_customers > 1]

print(f"\nRepeat Customers: {len(repeat_customers)}")

# Average Order Value
average_order_value = df["Revenue"].mean()

print(f"\nAverage Order Value: ₹{average_order_value:,.2f}")

# Customer Lifetime Value (basic)
customer_ltv = (
    df.groupby("Customer_Name")["Revenue"]
      .sum()
      .sort_values(ascending=False)
)

print("\nCustomer Lifetime Value (Top 10):")
print(customer_ltv.head(10))

# City-wise Customer Count
city_customers = (
    df.groupby("City")["Customer_Name"]
      .nunique()
      .sort_values(ascending=False)
)

print("\nCity-wise Unique Customers:")
print(city_customers)

# Save customer analytics
with pd.ExcelWriter("reports/customer_analytics.xlsx") as writer:
    top_customers.to_excel(writer, sheet_name="Top Customers")
    customer_ltv.to_excel(writer, sheet_name="Customer LTV")
    city_customers.to_excel(writer, sheet_name="City Customers")

print("\nCustomer analytics saved successfully!")

from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.enums import TA_CENTER
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer

# -----------------------------
# PDF Report Generation
# -----------------------------

print("\n===== PDF REPORT GENERATION =====")

styles = getSampleStyleSheet()

title_style = styles["Heading1"]
title_style.alignment = TA_CENTER

heading_style = styles["Heading2"]
normal_style = styles["Normal"]

pdf = SimpleDocTemplate("reports/ecommerce_report.pdf")

elements = []

# Title
elements.append(Paragraph("E-Commerce Sales Analytics Report", title_style))
elements.append(Spacer(1, 20))

# Executive Summary
elements.append(Paragraph("Executive Summary", heading_style))
elements.append(Paragraph(
    f"""
    This report summarizes the sales performance of the e-commerce business.
    Total Revenue: ₹{total_revenue:,.0f}
    Total Profit: ₹{total_profit:,.0f}
    Total Orders: {len(df)}
    """,
    normal_style
))
elements.append(Spacer(1, 20))

# Top Products
elements.append(Paragraph("Top 5 Best-Selling Products", heading_style))

for product, revenue in top_products.items():
    elements.append(Paragraph(
        f"• {product}: ₹{revenue:,.0f}",
        normal_style
    ))

elements.append(Spacer(1, 20))

# Top Customers
elements.append(Paragraph("Top 5 Customers", heading_style))

for customer, revenue in top_customers.head(5).items():
    elements.append(Paragraph(
        f"• {customer}: ₹{revenue:,.0f}",
        normal_style
    ))

elements.append(Spacer(1, 20))

# Revenue by Category
elements.append(Paragraph("Revenue by Category", heading_style))

for category, revenue in category_sales.items():
    elements.append(Paragraph(
        f"• {category}: ₹{revenue:,.0f}",
        normal_style
    ))

elements.append(Spacer(1, 20))

# Recommendations
elements.append(Paragraph("Business Recommendations", heading_style))
elements.append(Paragraph(
    """
    1. Focus marketing on top-performing products.
    2. Increase inventory for high-demand categories.
    3. Improve retention of repeat customers.
    4. Expand sales in high-performing cities.
    """,
    normal_style
))

# Generate PDF
pdf.build(elements)

print("\nPDF report generated successfully!")
print("Saved: reports/ecommerce_report.pdf")