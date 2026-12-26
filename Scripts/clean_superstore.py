"""Cleans the Superstore raw CSV and writes a formatted Excel workbook.

Run:  python clean_superstore.py
"""
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parent.parent
RAW = ROOT / "01_Raw_Data" / "Superstore_Raw.csv"
OUT = ROOT / "02_Cleaned_Data" / "Superstore_Cleaned.xlsx"

log = []


def step(action, detail, before, after):
    log.append({"Step": len(log) + 1, "Action": action, "Detail": detail,
                "Rows Before": before, "Rows After": after})


raw = pd.read_csv(RAW, encoding="utf-8", dtype={"Postal Code": str})
df = raw.copy()
n = len(df)
step("Load raw data", f"Loaded {RAW.name}: {n} rows, {df.shape[1]} columns", n, n)

# 1. Trim spaces in text columns
text_cols = df.select_dtypes(include=["object","str"]).columns
changed = 0
for c in text_cols:
    s = df[c].astype(str)
    t = s.str.strip().str.replace(r"\s+", " ", regex=True)
    changed += int((s != t).sum())
    df[c] = t
step("Trim extra spaces", f"Removed leading/trailing/double spaces in {len(text_cols)} text columns ({changed} cells changed)", n, n)

# 2. Missing values
nulls = int(raw.isna().sum().sum())
step("Check missing values", f"{nulls} blank cells found across all columns", n, n)

# 3. Duplicates (ignoring the Row ID serial number)
key = [c for c in df.columns if c != "Row ID"]
dups = int(df.duplicated(subset=key).sum())
df = df.drop_duplicates(subset=key, keep="first")
step("Remove duplicate rows", f"{dups} exact duplicate order lines removed (Row ID ignored)", n, len(df))
n = len(df)

# 4. Dates
df["Order Date"] = pd.to_datetime(df["Order Date"], format="%m/%d/%Y")
df["Ship Date"] = pd.to_datetime(df["Ship Date"], format="%m/%d/%Y")
step("Convert dates", "Order Date and Ship Date converted from text (M/D/YYYY) to real Date type", n, n)
bad_dates = int((df["Ship Date"] < df["Order Date"]).sum())
step("Validate dates", f"{bad_dates} rows with Ship Date before Order Date", n, n)

# 5. Postal code: restore leading zeros (e.g. 5408 -> 05408)
short = int((df["Postal Code"].str.len() < 5).sum())
df["Postal Code"] = df["Postal Code"].str.zfill(5)
step("Fix Postal Code", f"Stored as text and padded to 5 digits ({short} codes had lost a leading zero)", n, n)

# 6. Numbers
df["Sales"] = df["Sales"].round(2)
df["Profit"] = df["Profit"].round(2)
neg_sales = int((df["Sales"] <= 0).sum())
bad_qty = int((df["Quantity"] <= 0).sum())
bad_disc = int(((df["Discount"] < 0) | (df["Discount"] > 1)).sum())
step("Round amounts", "Sales and Profit rounded to 2 decimals", n, n)
step("Validate numbers", f"Sales<=0: {neg_sales}, Quantity<=0: {bad_qty}, Discount outside 0-100%: {bad_disc}", n, n)

# 7. Constant column
if df["Country"].nunique() == 1:
    step("Check Country column", f"Only one value ('{df['Country'].iloc[0]}'); kept for map visuals", n, n)

# 8. Derived columns
df["Order Year"] = df["Order Date"].dt.year
df["Order Quarter"] = "Q" + df["Order Date"].dt.quarter.astype(str)
df["Order Month No"] = df["Order Date"].dt.month
df["Order Month"] = df["Order Date"].dt.strftime("%b")
df["Shipping Days"] = (df["Ship Date"] - df["Order Date"]).dt.days
df["Profit Margin"] = (df["Profit"] / df["Sales"]).round(4)
df["Discount Band"] = pd.cut(df["Discount"], [-0.01, 0, 0.2, 0.4, 1.0],
                             labels=["0% (None)", "1-20%", "21-40%", "Above 40%"]).astype(str)
df["Profit Status"] = df["Profit"].apply(lambda p: "Profit" if p > 0 else ("Loss" if p < 0 else "Break-even"))
step("Add calculated columns",
     "Order Year, Order Quarter, Order Month No, Order Month, Shipping Days, Profit Margin, Discount Band, Profit Status",
     n, n)
step("Final dataset", f"{len(df)} rows, {df.shape[1]} columns ready for Power BI", n, len(df))

# Data dictionary
desc = {
    "Row ID": "Serial number of the order line", "Order ID": "Unique order number",
    "Order Date": "Date the order was placed", "Ship Date": "Date the order was shipped",
    "Ship Mode": "Shipping class", "Customer ID": "Unique customer code",
    "Customer Name": "Customer full name", "Segment": "Consumer / Corporate / Home Office",
    "Country": "Country (United States)", "City": "City of delivery", "State": "State of delivery",
    "Postal Code": "5-digit ZIP code (text)", "Region": "East / West / Central / South",
    "Product ID": "Unique product code", "Category": "Furniture / Office Supplies / Technology",
    "Sub-Category": "Product sub-category", "Product Name": "Product description",
    "Sales": "Sale amount in USD", "Quantity": "Units sold", "Discount": "Discount given (0-1)",
    "Profit": "Profit in USD (negative = loss)", "Order Year": "Year from Order Date (calculated)",
    "Order Quarter": "Quarter from Order Date (calculated)", "Order Month No": "Month number 1-12 (calculated)",
    "Order Month": "Month name (calculated)", "Shipping Days": "Ship Date minus Order Date (calculated)",
    "Profit Margin": "Profit / Sales (calculated)", "Discount Band": "Discount grouped into bands (calculated)",
    "Profit Status": "Profit / Loss / Break-even (calculated)",
}
dictionary = pd.DataFrame([{"Column": c, "Data Type": str(df[c].dtype).replace("datetime64[ns]", "date")
                            .replace("object", "text").replace("int64", "whole number")
                            .replace("float64", "decimal number"), "Description": desc.get(c, "")}
                           for c in df.columns])

summary = pd.DataFrame([
    ["Total Rows", len(df)], ["Total Columns", df.shape[1]],
    ["Date Range", f"{df['Order Date'].min():%d-%b-%Y} to {df['Order Date'].max():%d-%b-%Y}"],
    ["Total Orders", df["Order ID"].nunique()], ["Total Customers", df["Customer ID"].nunique()],
    ["Total Sales (USD)", round(df["Sales"].sum(), 2)], ["Total Profit (USD)", round(df["Profit"].sum(), 2)],
    ["Overall Profit Margin", f"{df['Profit'].sum() / df['Sales'].sum():.2%}"],
    ["Loss-making Lines", int((df["Profit"] < 0).sum())],
], columns=["Metric", "Value"])

with pd.ExcelWriter(OUT, engine="openpyxl", datetime_format="DD-MM-YYYY") as xw:
    df.to_excel(xw, sheet_name="Cleaned_Data", index=False)
    pd.DataFrame(log).to_excel(xw, sheet_name="Cleaning_Steps", index=False)
    dictionary.to_excel(xw, sheet_name="Data_Dictionary", index=False)
    summary.to_excel(xw, sheet_name="Summary", index=False)
    raw.to_excel(xw, sheet_name="Raw_Data", index=False)

# Formatting
wb = load_workbook(OUT)
head_fill = PatternFill("solid", fgColor="1F4E78")
for ws in wb.worksheets:
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.freeze_panes = "A2"
    for i, col in enumerate(ws.iter_cols(min_row=1, max_row=min(ws.max_row, 300)), 1):
        width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
        ws.column_dimensions[get_column_letter(i)].width = min(max(width + 2, 10), 60)

ws = wb["Cleaned_Data"]
ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
tbl = Table(displayName="Superstore", ref=ref)
tbl.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
ws.add_table(tbl)
cols = {c.value: c.column_letter for c in ws[1]}
fmt = {"Sales": '"$"#,##0.00', "Profit": '"$"#,##0.00;[Red]-"$"#,##0.00',
       "Discount": "0%", "Profit Margin": "0.00%"}
for name, f in fmt.items():
    for cell in ws[cols[name]][1:]:
        cell.number_format = f
for name in ("Order Date", "Ship Date"):
    ws.column_dimensions[cols[name]].width = 13
for sheet in ("Cleaning_Steps",):
    wb[sheet].column_dimensions["C"].width = 90
wb["Raw_Data"].sheet_properties.tabColor = "999999"
wb.save(OUT)

print(pd.DataFrame(log).to_string(index=False))
print(summary.to_string(index=False))
print("Saved:", OUT)

