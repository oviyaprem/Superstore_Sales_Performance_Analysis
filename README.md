<a id="top"></a>

# 🛒 Superstore Sales Performance Analysis

![Power BI](https://img.shields.io/badge/Power%20BI-Dashboard-F2C811?logo=powerbi&logoColor=black)
![DAX](https://img.shields.io/badge/DAX-Measures-1F5FB4)
![Power Query](https://img.shields.io/badge/Power%20Query-Data%20Prep-0B2A4A)
![Excel](https://img.shields.io/badge/Excel-Data%20Cleaning-217346?logo=microsoftexcel&logoColor=white)
![Python](https://img.shields.io/badge/Python-pandas-3776AB?logo=python&logoColor=white)
![Period](https://img.shields.io/badge/Period-2014--2017-0B2A4A)

A Data Analytics mini project on the US Superstore retail dataset (9,994 order lines, 21 columns, 2014–2017).
The raw data was cleaned and enriched in Excel, then modelled and visualised in a three-page interactive Power BI dashboard
covering sales, profit, products, discounts, regions and customers.

**Prepared by:** Oviya &nbsp;|&nbsp; **Domain:** Sales & E-commerce / Retail &nbsp;|&nbsp; **Report date:** December 2026

---

## 🧭 Contents

Click a section to jump to it.

1. [Project Summary](#-1-project-summary)
2. [Dashboard Preview](#-2-dashboard-preview)
   - [Page 1: Executive Overview](#page-1-executive-overview)
   - [Page 2: Product & Profitability](#page-2-product--profitability)
   - [Page 3: Regional & Customer](#page-3-regional--customer)
3. [Files in This Package](#-3-files-in-this-package)
4. [Dataset](#-4-dataset)
5. [Data Cleaning (Excel)](#-5-data-cleaning-excel)
6. [Dashboard Features](#-6-dashboard-features)
7. [Data Model & DAX Measures](#-7-data-model--dax-measures)
8. [Key Insights](#-8-key-insights)
9. [Recommendations](#-9-recommendations)
10. [Tools Used](#-10-tools-used)
11. [Upcoming Steps](#-11-upcoming-steps)

---

## 📌 1. Project Summary

The Superstore dataset holds every order line sold by a US retail chain over four years. After cleaning, 9,993 order lines
were analysed to find out what drives sales and profit, which products and regions lose money, and how discounts affect margin.

| Measure | Value (2014–2017) |
|---|---|
| 💰 Total Sales | $2,296,919 |
| 📈 Total Profit | $286,409 |
| 📊 Profit Margin | 12.5% |
| 🧾 Total Orders | 5,009 |
| 👥 Customers | 793 |
| 🛍 Average Order Value | $458.56 |
| 🚚 Average Shipping Days | 4.0 |
| ⚠️ Loss-making Order Lines | 1,870 |

**Highlights**

- 📈 Sales grew from **$484K in 2014 to $733K in 2017** (+51%), and profit almost doubled from $49.6K to $93.4K.
- 🏆 **Technology** is the most profitable category (17.4% margin), while **Furniture** earns only 2.5%.
- 🔻 **Tables, Bookcases and Supplies** are loss-making sub-categories; Tables alone lost $17.7K.
- 🏷 Orders with **discounts above 20% lose money**: margin falls from 29.5% (no discount) to −77.4% (above 40%).
- 🌎 The **West** region leads in sales ($725K) and margin (14.9%); **Central** has the lowest margin (7.9%).

[⬆ Back to top](#top)

---

## 🖼 2. Dashboard Preview

Click an image to open it at full size. Each page has a **page navigation bar** (top right) to move between pages.

### Page 1: Executive Overview

<img src="Screenshots/01_Executive_Overview.png" alt="Executive Overview" width="100%">

KPI cards, monthly sales & profit trend, yearly growth, sales by region, sales share by customer segment, and sales & profit by category.

### Page 2: Product & Profitability

<img src="Screenshots/02_Product_Profitability.png" alt="Product & Profitability" width="100%">

Profit by sub-category, profit margin by discount band, and a category / sub-category summary matrix.

### Page 3: Regional & Customer

<img src="Screenshots/03_Regional_Customer.png" alt="Regional & Customer" width="100%">

Sales vs profit by region, orders by ship mode, profit by segment and region, a state performance table, and loss-making states.

<details>
<summary>🔍 More close-up screenshots</summary>

**KPI cards**

<img src="Screenshots/04_KPI_Cards.png" alt="KPI Cards" width="100%">

**Page navigation buttons**

<img src="Screenshots/05_Page_Navigation.png" alt="Page Navigation" width="60%">

**Profit margin by discount band**

<img src="Screenshots/06_Discount_vs_Margin.png" alt="Discount vs Margin" width="70%">

</details>

[⬆ Back to top](#top)

---

## 📁 3. Files in This Package

### 🗂 Repository structure

```text
📦 Superstore_Sales_Performance_Analysis
 ┣ 📂 Data
 ┃ ┗ 📄 Superstore_Raw.csv                         ← original dataset (9,994 rows × 21 columns)
 ┣ 📂 Screenshots                                   ← dashboard page images
 ┣ 📂 Scripts
 ┃ ┗ 🐍 clean_superstore.py                        ← cleaning steps, reproducible
 ┣ 📗 Superstore_Cleaned.xlsx                      ← cleaned Excel workbook
 ┣ 📊 Superstore_Sales_Analysis.pbix               ← Power BI dashboard
 ┣ 📕 Superstore_Sales_Performance_Analysis.pdf    ← dashboard exported as PDF
 ┣ 📘 Superstore_Project_Documentation.docx        ← project report (Word)
 ┗ 📝 README.md
```

| Item | Type | Description |
|---|---|---|
| [Data/Superstore_Raw.csv](Data/Superstore_Raw.csv) | CSV | Original dataset downloaded from Hugging Face |
| [Superstore_Cleaned.xlsx](Superstore_Cleaned.xlsx) | Excel | Cleaned data (table `Superstore`) plus Cleaning Steps, Data Dictionary, Summary and Raw Data sheets |
| [Superstore_Sales_Analysis.pbix](Superstore_Sales_Analysis.pbix) | Power BI | Three-page interactive dashboard |
| [Superstore_Sales_Performance_Analysis.pdf](Superstore_Sales_Performance_Analysis.pdf) | PDF | Dashboard exported from Power BI |
| [Superstore_Project_Documentation.docx](Superstore_Project_Documentation.docx) | Word | Project report: objectives, cleaning, measures, insights |
| [Scripts/clean_superstore.py](Scripts/clean_superstore.py) | Python | Script that performs the cleaning and builds the Excel workbook |
| [Screenshots](Screenshots) | Images | Dashboard page images used in this README |

[⬆ Back to top](#top)

---

## 🗃 4. Dataset

| Dimension | Detail |
|---|---|
| Source | [Hugging Face: An-j96/SuperstoreData](https://huggingface.co/datasets/An-j96/SuperstoreData) |
| Domain | Sales & E-commerce / Retail |
| Size | 9,994 rows × 21 columns (raw); 9,993 rows × 29 columns (cleaned) |
| Period | January 2014 – December 2017 |
| Geography | United States: 4 regions, 49 states |
| Categories | Furniture, Office Supplies, Technology (17 sub-categories) |
| Segments | Consumer, Corporate, Home Office |

<details>
<summary>📋 Original columns</summary>

Row ID, Order ID, Order Date, Ship Date, Ship Mode, Customer ID, Customer Name, Segment, Country, City, State,
Postal Code, Region, Product ID, Category, Sub-Category, Product Name, Sales, Quantity, Discount, Profit.

</details>

[⬆ Back to top](#top)

---

## 🧹 5. Data Cleaning (Excel)

<details open>
<summary>🔧 Cleaning steps</summary>

| # | Step | Result |
|---|---|---|
| 1 | Trimmed extra spaces in all text columns | Consistent text values |
| 2 | Checked for missing values | 0 missing values |
| 3 | Removed duplicate order lines (ignoring Row ID) | 1 duplicate removed → 9,993 rows |
| 4 | Converted Order Date and Ship Date to real dates | Proper date type |
| 5 | Validated Ship Date ≥ Order Date | 0 invalid rows |
| 6 | Fixed Postal Codes to 5 digits (leading zeros restored) | 0 bad ZIP codes |
| 7 | Rounded Sales and Profit to 2 decimals | Clean currency values |
| 8 | Validated numbers (Sales > 0, Quantity > 0, Discount within 0–100%) | All valid |
| 9 | Added calculated columns (below) | 29 columns |
| 10 | Formatted as an Excel table with $ / % formats, frozen header | Ready for Power BI |

</details>

<details>
<summary>➕ Calculated columns added</summary>

| Column | Logic |
|---|---|
| Order Year | Year of Order Date |
| Order Quarter | Q1–Q4 |
| Order Month No / Order Month | Month number and name |
| Shipping Days | Ship Date − Order Date |
| Profit Margin | Profit ÷ Sales |
| Discount Band | 0% (None), 1-20%, 21-40%, Above 40% |
| Profit Status | Profit / Loss / Break-even |

</details>

[⬆ Back to top](#top)

---

## ✨ 6. Dashboard Features

<details open>
<summary>📊 Page 1: Executive Overview</summary>

- KPI cards: Total Sales, Total Profit, Profit Margin, Orders, Customers
- Line chart: monthly sales & profit trend (2014–2017)
- Column chart: yearly sales & profit growth
- Bar chart: sales by region
- Donut chart: sales share by customer segment
- Column chart: sales & profit by category

</details>

<details>
<summary>📦 Page 2: Product & Profitability</summary>

- KPI cards: Total Profit, Profit Margin, Avg Discount, Loss-making Order Lines, Units Sold
- Bar chart: profit by sub-category (losses highlighted)
- Column chart: profit margin by discount band
- Matrix: category / sub-category summary with sales, profit, margin and quantity

</details>

<details>
<summary>🗺 Page 3: Regional & Customer</summary>

- KPI cards: Total Sales, Customers, Avg Order Value, Avg Shipping Days, Orders
- Column chart: sales vs profit by region
- Donut chart: orders by ship mode
- Bar chart: profit by segment and region
- Table: state performance sorted by sales
- Bar chart: profit by state (loss-making states first)

</details>

<details>
<summary>🧭 Navigation & interaction</summary>

- Page navigator buttons on every page (Ctrl + click in Power BI Desktop, normal click in Power BI Service)
- Cross-filtering: clicking any chart filters the other visuals on the page

</details>

[⬆ Back to top](#top)

---

## 🧩 7. Data Model & DAX Measures

The model uses one cleaned table, `Superstore`, loaded from the Excel table through Power Query.
Month names are sorted by month number, and an `Order Month Start` column drives the trend chart.

<details open>
<summary>🧮 DAX measures</summary>

| Measure | DAX |
|---|---|
| Total Sales | `SUM ( Superstore[Sales] )` |
| Total Profit | `SUM ( Superstore[Profit] )` |
| Profit Margin % | `DIVIDE ( [Total Profit], [Total Sales] )` |
| Total Orders | `DISTINCTCOUNT ( Superstore[Order ID] )` |
| Total Customers | `DISTINCTCOUNT ( Superstore[Customer ID] )` |
| Total Quantity | `SUM ( Superstore[Quantity] )` |
| Average Discount | `AVERAGE ( Superstore[Discount] )` |
| Avg Shipping Days | `AVERAGE ( Superstore[Shipping Days] )` |
| Average Order Value | `DIVIDE ( [Total Sales], [Total Orders] )` |
| Loss Making Lines | `CALCULATE ( COUNTROWS ( Superstore ), Superstore[Profit] < 0 )` |

</details>

[⬆ Back to top](#top)

---

## 💡 8. Key Insights

| Area | Finding |
|---|---|
| 📈 Growth | Sales rose every year after 2015: $484K → $471K → $609K → $733K |
| 🏷 Category | Technology $836K sales / 17.4% margin; Office Supplies 17.0%; Furniture only 2.5% |
| 🔻 Sub-category | Losses in Tables (−$17.7K), Bookcases (−$3.5K) and Supplies (−$1.2K) |
| 💸 Discount | Margin 29.5% at 0%, 11.9% at 1–20%, −15.3% at 21–40%, −77.4% above 40% |
| 🌎 Region | West $725K (14.9%), East $678K (13.5%), Central $501K (7.9%), South $392K (11.9%) |
| 👥 Segment | Consumer is 51% of sales; Home Office has the best margin (14.0%) |
| 🏙 State | California ($458K) and New York ($311K) lead; Texas (−$25.7K), Ohio (−$17.0K) and Pennsylvania (−$15.6K) lose the most |
| 🚚 Shipping | Standard Class carries 59% of sales; average delivery time is about 4 days |

[⬆ Back to top](#top)

---

## ✅ 9. Recommendations

- 🏷 **Cap discounts at 20%**: every band above 20% is loss-making.
- 🪑 **Review Tables and Bookcases**: re-price, cut discounts or reduce stock.
- 🗺 **Fix loss-making states** (Texas, Ohio, Pennsylvania, Illinois): these states rely on heavy discounts.
- 💻 **Grow Technology and Office Supplies**: high margins and strong demand.
- 🌎 **Copy the West region's pricing approach** in Central, which has the lowest margin.

[⬆ Back to top](#top)

---

## 🛠 10. Tools Used

| Icon | Tool | How it was used |
|---|---|---|
| ![Excel](https://img.shields.io/badge/-Excel-217346?logo=microsoftexcel&logoColor=white) | Microsoft Excel | Cleaned data workbook, data dictionary, summary |
| ![Python](https://img.shields.io/badge/-Python-3776AB?logo=python&logoColor=white) | Python (pandas, openpyxl) | Reproducible cleaning and Excel formatting |
| ![Power Query](https://img.shields.io/badge/-Power%20Query-0B2A4A) | Power Query | Loading the Excel table and setting data types |
| ![DAX](https://img.shields.io/badge/-DAX-1F5FB4) | DAX | 10 measures for KPIs and charts |
| ![Power BI](https://img.shields.io/badge/-Power%20BI-F2C811?logo=powerbi&logoColor=black) | Power BI Desktop | Three-page interactive dashboard with page navigation |
| ![Word](https://img.shields.io/badge/-Word-2B579A?logo=microsoftword&logoColor=white) | Word / PDF | Project report and dashboard export |
| ![Markdown](https://img.shields.io/badge/-Markdown-000000?logo=markdown&logoColor=white) | Markdown | This README |

[⬆ Back to top](#top)

---

## 🚀 11. Upcoming Steps

- [ ] 🔮 Add sales forecasting for 2018 using Power BI's analytics pane
- [ ] 🗺 Add a filled map visual for state-level profit
- [ ] 🎛 Add slicers for Year, Region and Category
- [ ] 👤 Build a customer RFM (Recency, Frequency, Monetary) segmentation page
- [ ] ☁️ Publish the report to Power BI Service and share a live link

[⬆ Back to top](#top)
