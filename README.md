# 🛍️ Retail Sales Dashboard — Egypt (Power BI)

An end-to-end Power BI project that turns a **1,000,000-row flat retail sales file** into a clean **star-schema model** and an interactive one-page dashboard covering sales, profit, orders and year-over-year growth for an Egyptian retail chain (2023 – 2025, values in **EGP**).

<img width="1353" height="702" alt="Dashboard" src="https://github.com/user-attachments/assets/994d7446-a470-442d-adff-81f4632c4707" />


---

## 📌 Table of Contents
1. [Project Overview](#-project-overview)
2. [Dataset](#-dataset)
3. [Repository Structure](#-repository-structure)
4. [Data Cleaning & Transformation (Power Query)](#-data-cleaning--transformation-power-query)
5. [Data Model (Star Schema)](#-data-model-star-schema)
6. [DAX — Date Table & Measures](#-dax--date-table--measures)
7. [Dashboard Walkthrough](#-dashboard-walkthrough)
8. [Key Insights (2025)](#-key-insights-2025)
9. [How to Run the Project](#-how-to-run-the-project)
10. [Tools Used](#-tools-used)

---

## 🎯 Project Overview

**Business questions answered**

- How much did we sell and earn, and what is our profit margin?
- How many orders and customers do we have, and what is the average order value?
- How are sales trending month by month compared with last year?
- Which product categories, customer regions and store types drive revenue?
- Which regions are growing fastest year over year?

**Workflow**

```
Flat CSV (32 columns, 1M rows)
        │  Power Query: type, split, de-duplicate
        ▼
Star schema: FactSales + DimProduct + DimStore + DimCustomer + DimDate (DAX)
        │  DAX measures in a dedicated _Measures table
        ▼
Interactive dashboard with Year / Category / Region slicers
```

---

## 📂 Dataset

| Property | Value |
|---|---|
| File | `Retail_Sales_Flat.csv` (≈ 277 MB, shipped compressed as `data/Retail_Sales_Flat.7z`) |
| Rows | 1,000,000 order lines (each `OrderID` is unique) |
| Columns | 32 |
| Period | 1 Jan 2023 → 31 Dec 2025 (ship dates run to 7 Jan 2026) |
| Currency | Egyptian Pound (EGP) |
| Missing values | None |

**Dimensions inside the flat file**

| Entity | Distinct | Attributes |
|---|---|---|
| Customers | 20,000 | Name, Gender, AgeGroup (18-24 … 55+), Segment (Consumer / Corporate / Small Business), City, Governorate (18), Region (5) |
| Products | 160 | Name, Brand (33), Subcategory (13), Category (Electronics, Fashion, Furniture, Grocery, Home Appliances), UnitCost, ListPrice |
| Stores | 35 | Name, StoreType (Hypermarket, Mall, Online, Street), City, Governorate, Region |
| Orders | 1,000,000 | OrderDate, ShipDate, ShipMode (Standard, Express, Same Day, Store Pickup), PaymentMethod (Cash, Credit Card, Fawry, InstaPay, Installments) |

**Measures in the flat file:** `Quantity`, `UnitPrice`, `Discount`, `SalesAmount`, `TotalCost`, `Profit`.

<details>
<summary>Full column list (32)</summary>

`OrderID, OrderDate, ShipDate, ShipMode, PaymentMethod, CustomerID, CustomerName, Gender, AgeGroup, Segment, CustomerCity, CustomerGovernorate, CustomerRegion, ProductID, ProductName, Brand, Subcategory, Category, UnitCost, ListPrice, StoreID, StoreName, StoreType, StoreCity, StoreGovernorate, StoreRegion, Quantity, UnitPrice, Discount, SalesAmount, TotalCost, Profit`

</details>

---

## 🗂️ Repository Structure

```
retail-sales-egypt-powerbi-dashboard/
├── README.md
├── data/
│   └── Retail_Sales_Flat.7z        # compressed source CSV (extract before refreshing)
├── report/
│   └── RetailSales.pbix            # Power BI Desktop report
├── power-query/                    # M code for every query (Applied Steps)
│   ├── FactSales.pq
│   ├── DimProduct.pq
│   ├── DimStore.pq
│   └── DimCustomer.pq
├── dax/
│   ├── DimDate.dax                 # calculated date table
│   └── measures.dax                # all KPI measures
└── images/
    ├── dashboard.png
    ├── data-model.png
    └── reset-filter-icon.png       # icon used for the "clear all slicers" button
```

---

## 🧹 Data Cleaning & Transformation (Power Query)

All four tables are built from the **same flat CSV**. Each query shares the first three steps and then shapes the data for its own role.

### Shared steps (all queries)

| # | Step | Purpose |
|---|---|---|
| 1 | `Source` | `Csv.Document` — read the CSV (comma delimiter, 32 columns) |
| 2 | `Promoted headers` | Use the first row as column names |
| 3 | `Changed column type` | IDs and descriptive fields → **text**; `OrderDate`, `ShipDate` → **date**; `UnitCost`, `Discount`, `SalesAmount`, `TotalCost`, `Profit` → **decimal**; `ListPrice`, `Quantity`, `UnitPrice` → **whole number** |

### Table-specific steps

| Query | Steps after the shared ones | Result |
|---|---|---|
| **FactSales** | `Removed Columns` — drop all descriptive customer, product and store attributes (kept in the dims) → `Removed Duplicates` on `OrderID` | 14 columns: keys, dates, ship/payment info and numeric measures |
| **DimProduct** | `Removed Other Columns` (keep ProductID, ProductName, Brand, Subcategory, Category, UnitCost, ListPrice) → `Removed Duplicates` on `ProductID` → `Sorted Rows` by ProductID → `Changed Type` UnitCost → **Fixed decimal (currency)** | One row per product |
| **DimStore** | `Removed Other Columns` (keep StoreID, StoreName, StoreType, StoreCity, StoreGovernorate, StoreRegion) → `Removed Duplicates` on `StoreID` → `Sorted Rows` by StoreID | One row per store |
| **DimCustomer** | `Removed Other Columns` (keep CustomerID, CustomerName, Gender, AgeGroup, Segment, CustomerCity, CustomerGovernorate, CustomerRegion) → `Removed Duplicates` on `CustomerID` → `Sorted Rows` by CustomerID | One row per customer |

### Source code — FactSales

```m
let
  Source = Csv.Document(File.Contents("C:\Path\To\Retail_Sales_Flat.csv"), [Delimiter = ",", Columns = 32, QuoteStyle = QuoteStyle.None]),
  #"Promoted headers" = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
  #"Changed column type" = Table.TransformColumnTypes(#"Promoted headers", {{"OrderID", type text}, {"OrderDate", type date}, {"ShipDate", type date}, {"ShipMode", type text}, {"PaymentMethod", type text}, {"CustomerID", type text}, {"CustomerName", type text}, {"Gender", type text}, {"AgeGroup", type text}, {"Segment", type text}, {"CustomerCity", type text}, {"CustomerGovernorate", type text}, {"CustomerRegion", type text}, {"ProductID", type text}, {"ProductName", type text}, {"Brand", type text}, {"Subcategory", type text}, {"Category", type text}, {"UnitCost", type number}, {"ListPrice", Int64.Type}, {"StoreID", type text}, {"StoreName", type text}, {"StoreType", type text}, {"StoreCity", type text}, {"StoreGovernorate", type text}, {"StoreRegion", type text}, {"Quantity", Int64.Type}, {"UnitPrice", Int64.Type}, {"Discount", type number}, {"SalesAmount", type number}, {"TotalCost", type number}, {"Profit", type number}}),
  #"Removed Columns" = Table.RemoveColumns(#"Changed column type",{"CustomerName", "Gender", "AgeGroup", "Segment", "CustomerCity", "CustomerGovernorate", "CustomerRegion", "ProductName", "Brand", "Subcategory", "Category", "UnitCost", "ListPrice", "StoreName", "StoreType", "StoreCity", "StoreGovernorate", "StoreRegion"}),
  #"Removed Duplicates" = Table.Distinct(#"Removed Columns", {"OrderID"})
in
  #"Removed Duplicates"
```

### Source code — DimProduct

```m
let
  Source = Csv.Document(File.Contents("C:\Path\To\Retail_Sales_Flat.csv"), [Delimiter = ",", Columns = 32, QuoteStyle = QuoteStyle.None]),
  #"Promoted headers" = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
  #"Changed column type" = Table.TransformColumnTypes(#"Promoted headers", { /* same 32-column typing as FactSales */ }),
  #"Removed Other Columns" = Table.SelectColumns(#"Changed column type",{"ProductID", "ProductName", "Brand", "Subcategory", "Category", "UnitCost", "ListPrice"}),
  #"Removed Duplicates" = Table.Distinct(#"Removed Other Columns", {"ProductID"}),
  #"Sorted Rows" = Table.Sort(#"Removed Duplicates",{{"ProductID", Order.Ascending}}),
  #"Changed Type" = Table.TransformColumnTypes(#"Sorted Rows",{{"UnitCost", Currency.Type}})
in
  #"Changed Type"
```

### Source code — DimStore

```m
let
  Source = Csv.Document(File.Contents("C:\Path\To\Retail_Sales_Flat.csv"), [Delimiter = ",", Columns = 32, QuoteStyle = QuoteStyle.None]),
  #"Promoted headers" = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
  #"Changed column type" = Table.TransformColumnTypes(#"Promoted headers", { /* same 32-column typing as FactSales */ }),
  #"Removed Other Columns" = Table.SelectColumns(#"Changed column type",{"StoreID", "StoreName", "StoreType", "StoreCity", "StoreGovernorate", "StoreRegion"}),
  #"Removed Duplicates" = Table.Distinct(#"Removed Other Columns", {"StoreID"}),
  #"Sorted Rows" = Table.Sort(#"Removed Duplicates",{{"StoreID", Order.Ascending}})
in
  #"Sorted Rows"
```

### Source code — DimCustomer

```m
let
  Source = Csv.Document(File.Contents("C:\Path\To\Retail_Sales_Flat.csv"), [Delimiter = ",", Columns = 32, QuoteStyle = QuoteStyle.None]),
  #"Promoted headers" = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
  #"Changed column type" = Table.TransformColumnTypes(#"Promoted headers", { /* same 32-column typing as FactSales */ }),
  #"Removed Other Columns" = Table.SelectColumns(#"Changed column type",{"CustomerID", "CustomerName", "Gender", "AgeGroup", "Segment", "CustomerCity", "CustomerGovernorate", "CustomerRegion"}),
  #"Removed Duplicates" = Table.Distinct(#"Removed Other Columns", {"CustomerID"}),
  #"Sorted Rows" = Table.Sort(#"Removed Duplicates",{{"CustomerID", Order.Ascending}})
in
  #"Sorted Rows"
```

> The complete, unabridged M code for every query is in the [`power-query/`](power-query) folder.

---

## 🧩 Data Model (Star Schema)

<img width="1466" height="753" alt="RetailSales Schema" src="https://github.com/user-attachments/assets/805c726a-2393-4d02-b129-b082bf1b710c" />


| From (many) | To (one) | Cardinality | Filter direction |
|---|---|---|---|
| `FactSales[ProductID]` | `DimProduct[ProductID]` | Many-to-one | Single |
| `FactSales[StoreID]` | `DimStore[StoreID]` | Many-to-one | Single |
| `FactSales[CustomerID]` | `DimCustomer[CustomerID]` | Many-to-one | Single |
| `FactSales[OrderDate]` | `DimDate[Date]` | Many-to-one | Single |

- **FactSales** holds one row per order with foreign keys and numeric values.
- **DimProduct / DimStore / DimCustomer** come from Power Query (see above).
- **DimDate** is a DAX calculated table (below).
- **_Measures** is an empty helper table that keeps all measures in one place.

---

## 🧮 DAX — Date Table & Measures

### DimDate (calculated table)

The calendar covers every full year from the first order date to the last order/ship date, so time-intelligence functions work correctly.

```dax
DimDate =
VAR _MinYear = YEAR ( MIN ( FactSales[OrderDate] ) )
VAR _MaxYear = YEAR ( MAX ( MAX ( FactSales[OrderDate] ), MAX ( FactSales[ShipDate] ) ) )
RETURN
    ADDCOLUMNS (
        CALENDAR ( DATE ( _MinYear, 1, 1 ), DATE ( _MaxYear, 12, 31 ) ),
        "Year", YEAR ( [Date] ),
        "Year Start", DATE ( YEAR ( [Date] ), 1, 1 ),
        "Year End", DATE ( YEAR ( [Date] ), 12, 31 ),
        "MonthNumber", MONTH ( [Date] ),
        "Month Start", DATE ( YEAR ( [Date] ), MONTH ( [Date] ), 1 ),
        "Month End", EOMONTH ( [Date], 0 ),
        "DaysInMonth", DATEDIFF ( DATE ( YEAR ( [Date] ), MONTH ( [Date] ), 1 ), EOMONTH ( [Date], 0 ), DAY ) + 1,
        "YearMonthNumber", INT ( FORMAT ( [Date], "YYYYMM" ) ),
        "YearMonthName", INT ( FORMAT ( [Date], "YYYY-MMM" ) ),
        "DayNumber", DAY ( [Date] ),
        "DayName", FORMAT ( [Date], "DDDD" ),
        "WeekOfDay", WEEKDAY ( [Date] ),
        "MonthName", FORMAT ( [Date], "MMMM" ),
        "MonthNameShort", FORMAT ( [Date], "MMM" ),
        "Quarter", QUARTER ( [Date] ),
        "QuarterName", "Q" & FORMAT ( [Date], "Q" )
    )
```

### Measures (`_Measures` table)

| Measure | DAX | Meaning |
|---|---|---|
| **Total Sales** | `SUM ( FactSales[SalesAmount] )` | Revenue after discount |
| **Total Profit** | `SUM ( FactSales[Profit] )` | Sales minus total cost |
| **Profit%** | `DIVIDE ( [Total Profit], [Total Sales] )` | Profit margin |
| **Orders** | `DISTINCTCOUNT ( FactSales[OrderID] )` | Number of orders |
| **Customers** | `DISTINCTCOUNT ( DimCustomer[CustomerID] )` | Number of customers |
| **Avg Order Value** | `DIVIDE ( [Total Sales], [Orders] )` | Average revenue per order |
| **Sales LY** | `CALCULATE ( [Total Sales], SAMEPERIODLASTYEAR ( DimDate[Date] ) )` | Same period last year |
| **YoY%** | `DIVIDE ( [Total Sales] - [Sales LY], [Sales LY] )` | Year-over-year growth |
| **YoY Color** | `IF ( [YoY%] >= 0, "#008000", "#FF0000" )` | Green / red font for YoY% |

```dax
Total Sales     = SUM ( FactSales[SalesAmount] )
Total Profit    = SUM ( FactSales[Profit] )
Profit%         = DIVIDE ( [Total Profit], [Total Sales] )
Orders          = DISTINCTCOUNT ( FactSales[OrderID] )
Customers       = DISTINCTCOUNT ( DimCustomer[CustomerID] )
Avg Order Value = DIVIDE ( [Total Sales], [Orders] )
Sales LY        = CALCULATE ( [Total Sales], SAMEPERIODLASTYEAR ( DimDate[Date] ) )
YoY%            = DIVIDE ( [Total Sales] - [Sales LY], [Sales LY] )
YoY Color       = IF ( [YoY%] >= 0, "#008000", "#FF0000" )
```

---

## 📊 Dashboard Walkthrough

| Area | Visual | What it shows |
|---|---|---|
| **Left panel** | Title + 3 slicers | Year (2023 / 2024 / 2025 buttons), Category list, CustomerRegion list |
| | Reset button | Funnel icon bookmark that clears all slicers |
| **Top row** | 6 KPI cards | Total Sales, Total Profit, Profit%, Orders, Avg Order Value, Customers |
| **Centre** | Line chart | Total Sales vs Sales LY by month (date hierarchy, drill-down enabled) |
| | Matrix | Sales, Profit, Profit% and YoY% by CustomerRegion (expandable to governorate/city), data bars on Sales, YoY% coloured by `YoY Color` |
| **Right** | Bar chart | Total Sales by Category |
| | Donut chart | Sales share by StoreType |

Colour theme: pink / magenta palette on a light background.

---

## 💡 Key Insights (2025)

| KPI | 2025 value |
|---|---|
| Total Sales | **EGP 4.54 bn** |
| Total Profit | **EGP 1.08 bn** |
| Profit margin | **23.8 %** |
| Orders | **385K** |
| Avg Order Value | **EGP 11.8K** |
| Customers | **20K** |
| YoY sales growth | **+16.0 %** vs 2024 |

- **Steady growth:** sales rose from EGP 3.28 bn (2023) to 3.92 bn (2024) to 4.54 bn (2025), while margin held at about 23.8 %.
- **Q4 peak:** November and December are the strongest months (≈ EGP 538M and 562M), well above the ≈ 310–375M monthly run-rate earlier in the year.
- **Electronics leads** with about EGP 2.33 bn — roughly half of all sales — followed by Home Appliances (951M), Fashion (709M) and Furniture (516M). Grocery is small (41M).
- **Greater Cairo is the largest region** (EGP 1.55 bn), followed by Delta (1.04 bn) and Alexandria & Coast (860M). **Canal grew fastest** (+17.2 % YoY), though it is the smallest region.
- **Online is the top channel** (30.8 % of sales), ahead of Hypermarket (28.5 %), Street (20.4 %) and Mall (20.4 %).
- Margins are very consistent across regions (23.7 % – 24.0 %), so growth is driven by volume rather than pricing.

---

## ▶️ How to Run the Project

1. **Clone or download** this repository.
2. **Extract** `data/Retail_Sales_Flat.7z` (7-Zip or Windows 11 built-in extraction) to get `Retail_Sales_Flat.csv`.
3. Open `report/RetailSales.pbix` in **Power BI Desktop**.
4. Go to **Transform data → Data source settings → Change Source…** and point it to your extracted CSV (the original path was a local drive).
5. Click **Refresh**.

To rebuild from scratch instead, create four Blank Queries, paste the code from `power-query/`, set the file path, then add `dax/DimDate.dax` as a calculated table, mark it as a Date Table, create the relationships above and add the measures from `dax/measures.dax`.

---

## 🛠️ Tools Used

- **Power BI Desktop** — data modelling and visualisation
- **Power Query (M)** — data cleaning and star-schema shaping
- **DAX** — calculated date table, KPIs and time intelligence

---

⭐ If you find this project useful, consider giving it a star!
