# TechnoHacks Internship — Data Analytics Tasks

This repository contains the deliverables for a series of data analytics tasks completed during the TechnoHacks internship. The work progresses from basic spreadsheet functions through data visualization, data cleaning, an interactive dashboard, and a Tableau workbook.

## Contents

| File | Task | Tool |
|---|---|---|
| `Task1_Sales_Data_and_Functions.xlsx` | Task 1 — Sales Data & Basic Functions | Excel |
| `Task2_Creating_Charts.xlsx` | Task 2 — Data Visualization (Charts) | Excel |
| `Task3_Data_Cleaning.xlsx` | Task 3 — Data Cleaning | Excel |
| `Task4_Interactive_Dashboard.xlsx` | Task 4 — Interactive Sales Dashboard | Excel |
| `Task_7_Data_Visualization_with_Tableau.twb` | Task 7 — Data Visualization with Tableau | Tableau |

---

### Task 1 — Sales Data & Basic Functions
**Sheet:** `Task1 - Sales Data` | **Range:** A1:H21

Regional sales performance for Q1 2024 covering 12 salespeople across four regions and four products.

| # | Salesperson | Region | Product | Units Sold | Unit Price ($) | Revenue ($) | Commission ($) |
|---|---|---|---|---|---|---|---|
| 1 | Alice Johnson | North | Laptop | 42 | 850 | 35,700 | 2,856.00 |
| 2 | Bob Smith | South | Monitor | 65 | 320 | 20,800 | 1,664.00 |
| 3 | Carol White | East | Keyboard | 128 | 75 | 9,600 | 768.00 |
| 4 | David Brown | West | Laptop | 37 | 850 | 31,450 | 2,516.00 |
| 5 | Eva Martinez | North | Mouse | 210 | 25 | 5,250 | 420.00 |
| 6 | Frank Lee | South | Laptop | 55 | 850 | 46,750 | 3,740.00 |
| 7 | Grace Kim | East | Monitor | 48 | 320 | 15,360 | 1,228.80 |
| 8 | Henry Davis | West | Keyboard | 95 | 75 | 7,125 | 570.00 |
| 9 | Ivy Wilson | North | Mouse | 175 | 25 | 4,375 | 350.00 |
| 10 | Jack Taylor | South | Laptop | 61 | 850 | 51,850 | 4,148.00 |
| 11 | Karen Anderson | East | Monitor | 39 | 320 | 12,480 | 998.40 |
| 12 | Liam Thomas | West | Laptop | 44 | 850 | 37,400 | 2,992.00 |

**Formulas used (row 4 shown, filled down to row 15):**
- `Revenue (G4)` → `=E4*F4` (Units Sold × Unit Price)
- `Commission (H4)` → `=G4*0.08` (8% of Revenue)

**Summary statistics (rows 18–21):**
| Metric | Formula | Result |
|---|---|---|
| Total Revenue | `=SUM(G4:G15)` | $278,140 |
| Total Commission | `=SUM(H4:H15)` | $22,251.20 |
| Average Revenue | `=AVERAGE(G4:G15)` | $23,178.33 |
| Avg Commission | `=AVERAGE(H4:H15)` | $1,854.27 |
| Max Revenue | `=MAX(G4:G15)` | $51,850 |
| Min Revenue | `=MIN(G4:G15)` | $4,375 |
| Total Units Sold | `=SUM(E4:E15)` | 999 |
| Record Count | `=COUNT(G4:G15)` | 12 |

---

### Task 2 — Creating Charts
**Sheet:** `Task2 - Charts` | **Range:** A1:K51 | Built on the Task 1 dataset, aggregated by region and by month.

**Source tables:**

| Region | Revenue ($) | | Region | Units | | Month | Revenue ($) |
|---|---|---|---|---|---|---|---|
| North | 69,700 | | North | 427 | | Jan | 42,000 |
| South | 110,450 | | South | 381 | | Feb | 51,000 |
| East | 29,765 | | East | 262 | | Mar | 47,000 |
| West | 68,825 | | West | 176 | | Apr | 63,000 |
| | | | | | | May | 58,000 |
| | | | | | | Jun | 75,000 |

**Charts embedded (native Excel chart objects):**
1. **Bar Chart — "Revenue by Region — Bar Chart"** (clustered column): plots Region Revenue.
2. **Pie Chart — "Units Sold by Region — Pie Chart"**: plots Region Units, with data labels.
3. **Line Chart — "Monthly Revenue Trend — Line Chart"**: plots Jan–Jun monthly revenue.

**Written chart analysis (rows 48–51):**
| Chart | Insight |
|---|---|
| Bar Chart | South region leads in revenue ($110K), driven by high laptop sales volume. |
| Pie Chart | North & South dominate units sold (49% combined), indicating strongest sales activity. |
| Line Chart | Monthly revenue shows a steady upward trend, peaking in June at $75K (+79% vs. Jan). |

---

### Task 3 — Data Cleaning
**Sheet:** `Task3 - Data Cleaning` | **Range:** A1:K24 | Side-by-side Before/After layout (Before: columns A–E, rows 4–13 / After: columns G–K, rows 4–10).

**❌ Before (raw, 10 rows, 7 effective unique customers):**

| ID | Customer Name | Email | Purchase ($) | Date |
|---|---|---|---|---|
| 1 | `  Alice Johnson  ` | alice@email.com | 150 | 2024-01-15 |
| 2 | bob smith | BOB@EMAIL.COM | 89.5 | 2024-01-16 |
| 3 | Carol White | carol@email.com | *(missing)* | 2024-01-17 |
| 4 | `  Alice Johnson  ` | alice@email.com | 150 | 2024-01-15 |
| 5 | DAVID BROWN | david@email .com | 220 | 2024-01-18 |
| 6 | Eva Martinez | eva@email.com | 75.25 | 01/19/2024 |
| 7 | frank lee | frank@email.com | *(missing)* | 2024-01-20 |
| 8 | Carol White | carol@email.com | 310 | 2024-01-17 |
| 9 | Grace  Kim | grace@email.com | 95 | 2024-01-21 |
| 10 | `  Alice Johnson  ` | alice@email.com | 150 | 2024-01-15 |

**✅ After (cleaned, 7 unique rows):**

| ID | Customer Name | Email | Purchase ($) | Date |
|---|---|---|---|---|
| 1 | Alice Johnson | alice@email.com | 150 | 2024-01-15 |
| 2 | Bob Smith | bob@email.com | 89.5 | 2024-01-16 |
| 3 | Carol White | carol@email.com | 310 | 2024-01-17 |
| 4 | David Brown | david@email.com | 220 | 2024-01-18 |
| 5 | Eva Martinez | eva@email.com | 75.25 | 2024-01-19 |
| 6 | Frank Lee | frank@email.com | 0 | 2024-01-20 |
| 7 | Grace Kim | grace@email.com | 95 | 2024-01-21 |

**Issues identified:** 3× duplicate rows (rows 4 & 10 vs. row 1) · 2× missing values (rows 3 & 7) · 1× stray space inside an email domain (row 5) · 2× inconsistent name casing · 1× double space in a name (row 9) · 1× non-ISO date format (row 6).

**Cleaning steps applied:**
| Technique | Action |
|---|---|
| `TRIM()` | Removed leading/trailing spaces from Customer Names (rows 1, 4, 5, 10) |
| Remove Duplicates | Deleted 2 duplicate rows (IDs 4 & 10 — exact copies of ID 1) |
| Find & Replace | Removed stray space from `email .com` in David Brown's address |
| `PROPER()` | Standardized name casing (`bob smith` → `Bob Smith`, `DAVID BROWN` → `David Brown`) |
| Date standardization | Reformatted `01/19/2024` → `2024-01-19` (ISO format) |
| Missing-value handling | Flagged missing Purchase values; filled Frank Lee with `0.00` pending confirmation |
| `SUBSTITUTE()` | Fixed double space: `Grace  Kim` → `Grace Kim` |

---

### Task 4 — Interactive Sales Dashboard
**Sheet:** `Task4 - Dashboard` | **Range:** A1:P15 | KPI cards + breakdown tables, driven by a hidden raw-data block (columns M–P, rows 2–13) reusing the Task 1 transactions.

**KPI cards (row 4), each tagged "▲ vs prior period":**
| KPI | Formula | Value |
|---|---|---|
| Total Revenue | `=SUM(P2:P13)` | 278,140 |
| Total Units | `=SUM(O2:O13)` | 999 |
| Avg Deal Size | `=AVERAGE(P2:P13)` | 23,178.33 |
| Total Commission | `=SUM(P2:P13)*0.08` | 22,251.20 |

**By Region** (`=SUMIF(M2:M13, region, P2:P13)` / `O2:O13` for units):
| Region | Revenue ($) | Units |
|---|---|---|
| North | 45,325 | 427 |
| South | 119,400 | 181 |
| East | 37,440 | 215 |
| West | 75,975 | 176 |
| **TOTAL** | **278,140** | **999** |

**By Product** (`=SUMIF(N2:N13, product, P2:P13)` / `O2:O13` for units):
| Product | Revenue ($) | Units |
|---|---|---|
| Laptop | 203,150 | 239 |
| Monitor | 48,640 | 152 |
| Keyboard | 16,725 | 223 |
| Mouse | 9,625 | 385 |
| **TOTAL** | **278,140** | **999** |

A native bar chart visualizes one of these breakdowns. A note (row 15) documents how to make the dashboard truly interactive: **Insert → Slicer**, connected to PivotTables built on the M2:P13 raw-data block, to filter live by Region or Product.

---

### Task 7 — Data Visualization with Tableau
**File:** `.twb` (workbook XML only — no data extract embedded) | **Tableau version:** 18.1 (saved with Tableau 2026.2)

**Data source:** `Sales Data (Retail_Sales_Dataset)` — a federated data source with fields:
`Transaction ID, Salesperson, Region, Category, Product, Quantity, Unit Price (₹), Discount, Payment Mode, Customer Rating, Date, Month, Year`

**Calculated field:**
- **Revenue** = `[Quantity] * [Unit Price (₹)] * (1 - [Discount])`

**Worksheets:**
| Worksheet | Mark type | Shelves |
|---|---|---|
| Monthly Trend | Line/Automatic | Columns: `Date` (by Month) · Rows: `SUM(Revenue)` & `Year` |
| Payment Mode | Pie | Breaks down transactions/revenue by Payment Mode |
| Revenue by Category | Bar/Automatic | Rows: `Category` · Columns: `SUM(Revenue)` |

**Dashboard:** **Retail Sales Dashboard** — combines all three worksheets into a single interactive view (with sort-by-tab-order enabled), giving a retail sales overview by time, payment method, and product category.

> Note: `.twb` files reference the original data source rather than embedding it; open this file in Tableau Desktop (or Tableau Public/Reader) with the source data connected to view the visuals.

---

## How to view these files
- **`.xlsx` files** — open in Microsoft Excel, Google Sheets, or LibreOffice Calc.
- **`.twb` file** — open in Tableau Desktop or Tableau Reader. If prompted for a missing data connection, reconnect it to the original Retail Sales dataset.
