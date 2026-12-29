<div align="center">

# 📊 MIS Executive Reporting System — theLook eCommerce (Excel)

### End-to-end daily, weekly & monthly MIS reporting, target tracking, pending-order ageing and exception reporting built in Microsoft Excel on a continuously updated BigQuery eCommerce dataset — also built in **Power BI**

[![Tool](https://img.shields.io/badge/Tool-Microsoft%20Excel%20(Office%20365)-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)](#-excel-mis-system)
[![Source](https://img.shields.io/badge/Source-Google%20BigQuery-4285F4?style=for-the-badge&logo=googlebigquery&logoColor=white)](#-data-source)
[![Reconciliation](https://img.shields.io/badge/Reconciliation-7%20of%207%20PASS-2E9E5B?style=for-the-badge)](#-validation)
[![Power BI](https://img.shields.io/badge/Also%20built%20in-Power%20BI-F2C811?style=for-the-badge&logo=powerbi&logoColor=black)](#-power-bi-version)
[![Status](https://img.shields.io/badge/Status-Complete-success?style=for-the-badge)](#)


</div>

---

## 📑 Table of Contents

- [Overview](#-overview)
- [Download Project Excel File](#-download-project-excel-file)
- [Refreshing the Data](#-refreshing-the-data)
- [Key Features](#-key-features)
- [Dashboard Preview](#%EF%B8%8F-dashboard-preview)
- [Power BI Version](#-power-bi-version)
- [Data Source](#-data-source)
- [Data Model](#%EF%B8%8F-data-model)
- [Business Rules & Assumptions](#-business-rules--assumptions)
- [Excel Formulas](#-excel-formulas)
- [ETL / Data Cleaning](#-etl--data-cleaning)
- [Challenges Faced & How I Solved Them](#-challenges-faced--how-i-solved-them)
- [Tech Stack](#%EF%B8%8F-tech-stack)
- [Repository Structure](#-repository-structure)
- [Business Problem](#-business-problem)
- [Key Findings (Summary)](#-key-findings-summary)
- [Detailed Findings](#-detailed-findings)
- [Validation](#-validation)
- [Recommendations](#-recommendations)
- [Limitations & Roadmap](#-limitations--roadmap)
- [Related Projects](#-related-projects)
- [Author](#-author)
- [License](#-license)

---

## 📌 Overview

This project is a **9+ sheet Excel MIS reporting system** that simulates the day-to-day responsibilities of an **MIS Executive**: pulling data from a cloud warehouse, cleaning and modelling it, calculating KPIs, producing daily / weekly / monthly reports, tracking performance against targets, chasing pending orders and surfacing exceptions for management.

It is built on **theLook eCommerce**, a public dataset in Google BigQuery that is refreshed regularly. It is a **synthetic** dataset (a fictional online clothing retailer provided by the Looker team for practitioner testing), so the numbers illustrate reporting design and not real business results.


| | |
|---|---|
| 🗂️ **Order items analysed** | 180,829 (snapshot of 19 Dec 2026) |
| 💰 **Net revenue** | $8,028,539 (excludes cancelled and returned items) |
| 🧾 **Orders** | 124,595 |
| 👥 **Customers** | 79,755 |
| 📦 **Products / Categories** | 29,120 / 26 |
| 🏭 **Distribution centres** | 10 |
| 📑 **Report sheets** | Daily, Weekly, Monthly, Targets, Pending, Exceptions, Pivot, Dashboard, Checks |
| ✅ **Reconciliation checks** | 7 of 7 pass |
| 📅 **Report date** | 19 Dec 2026 (latest order date in the data) |

---

## 📥 Download Project Excel File

The Excel workbook is too large to keep in this repository, so it is shared through Google Drive.

👉 **[Download .xlsx file](https://docs.google.com/spreadsheets/d/14fYjeeJlAZNJFS6HIqRQcTXxfqfuyAh0/edit?usp=sharing&ouid=103795077483112048512&rtpof=true&sd=true)**

| Detail | Information |
|---|---|
| File name | `MIS_Excel_Project.xlsx` |
| Data snapshot | 19 Dec 2026 |
| Recommended app | Microsoft Excel (Office 365), for dynamic array formulas |

**How to download and open**
1. Click the link above.
2. Click the **Download** icon on the Google Drive page.
3. Open the file in Excel. If Excel shows Protected View, click **Enable Editing**.

---

## 🔄 Refreshing the Data

The MIS Reporting System uses a **semi-automated refresh workflow**. BigQuery handles data extraction and SQL transformations, while Excel Power Query imports and refreshes the exported CSV files.

| Step | Action |
|---|---|
| 1 | Execute the three predefined BigQuery SQL queries to retrieve the latest data. |
| 2 | Export the query results as CSV files and replace the corresponding files in the project's `data` folder. Keep the original filenames and folder structure unchanged. |
| 3 | Open the Excel MIS workbook and select **Data → Refresh All**. Power Query reloads the updated CSV files and applies the existing transformation steps. |
| 4 | The `Report_Date` is dynamically calculated using `MAX(order_date)` from the refreshed dataset, ensuring that reporting periods are based on the latest available order date. |
| 5 | Review the **Checks** sheet and verify that all validation checks display **ALL PASS** before distributing or using the reports. |

### Dynamic Reporting Logic

`Report_Date` is derived from the maximum available `order_date`, rather than `TODAY()`.

This ensures that the reporting system reflects the latest available business data, even when the dataset has not been updated for the current calendar day.

### Refresh Dependency

**BigQuery SQL → CSV Exports → Excel Power Query → MIS Reports → Validation Checks**

*Note: Data extraction from BigQuery requires manual execution and CSV replacement. Refreshing the Excel workbook updates the reports using the newly exported files.*

---

## ✨ Key Features

- **9+ report sheets**: Daily, Weekly, Monthly, Targets, Pending, Exceptions, Pivot, Dashboard and Checks
- **One source table**: every report reads from the same `order_items` table, so the reports cannot disagree with each other
- **20 KPIs**: net revenue, items, orders, AOV, DoD / WoW / MoM / YoY growth, cancellation and return rates, gross margin, target achievement, pending and SLA measures
- **Target engine**: no targets exist in the data, so targets are generated as last year's revenue × (1 + growth), with the growth rate in a single input cell
- **Pending-order ageing**: items in Processing grouped into 7 age buckets, with the 10 oldest listed
- **Exception reporting**: categories above a 16% cancellation or return threshold flagged automatically, plus data-integrity flags
- **Dynamic arrays**: `UNIQUE`, `SORT`, `SORTBY`, `FILTER`, `SEQUENCE`, `TAKE`, `HSTACK` and `LET` build month lists, top-N tables and trends with no manual ranges
- **Conditional formatting**: ▲ / ▼ growth signals, red / amber / green achievement rules, data bars, best-row highlight and PASS / FAIL badges
- **One theme across all sheets**: "Navy & Teal" palette, Segoe UI, gridlines off, consistent title band on every sheet
- **Validated against the source**: 7 reconciliations on a Checks sheet (see [Validation](#-validation))
- **Also built in Power BI**: the same KPIs and rules rebuilt with DAX (see [Power BI Version](#-power-bi-version))

---

## 🖥️ Dashboard Preview

### 1️⃣ Dashboard
One-page executive view: six headline KPI cards, Net Revenue vs Target for selected months, category and distribution-centre splits, order status mix.

<img src="images/dashboard01.png" alt="Executive Dashboard" width="100%">

### 2️⃣ Daily MIS
Single-day flash report: Net Revenue, items, orders, Avg Order Value, day-over-day growth, cancellation rate and pending items; a 30-day revenue trend; Net Revenue by category and distribution centre; items by status; Top 5 products.

<img src="images/daily_mis.png" alt="Daily MIS" width="100%">

### 3️⃣ Weekly MIS
Last complete Monday-to-Sunday week against the previous week, with week-over-week growth, cancellation and return rates, and a 12-week trend.

<img src="images/weekly_mis.png" alt="Weekly MIS" width="100%">

### 4️⃣ Monthly MIS
Month dropdown with Net Revenue, gross margin %, MoM and YoY growth, and a 12-month trend. The selected month is highlighted in the table.

<img src="images/monthly_mis.png" alt="Monthly MIS" width="100%">

### 5️⃣ Targets
Net Revenue vs Target for 12 months, Target Achievement % by category and distribution centre, with red / amber / green rules. Target growth is adjustable in one cell.

<img src="images/target_vs_actual.png" alt="Targets" width="100%">

### 6️⃣ Pending MIS
Operations view of items still in Processing: ageing buckets, pending items by category and distribution centre, and the 10 oldest pending items.

<img src="images/pending_orders.png" alt="Pending MIS" width="100%">

### 7️⃣ Exceptions
Exception-first sheet: categories above the cancellation / return threshold, data-integrity counts for date errors, and items sold below cost.

<img src="images/exceptions_report.png" alt="Exceptions" width="100%">

### 8️⃣ Pivot, Slicers & Timeline
Net Revenue by category with status and distribution-centre slicers and a date timeline for quick ad-hoc slicing.

<img src="images/pivot.png" alt="Pivot" width="100%">

### 9️⃣ Checks
Seven reconciliations between the reports and the source data, ending in a single **ALL PASS** flag.

<img src="images/checks.png" alt="Checks" width="100%">


---

## 🔌 Power BI Version

Before the Excel build, the same project was completed in **Power BI**, connected to BigQuery. It answers the same business questions with a different tool, which makes it easy to compare how each one handles reporting.

| | **Power BI version** | **Excel version** |
|---|---|---|
| **Data source** | Google BigQuery connector (Import mode) | CSV exports from BigQuery, loaded with Power Query |
| **Logic** | 35+ DAX measures | `SUMIFS`, `COUNTIFS`, `XLOOKUP`, dynamic arrays |
| **Pages / sheets** | 7 report pages | 9+ sheets |
| **Interactivity** | Slicers, page navigator | Month dropdown, slicers, timeline, input cells |
| **Refresh** | Home → Refresh | Replace the 3 CSVs, then Data → Refresh All |
| **Latest day** | Calendar and ageing follow `TODAY()` / `UTCNOW()` | `Report_Date` follows `MAX(order_date)` |
| **Validation** | Matched against a direct BigQuery query | A Checks sheet with 7 reconciliations |
| **Link** | 🔗 [[powerbi-mis-executive-reporting-system]](https://github.com/shivanand-Mathapati-Analyst/powerbi-mis-executive-reporting-system) | You are here |

> The two versions were exported at different times (Power BI snapshot latest, Excel snapshot 19 Dec), and item statuses in the source change over time, so row counts and totals differ slightly. The business rules and KPI definitions are the same.

---

## 🌐 Data Source

| Item | Detail |
|---|---|
| Dataset | `bigquery-public-data.thelook_ecommerce` (Google Looker team, Google Cloud Marketplace) |
| Nature | **Synthetic**: a fictional clothing retailer, production-shaped, provided for testing and evaluation |
| Refresh | Updated regularly. Excel snapshot taken 19 Dec 2026 |
| Tables used | `order_items`, `products`, `distribution_centers`, plus `inventory_items` (joined at export for item cost) |
| Tables not used | `events` (about 2.4M clickstream rows), `users` and `orders` (customer and order IDs come from `order_items`) |

| Exported file | Rows |
|---|---:|
| order_items.csv | 180,829 |
| products.csv | 29,120 |
| distribution_centers.csv | 10 |

Item statuses: `Shipped`, `Complete`, `Processing`, `Cancelled`, `Returned`.

<details>
<summary><strong>Simplified example of the order_items export</strong></summary>

```sql
SELECT oi.order_id, oi.product_id, oi.status, oi.sale_price, inv.cost,
  FORMAT_TIMESTAMP('%Y-%m-%d %H:%M:%S', oi.created_at)   AS created_at,
  FORMAT_TIMESTAMP('%Y-%m-%d %H:%M:%S', oi.shipped_at)   AS shipped_at,
  FORMAT_TIMESTAMP('%Y-%m-%d %H:%M:%S', oi.delivered_at) AS delivered_at,
  FORMAT_TIMESTAMP('%Y-%m-%d %H:%M:%S', oi.returned_at)  AS returned_at
FROM `bigquery-public-data.thelook_ecommerce.order_items` AS oi
LEFT JOIN `bigquery-public-data.thelook_ecommerce.inventory_items` AS inv
  ON oi.inventory_item_id = inv.id
```
</details>

---

## 🗃️ Data Model


| Table | Type | Rows | Description |
|---|---|---:|---|
| **order_items** | Fact | 180,829 | One row per item: status, sale price, cost, timestamps, product, order |
| **products** | Dimension | 29,120 | Product name, category, brand, distribution centre key |
| **distribution_centers** | Dimension | 10 | DC name and location |
| **Control** | Helper | n/a | Month list, top 10 categories, DC totals and status counts that drive dropdowns and charts |

**Helper columns added to `order_items`:** `order_date`, `net_revenue`, `category`, `dc_name`, `days_in_processing`, `ageing_bucket`, `date_error_flag`.

**Named cell:** `Report_Date` (on Control) drives every period calculation.

**Design decision:** the item cost is joined to `order_items` **during the BigQuery export**, not with a lookup formula in Excel. An XLOOKUP across about 489K inventory rows froze the workbook, so the join moved upstream. The remaining lookups (category and DC) use binary-search XLOOKUP on sorted columns, which stays fast.

---

## 📏 Business Rules & Assumptions

The dataset has no targets, SLA rules or thresholds, so the following are **assumptions made for this project**. In a real engagement they would come from management.

| Rule | Definition |
|---|---|
| Net items / net revenue | Items with status `Shipped`, `Complete` or `Processing`; Cancelled and Returned are excluded |
| Cancellation rate | Cancelled items ÷ all items |
| Return rate | Returned items ÷ (Shipped + Complete + Returned) |
| Pending | Items with status `Processing` |
| SLA | A Processing item must ship within **3 days**; older items are SLA breaches |
| Target | Same period last year × (1 + growth); growth default **10%** (input cell) |
| Exception threshold | Category cancellation or return rate above **16%** (input cell, about 1 point above the company average) |
| Report date | `MAX(order_date)`; the dataset's timestamps run ahead of the calendar, so `TODAY()` is not used |
| Date ranges | `>=` first day of the period and `<` first day of the next period, so no extra day is counted |
| Currency | USD (assumed) |

---

## 🧮 Excel Formulas

A sample of the formulas used (names follow the workbook; click the triangles):

<details>
<summary><strong>📌 Core KPIs</strong></summary>

```excel
Report_Date      =MAX(order_items[order_date])

Net Revenue      =SUM(SUMIFS(order_items[sale_price],order_items[status],{"Shipped","Complete","Processing"},
                    order_items[order_date],Report_Date))

Pending Items    =COUNTIFS(order_items[status],"Processing")

Cancellation Rate =COUNTIFS(order_items[status],"Cancelled") / ROWS(order_items[status])

Avg Order Value  =IFERROR(Net_Revenue / Net_Orders, 0)
```

> Net orders use a unique count of `order_id` on net items; the exact helper is documented in the playbook.
</details>

<details>
<summary><strong>📅 Dates, Weeks and Months</strong></summary>

```excel
Last complete week start   =Report_Date-WEEKDAY(Report_Date,2)+1-7

12-week trend (start dates) =SEQUENCE(12,1,$B$3-77,7)        // 77 = 11 weeks x 7 days back from the latest week

Month list (newest first)  =SORT(UNIQUE(DATE(YEAR(order_items[order_date]),MONTH(order_items[order_date]),1)),,-1)

Monthly net revenue        =SUMIFS(order_items[net_revenue],
                              order_items[order_date],">="&B3,
                              order_items[order_date],"<"&DATE(YEAR(B3),MONTH(B3)+1,1))
```
</details>

<details>
<summary><strong>🎯 Target vs Actual</strong></summary>

```excel
Target             =Last_Year_Net_Revenue * (1 + Targets!$B$3)

Variance           =Net_Revenue - Target

Achievement %      =IFERROR(Net_Revenue / Target, 0)
```
</details>

<details>
<summary><strong>🔎 Lookups and Dynamic Arrays</strong></summary>

```excel
Category lookup (binary search, sorted key)
=XLOOKUP([@product_id], products[id], products[category], "Unknown", 0, 2)

Top 10 categories
=TAKE(SORTBY(UNIQUE(order_items[category]), category_totals, -1), 10)
```
</details>

<details>
<summary><strong>🚨 Exceptions</strong></summary>

```excel
Items sold below cost      =SUMPRODUCT(--(order_items[sale_price] < order_items[cost]))

Category above threshold   (conditional format rule)  =D6>Exceptions!$B$3

Date error flag            1 when shipped is before created, or delivered is before shipped
```
</details>

---

## 🔄 ETL / Data Cleaning

Data is loaded from CSV with **Power Query** and prepared in the workbook:

- Three CSVs loaded with explicit data types, so no column changes on import
- `order_date` built **in Power Query** from the raw timestamp text, instead of in a worksheet column
- `TRIM`, `CLEAN` and `PROPER` applied to text fields so names and categories group cleanly
- `days_in_processing` calculated against `Report_Date` and bucketed into **0-2, 3-5, 6-10, 11-30, 31-90, 91-365 days and over 1 year**
- `date_error_flag` added for items with an invalid date sequence: **35,544 items (19.66%)** flagged, not deleted, and counted on the Exceptions sheet
- Tested for items sold below cost using `sale_price` against `cost`: **0 found**
- Heavy sheets switched to **manual calculation** while filling formulas, then back to automatic, to keep the workbook responsive

---

## 🧱 Challenges Faced & How I Solved Them

These are the real problems met while cleaning the data and writing the formulas, and what fixed each one.

### 🧹 Data cleaning and loading

| # | Challenge | What happened | Fix |
|---|---|---|---|
| 1 | **No BigQuery connector in Excel** | Excel could not connect to BigQuery directly | Exported three CSVs and loaded them with Power Query |
| 2 | **Timestamps would not convert** | BigQuery `TIMESTAMP` values failed to convert cleanly | Formatted every timestamp as text with `FORMAT_TIMESTAMP` in the export, then converted to date in Power Query |
| 3 | **Date column glitch** | A date helper column showed strikethrough-style text and broke date filters | Built `order_date` in Power Query, not as a worksheet column |
| 4 | **Dataset dates run ahead of the calendar** | `TODAY()` made "today" fall outside the data | Created `Report_Date = MAX(order_date)` and used it everywhere |
| 5 | **Invalid date sequences** | 35,544 items (19.66%) shipped before they were created, or were delivered before they shipped | Flagged with `date_error_flag`, kept in the data and reported on the Exceptions sheet |
| 6 | **Indian-style number display** | Regional settings showed `1,80,829` and `$1,74,695.17` | Applied explicit custom formats such as `#,##0` and `$#,##0.00` |

### ⚡ Performance

| # | Challenge | What happened | Fix |
|---|---|---|---|
| 7 | **XLOOKUP froze Excel** | An exact-match XLOOKUP over about 489K inventory rows made the workbook unusable | Joined item cost during the BigQuery export, and used binary-search XLOOKUP (`search_mode 2`) on sorted columns for the rest |
| 8 | **Slow recalculation** | Filling thousands of formula rows triggered recalculation after every edit | Switched to manual calculation while filling, then back to automatic |

### 🧮 Writing formulas

| # | Challenge | What happened | Fix |
|---|---|---|---|
| 9 | **`#SPILL!` in Days_in_Processing** | The formula returned an array that could not spill inside a table column | Fixed the reference with `@` so each row returns one value |
| 10 | **`EOMONTH` returned `#VALUE!`** | `EOMONTH` does not accept a whole column or array of dates | Built month boundaries with `DATE(YEAR(x), MONTH(x)+1, 1)` |
| 11 | **Extra day in the monthly trend** | The trend used `<=` end date, which pulled in the first day of the next month and overstated revenue by $14,143.29 | Changed to `>=` first day and `<` first day of next month |
| 12 | **`SUMIFS` on a `FILTER` result** | The Top 5 products table returned `#VALUE!` because `SUMIFS` needs real ranges, not arrays | Pointed `SUMIFS` at the table columns and used the `FILTER` result only for the list of names |
| 13 | **Misplaced bracket in `LET` / `FILTER`** | A missing "(" closed `FILTER` early and broke the Top 5 formula | Rebuilt the formula step by step and recorded the rule in the playbook |
| 14 | **False "sold below cost" result** | The first test used `net_revenue`, which returned 45,316 items, and a `COUNTIFS` with a boolean array was invalid | Compared `sale_price` with `cost` using `SUMPRODUCT`, which returned the correct 0 |
| 15 | **Weekly range confusion** | The 12-week trend start was hard to explain: why `-77`? | Documented the logic: 11 weeks × 7 days back from the latest week start, so 12 weeks end on the latest |
| 16 | **Totals that did not match** | Category, DC and status totals needed to equal the KPI total | Added the Checks sheet so every mismatch is caught automatically |

---

## 🛠️ Tech Stack

| Tool | Purpose |
|---|---|
| **Google BigQuery** | Source data warehouse (public dataset) and SQL export with the cost join |
| **Microsoft Excel (Office 365)** | Reports, formulas, PivotTables, slicers, dashboard |
| **Power Query (M)** | Data loading, typing and cleaning |
| **Dynamic array functions** | `UNIQUE`, `SORT`, `SORTBY`, `FILTER`, `SEQUENCE`, `TAKE`, `HSTACK`, `LET` |
| **Power BI Desktop** | First version of the project: data model, 35+ DAX measures, 7 pages |

---

## 📁 Repository Structure

```
MIS-Executive-Reporting-System-Excel/
│
├── data/
│   ├── order_items.csv
│   ├── products.csv
│   └── distribution_centers.csv
├── excel/
│   └── MIS_Excel_Project.xlsx          # Excel workbook
├── images/                             
│   ├── dashboard01.png
│   ├── dashboard02.png
│   ├── daily_mis.png
│   ├── weekly_mis.png
│   ├── monthly_mis.png
│   ├── target_vs_actual.png
│   ├── pending_orders.png
│   ├── exceptions_reports.png
│   ├── pivot.png
│   └── checks.png
└── README.md
```

---

## 🧩 Business Problem

> **Business question:** *"Management needs one reporting layer to monitor daily performance, review weekly and monthly results, track performance against target, chase pending orders and see exceptions before they become problems."*

The workbook answers this with a daily flash, weekly and monthly reviews, a target-vs-actual engine, an ageing-based pending-order tracker, an exception sheet and a reconciliation sheet that proves the numbers.

---

## 📈 Key Findings (Summary)

*Report date 19 Dec 2026. Figures can move slightly between refreshes, because item statuses in this dataset change over time.*

- **Revenue:** net revenue is **$8,028,539** in total. **November 2026** reached **$378,857**, up **20.5%** on October and **123.7%** on November 2025
- **Margin:** gross margin for November was **$196,197 (51.8%)** on $182,660 of cost
- **Target:** against the assumed target (last year +10%), November achieved **203.4%**, a variance of +$192,574
- **Weekly:** the last complete week (7–13 Dec) delivered **$154,526**, up **62.3%** week on week, with an average order value of $71.34
- **Order mix:** that week had a **15.6%** cancellation rate and a **15.1%** return rate
- **Pending backlog:** **36,450** items are in Processing, worth **$2.16M**; **22,045 (about 60%) have been Processing for over a year**
- **Top performers:** Houston TX is top ($1,139,159) distribution centre and Outerwear & Coats is the top category ($967,815)
- **Category exceptions:** at a 16% threshold, **1 category** is above on cancellations (Sleep & Lounge) and **4 categories** are above on returns
- **Data integrity:** **35,544 items (19.66%)** have a date error, and **no item** was sold below its cost

---

## 🔍 Detailed Findings

### 🔴 Finding 1: A large, very old Processing backlog

| Ageing bucket | Pending items | Pending revenue |
|---|---:|---:|
| 0-2 days | 237 | $13,226.06 |
| 3-5 days | 732 | $42,092.66 |
| 6-10 days | 602 | $34,495.37 |
| 11-30 days | 1,207 | $73,932.23 |
| 31-90 days | 2,930 | $169,077.73 |
| 91-365 days | 8,697 | $530,111.95 |
| Over 1 year | 22,045 | $1,296,918.64 |
| **Total** | **36,450** | **$2,159,854.64** |

The oldest pending item (Order 46043) has been waiting **2,867 days**, about 7.9 years. In a real company this would be an urgent escalation. Here it is partly a characteristic of the synthetic data, but it shows how the Pending sheet works as a control report. The backlog is spread across all distribution centres (Memphis TN holds the most at 4,926 items) and categories (Intimates holds the most at 2,738).

### 🔴 Finding 2: Inconsistent dates in the source

**35,544 items (19.66%)** carry a date error, for example an item "shipped" before it was created. They are listed on the Exceptions sheet, and any dispatch-time KPI must exclude them or it would produce negative durations.

### 🔴 Finding 3: Return rates cluster just above the threshold

| Category | Return rate |
|---|---:|
| Maternity | 16.25% |
| Pants & Capris | 16.22% |
| Outerwear & Coats | 16.05% |
| Underwear | 16.05% |

Across all 26 categories, cancellation rates run from **14.19% to 16.05%** and return rates from **13.18% to 16.25%**. Every category sits close to the company average, so the 16% threshold flags only the clearest outliers: Sleep & Lounge on cancellations (16.05%) and the four categories above on returns.

### 🟡 Finding 4: Growth is unusually strong

November was 123.7% above the same month last year, and the last week was up 62.3%. This is a feature of the synthetic generator, where volumes grow steadily and timestamps run ahead of the calendar, so growth and target achievement should be read as demonstrations of the reports and not as a business forecast.

### 🟢 Finding 5: Pricing is clean

No item was sold below its inventory cost, so there are no negative-margin exceptions.

---

## ✅ Validation

The **Checks** sheet compares each report with the source data:

| # | Check | Result |
|---|---|---|
| 1 | Row count in the workbook equals the BigQuery count (180,829) | PASS |
| 2 | Daily: category total equals net revenue | PASS |
| 3 | Daily: distribution-centre total equals net revenue | PASS |
| 4 | Pending: bucket total equals pending items (36,450) | PASS |
| 5 | Monthly: last trend point equals the month's net revenue | PASS |
| 6 | Targets: category total equals the month total | PASS |
| 7 | Pivot grand total equals all net revenue ($8,028,539) | PASS |

All seven return **PASS**, and the result cell shows **ALL PASS** in green. Any failure turns it red.

Other cross-checks done while building:
- Weekly: the last point of the 12-week trend equals the weekly net revenue card
- Monthly: after the `<` next-month fix, October ($314,504.98) and November ($378,857.48) match the trend table
- Status counts for the day (34 / 57 / 44 / 26 / 82) add up to the 243 total items

---

## 💡 Recommendations

These are suggested actions based on the findings. Targets, SLA days and thresholds are the project's own assumptions.

| # | Recommendation | Finding addressed |
|---|---|---|
| 1 | Review the **22,045 items older than one year** in Processing: confirm whether they should be shipped, cancelled or closed, and assign an owner | Finding 1 |
| 2 | Set an **aged-order cut-off** (for example, escalate anything over 30 days) and review the Pending sheet weekly | Finding 1 |
| 3 | Add **date-sequence validation** at source (created ≤ shipped ≤ delivered) and exclude flagged records from dispatch-time KPIs | Finding 2 |
| 4 | Review return reasons for **Maternity, Pants & Capris, Outerwear & Coats and Underwear**, and the cancellation rate of **Sleep & Lounge** | Finding 3 |
| 5 | Read growth and target achievement with the synthetic-data caveat, and replace the assumed **10% growth target** with management-approved targets per category and distribution centre | Finding 4 |
| 6 | Keep **Net Revenue vs Target** and **Pending Items by age** as paired weekly KPIs, so volume growth and operational backlog are read together | Overall |
| 7 | Run a **daily refresh and a Checks review** before reports are sent | Validation |

---

## 🚧 Limitations

**Limitations**
- Synthetic data: absolute values are not real business results
- Targets, SLA days and thresholds are assumptions
- Data is loaded from CSV exports, so refresh is manual and not scheduled
- Past-month figures can shift between refreshes because item statuses change
- The date inconsistencies have not been traced to a root cause
- Excel handles this volume (180K rows) well, but would need Power Pivot or a database beyond a few million rows

---

## 🔗 Related Projects

### 🛒 MIS Executive Reporting System: theLook eCommerce

| Project | Tool | Link |
|---|---|---|
| 📊 MIS Executive Reporting System | Power BI | [powerbi-mis-executive-reporting-system](https://github.com/shivanand-Mathapati-Analyst/powerbi-mis-executive-reporting-system) |
| 📗 MIS Executive Reporting System | Excel | You are here |

### 📦 Superstore Sales Analysis: Sample Superstore dataset

| Project | Tool | Link |
|---|---|---|
| 📊 Superstore Sales Analysis | Power BI | [powerbi-sales-analysis-project](https://github.com/shivanand-Mathapati-Analyst/powerbi-sales-analysis-project) |
| 📗 Superstore Sales Analysis | Excel | [excel-superstore-sales-analysis](https://github.com/shivanand-Mathapati-Analyst/excel-superstore-sales-analysis) |
| 🗄️ Superstore Sales Analysis | SQL Server | [sql-superstore-sales-analysis](https://github.com/shivanand-Mathapati-Analyst/sql-superstore-sales-analysis) |

### 🛒 Customer Segmentation (RFM Analysis): UK Online Retail dataset

| Project | Tool | Link |
|---|---|---|
| 📗 Customer Segmentation Analysis | Excel | [excel-customer-segmentation-analysis](https://github.com/shivanand-Mathapati-Analyst/excel-customer-segmentation-analysis) |
| 📊 Customer Segmentation Analysis | Power BI | [powerbi-customer-segmentation-analysis](https://github.com/shivanand-Mathapati-Analyst/powerbi-customer-segmentation-analysis) |
| 🗄️ Customer Segmentation Analysis | SQL Server | [sql-customer-segmentation-analysis](https://github.com/shivanand-Mathapati-Analyst/sql-customer-segmentation-analysis) |

### 👥 HR Analytics: Employee Attrition, Workforce & Compensation Analysis

| Project | Tool | Link |
|---|---|---|
| 👥 HR Analytics: Attrition, Workforce & Compensation | SQL Server + Power BI | [hr-analytics-attrition-sql-powerbi](https://github.com/shivanand-Mathapati-Analyst/hr-attrition-analytics-sql-powerbi) |

---

## 👤 Author

**Shivanand S Mathapati**

- 💼 LinkedIn: [shivanand-s-mathapati](https://www.linkedin.com/in/shivanand-s-mathapati/)
- ✉️ Email: shivanandmathapati350@gmail.com
- 🐙 GitHub: [shivanand-Mathapati-Analyst](https://github.com/shivanand-Mathapati-Analyst)

---

## 📄 License

This project is licensed under the **MIT License**. You are free to use the report structure and formula patterns for your own learning or portfolio projects. See [LICENSE](LICENSE) for details.

---

<div align="center">

⭐ **If you found this project useful, consider giving it a star!** ⭐

</div>
