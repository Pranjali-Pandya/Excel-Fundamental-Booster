# Superstore Retail Sales Analysis & Interactive Dashboard (`Exam_Completed_2.xlsx`)

## Overview
This workbook contains an end-to-end retail sales data analysis, visualization, and interactive reporting model built on 9,800 Superstore transaction records. All original data cleaning, Pivot Tables, and lookup/logical formulas have been preserved and expanded with conditional formatting, charts, a dynamic dashboard, and full workbook documentation.

---

## Workbook Structure & Tab Guide

| Tab Order | Sheet Name | Purpose & Key Contents |
| :--- | :--- | :--- |
| **1** | `Documentation` | Workbook overview, tab organization guide, naming conventions, formatting standards, and user instructions. |
| **2** | `Dashboard` | Interactive executive dashboard featuring a Region dropdown filter (`C5`), 4 dynamic KPI cards, 4 dynamic summary tables, and 4 linked charts. |
| **3** | `Cleaned_data` | 9,800 cleaned and standardized retail order records (`A1:R9801`) formatted with currency (`$#,##0.00`), standard dates (`YYYY-MM-DD`), and conditional formatting on high-value sales ($\ge \$1,000$). |
| **4** | `Pivot_Analysis` | Multi-dimensional Pivot Tables summarizing Sales across Category, Region, Customer Segment, and Order Date (Years/Quarters/Months), paired with Column, Bar, and Pie charts. |
| **5** | `Formula_Analysis` | Product lookup and classification model (`A1:F11`) utilizing `VLOOKUP`, `INDEX-MATCH`, `IF`, and Nested `IF` formulas with traffic-light conditional formatting and data bars. |

---

## Summary of Completed Tasks

### 1. Data Cleaning & Preparation (`Cleaned_data`)
* Removed duplicate records and handled missing values across 9,800 line items.
* Standardized `Order Date` and `Ship Date` formats (`YYYY-MM-DD`) and formatted `Sales` as currency (`$#,##0.00`).

### 2. Pivot Table Analysis (`Pivot_Analysis`)
* **Category Summary:** Total sales breakdown across *Furniture*, *Office Supplies*, and *Technology*.
* **Regional Summary:** Sales distribution across *West*, *East*, *Central*, and *South*.
* **Segment Summary:** Revenue contribution by *Consumer*, *Corporate*, and *Home Office*.
* **Time-Series Analysis:** Multi-year sales breakdown from 2015 to 2018.

### 3. Advanced Formulas (`Formula_Analysis`)
* **`VLOOKUP` & `INDEX-MATCH`:** Dynamically retrieves `Product Name`, `Category`, and `Sales` using `Product ID`.
* **`IF` Condition (`Sales-Status(IF)`):** Classifies orders into `High Sales` or `Low Sales` against a threshold.
* **`Nested IF` (`Sales Level(Nested-IF)`):** Categorizes transaction performance into `High`, `Medium`, and `Low` tiers.

### 4. Data Visualization & Conditional Formatting
* **Conditional Formatting:**
  * `Formula_Analysis!E2:E11` & `F2:F11`: Color-coded status rules (Green for High, Amber for Medium, Red for Low).
  * `Formula_Analysis!D2:D11`: Blue gradient data bars to compare relative sales magnitudes.
  * `Cleaned_data!R2:R9801`: Highlighted high-value transactions ($\ge \$1,000$) in green.
* **Charts:** Added Clustered Bar, Clustered Column, Line, and Pie charts across `Pivot_Analysis` and `Dashboard`.

### 5. Interactive Dashboard (`Dashboard`)
* **Dynamic Filter (`C5`):** Data-validated dropdown (`All`, `West`, `East`, `Central`, `South`) controlling the entire dashboard.
* **KPI Cards:** Real-time `SUMIFS` / `COUNTIFS` metrics for **Total Sales**, **Total Line Items**, **Avg Revenue / Item**, and **Top Category Sales**.
* **Dynamic Summary Tables & Charts:** Automatic recalculation across Category Performance, Yearly Sales Trend (2015–2018), Customer Segment Breakdown, and Ship Mode Performance.

---

## Naming & Formatting Conventions
* **Sheet Names:** Written in `Title_Case` with underscores and no spaces (`Cleaned_data`, `Pivot_Analysis`, `Formula_Analysis`).
* **Calculated Columns:** Labeled with the underlying function in parentheses for clarity (e.g., `Sales-Status(IF)`, `Sales Level(Nested-IF)`).
* **Number Formatting:**
  * Currency: `$#,##0.00`
  * Counts / Integers: `#,##0`
  * Percentages: `0.0%`
  * Dates: `YYYY-MM-DD`

---

## How to Use & Maintain This Workbook
1. **Filter the Dashboard:** Open the `Dashboard` tab, select cell **`C5`**, and choose any region (`All`, `West`, `East`, `Central`, `South`) from the dropdown menu to update all KPIs, tables, and charts automatically.
2. **Add Optional Pivot Slicers:** On `Pivot_Analysis`, click any Pivot Table $\rightarrow$ **PivotTable Analyze** $\rightarrow$ **Insert Slicer** (e.g., *Region*, *Category*, *Segment*) or **Insert Timeline** (*Order Date*), link them via **Report Connections**, and move them onto `Dashboard`.
3. **Refresh Data:** If new rows are added to `Cleaned_data`, press **`Ctrl + Alt + F5`** (or go to **Data** $\rightarrow$ **Refresh All**) to update all Pivot Tables and visuals.
