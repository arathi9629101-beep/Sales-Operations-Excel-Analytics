# Sales-Operations-Excel-Analytics
End-to-end Excel Sales Operations Analytics assessment covering multi-sheet lookups, data quality diagnostics, conditional aggregation, PivotTables, and advanced dynamic formulas across 2,000+ retail order records.

# Sales Operations Analytics – Excel Minor Project

## 📌 Project Overview

Sales Operations Analytics is a Data Analytics minor project focused on analyzing retail sales performance, data quality anomalies, regional revenue distribution, and sales representative target attainment across 6 Indian cities using Microsoft Excel.

The project analyzes a multi-sheet relational Excel workbook (`13548664-Excel_Minor_Project.xlsx`) containing 2,000 order records, 300 customer profiles, 60 product SKUs, 30 sales representatives, and a 12-month sales target matrix. All 30 business questions across Lookup Functions (Q1), Data Cleaning & Quality Diagnostics (Q2), Conditional Aggregation (Q3), PivotTables (Q4), and Advanced Formulas (Q5) are dynamically solved using formula-driven helper columns, PivotTables, and non-destructive auditing formulas.

## 🎯 Objectives

- Build dynamic cross-sheet lookup architectures (`VLOOKUP`, `INDEX/MATCH`, two-way matrix lookups, chained lookups, approximate slab matching, and self-joins)
- Audit raw operational datasets for duplicates, whitespace, case inconsistencies, orphaned foreign keys, discontinued SKUs, and high-discount cancellation patterns without modifying source columns
- Compute multi-condition revenue, order volume, average order value (AOV), and target attainment tiers (`Below`, `On Track`, `Exceeds`) across customer segments and demographics
- Construct 2D PivotTables with `% of Row Total` distributions, quarterly date groupings, and custom `profit_margin` calculated fields
- Execute advanced ranking, cumulative running totals, regional product rankings, and multi-condition maximums

## 🔍 Key Analytical Areas & Excel Patterns

- **Section Q1 – Lookup Functions (Q1.1–Q1.8):** Single-key `VLOOKUP`, left-lookup `INDEX/MATCH`, two-way `INDEX/MATCH/MATCH` on the `Targets` matrix, multi-hop product category chains, approximate-match discount slab classification, string concatenation, and self-joins on `Sales_Reps` for `team_lead_id` mapping
- **Section Q2 – Data Cleaning & Quality Diagnostics (Q2.1–Q2.6):** Non-destructive quality auditing using `SUMPRODUCT`, `COUNTIF/COUNTIFS`, `LEN(TRIM())`, and `ISNA(MATCH())`—identifying 20 duplicate `order_id` values, 15 names with leading/trailing whitespace, 6 standardized cities, 30 missing `customer_id` references, 174 orders for discontinued SKUs, and 58 high-discount (`>20%`) cancelled orders
- **Section Q3 – Conditional Aggregation (Q3.1–Q3.6):** Multi-criteria `SUMIFS`, `COUNTIFS`, and array `AVERAGE(IF())` aggregations across Q3 Mumbai revenue (`₹12,17,239.01`), high-discount completed orders (`723`), Corporate Electronics AOV (`₹13,981.40`), Top 3 rep combined revenue (`₹33,42,678.55`), `R015` Nov-24 target attainment (`Below`), and Corporate 30–40 age-band revenue (`₹9,82,568.40`)
- **Section Q4 – PivotTables & Calculated Fields (Q4.1–Q4.5):** 2D regional/category intersections (`South × Electronics`: `₹13,14,107.39`), peak single monthly rep revenue (`₹2,16,421.52`), `% of Row Total` revenue shares (`North Apparel`: `14.02%`), quarterly revenue groupings (`Q4 2024`: `₹64,59,442.98`), and a custom `profit_margin` calculated field (`Delhi`: `45.97%`)
- **Section Q5 – Advanced Analytics (Q5.1–Q5.5):** Rep revenue ranking (`Rank #7`: `Amit Singh`), cumulative Jan–Aug 2024 revenue (`₹1,80,50,689.60`), West region product ranking (`#2`: `Smart Watch`), Top 5 rep concatenation, and conditional `MAXIFS` (`Bengaluru Grocery`: `₹22,134.00`)

## 🛠️ Technologies Used

- Microsoft Excel (Office 365 / Excel 2021+)
- Lookup & Reference Functions (`VLOOKUP`, `INDEX`, `MATCH`, `CHOOSE`/`TRANSPOSE`)
- Aggregation & Array Functions (`SUMIFS`, `COUNTIFS`, `AVERAGE`, `LARGE`, `MMULT`, `SUMPRODUCT`, `MAXIFS`)
- PivotTables, Date Grouping, `% of Row Total`, and Calculated Fields
- Data Auditing & Text Functions (`TRIM`, `LEN`, `TEXT`, `IFERROR`, `ISNA`)

## ⚙️ How It Works

1. Preserve the original raw columns across all 5 source tabs (`Orders`, `Customers`, `Products`, `Sales_Reps`, `Targets`) without direct edits.
2. Add non-destructive helper columns (`category`, `unit_cost`, `is_active`, `segment`, `cust_age`, `sales_region`, `order_month`) to the right of `Orders` (`Columns L:R`) and `total_revenue` on `Sales_Reps` (`Column F`).
3. Populate dynamic formulas across all 30 yellow answer cells in `Q1_Lookups`, `Q2_Cleaning`, `Q3_Aggregation`, `Q4_Pivot`, and `Q5_Advanced`.
4. Build and link PivotTable views on `Pivot_Scratch` to drive the 2D breakdowns, `% of Row Total` metrics, quarterly rollups, and `profit_margin` calculated field.

## 📂 Project File

`13548664-Excel_Minor_Project.xlsx`

This Excel workbook contains the 5 raw data sheets, helper columns, `Pivot_Scratch` PivotTable workspace, and all 5 completed question tabs (`Q1_Lookups` through `Q5_Advanced`) with dynamic formulas.

## 📊 Expected Output

The workbook generates dynamic summary metrics and PivotTable views covering:

- Cross-sheet customer, product, sales rep, target, and discount-tier lookups (`Q1.1–Q1.8`)
- Data quality audit counts for duplicate IDs, whitespace errors, case-standardized cities, broken foreign keys, discontinued SKUs, and promo-abuse flags (`Q2.1–Q2.6`)
- Filtered revenue, order counts, average order values, Top 3 rep earnings, and target attainment classifications (`Q3.1–Q3.6`)
- Regional/category PivotTable matrices, peak monthly rep totals, row-percentage shares, Q4 revenue rollups, and Delhi profit margins (`Q4.1–Q4.5`)
- Sales rep leaderboard rankings, cumulative YTD revenue, regional top products, Top 5 rep summaries, and city-category order maximums (`Q5.1–Q5.5`)

## 🚀 How to Run

1. Download or clone this repository.
2. Open `13548664-Excel_Minor_Project.xlsx` in Microsoft Excel (Excel 2019 / 2021 / Microsoft 365 recommended for full array and `MAXIFS` support).
3. Review the dynamic formulas in Column E (`Your Answer`) across `Q1_Lookups`, `Q2_Cleaning`, `Q3_Aggregation`, `Q4_Pivot`, and `Q5_Advanced`, along with the PivotTable on `Pivot_Scratch`.
