# Excel Portfolio

Three hands-on Excel projects covering business reporting, data cleaning and teaching. Everything is built with live formulas, so every number recalculates when the inputs change.

> All datasets are **synthetic** (randomly generated for demonstration). No real company or personal data is used.

## Projects

| # | Project | Focus | File |
|---|---------|-------|------|
| 1 | [Sales Performance Dashboard](#1-sales-performance-dashboard) | Reporting, charts, conditional aggregation | [`Project1_Sales_Dashboard.xlsx`](01-sales-dashboard/Project1_Sales_Dashboard.xlsx) |
| 2 | [Customer Data Cleaning](#2-customer-data-cleaning) | Data prep, text and date functions, lookups | [`Project2_Data_Cleaning.xlsx`](02-data-cleaning/Project2_Data_Cleaning.xlsx) |
| 3 | [Gradebook & Formula Lab](#3-gradebook--formula-lab) | Teaching resource, logic, lookups, ranking | [`Project3_Gradebook_Formula_Lab.xlsx`](03-gradebook-formula-lab/Project3_Gradebook_Formula_Lab.xlsx) |

---

## 1. Sales Performance Dashboard

A one-page dashboard built on 300 orders across 5 Kenyan regions, 4 product categories and 12 products (2025).

![Sales dashboard](01-sales-dashboard/screenshots/dashboard.png)

**What it shows**
- KPI cards: total revenue, orders, units sold, average order value
- Revenue and units by region, category, month and product, with share % and product rankings
- Four charts: revenue by region, category share, monthly trend, revenue by product
- A Notes sheet with auto-generated insights (top region, top category, best month, top product)

**Skills demonstrated:** `SUMIFS`, `COUNTA`, `RANK`, `INDEX`/`MATCH`, `TEXT`, `MONTH`, helper columns, absolute and relative references, data bars, colour scales, charts, filters, freeze panes.

**Try it:** open the `Sales_Data` sheet and change a unit price. The dashboard and charts update. The Notes sheet also has step-by-step instructions to build a PivotTable on the same data.

---

## 2. Customer Data Cleaning

A messy customer export (118 rows) cleaned using formulas only, with a before/after summary.

![Cleaning summary](02-data-cleaning/screenshots/summary.png)

**Problems fixed**
- Extra spaces and inconsistent capitalisation in names
- Phone numbers in five different formats, standardised to `+254XXXXXXXXX`
- County spelled many ways (`Nbi`, `nairobi`, `NAIROBI `), mapped through a lookup table
- Dates stored as text in two formats, converted to real dates
- Amounts stored as text (`KES 1,200`, ` 1,500 `), converted to numbers
- Mixed-case and blank emails
- 12 duplicate customers flagged, plus rows needing review (missing email, unknown county)

**Result:** duplicates overstated revenue by **KES 19,400 (about 10.7%)**. Cleaning them gives the correct total.

**Skills demonstrated:** `TRIM`, `PROPER`, `LOWER`, `SUBSTITUTE`, `LEFT`/`MID`/`RIGHT`, `DATE`, `VALUE`, `INDEX`/`MATCH`, `IFERROR`, `COUNTIF`, `SUMIFS`, conditional formatting.

The `Steps_Log` sheet lists each issue, the formula used and the equivalent Power Query step.

---

## 3. Gradebook & Formula Lab

A teaching resource: a gradebook for 30 students and a lab that explains common Excel formulas one by one.

![Formula Lab](03-gradebook-formula-lab/screenshots/formula-lab.png)

**Gradebook**
- Editable assessment weights, pass mark and grade bands on the `Assumptions` sheet
- Weighted score, grade, unique rank and pass/fail per student
- Class summary with averages, highest/lowest, pass rate, grade distribution chart and a top-5 list

**Formula Lab**
- 22 live formulas, each shown as text, with its result and a plain-English explanation
- Groups: lookups (`INDEX`/`MATCH`, `VLOOKUP`, two-way lookup, approximate match), conditional maths (`SUMIFS`, `COUNTIFS`, `AVERAGEIFS`, `MAXIFS`, `SUMPRODUCT`), logic (`IF`, nested `IF`, `IFS`, `AND`/`OR`), text, and dates
- 3 Excel 365 functions to try yourself: `XLOOKUP`, `FILTER`, `UNIQUE` + `SORT`

**Suggested lesson:** trace one student by hand, change a weight on `Assumptions`, then work through the Formula Lab top to bottom.

---

## Skills summary

Formulas and functions · lookups · conditional aggregation · text and date handling · data cleaning · dashboards and charts · conditional formatting · documentation of assumptions · teaching and explaining formulas

## How to use

1. Download or clone this repository.
2. Open any `.xlsx` file in Microsoft Excel (or LibreOffice Calc).
3. Blue cells are editable inputs. Everything else is calculated.

## Repository structure

```
ms-excel/
├── README.md
├── 01-sales-dashboard/
│   ├── Project1_Sales_Dashboard.xlsx
├── 02-data-cleaning/
│   ├── Project2_Data_Cleaning.xlsx
└── 03-gradebook-formula-lab/
    ├── Project3_Gradebook_Formula_Lab.xlsx
```
