# Excel Sales Dashboard

A formula-driven Microsoft Excel dashboard with genuine native PivotTables, analysing one year of sample sales data: headline KPIs, monthly trend, regional and category performance, and business insights.

> **Fictional demonstration data:** Every record in this project is synthetic and generated for learning. No real company, customer, or private data is used, and the results must not be presented as real business performance.

## Overview

This project combines Ahmed Saeed's BBA background and advanced Excel skills into a practical business-analytics portfolio piece. The workbook contains 1,316 fictional orders across 12 months of 2026, five Pakistani regions, four sales channels, three product categories, and twelve products. All KPIs and summary tables are live Excel formulas linked to the underlying data, so the dashboard updates when the data changes. The workbook also contains two real, refreshable PivotTables on the **PivotTables** sheet (Region × Category, and Channel) built on the same data.

Headline results from the demonstration data:

- Total revenue: **PKR 38,483,254**
- Total profit: **PKR 14,774,221** (38.4% margin)
- Orders: **1,316** · Units sold: **6,014**
- Average order value: **PKR 29,243**
- Leading region: **Punjab** (34.4% of revenue)
- Leading category: **Electronics** (47.8% of revenue)
- Hero product: **Ergonomic Office Chair** (PKR 7,243,978 revenue)

## Problem it solves

Businesses collect sales records but often cannot quickly answer: How much did we earn? Which regions, categories, products, and channels drive performance? How is revenue trending, and what should we do next? This workbook turns raw order rows into a clear dashboard, structured analysis tables, and recommendations supported by the numbers.

## Features

- **Dashboard sheet** with six live KPI cards: total revenue, total profit, orders, units sold, average order value, and profit margin
- Interactive **Focus Region** dropdown (data validation) with live region revenue, profit, and revenue-share formulas
- Charts for monthly revenue trend, revenue by region, and revenue by category
- **Data sheet** as a structured Excel Table (`SalesData`) with filters, frozen panes, formatted currency, and formula columns for revenue, cost, profit, and margin
- **Analysis sheet** with formula-driven summary tables using `SUMIFS`, `COUNTIFS`, and related functions: monthly trend with growth %, plus region, category, product, and channel performance with margin and revenue share
- **PivotTables sheet** with two genuine native PivotTables sharing one pivot cache over `Data!$A$1:$N$1317`: (1) Region > Category rows with Sum of Revenue and Sum of Profit, subtotals and grand total (PKR 38,483,254 revenue / PKR 14,774,221 profit); (2) Channel rows with Sum of Revenue, Sum of Profit, and Count of Order ID (1,316 orders). Both refresh from the Data sheet and support dragging in other fields (Product, City, Date...)
- Conditional formatting (data bars, colour scales, low-margin highlighting)
- **Insights sheet** with business insights and recommendations calculated from the actual dataset
- Print-ready page setup (landscape, fit-to-page, print titles)
- Reproducible data generation script with a fixed random seed

## Technologies used

- Microsoft Excel (structured Tables, formulas, native PivotTables, charts, data validation, conditional formatting)
- Compatible with LibreOffice Calc (verified by recalculation, PDF rendering, and PivotTable refresh after a source-data change)
- Python with openpyxl for reproducible workbook generation (`scripts/build_workbook.py`); because openpyxl cannot create PivotTables, the script injects the native pivot cache/table XML parts into the workbook package after saving

## Download the workbook

**[Download excel-sales-dashboard.xlsx](https://github.com/ahmedsaeedofficial01/excel-sales-dashboard/raw/main/excel-sales-dashboard.xlsx)** — open it in Microsoft Excel or LibreOffice Calc and start with the README sheet inside the workbook. The sample dataset is also available as [`data/sample-sales-data.csv`](data/sample-sales-data.csv).

## Key formulas

Every headline number is a live formula over the structured `SalesData` table — nothing is hard-coded:

| Measure | How it is calculated |
| --- | --- |
| Revenue (per order) | `Units Sold × Unit Price` |
| Profit (per order) | `Revenue − (Units Sold × Unit Cost)` |
| Total revenue / profit / units | `SUM` over the matching `SalesData` column |
| Orders | `COUNTA` of order IDs in `SalesData` |
| Average order value | `Total Revenue ÷ Orders` |
| Profit margin | `Total Profit ÷ Total Revenue` |
| Region / category / product / channel summaries | `SUMIFS` and `COUNTIFS` filtered on the selected dimension |
| Monthly growth % | `(This Month Revenue − Last Month Revenue) ÷ Last Month Revenue` |
| Focus Region revenue share | `SUMIFS(Revenue, Region, Focus Region) ÷ Total Revenue` |

Click any KPI or summary cell and read its formula in the formula bar to audit it.

## Interactive region selector

The yellow **Focus Region** dropdown on the Dashboard uses data validation plus live `SUMIFS` formulas. Selecting a region instantly updates its revenue, profit, orders, and share of total revenue. Actual values from the fictional dataset:

| Focus Region | Revenue (PKR) | Profit (PKR) | Orders | Revenue share |
| --- | ---: | ---: | ---: | ---: |
| Punjab | 13,241,482 | 5,068,487 | 445 | 34.4% |
| Sindh | 10,307,620 | 3,966,268 | 345 | 26.8% |
| Islamabad Capital Territory | 5,763,286 | 2,174,497 | 177 | 15.0% |
| Khyber Pakhtunkhwa | 5,638,916 | 2,168,280 | 215 | 14.7% |
| Balochistan | 3,531,950 | 1,396,689 | 134 | 9.2% |

These are synthetic demonstration results, not real business performance.

## Screenshot

![Excel Sales Dashboard](assets/dashboard.png)

## Setup

No installation is required beyond a spreadsheet application.

1. Download or clone this repository.
2. Open `excel-sales-dashboard.xlsx` in Microsoft Excel or LibreOffice Calc.
3. Start with the **README** sheet inside the workbook, then explore the **Dashboard**.

To regenerate the dataset and workbook from source (optional):

```bash
python scripts/build_workbook.py
```

This requires Python 3 and `openpyxl`. The fixed seed (`20261226`) reproduces the same fictional dataset, and the script also rebuilds the native PivotTable cache/table parts, so no manual PivotTable setup is needed after regeneration.

To verify the workbook still matches its documented claims (sheet names, 1,316 orders, revenue/profit totals recomputed from the raw columns, live formulas, and the two native PivotTable parts):

```bash
python3 scripts/validate_workbook.py
```

## How to use

- Read the KPI cards and charts on the **Dashboard**, then change the yellow **Focus Region** cell to inspect a region.
- Filter and sort the **Data** table; add new rows inside the table and the formula columns, filters, KPIs, and summaries extend automatically.
- Check any value on the **Analysis** sheet and read its formula in the formula bar to see exactly how it is calculated.
- Explore the **PivotTables** sheet: these are genuine native PivotTables, not static tables. After changing any value on the Data sheet, right-click a PivotTable and choose **Refresh** (Excel: **PivotTable Analyze → Refresh** or **Data → Refresh All**; LibreOffice Calc: right-click → **Refresh**). The pivot cache is also set to refresh on load. Drag fields such as Product or City into Rows/Columns to explore further. If you add orders beyond row 1317, extend the source first via **PivotTable Analyze → Change Data Source**. The Dashboard/Analysis summaries remain formula-driven and update automatically without a refresh.
- Read the **Insights** sheet for the evidence and recommendation behind each headline finding.

## Project structure

```text
excel-sales-dashboard/
├── excel-sales-dashboard.xlsx   # Dashboard workbook (6 sheets, incl. native PivotTables)
├── README.md
├── LICENSE
├── .gitignore
├── assets/
│   └── dashboard.png            # Dashboard screenshot
├── data/
│   └── sample-sales-data.csv    # Fictional demonstration dataset
└── scripts/
    ├── build_workbook.py        # Reproducible data + workbook generator
    └── validate_workbook.py     # Checks workbook against documented totals
```

## Sample data

`data/sample-sales-data.csv` contains the same fictional records as the workbook's Data sheet: order ID, date, region, city, channel, category, product, units, unit price, unit cost, revenue, cost, profit, and margin. Prices are illustrative in Pakistani rupees (PKR). The data was generated with a deterministic seed for reproducibility and contains no real or confidential information.

## What I learned

- Designing a dashboard around the questions a business actually asks
- Building KPIs and summaries with `SUMIFS`/`COUNTIFS` instead of hard-coded values
- Structuring raw data as an Excel Table so formulas and filters scale with new rows
- Building genuine native PivotTables (pivot cache + table definitions) and verifying they refresh when the source data changes
- Using data validation and conditional formatting to make a workbook interactive and readable
- Turning numbers into clear insights and recommendations
- Verifying a workbook by recalculating it in a second application and checking totals against the source data

## Limitations and future improvements

- The dataset is fictional and simplified; real analysis would need data cleaning, returns/refunds handling, and cost definitions agreed with the business
- Add slicers/timeline controls for the PivotTables as an additional exploration view
- Add year-on-year comparison once a second year of data exists
- Add forecasting for the seasonal trend and a target-vs-actual view
- Connect the workbook to a live data source instead of a static table

## AI assistance disclosure

Developed with AI assistance. Ahmed defined the requirements, project scope, and honesty rules (fictional data clearly labelled), and the implementation was tested by recalculating the workbook, verifying KPI and PivotTable totals against the source dataset, rendering it in LibreOffice Calc, and refreshing the PivotTables after a test change to the source data.

## License

This project is licensed under the MIT License. See the [LICENSE](LICENSE) file for details.
