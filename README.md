# Supply Chain & SLA Adherence MIS Dashboard (Excel)

An interactive **Management Information System (MIS) Dashboard** built in **Microsoft Excel** on **180,519 supply chain order records** from the DataCo Smart Supply Chain dataset. Designed to track delivery SLA adherence, spot shipping-mode bottlenecks, and support fast leadership decisions without slowing down Excel.

## Business Problem
With over 180,000 rows of raw operational and sales data, pasting records directly into an Excel sheet causes slow formulas, bloated files, and frequent crashes. Management needed a lightweight, refreshable report to answer three key questions:
1. What percentage of orders are delivered **On-Time** vs. **SLA Breached**?
2. Which **shipping modes** are missing their delivery SLAs the most?
3. How do **order volume, sales, and market performance** trend across years?

## Key Insights Uncovered
- **Total Orders Analyzed:** 180,519 orders (Total Sales: 3,67,84,735)
- **Overall SLA Performance:** Only **42.72%** On-Time vs. **57.28%** SLA Breached
- **Critical Bottleneck by Shipping Mode:**
  - **First Class:** 100.00% SLA Breached (0.00% On-Time)
  - **Second Class:** 79.73% SLA Breached (20.27% On-Time)
  - **Same Day:** 47.83% SLA Breached (52.17% On-Time)
  - **Standard Class:** 39.77% SLA Breached (60.23% On-Time)

## Tools & Excel Features Used
- **Power Query (ETL):** Selected 19 reporting columns from 50+ raw fields, resolved US/India date-locale parsing errors (`Date.FromText` with `"en-US"`), and engineered two custom KPI columns (`Delivery Variance Days` and `SLA Status`).
- **Excel Data Model:** Loaded 180,519 rows as a compressed connection (*Only Create Connection → Add to Data Model*) to keep the workbook fast and easily refreshable.
- **PivotTables & PivotCharts:** Built 4 PivotTables and 3 visuals — a **100% Stacked Bar** chart for Shipping Mode SLA %, a **Dual-Axis Combo** chart (Sales bars + Orders line) for Year-over-Year trends, and a **Clustered Column** chart for Market performance.
- **Bulletproof KPI Cards (`XLOOKUP`):** Linked 4 dynamic KPI cards (`Total Orders`, `On-Time Delivery %`, `SLA Breached %`, `Total Sales`) using `XLOOKUP` with a `0` fallback so rows collapsing under slicer filters never break the dashboard.
- **Interactive Slicers:** Added cross-connected slicers for **Market**, **Shipping Mode**, and **Order Date (Year)** linked to all 4 PivotTables.

## Technical Challenge Solved
When filtering for **First Class** shipping, zero orders were On-Time, which caused the PivotTable to collapse the `On-Time` row and shift `SLA Breached` into the wrong cell—showing incorrect percentages on direct cell-linked KPI cards. Similarly, selecting a single year shifted the `Grand Total` row in the Sales PivotTable. Replacing direct cell links with `XLOOKUP` lookup formulas eliminated row-shift errors across every slicer combination.

## Files Included
- `Supply_Chain_MIS_Dashboard.xlsx` — Complete interactive dashboard (`Dashboard` and `Pivot_Analysis` sheets)
- `screenshots/dashboard_preview.png` — Preview screenshot of the dashboard

## Dataset Source
- [DataCo Smart Supply Chain for Big Data Analysis (Kaggle)](https://www.kaggle.com/datasets/alinoranianesfahani/dataco-smart-supply-chain-for-big-data-analysis)
