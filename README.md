# Superstore Sales & Profit Intelligence Dashboard (Excel)

An end-to-end Microsoft Excel data analysis and interactive dashboard project built on the **Sample - Superstore** dataset (`9,994` records, `21` original fields). The workbook covers Power Query ingestion, data cleaning, dynamic Excel Tables, multi-dimensional Pivot Tables, advanced lookup/nested formulas, conditional formatting, and an interactive executive dashboard.

---

## Project Objectives

* Import and standardize raw CSV data using **Power Query** with locale-aware date parsing.
* Clean and structure the dataset into a dynamic Excel Table (`SuperstoreData`) with calculated business columns.
* Summarize sales, profit, order volume, and product performance across multiple **Pivot Tables**.
* Build an interactive **Order Lookup Tool** and KPI validation checks using advanced Excel formulas.
* Design an executive-ready **Interactive Dashboard** driven by dynamic KPI cards, Pivot Charts, Slicers, and a Timeline.

---

## Workbook Structure

| Sheet Name | Purpose & Contents |
| :--- | :--- |
| **`Documentation`** | Project overview, sheet directory, data cleaning log, naming conventions, and user guide. |
| **`Dashboard`** | Interactive executive view featuring 4 dynamic KPI cards (Total Sales, Total Profit, Total Orders, Avg Discount), 4 Pivot Charts, 3 Slicers (`Region`, `Category`, `Segment`), and an `Order Date` Timeline. |
| **`Formula_Analysis`** | Interactive Order Lookup tool and formula showcase (`VLOOKUP`, `INDEX-MATCH`, `IFERROR`, `SUMIFS`, `ROUND` + `AVERAGEIFS`). |
| **`Pivot 1` & `Pivot 2`** | Summary Pivot Tables powering all visuals and KPIs (`pvt_SalesByCategory`, `pvt_SalesByRegion`, `pvt_MonthlyTrend`, `pvt_Top10Products`, `pvt_SegmentByCategory`, `pvt_ShipMode`, `pvt_KPIs`). |
| **`Clean data`** | Working dataset formatted as Excel Table `SuperstoreData` with standardized data types, calculated columns, and conditional formatting. |
| **`Raw Data`** | Original untouched Power Query import preserved as a backup. |

---

## Key Technical Highlights

### 1. Data Ingestion & Cleaning
* **Power Query Import:** Loaded `Sample - Superstore.csv` using `1252: Western European (Windows)` encoding to preserve special characters in product names.
* **Locale Date Conversion:** Standardized `Order Date` and `Ship Date` using `English (United States)` locale to prevent `MM/DD/YYYY` vs. `DD/MM/YYYY` parsing errors.
* **Data Quality Checks:** Verified `0` exact row duplicates and `0` missing/blank cells across all `9,994` records.
* **Formatting:** Applied Currency (`$`) to `Sales` and `Profit`, Percentage (`%`) to `Discount`, 5-digit Zip Code (`00000`) to `Postal Code`, and Short Date to date fields.

### 2. Feature Engineering & Advanced Formulas
Added calculated columns directly to the `SuperstoreData` table:
* **`Profit Status`** *(Nested `IF`)*: Classifies orders as `Profitable`, `Loss`, or `Break-even`.
* **`Shipping Days`** *(Date Arithmetic)*: Calculates delivery lead time (`Ship Date - Order Date`).
* **`Discount Tier`** *(Nested `IF`)*: Segments orders into `No Discount`, `Low Discount` ($\le 20\%$), and `High Discount` ($> 20\%$).
* **`Order_Flag`** *(`IF` + `AND`)*: Flags high-value profitable orders (`Sales >= 500` and `Profit > 0`) as `Star Order`.

Built an interactive lookup & target-tracking block on `Formula_Analysis`:
* **`VLOOKUP`** to retrieve `Customer Name` by `Order ID`.
* **`INDEX-MATCH`** and **`IFERROR` + `INDEX-MATCH`** to safely pull `Sales` and `Profit` with `"Order Not Found"` error handling.
* **`IF` + `SUMIFS`** to evaluate regional sales against target thresholds.
* **`ROUND` + `AVERAGEIFS`** to compute rounded average profit for specific Region + Category combinations.

### 3. Data Visualization & Interactivity
* **Conditional Formatting:** Red highlights for negative `Profit` values on `Clean data`, Data Bars on `pvt_Top10Products`, and a Green-Yellow-Red heatmap on `pvt_SegmentByCategory`.
* **Charts:** Combo Chart (`Sales & Orders by Category`), Doughnut Chart (`Sales Share by Region`), Line Chart (`Monthly Sales Trend`), and Horizontal Bar Chart (`Top 10 Products by Sales`).
* **Global Filtering:** All 3 Slicers and the `Order Date` Timeline are connected via **Report Connections** to every Pivot Table and KPI card on the dashboard.

---

## How to Use

1. Download and open **`Yash_ExcelDashboard.xlsx`** in Microsoft Excel (Desktop recommended for full Slicer/Timeline interactivity).
2. Navigate to the **`Dashboard`** tab and click any **Region**, **Category**, or **Segment** slicer button (hold `Ctrl` for multi-select).
3. Drag the **`Order Date` Timeline** handles to filter by year, quarter, or month.
4. Click the **Clear Filter** icon (funnel with a red `X`) on any slicer or timeline to reset the view.
5. To test the lookup tool, go to **`Formula_Analysis`** and enter any valid `Order ID` (e.g., `CA-2016-152156`) in cell **`B2`**.
6. If new rows are added to **`Clean data`**, go to **Data → Refresh All** to update all Pivot Tables, KPI cards, and charts automatically.

---

## Tools & Skills Used

* **Microsoft Excel** (Power Query, Excel Tables, Pivot Tables, Pivot Charts, Slicers, Timelines, Conditional Formatting, Advanced Formulas)

---

## Author

**Yash Ramesh Shimpi**  
*Aspiring Data Analyst | Excel • SQL • Python • Power BI*
