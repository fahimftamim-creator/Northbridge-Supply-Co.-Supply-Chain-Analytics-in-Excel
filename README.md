# Northbridge Supply Co. — Supply Chain Analytics in Excel

An end-to-end Excel analytics project on a fictional US distributor, covering **formulas, PivotTables, Power Query, Power Pivot and DAX**.

> **Scenario:** Northbridge Supply Co. ships home, office, electronics, packaging and cleaning products from **5 warehouses** to **160 business customers**, buying from **10 international suppliers**. As the new operations analyst, the goal is to answer three questions for leadership:
>
> 1. **Why do deliveries run late?**
> 2. **Which suppliers are the problem?**
> 3. **Where does margin come from?**

The data is synthetic but modelled on real distribution operations: seasonality, uneven supplier reliability, cross-region shipping delays, cancellations and returns, and the messy exports a real ERP system produces. Orders cover **2024–2025**, with **2026 Q1** held back as a Power Query refresh test. All money is in USD.

---

## Repository contents

| File | What it is |
|---|---|
| `SupplyChain_Practice.xlsx` | The practice pack: `START_HERE` (scenario, business rules, data dictionary), a `Tasks` sheet with 40+ graded tasks, and clean source tables |
| `basic_analysis_using_formula_and_pivot_tablse.xlsx` | Worked solution for **Stages 1–2**: Excel formulas, dynamic arrays, PivotTables, slicers and a dashboard |
| `advanced_analysis_using_power_query_and_power_pivot.xlsx` | Worked solution for **Stages 3–4**: Power Query cleaning, Data Model, DAX measures and a final analysis sheet |
| `README.txt` | Original quick-start notes from the practice pack |

> ⚠️ **Spoiler warning:** the two `*_analysis_*` workbooks are worked solutions. If you want to use this as a practice pack, attempt the tasks in `SupplyChain_Practice.xlsx` first.

> **Not included in this repo:** the `PowerQuery_Raw/` folder (8 quarterly CSV exports), `Refresh_Test/orders_2026_Q1.csv`, and `Answer_Key.xlsx`. The Power Query stage reads from `PowerQuery_Raw/`, so add that folder if you want to re-run Stage 3 from scratch.

---

## Dataset

The data model is a classic star schema, with `Orders` as the fact table.

| Table | Rows | Description |
|---|---|---|
| `tblOrders` | 14,914 lines (7,794 distinct orders) | Order lines with dates, quantity, price, discount and `Status` (Delivered / Returned / Cancelled). `OrderID` + `LineNo` is unique |
| `tblProducts` | 40 | 5 categories, `SupplierID`, `UnitCost`, `ListPrice` |
| `tblSuppliers` | 10 | Country, `QuotedLeadTimeDays`, payment terms |
| `tblCustomers` | 160 | Segment (Retail / Wholesale / E-commerce) and Region |
| `tblWarehouses` | 5 | Newark, Atlanta, Chicago, Los Angeles, Dallas |
| `tblInventory` | 200 | On-hand stock and reorder point per product × warehouse at 31-Dec-2025 |
| `Calendar` | 731 days | Date table for 2024–2025 (used in the Data Model) |

### Business rules (applied consistently across every file)

| Metric | Definition |
|---|---|
| **Revenue** | `Quantity × UnitPrice × (1 − Discount)`, **Delivered lines only** |
| **Gross margin** | Revenue − `Quantity × UnitCost`, Delivered lines only |
| **Delay days** | `DeliveryDate − PromisedDate`; a line is **late** if delay > 0 |
| **On-time %** | On-time lines ÷ lines that have a `DeliveryDate` |
| **Cancelled lines** | No `ShipDate` and no `DeliveryDate`. Returned lines *do* have dates |
| **Time reporting** | Year and month always come from `OrderDate` |

---

## Learning path

The pack is organised into five stages. Tasks are tracked in the `Tasks` sheet, each with a difficulty level and skill tags.

| Stage | Focus | Key skills | Tasks |
|---|---|---|---|
| **1. Formulas** | Revenue, delays, on-time %, margin, top customers, supplier scorecard, inventory risk | `XLOOKUP`, `COUNTIFS`, `AVERAGEIFS`, `SUMIFS`, `LET`, `UNIQUE` / `SORT` / `FILTER`, text and date functions | F01–F11 |
| **2. PivotTables** | Revenue trends, margin by category, late-rate heatmap, cross-region impact, dashboard | Calculated fields, Top N filters, conditional formatting, PivotCharts, slicers | P00–P06 |
| **3. Power Query** | Combine and clean 8 messy quarterly CSVs | Folder query, append, data types and locale, trim/clean, remove duplicates, merges, M custom columns, Group By, refresh | Q01–Q08 |
| **4. Power Pivot & DAX** | Data Model, relationships, measures | `CALCULATE`, `FILTER`, `DISTINCTCOUNT`, `DIVIDE`, `SAMEPERIODLASTYEAR`, `TOTALYTD`, `RANKX`, Pareto analysis | D01–D09 |
| **5. Capstone** | One workbook, end to end | Power Query → Data Model → DAX → dashboard → recommendations | CAP |

---

## What each solution workbook contains

### `basic_analysis_using_formula_and_pivot_tablse.xlsx`
- **Orders** — calculated columns (line revenue, status, helper fields) and a KPI block: lost revenue from cancellations and returns, distinct orders, lines per order, on-time / late / early delivery %
- **Top 10's** — dynamic Top 10 customers by revenue and a supplier scorecard (on-time % and average delay)
- **Inventory** — `AvgDailyDemand`, `DaysofCover` and an `AtRisk` flag comparing cover against supplier lead time
- **Pivot Table** — 5 PivotTables: revenue by year and month, margin by category, late rates and more
- **Dashboard** — PivotCharts with slicers

### `advanced_analysis_using_power_query_and_power_pivot.xlsx`
- **Quaterly_Report** — the 8 quarterly CSVs appended into a single query (≈16,100 raw rows before cleaning)
- **supplier_monthly_summary** — a Group By query on supplier × month (lines, delivered revenue, late lines)
- **Calender** — date table for time intelligence
- **tbl\* tables** — the cleaned tables loaded to the Data Model
- **final analysis** — DAX-driven PivotTables: revenue, cost, margin %, YoY %, orders and lines per order, on-time % by ship mode, average delay by warehouse, supplier scorecard, and cancel/return rates by customer

---

## Key findings

Figures below are calculated from the clean `Orders` data and reconcile with the `final analysis` sheet.

### Financial headline

| Metric | Value |
|---|---|
| Delivered revenue (2024–2025) | **$3,849,085** |
| Total cost | $2,530,241 |
| Gross margin | **$1,318,844 (34.3%)** |
| Revenue 2024 → 2025 | $1.75M → $2.10M (**+20%**) |
| Order status mix | 13,941 Delivered · 428 Returned · 545 Cancelled |

### Delivery performance

- **Overall on-time delivery is 78.2%.**
- **Ship mode:** Same Day is best at 85.9%; Standard Class is worst at 77.2%.
- **Cross-region shipping hurts badly:** lines shipped from a warehouse outside the customer's region are on time **54.5%** of the time, versus **81.5%** for in-region lines.
- **Supplier reliability varies widely:** on-time rates range from 63.5% (Dhaka Apparel & Home) to 85.7% (Toronto Paper & Pack). Shenzhen BrightTech has the most late lines in absolute terms (695) and is also the largest supplier by revenue ($1.04M).
- **Warehouses:** Los Angeles and Newark have the most late lines (814 and 773); average delay on late lines is roughly 2.1–2.2 days everywhere, so the difference is in *how often* deliveries are late rather than how late.

### Margin

| Category | Margin % | Gross margin $ |
|---|---|---|
| Cleaning & Janitorial | 36.9% | $177K |
| Home & Kitchen | 36.6% | $482K |
| Packaging & Shipping | 34.2% | $141K |
| Electronics Accessories | 31.7% | $338K |
| Office Supplies | 31.4% | $181K |

Home & Kitchen drives the most margin dollars; Cleaning & Janitorial has the best rate.

---

## Recommendations for leadership

1. **Reduce cross-region fulfilment.** A 27-point on-time gap (54.5% vs 81.5%) is the clearest delivery problem in the data. Review inventory placement so customers are served from their home-region warehouse.
2. **Put the weakest suppliers on a performance plan.** Dhaka Apparel & Home (63.5%) and Gujarat Home Goods (69.6%) are well below the 78% average. Shenzhen BrightTech and Hanoi Textile Works combine below-average reliability with high volume, so improving them has the biggest absolute effect on late lines.
3. **Protect margin where it is earned.** Prioritise stock and service levels for Home & Kitchen and Cleaning & Janitorial; review pricing and cost on Office Supplies and Electronics Accessories, where margin trails by about 5 points.

---

## How to use this project

**Requirements:** Excel for Windows or Microsoft 365 with Power Query and Power Pivot. Several formulas use dynamic arrays and `XLOOKUP`, so Excel 2016/2019 will not support everything. The Data Model and DAX features are not available in Excel for Mac in all versions.

1. Open `SupplyChain_Practice.xlsx` and read `START_HERE` (scenario, business rules, data dictionary).
2. Work through the `Tasks` sheet in order, typing answers into the yellow cells.
3. For **Stage 3**, point Power Query at your `PowerQuery_Raw` folder: *Data → Get Data → From File → From Folder*.
4. Test the refresh (Task Q08) by dropping `orders_2026_Q1.csv` into that folder and choosing *Refresh All* without editing any query.
5. Compare your results with the solution workbooks.

---

## Skills demonstrated

`Excel formulas` · `Dynamic arrays` · `PivotTables & PivotCharts` · `Slicers & dashboards` · `Power Query (M)` · `Data cleaning` · `Power Pivot Data Model` · `DAX` · `Time intelligence` · `Supply chain KPIs` (on-time %, delay, days of cover, margin)

---

## License and data note

All data is **synthetic** and generated for learning purposes. Company, customer and supplier names are fictional and any resemblance to real businesses is coincidental.
