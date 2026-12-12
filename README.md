# Saudi Delivery Company — Mini ERP & BI Dashboard

A small but complete data model for a last-mile delivery company, built in Excel and designed to be reported on in Power BI: orders, cash-on-delivery, revenue, expenses, fuel, vehicle maintenance, driver settlements, invoices and a general ledger.

The point of the project was the reporting layer: get 12 linked tables into a shape where a manager can answer "are we profitable, and where does the money go?" in one screen.

## Screenshots

The dashboard, rendered in the browser from the same dataset:

![Dashboard](docs/screenshots/fastreach-dashboard.jpg)

The Power BI report — driver performance against delivery success:

![Power BI](docs/screenshots/powerbi-driver-performance.jpg)

## What is in here

| Folder | Contents |
|---|---|
| `excel/` | Two workbooks: `_Pro` (18 sheets, the full model) and `_Mobile` (a lighter version) |
| `powerbi/` | `FASTREACH_PowerBI_Build_Spec.txt` (page-by-page visual spec), `FASTREACH_DAX_Measures.dax` (the full measure library, ready to paste), `FASTREACH_PowerQuery_Load.pq` (typed Power Query load scripts), `FASTREACH_PowerBI_Theme.json` (report theme), `BUILD_GUIDE_AR.md` (step-by-step build guide in Arabic) |
| `dashboard/` | `FASTREACH_Dashboard.html` — the dashboard as one self-contained file: eight pages of KPIs and charts, no server, no internet. `build_dashboard.py` regenerates it from the workbook |

## The data model

18 sheets in the Pro workbook: a `HOME` page, a `README`, an `Executive_Dashboard`, a `Data_Dictionary`, and twelve tables —

| Table | Rows | What it holds |
|---|---|---|
| Orders | 1,200 | Every delivery: customer, driver, vehicle, city, status, times |
| Revenue | 1,329 | What each order billed |
| COD | 823 | Cash on delivery collected, and what is still pending |
| Expenses | 300 | Operating costs by category |
| Fuel | 200 | Fuel spend per vehicle |
| Maintenance | 120 | Vehicle service records |
| Journal_Entries | 1,050 | Double-entry ledger behind the financials |
| Invoices | 90 | Customer invoices |
| Driver_Settlements | — | What each driver owes and is owed |
| Customers / Drivers / Vehicles / Accounts | 10 / 20 / — / — | The dimension tables |

## The measures

`powerbi/DAX.txt` holds the DAX for total orders, delivered orders, success rate, revenue, expenses, net profit, profit margin, COD collected versus pending, average delivery time, and the driver and city rankings.

## A note on the data

The dataset is generated demo data, not a real company's books. The dashboard is honest about what that data shows — including a negative margin — because the point of the exercise is the model and the reporting, not a flattering screenshot.

## Reproducing the numbers

`analysis/analyze.py` reads the workbook with pandas and recomputes every KPI on the dashboard, so the figures are checkable rather than only visible in a screenshot.

```bash
python3 analysis/analyze.py
```

It writes `analysis/output/kpis.json`, three ranking CSVs (city, driver, expense category) and a monthly orders chart.

### One finding worth knowing

The script checks the numbers against each other, and they do not fully reconcile. The `Revenue` sheet posts **delivery fees only** (22,590 SAR across 1,329 rows), while the order value sits separately in `Orders` (322,400 SAR across 1,200 orders) and is never posted to Revenue. Operating costs in `Expenses` total 865,688 SAR, dominated by salaries.

So the margin on the dashboard, -3732%, is fees minus all operating costs. Counting order value as revenue instead gives -168%. Either way the demo dataset spends far more than it earns: it was generated to exercise the model and the reporting, not to describe a solvent company.

That is a property of the demo data, not of the model. Point the same measures at real ledgers and the reporting layer works as designed. It is written down here rather than quietly fixed, because a report nobody has reconciled is the thing that gets you into trouble.

## Opening it

- **Dashboard (one click):** double-click `dashboard/FASTREACH_Dashboard.html`. Every KPI and chart is already rendered inside the file, computed from the workbook by `build_dashboard.py`; it needs no server, no internet and no Power BI. Tabs across the top: Executive overview, Orders & operations, Driver performance, Fleet, Finance, COD, Customers.
- **Power BI:** open `excel/Saudi_Delivery_Mini_ERP_Pro.xlsx` in Power BI Desktop and follow `powerbi/BUILD_GUIDE_AR.md` (Arabic, numbered, about fifteen minutes). It walks through the load, the typed Power Query scripts, the Calendar table, the eighteen relationships, pasting the measures from `FASTREACH_DAX_Measures.dax`, importing `FASTREACH_PowerBI_Theme.json`, and the page layout in `FASTREACH_PowerBI_Build_Spec.txt`. It ends with the expected numbers to check against: 1,200 orders, 780 delivered, 22,589.60 revenue, 865,688 expenses, 84,740 pending COD, 41.7 minutes average delivery.
- **Excel:** the `_Pro` workbook has a `HOME` sheet and an `Executive_Dashboard` sheet with live formulas.
