# Inventory & Warehouse Management Dashboard (Excel + Power BI)

Interactive inventory analytics portfolio project built using **Microsoft Excel**, **Power Query**, and **Microsoft Power BI** to monitor stock availability, stock movement, supplier contribution, low-stock alerts, and stock-out trends.

![Inventory Analytics Dashboard Preview](docs/dashboard_preview.png)

## Folder Structure

```text
Inventory-Warehouse-Management-Dashboard/
├── README.md
├── .gitignore
├── docs/
│   ├── dashboard_preview.png
│   ├── Inventory_Analytics_PowerBI_Report.pdf
│   └── Project_Report.docx
├── excel/
│   └── Inventory_Excel_Data.xlsx
└── powerbi/
    └── Inventory_Analytics_Dashboard.pbix
```

## Objectives
* Present key inventory KPIs in a clear executive dashboard format.
* Track **Total Stock**, **Total Stock In**, **Total Stock Out**, and **Low Stock Count**.
* Compare **Closing Stock** across products and suppliers.
* Monitor **Stock-Out trends** over time using sales dates.
* Enable interactive filtering by **Product Name** and **Supplier Name**.

## Tools & Concepts Used
* **Microsoft Excel:** Data entry, Excel Table conversion, Pivot Tables, Charts, Conditional Formatting, and formulas:
  * **Closing Stock:** `=Opening Stock + Stock In - Stock Out` (`=C2+D2-E2`)
  * **Low Stock Alert:** `=IF(F2<G2,"LOW STOCK","AVAILABLE")`
* **Power Query:** Removed blank rows and duplicate Product IDs, converted numeric fields to Whole Number type, and verified Sales Date formatting.
* **Microsoft Power BI:** KPI cards, Clustered Column Chart, Pie Chart, Line Chart with date hierarchy, Slicers, and Q&A visual.
* **DAX Measures:**
  ```dax
  Total Stock = SUM('Raw data'[Closing Stock])
  Total Stock In = SUM('Raw data'[Stock In])
  Total Stock Out = SUM('Raw data'[Stock Out])
  Low Stock Count = COUNTROWS(FILTER('Raw data', 'Raw data'[Closing Stock] < 'Raw data'[Reorder Level]))
  ```
* **Inventory & TallyPrime Concepts:** Opening Stock, Stock In (Purchase Voucher), Stock Out (Sales Voucher), Closing Stock, Reorder Level, Stock Groups, and FIFO (First In First Out).

## Author
**Hasim** — B.Com (General), B.S. Abdur Rahman Crescent Institute of Science and Technology, Chennai, India.
