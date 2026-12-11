# 🍕 Pizza Sales Dashboard (Excel)

An interactive Excel dashboard that analyses one year (2015) of pizza orders: revenue, order volume, best/worst sellers, category and size mix, and ordering patterns by month and weekday. Built with an Excel Table, a shared PivotCache, 10 PivotTables, native charts, slicers and a timeline.

<img width="1072" height="424" alt="Pizza Sales Dashboard" src="https://github.com/user-attachments/assets/b939b707-7d64-426e-9760-dd002a0820a2" />


---

## 📌 Table of Contents
1. [Project Overview](#-project-overview)
2. [Dataset](#-dataset)
3. [Tools & Skills](#-tools--skills)
4. [Stage 1 – Data Cleaning & Preparation](#-stage-1--data-cleaning--preparation)
5. [Stage 2 – Data Modelling (Table → PivotCache → PivotTables)](#-stage-2--data-modelling)
6. [Stage 3 – PivotTables (Analysis Layer)](#-stage-3--pivottables-analysis-layer)
7. [Stage 4 – Dashboard Build](#-stage-4--dashboard-build)
8. [Key Insights](#-key-insights)
9. [Known Limitations & Next Steps](#-known-limitations--next-steps)
10. [Repository Structure](#-repository-structure)
11. [How to Use](#-how-to-use)

---

## 🎯 Project Overview

**Business questions answered**

- How much revenue, how many orders, how many units and how many customers did the pizzeria have in 2015?
- Which pizza categories and sizes drive the most revenue?
- Which pizzas are the top 5 and bottom 5 sellers?
- In which months and on which weekdays do orders peak or drop?

**Headline KPIs**

| KPI | Value |
|---|---|
| Total Sales | **$8,436.05** |
| Total Orders | **499** |
| Total Quantity | **511** |
| Total Customers (rows counted) | **499** |

---

## 🗂 Dataset

- **Sheet:** `Data` (Excel Table named `Table1`) – 499 rows × 14 columns
- **Period:** 01‑Jan‑2015 → 28‑Dec‑2015
- **Grain:** one row = one order line

| Column | Description |
|---|---|
| `order_id (رقم الطلب)` | Unique order number |
| `pizza_id (رقم البيتزا)` | Pizza SKU (89 distinct, e.g. `classic_dlx_m`) |
| `Customer Name (اسم العميل)` | Customer name |
| `quantity (الكمية)` | Units ordered (1–4) |
| `month` | Month name (calculated column) |
| `order_date` | Order date |
| `WeekDay` | Day of week |
| `order_time (وقت الطلب)` | Time of order |
| `unit_price (سعر الوحدة)` | Price per unit ($9.75 – $25.50) |
| `Sales` | Revenue = unit price × quantity (calculated column) |
| `pizza_size` | S / M / L / XL |
| `pizza_category (فئة البيتزا)` | Classic / Chicken / Supreme / Veggie |
| `pizza_ingredients (مكونات البيتزا)` | Ingredient list |
| `pizza_name (اسم البيتزا)` | Pizza name (32 distinct) |

> The dataset uses **bilingual (English + Arabic) column headers**, which are preserved in the model and in the PivotTable field names.

---

## 🛠 Tools & Skills

- **Microsoft Excel** – Tables, structured references, calculated columns
- **PivotTables & PivotCharts** – 10 PivotTables on one shared cache
- **Slicers & Timeline** – interactive filtering
- **Excel charts** – pie, doughnut, line, column, bar
- **Dashboard design** – KPI cards, card layout, colour highlighting

---

## 🧹 Stage 1 – Data Cleaning & Preparation

The raw order data was prepared and validated before any analysis. Checks were run on the final `Data` sheet:

| Step | What was done / verified | Result |
|---|---|---|
| 1. Convert range to Excel Table | Data converted to `Table1` so formulas, PivotTables and charts expand automatically with new rows | ✅ |
| 2. Column structure | Kept ID, customer, product, date/time, price and quantity fields in one flat, tidy table (one row per order line) | ✅ |
| 3. Missing values | Checked every column for blanks/nulls | **0 missing values** |
| 4. Duplicates | Checked for duplicate rows and duplicate `order_id` | **0 duplicates** |
| 5. Whitespace / text consistency | Checked text columns for leading/trailing spaces and inconsistent labels (sizes S/M/L/XL, 4 categories) | Clean |
| 6. Data types | `order_date` → Date, `order_time` → Time, `unit_price` → Currency/Number, `quantity` → Integer, text fields → Text | ✅ |
| 7. Date range | Validated all dates fall within 2015 (01‑Jan → 28‑Dec) | ✅ |
| 8. Derived column – `month` | `=TEXT([@[order_date]],"mmmm")` to give a readable month name for analysis | ✅ |
| 9. Derived column – `WeekDay` | Day name derived from `order_date` (validated 100% consistent with the date) | ✅ |
| 10. Derived column – `Sales` | `=[@[unit_price (سعر الوحدة)]]*[@[quantity (الكمية)]]` | ✅ |
| 11. Reconciliation | Sum of `Sales` = **8,436.05** and sum of `quantity` = **511**, matching the PivotTable grand totals | ✅ |

---

## 🧱 Stage 2 – Data Modelling

The model is intentionally simple and lightweight – a **single flat fact table** (no lookup tables are needed for this dataset):

```
                      ┌──────────────────────────┐
   Data sheet  ─────► │  Table1 (Excel Table)    │
   (499 orders)       │  + calculated columns    │
                      │  month · WeekDay · Sales │
                      └────────────┬─────────────┘
                                   │  one shared PivotCache
                                   ▼
                 ┌─────────────────────────────────────┐
                 │   10 PivotTables  (sheet: pivot)    │
                 └────────────┬────────────────────────┘
                              │  GETPIVOTDATA / PivotCharts
                              ▼
                 ┌─────────────────────────────────────┐
                 │  dashboard sheet                    │
                 │  KPIs · 6 charts · 2 slicers · timeline │
                 └─────────────────────────────────────┘
```

**Modelling decisions**

- `Table1` is the **single source of truth**; every PivotTable reads from the same PivotCache, so a refresh updates the whole report.
- Measures are built from calculated columns (`Sales`) and PivotTable value-field settings (**Sum** of Sales / Quantity, **Count** of `order_id` / customers), and each KPI card is renamed (e.g. *total sales*, *total quantity*) for clean display.
- The **slicers** (`pizza_category`, `pizza_size`) and the **timeline** (`order_date`) are connected to the PivotTables, so one click filters every chart on the dashboard.

---

## 📊 Stage 3 – PivotTables (Analysis Layer)

All PivotTables live on the `pivot` sheet and feed the dashboard.

<img width="1075" height="352" alt="pivot tables" src="https://github.com/user-attachments/assets/9b26c4ec-9f4e-43dd-bba7-4ba8b8c62726" />


| # | PivotTable | Rows | Values | Used for |
|---|---|---|---|---|
| 1 | Sales by category | `pizza_category` | Sum of `Sales` | Pie chart *Total Sales by Category* |
| 2 | Orders by month | `month` | Count of `order_id` | Line chart *Monthly Order Value Peaks* |
| 3 | Total sales | – | Sum of `Sales` | KPI card **Total Sales** |
| 4 | Total quantity | – | Sum of `quantity` | KPI card **Total Quantity** |
| 5 | Total orders | – | Count of `order_id` | KPI card **Total Orders** |
| 6 | Total customers | – | Count of `Customer Name` | KPI card **Total no. of Customers** |
| 7 | Sales by size | `pizza_size` | Sum of `Sales` | Doughnut chart *Total Sales by Pizza Size* |
| 8 | Orders by weekday | `WeekDay` | Count of `order_id` | Column chart *Total Orders by Days* |
| 9 | Top 5 pizzas | `pizza_name` (Top 10 filter → Top 5) | Sum of `Sales` | Bar chart *Top 5 selling Pizza* |
| 10 | Bottom 5 pizzas | `pizza_name` (Top 10 filter → Bottom 5) | Sum of `Sales` | Bar chart *Bottom 5 selling Pizza* |

---

## 🖥 Stage 4 – Dashboard Build

<img width="1072" height="424" alt="Pizza Sales Dashboard" src="https://github.com/user-attachments/assets/6aedae13-d08b-40e8-a144-2370c8ed3129" />


1. **Layout** – a dark-grey title banner (*Pizza Sales Dashboard*) over a KPI strip, then a grid of rounded light-grey chart cards, with the filter panel on the right.
2. **KPI cards** – four icon cards (Total Sales, Total Orders, Total Quantity, Total Customers) linked to the PivotTables with `GETPIVOTDATA`, e.g. `=GETPIVOTDATA("Sales",pivot!$A$11)`, so they always reflect the current filter state.
3. **Charts** (6 PivotCharts):
   - 🥧 **Total Sales by Category** – pie
   - 📈 **Monthly Order Value Peaks** – line with markers and data labels; peak months highlighted
   - 🍩 **Total Sales by Pizza Size** – doughnut
   - 📊 **Total Orders by Days** – column chart; **Friday highlighted** as the busiest day
   - 🏆 **Top 5 selling Pizza** – horizontal bar (title in orange)
   - ⚠️ **Bottom 5 selling Pizza** – horizontal bar (title in red)
4. **Interactivity** – a filter panel with **slicers** for `pizza_category` and `pizza_size` and a **timeline** for `order_date` (quarters), all linked to every PivotTable.
5. **Formatting** – gridlines and headings hidden, consistent blue palette, data labels on charts, highlighted data points for the key takeaways.

---

## 💡 Key Insights

- 💰 **Revenue:** $8,436.05 from 499 orders and 511 units.
- 🥬 **Veggie** is the top category (**28%**, $2,365.25), followed by **Classic** (27%, $2,274.75), **Supreme** (24%, $2,052.05) and **Chicken** (21%, $1,744.00).
- 📅 **Seasonality:** orders are lowest in Feb–Mar–Apr (30–34/month), peak in **June (54)**, stay high through summer, and dip again in November (34).
- 🗓 **Weekdays:** **Friday is the busiest day (91 orders)**; **Wednesday is the slowest (48)**.
- 🏆 **Top 5 pizzas (by sales):** Classic Deluxe ($459), Four Cheese ($433), Thai Chicken ($429), Greek ($402), Barbecue Chicken ($384).
- ⚠️ **Bottom 5 pizzas (by sales):** Brie Carre ($47), Spinach Supreme ($75), Chicken Alfredo ($88), Pepperoni ($123), Calabrese ($167) – candidates for menu review or promotion.
- 📏 **Size mix:** Large pizzas generate the most revenue ($4,004.50), then Medium ($2,262.25), Small ($1,888.80) and XL ($280.50).

---

## ⚠️ Known Limitations & Next Steps

- **Customers KPI** counts rows of the customer-name field (499), not distinct customers (the data contains **466 distinct names**). A *Distinct Count* needs the Excel Data Model (Power Pivot) – a good next step.
- **Pizza Size doughnut** currently shows a single "Total 100%" slice because its source PivotTable has no `pizza_size` in Rows; adding the field gives the L / M / S / XL split listed above.
- *Monthly Order Value Peaks* plots the **number of orders** per month, not order value – consider renaming the chart or switching to Sum of Sales.
- Possible extensions: Power Query for repeatable cleaning, a Data Model with Calendar/Product dimensions, DAX measures (distinct customers, average order value, MoM growth), and an hourly heat-map from `order_time`.

---

## 📁 Repository Structure

```
Pizza-Sales-Dashboard-Excel/
├── Pizza_Sales_Dashboard.xlsx      # workbook: pivot · Data · dashboard sheets
├── README.md
└── images/
    ├── Pizza_Sales_Dashboard.png   # dashboard screenshot
    └── pivot_tables.png            # PivotTables screenshot
```

## ▶️ How to Use

1. Download `Pizza_Sales_Dashboard.xlsx` and open it in desktop Excel (slicers/timeline need Excel 2013+).
2. Go to the **dashboard** sheet and use the slicers (category, size) and the timeline (order date) to filter.
3. To refresh after adding rows to `Data`: **Data → Refresh All**.

---

⭐ If you found this project useful, feel free to star the repo!
