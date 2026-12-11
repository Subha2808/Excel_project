<div align="center">

# 📊 Sales Revenue Dashboard with KPI Tracker

**An interactive, automated Excel dashboard that turns 500 raw order records into live KPIs, charts and business insights.**

![Excel](https://img.shields.io/badge/Microsoft%20Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![VBA](https://img.shields.io/badge/VBA-Macros-blue?style=for-the-badge)
![Status](https://img.shields.io/badge/Status-Completed-success?style=for-the-badge)
![Duration](https://img.shields.io/badge/Duration-4%20Days-orange?style=for-the-badge)

</div>

---

## 📑 Table of Contents

- [Project Overview](#-project-overview)
- [Key Results](#-key-results-2026-sample-data)
- [Dashboard Preview](#-dashboard-preview)
- [Features](#-features)
- [Workbook Structure](#-workbook-structure)
- [Dataset Description](#-dataset-description)
- [Tools & Technologies](#-tools--technologies)
- [Formulas Used](#-formulas-used)
- [VBA Automation](#-vba-automation)
- [How to Use](#-how-to-use)
- [Repository Structure](#-repository-structure)
- [Assumptions](#-assumptions)
- [Learning Outcomes](#-learning-outcomes)
- [Author](#-author)

---

## 🎯 Project Overview

This project is an **interactive sales analytics solution built entirely in Microsoft Excel**. It tracks **sales revenue, profit and targets** for a company across:

| Dimension     | Count |
|---------------|:-----:|
| Regions       |   4   |
| Categories    |   4   |
| Products      |  12   |
| Salespeople   |   8   |
| Orders        |  500  |
| Period        | Jan – Dec 2026 |

Managers can filter the whole dashboard by **Region** and **Category** using dropdowns, and every KPI, chart and insight updates instantly. The project demonstrates advanced Excel skills: formulas, data validation, conditional formatting, charts and VBA automation.

---

## 🏆 Key Results (2026 Sample Data)

| KPI                     | Value            |
|-------------------------|------------------|
| 💰 Total Revenue        | **18,962,470**   |
| 📈 Total Profit         | **4,349,670**    |
| 📊 Profit Margin        | **22.9%**        |
| 🧾 Total Orders         | **500**          |
| 🛒 Average Order Value  | **37,924.94**    |
| 🎯 Target Achieved      | **102.4%**       |

**Highlights from the data**

| Insight                           | Result            |
|-----------------------------------|-------------------|
| Best month (revenue)              | June              |
| Top region                        | South             |
| Top category                      | Electronics       |
| Top product                       | Laptop            |
| Top salesperson                   | Karthik Rao       |
| Salespeople meeting target        | 5 of 8            |
| Months at / above target          | 10 of 12          |
| Returning-customer revenue share  | 63.3%             |

---

## 🖼️ Dashboard Preview

> Default view: all regions and all categories.

<!-- Replace the path below with your actual screenshot file -->
![Dashboard Screenshot](screenshots/dashboard.png)

---

## ✨ Features

- **Interactive filters**: Region and Category dropdowns (Data Validation) drive every KPI and chart.
- **Six KPI cards**
  - Total Revenue
  - Total Profit
  - Profit Margin
  - Total Orders
  - Average Order Value
  - Target Achieved %
- **Five charts**
  - Monthly Revenue vs Target (combo chart)
  - Revenue by Region (column chart)
  - Revenue Share by Category (doughnut chart)
  - Top 5 Products (bar chart)
  - Salesperson Revenue vs Target
- **Target tracking** with colour-coded achievement:
  - 🟢 Green at **100%** or above
  - 🔴 Red **below 90%**
  - Salesperson status: `Target Met` / `Near Target` / `Below Target`
- **Auto-updating Key Insights**: best month, top region, top category, top product, top salesperson.
- **VBA automation**: refresh, reset filters, export to PDF and add new orders.
- **Error-free workbook**: 0 errors across 3,200+ formulas, with data validation and documented assumptions.

---

## 🗂️ Workbook Structure

The workbook keeps **data, calculations and presentation separate** across five clearly named sheets:

| Sheet          | Purpose                                                                                      |
|----------------|----------------------------------------------------------------------------------------------|
| `Dashboard`    | Presentation layer: filters, KPI cards, charts and key insights                              |
| `Raw_Data`     | 500 order records plus calculated columns (Month, Revenue, Total Cost, Profit, Margin %)     |
| `Calculations` | Helper tables that feed every KPI and chart (monthly, region, category, product, customer type, salesperson) |
| `Targets`      | Input cells for monthly regional targets and annual salesperson targets                      |
| `Macros_Info`  | Setup instructions and full VBA source code                                                  |

### Calculation Tables (`Calculations` sheet)

```text
1. Monthly Performance      (Region + Category filters)
2. Region Summary           (Category filter only)
3. Category Summary         (Region filter only)
4. Product Ranking          (Region + Category filters)
5. Top 5 Products           (Region + Category filters)
6. Customer Type Analysis   (Region + Category filters)
7. Salesperson Performance  (Full year, not affected by filters)
```

---

## 📦 Dataset Description

The dataset contains **500 sales orders** (sample data created for this project) from **January to December 2026**.

| Column          | Description                          | Type        |
|-----------------|--------------------------------------|-------------|
| Order ID        | Unique order identifier (ORD-1001…)  | Input       |
| Order Date      | Date of the order                    | Input       |
| Region          | North / South / East / West          | Input       |
| Salesperson     | One of 8 salespeople                 | Input       |
| Category        | Electronics / Furniture / Office Supplies / Accessories | Input |
| Product         | One of 12 products                   | Input       |
| Quantity        | Units sold                           | Input       |
| Unit Price      | Price per unit                       | Input       |
| Discount %      | Discount applied (0–15%)             | Input       |
| Cost Price      | Cost per unit                        | Input       |
| Customer Type   | New / Returning                      | Input       |
| Month No / Month | Derived from Order Date             | Calculated  |
| Revenue         | Quantity × Unit Price × (1 − Discount) | Calculated |
| Total Cost      | Quantity × Cost Price                | Calculated  |
| Profit          | Revenue − Total Cost                 | Calculated  |
| Profit Margin % | Profit ÷ Revenue                     | Calculated  |

---

## 🛠️ Tools & Technologies

| Area             | Details                                                                                  |
|------------------|------------------------------------------------------------------------------------------|
| **Formulas**     | SUMIFS, COUNTIFS, IF, IFERROR, INDEX-MATCH, RANK, SUM, MONTH, TEXT, wildcard `"*"` for the "All" filter |
| **Dashboard**    | Dropdown filters, KPI cards, combo / column / doughnut / bar charts, auto-updating insights |
| **Formatting**   | Conditional Formatting, number formats, freeze panes, AutoFilter, tab colours            |
| **Data Quality** | Data Validation lists and rules for Region, Category, Customer Type, Quantity and Discount |
| **Automation**   | VBA macros assigned to buttons, saved as `.xlsm`                                         |

---

## 🧮 Formulas Used

**How the "All" filter works** (wildcard criteria):

```excel
Region criteria   : =IF(Dashboard!D4="All", "*", Dashboard!D4)
Category criteria : =IF(Dashboard!I4="All", "*", Dashboard!I4)
```

**Filtered revenue example** (pattern used across the workbook):

```excel
=SUMIFS(Raw_Data!N:N, Raw_Data!E:E, RegionCriteria, Raw_Data!G:G, CategoryCriteria, Raw_Data!C:C, MonthNo)
```

> The formulas above illustrate the approach; exact cell references are in the workbook.

---

## ⚙️ VBA Automation

Four macros are included (full source in the `Macros_Info` sheet and `DashboardMacros.bas`):

| Macro               | What it does                                                          |
|---------------------|-----------------------------------------------------------------------|
| `RefreshDashboard`  | Refreshes all data, recalculates and returns to the Dashboard         |
| `ClearFilters`      | Resets Region and Category filters to **All**                         |
| `ExportDashboardPDF`| Exports the Dashboard as a one-page landscape PDF                     |
| `AddNewOrder`       | Adds a new order row via input boxes; formulas are copied automatically |

### Setting up the macros

```text
1. Press Alt + F11 to open the VBA editor
2. File > Import File...  and choose DashboardMacros.bas
3. Close the editor
4. File > Save As > "Excel Macro-Enabled Workbook (*.xlsm)"
5. On the Dashboard: Developer > Insert > Button (Form Control),
   then assign each macro to a button
```

---

## 🚀 How to Use

1. **Clone or download** this repository.
   ```bash
   git clone https://github.com/<your-username>/Sales-Revenue-Dashboard-KPI-Tracker.git
   ```
2. **Open** `Sales_Revenue_Dashboard_KPI_Tracker.xlsx` in Microsoft Excel.
3. Go to the **Dashboard** sheet.
4. Pick a **Region** and **Category** from the yellow dropdown cells. All KPIs, charts and insights update automatically.
5. *(Optional)* Change targets in the **Targets** sheet (blue input cells) and watch the achievement colours update.
6. *(Optional)* Add the macros using the steps above to enable button automation.

**Requirements:** Microsoft Excel 2016 or later (desktop version recommended for macros).

---

## 📁 Repository Structure

```text
Sales-Revenue-Dashboard-KPI-Tracker/
│
├── 📄 README.md
├── 📊 Sales_Revenue_Dashboard_KPI_Tracker.xlsx
├── 📝 Advanced_Excel_Project_Report.docx
├── 🧩 DashboardMacros.bas
│
└── 🖼️ screenshots/
    └── dashboard.png
```

---

## 📌 Assumptions

- All data is **sample data** created for this project; it is not real company data.
- Targets are set **per Region** (monthly) and **per Salesperson** (annual).
- When a Category is selected, *Target Achieved* compares that category's revenue with the **full regional target**.
- Salesperson performance covers the full year and is **not affected** by dashboard filters.
- Amounts are in plain currency units (no symbol); change the number format if needed.

---

## 🎓 Learning Outcomes

- Building a multi-sheet workbook with a clean separation of **data, calculations and presentation**.
- Using `SUMIFS`, `COUNTIFS`, `INDEX-MATCH` and `RANK` to create dynamic, filter-driven reports.
- Designing KPI cards and choosing the right chart type for each business question.
- Applying **Data Validation** and **Conditional Formatting** to improve accuracy and readability.
- Automating repetitive work with **VBA macros** and preparing a project for GitHub submission.

---

## ✅ Conclusion

The project delivers a complete, working sales analytics solution in Excel. For the 2026 sample data, the business generated about **18.96 million in revenue** and **4.35 million in profit (22.9% margin)** across 500 orders, achieving **102.4% of target**. The workbook is accurate, easy to use and can be reused with real company data.

---

## 👤 Author

| Field            | Details                      |
|------------------|------------------------------|
| **Name**         | `<SUBHADEEP BASAK>`                |
| **AF Code**      | `<AF05381975>`             |
| **Trainer**      | `<SIR SAYAN SAU>`             |
| **GitHub**       | [@your-username](https://github.com/Subha2808) |

---

<div align="center">

⭐ If you found this project useful, please consider giving it a star!

</div>
