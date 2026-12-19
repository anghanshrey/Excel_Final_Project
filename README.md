<div align="center">

# 📊 Data Intelligence Dashboard

<img src="https://readme-typing-svg.demolab.com?font=Fira+Code&weight=700&size=25&pause=1000&color=36BCF7&center=true&vCenter=true&width=850&lines=Data+Intelligence+Dashboard;Excel+Analytics+Project;Learn+Excel+Through+Practice" alt="Typing Animation" />

![Excel](https://img.shields.io/badge/Microsoft-Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![Formulas](https://img.shields.io/badge/Language-Excel%20Formulas-blue?style=for-the-badge)
![Status](https://img.shields.io/badge/Status-Completed-success?style=for-the-badge)
![Level](https://img.shields.io/badge/Level-Beginner%20to%20Intermediate-orange?style=for-the-badge)

**An Excel analytics project that turns 250 customer transactions into KPIs, charts, an interactive dashboard and a written insights report.**

</div>

---

## 📌 About The Project

The Data Intelligence Dashboard is a full-fledged analysis and reporting solution built in Microsoft Excel.

It analyses 250 customer transactions (April 2024 – April 2025) across 50 customers, 10 products and 5 regions. The workbook demonstrates date functions, multi-value filtering, conditional formatting with icons, What-If analysis, linear regression, formula-based group-by analysis, charts and a dashboard.

The project is designed for beginners, Excel practical examinations, and GitHub portfolios.

## 🎯 Project Objectives

- Clean and structure transaction data in a multi-sheet workbook.
- Use date and time functions for time-based analysis.
- Find high-value customers using formulas.
- Identify the most sold and most frequently purchased products.
- Run What-If analysis and linear regression.
- Build charts and an interactive dashboard with KPI indicators.
- Tell the story behind the data in a written report.

## ✨ Features

- 11 organised worksheets (Raw Data, Analysis, Visualizations, Dashboard and more).
- Date & Time functions: `TODAY`, `NOW`, `DATEDIF`, `EOMONTH`.
- Multi-value filter by Region and Category.
- Conditional formatting with arrow icons, data bars and colour scales.
- Timestamp using `NOW` with iterative calculation.
- Scenario Manager (3 scenarios) and Goal Seek.
- Linear regression laid out like the Data Analysis ToolPak.
- Formula-based GroupBy for high-value customers.
- Most frequent product and repeating-name detection.
- Compare two lists and extract matching names.
- Abbreviations using `TEXT`, `LEFT`, `MID`, `UPPER`.
- Interactive dashboard with a Region dropdown and KPI indicators.
- Insights report with recommendations.

## 🗂️ Workbook Sheets

| Sheet Name | Description |
|---|---|
| Project Instructions | Original project brief |
| Raw Data | 250 transactions plus formula helper columns |
| Analysis | Date functions, timestamp log, KPIs, product, category, region, payment, segment and monthly tables |
| Customer Analysis | GroupBy by customer, high-value tiers, top 10, repeat buyers |
| Filter and Lists | Multi-value filter with dropdowns |
| Lists and Text | Two-list comparison, abbreviations, `TEXT` examples |
| What-If and Regression | Scenario Manager, Goal Seek, regression models |
| Visualizations | Six charts: bar, line and pie |
| Dashboard | KPI cards, icons, charts and Region filter |
| Insights Report | Key metrics, data story, recommendations |
| Pivot and Setup Guide | Requirements checklist and manual setup steps |

## 🧩 Workbook Flow

```mermaid
flowchart LR
    A[Raw Data] --> B[Analysis]
    A --> C[Customer Analysis]
    A --> D[Filter and Lists]
    A --> E[Lists and Text]
    B --> F[What-If and Regression]
    B --> G[Visualizations]
    B --> H[Dashboard]
    C --> H
    B --> I[Insights Report]
    C --> I
```

## 📋 Dataset Columns

| Column | Description |
|---|---|
| Transaction_ID | Unique transaction number |
| Date | Transaction date |
| Customer_ID / Customer_Name | Customer identity |
| Product_ID / Product_Name / Category | Product details |
| Quantity / Unit_Price / Total_Amount | Sales values |
| Payment_Method | Cash, Credit Card, Debit Card, PayPal |
| Region | Central, East, North, South, West |
| Customer_Segment | Basic, Standard, Premium |
| Customer_Since | Date the customer joined |

## 🛠️ Technologies Used

- Microsoft Excel (Desktop)
- Excel Formulas & Functions
- Charts & Conditional Formatting
- What-If Analysis
- Git & GitHub
- Markdown

## 📁 Project Structure

```text
Data-Intelligence-Dashboard/
│
├── PR_Final_Project.xlsx
│
├── screenshots/
│   ├── dashboard.png
│   ├── analysis.png
│   └── regression.png
│
├── README.md
│
└── LICENSE
```

## ⚙️ Installation & Setup

### Step 1: Install Microsoft Excel

Use Excel 2016 or later (Excel 365 recommended).

### Step 2: Clone Repository

```bash
git clone https://github.com/anghanshrey/data-intelligence-dashboard.git
```

### Step 3: Open the Workbook

```text
PR_Final_Project.xlsx
```

### Step 4: Enable Iterative Calculation

Go to **File → Options → Formulas** and tick **Enable iterative calculation**. This keeps the timestamp cells frozen after they are first stamped.

### Step 5: Explore

Open the **Dashboard** sheet and choose a region from the dropdown in cell `C3`.

## 📚 Excel Concepts Covered

| Topic | Concepts |
|---|---|
| Date & Time | TODAY, NOW, DATEDIF, EOMONTH, EDATE |
| Lookup | INDEX, MATCH |
| Aggregation | SUMIF, SUMIFS, COUNTIF, COUNTIFS, MINIFS, MAXIFS |
| Ranking | RANK, PERCENTILE, LARGE |
| Text | LEFT, MID, FIND, UPPER, LOWER, PROPER, TEXT |
| Conditional Formatting | Icon sets, data bars, colour scales |
| What-If | Scenario Manager, Goal Seek |
| Statistics | LINEST, SLOPE, INTERCEPT, RSQ, CORREL |
| Validation | Data validation dropdowns |
| Charts | Bar, Line, Pie |

## 📝 Project Tasks

1. Use `TODAY`, `NOW`, `DATEDIF` and `EOMONTH`.
2. Use a multi-value filter (FILTER-style) to return matching rows.
3. Apply conditional formatting with icons and arrows.
4. Create a timestamp using `NOW` with iterative calculation.
5. Perform What-If analysis with Scenario Manager and Goal Seek.
6. Run linear regression (ToolPak-style output).
7. Find high-value customers using formula-based GroupBy.
8. Build a dashboard with charts and KPI indicators.
9. Find the most frequently purchased product and repeating names.
10. Compare two lists and extract matching names.
11. Create abbreviations using text functions.
12. Write a final report with insights and storytelling.

## 💡 Sample Formulas

### 1. Total Revenue

```excel
=SUM('Raw Data'!$N$2:$N$251)
```

### 2. Customer Tenure in Years

```excel
=DATEDIF(M2, TODAY(), "Y")
```

### 3. Total Spend per Customer (GroupBy)

```excel
=SUMIF('Raw Data'!$C$2:$C$251, A9, 'Raw Data'!$N$2:$N$251)
```

### 4. High-Value Customer Flag

```excel
=IF(F9 >= $B$4, "High-Value", "Standard")
```

### 5. Customer Initials

```excel
=UPPER(LEFT(B9,1) & MID(B9, FIND(" ",B9)+1, 1))
```

## 📈 Key Findings

| Metric | Result |
|---|---|
| Total Revenue | $229,192.47 |
| Transactions | 250 |
| Unique Customers | 50 |
| Average Order Value | $916.77 |
| Top Product by Revenue | Laptop |
| Most Sold Product (units) | Bookshelf |
| Top Region | East (25.9% of revenue) |
| Top Customer | Mark Carter ($15,659.65) |

- Laptops and Smartphones generate about 59% of revenue from only 22% of transactions.
- The top 10 customers contribute about 41% of revenue.
- East leads on average order value, while North has the most transactions.
- Monthly revenue peaks in December–January and has no reliable linear trend.

## 📸 Project Screenshots

Add your actual Excel screenshots here.

<div align="center">

### Dashboard

<img src="screenshots/dashboard.png" width="800" alt="Dashboard"/>

### Analysis

<img src="screenshots/analysis.png" width="800" alt="Analysis"/>

</div>

## ⚠️ Notes & Assumptions

- PivotTables, Pivot Charts, Slicers and the Timeline are created inside Excel; steps are in the **Pivot and Setup Guide** sheet. Formula-based tables and charts cover the same analysis.
- The FILTER-style output uses `INDEX`/`MATCH` so it works in every Excel version.
- The campaign list used for the list comparison is a sample; replace it with your own names.
- Dashboard targets, scenario percentages and the Goal Seek target are hypothetical assumptions.
- Region and segment vary between transactions for the same customer ID; analyses use the value recorded on each row.

## 🎓 Learning Outcomes

- Structuring data for analysis.
- Writing lookup, aggregation and text formulas.
- Using conditional formatting for KPI indicators.
- Applying What-If analysis and regression.
- Building charts and dashboards.
- Communicating findings through data storytelling.

## 🚀 Future Improvements

- Add real PivotTables with Slicers and a Timeline.
- Connect to a live data source with Power Query.
- Add a customer churn and retention analysis.
- Build a Power BI version of the dashboard.
- Add profit margin analysis with cost data.

## 👨‍💻 Author

<div align="center">

### Shrey Anghan

**Full Stack Developer | Data Learner**

[![GitHub](https://img.shields.io/badge/GitHub-anghanshrey-black?style=for-the-badge&logo=github)](https://github.com/anghanshrey)

[![LinkedIn](https://img.shields.io/badge/LinkedIn-Connect-blue?style=for-the-badge&logo=linkedin)](https://www.linkedin.com/)

</div>

---

<div align="center">

### ⭐ If you like this project, give it a star!

**Made with ❤️ using Microsoft Excel**

<img src="https://img.shields.io/badge/Keep-Learning-blue?style=flat-square" alt="Keep Learning"/>

</div>
