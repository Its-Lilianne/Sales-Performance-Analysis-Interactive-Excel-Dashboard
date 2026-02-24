# 📊 Sales Performance Intelligence Dashboard (Excel)

## 🔍 Executive Summary

This project presents an interactive Sales Performance Intelligence Dashboard developed in Microsoft Excel to analyze transactional sales data and deliver executive-level business insights.

The objective was to design a structured analytical workflow — from raw data transformation to KPI modeling and interactive reporting — enabling stakeholders to monitor revenue performance, profitability, cost distribution, and customer trends dynamically.

The final solution leverages Excel Tables, calculated fields, PivotTables, slicers, and KPI architecture to simulate a real-world business intelligence reporting environment.

---

![image alt](https://github.com/Its-Lilianne/Sales-Performance-Analysis-Interactive-Excel-Dashboard/blob/dcc32f98afd11d49adf9be3ae089785f6e04e6f7/EXCEL%20CAPSTONE%20PROJECT%20DASHBOARD-----%20LILIAN%20AJAH.png)


## 🎯 Business Objectives

Organizations require clear visibility into performance drivers across products, regions, sales teams, and time periods.

This dashboard was built to answer the following strategic questions:
* What are the total Revenue, COGS, and Profit?
* Which products generate the highest profitability?
* Which sales representatives contribute most to revenue?
* Which cities incur the highest operational costs?
* Are there identifiable monthly trends or seasonal performance drops?
* How does performance change when filtered by Region or Product Category?



## 🗂️ Dataset Overview

The dataset consists of transactional sales records with the following attributes:

* Date
* Region
* City
* Customer Type
* Channel
* Product
* Category
* Unit Price
* Quantity
* Sales Rep
* Cost Price

Each row represents a single transaction.



## 🧹 Data Preparation & Transformation
### Step 1: Convert Data to Excel Table

The raw dataset was converted into an Excel Table to:
* Enable structured references
* Allow dynamic updates
* Support PivotTables and slicers

### Step 2: Create Calculated Columns
To derive meaningful business metrics, the following calculated columns were created:

🔹 Revenue

Revenue represents the total sales value per transaction.

```
Revenue = Unit Price × Quantity
```

Excel formula:

```
=[@[Unit Price]] * [@Quantity]
```
---

🔹 COGS (Cost of Goods Sold)

COGS represents the total product cost per transaction.

```
COGS = Cost Price × Quantity
```

Excel formula:

```
=[@[Cost Price]] * [@Quantity]
```

---

🔹 Profit

Profit measures gross profitability per transaction.

```
Profit = Revenue − COGS
```

Excel formula:

```
=[@Revenue] - [@COGS]
```

---

🔹 Month

To enable time-based analysis, a Month column was created from the Date field.

Excel formula:

```
=TEXT([@Date], "mmm")
```
This ensures proper grouping inside PivotTables for trend analysis.



## 📊 KPI Development

Four key performance indicators were created using PivotTables:
* Total Revenue
* Total COGS
* Total Profit
* Total Customers (count of transactions)

Each KPI was built in a backend sheet and connected to slicers for dynamic filtering.

To improve executive readability, values were formatted using auto-scaling (K, M, B) formatting.

Example formatting:
```
$2.33B instead of $2,328,370,000
```


## 📈 Pivot Analysis & Visualizations
1️⃣ Product by Profit

Purpose: Identify the most profitable product.

Configuration:

* Rows → Product
* Values → Sum of Profit
* Sorted Largest to Smallest

Insight: Highlights the top-performing products that contribute most to overall profitability.

2️⃣ Sales Rep by Revenue

Purpose: Identify top revenue-generating sales representatives.

Configuration:

* Rows → Sales Rep
* Values → Sum of Revenue
* Sorted Largest to Smallest

Insight: Shows individual performance and contribution to total revenue.

3️⃣ City by COGS

Purpose: Identify cities with the highest operational cost.

Configuration:

* Rows → City
* Values → Sum of COGS

Insight: Helps monitor cost concentration across locations.

4️⃣ Monthly Customer Trend

Purpose: Identify the worst-performing month.

Configuration:

* Rows → Month
* Values → Count of Customer Type
* Line Chart used for trend analysis

Insight: Reveals seasonality and customer engagement patterns.



## 🎛 Interactive Dashboard Features
Slicers Added:

* Region
* Category

All PivotTables were connected to slicers using “Report Connections” to ensure full dashboard interactivity.

This allows stakeholders to:

* Filter performance by region
* Filter by product category
* View real-time KPI changes

## 🎨 Dashboard Design Principles Applied

* Executive-style KPI cards
* Clean layout with logical visual grouping
* Proper sorting for storytelling (largest to smallest)
* Reduced clutter (minimal gridlines and chart borders)
* Clear labelling and consistent formatting

The layout was structured to present:

Top Section → High-Level KPIs
Middle Section → Performance Breakdown
Bottom Section → Trend Analysis

## 📌 Key Insights

* A small number of products drive a large portion of total profit.
* Revenue contribution varies significantly among sales representatives.
* Certain cities have disproportionately high COGS.
* Monthly customer trends reveal performance fluctuations across periods.
* Regional and category filters significantly change performance patterns.

## 🛠 Tools & Skills Demonstrated

* Microsoft Excel
* Data Cleaning & Structuring
* Calculated Columns
* PivotTables & PivotCharts
* Slicers & Dashboard Interactivity
* KPI Design
* Business Performance Analysis
* Data Storytelling

## 🚀 Future Improvements

* Add Profit Margin KPI
* Include Year-to-Date (YTD) metrics
* Add variance vs previous month
* Rebuild dashboard in Power BI
* Automate transformation using Power Query


## 🏁 Final Note

This project reflects my approach to combining structured analysis with business storytelling to drive data-informed decisions.


### 👩🏽‍💻 About Me

**Lilian Arnold-Addo**

I am a Junior Data Analyst with a background in Computer Science and experience in administration and data analysis. I am currently strengthening my skills in Excel, Power BI, SQL, and Python to transition into a full-time data analytics role.
