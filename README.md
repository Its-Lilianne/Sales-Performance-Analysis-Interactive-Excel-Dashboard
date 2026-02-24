# 📊 Sales Performance Intelligence Dashboard (Excel)

## 🔍 Executive Summary

This project presents an interactive Sales Performance Intelligence Dashboard developed in Microsoft Excel to analyze transactional sales data and deliver executive-level business insights.

The objective was to design a structured analytical workflow — from raw data transformation to KPI modeling and interactive reporting — enabling stakeholders to monitor revenue performance, profitability, cost distribution, and customer trends dynamically.

The final solution leverages Excel Tables, calculated fields, PivotTables, slicers, and KPI architecture to simulate a real-world business intelligence reporting environment.

---

![image alt]()


## 🎯 Business Objectives

Organizations require clear visibility into performance drivers across products, regions, sales teams, and time periods.

This dashboard was built to answer the following strategic questions:

* What are the total Revenue, COGS, and Profit?
* Which products generate the highest profitability?
* Which sales representatives contribute most to revenue?
* Which cities incur the highest operational costs?
* Are there identifiable monthly trends or seasonal performance drops?
* How does performance change when filtered by Region or Product Category?

---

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

---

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

---

## 🧠 Business Assumptions & Analytical Decisions

### Why the Dataset Was Challenged

Initial analysis showed **negative total profit**, which is unrealistic for a functioning retail business. This prompted a reassessment of the data structure.

### Key Assumption Introduced

* `SalesAmount` represents **unit selling price**, not total revenue
* Revenue should therefore be calculated as:

  > Quantity × SalesAmount

This assumption was applied consistently and clearly documented, resulting in more realistic financial outcomes.

---

## 📐 DAX Measures (Adjusted Business Logic)

**Total Revenue**

```
Total Revenue =
SUMX(Sales, Sales[Quantity] * Sales[SalesAmount])
```

**Total Cost**

```
Total Cost =
SUMX(Sales, Sales[Quantity] * Sales[UnitCost])
```

**Total Profit**

```
Total Profit =
[Total Revenue] - [Total Cost]
```

**Total Customer**

```
Total Customer =
DISTINCTCOUNT(Customers[CustomerID])
```

**Total Sales**

```
Total Sales =
COUNTROWS(Sales)
```


**Profit Margin %**

```
Profit Margin % =
DIVIDE([Total Profit], [Total Revenue])
```

---

## 📈 KPI Summary (Adjusted View)

* **Total Revenue:** ₦3.1M
* **Total Cost:** ₦2.2M
* **Total Profit:** ₦932K
* **Total Customer:** 250
* **Total Sales:** 5200
* **Profit Margin:** 30%

This adjusted view provides a more accurate representation of operational performance.

---

## 📊 Dashboard Design & Visuals

The dashboard was designed using a **minimal, executive-friendly theme**, focusing on clarity and interaction.

### Key Visuals

* Brand by Profit (Most profitable products)
* Color by Total Purchase (Best-selling color)
* Monthly Customer Count (Performance gaps)
* Income Level by Profit (Customer value segmentation)
* Revenue KPIs (Cards)

### Interactivity

* **Slicers:** Region, Gender
* **Insight Pop-up Panel:** Executive narrative accessible via button
* **Recommendations Pop-up:** Action-oriented summary

Limited time coverage was handled by:

* Avoiding misleading trend lines
* Using categorical comparisons instead of forecasts
* Explicitly stating time constraints in insights

---

## 🧩 UX & Storytelling Features

* Toggleable **Insights** and **Recommendations** panels
* Clear separation between metrics and interpretation
* Consulting-style executive narratives
* Transparent communication of assumptions

---

## 📌 Key Executive Insight (Adjusted View)

After applying commercially realistic pricing and cost assumptions, the business generated ₦3.1M in total revenue against a ₦2.2M cost base, delivering an adjusted profit of ₦932K and a 30% margin. This indicates a structurally healthy operating model with effective cost control and strong value capture from sales activities.

---

## 🎯 Recommendations

Management should prioritize scaling high-margin product segments, reinforce cost discipline, and leverage regional and customer insights to optimize pricing strategies. With a demonstrated 30% margin under realistic assumptions, the business is well-positioned for targeted growth initiatives.

---

## 🚀 Tools & Skills Demonstrated

* Power BI (Data Modelling, DAX, Visualization)
* Business-focused data validation
* Analytical storytelling
* Dashboard UX design
* Critical thinking & assumption management

---

## 📁 Repository Structure

```
📦 PowerBI-Sales-Dashboard
 ┣ 📂 Data
 ┣ 📂 DAX
 ┣ 📂 Dashboard
 ┣ 📄 README.md
```


---

## 🏁 Final Note

This project reflects not just technical execution, but **analytical judgment** — a core skill for real-world data analysts. Rather than accepting flawed data at face value, the analysis challenges assumptions, documents decisions, and delivers insights aligned with business reality.

---

## 👤 Author

**Lilian Arnold-Addo**
*Data Analyst | Power BI | Data Storytelling*
