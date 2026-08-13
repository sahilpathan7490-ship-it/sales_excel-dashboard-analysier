# sales_excel-dashboard-analysier
📊 Retail Sales Performance Dashboard -- Excel

📌 Project Overview

This project was created as part of a Final Practical Exam in Excel
Data Analysis. The objective is to transform raw retail sales data
into a clean, structured and interactive dashboard using Microsoft
Excel.

The project covers data import, data cleaning, PivotTables, advanced
Excel formulas, data visualization, interactive dashboard features and
documentation.

🎯 Project Objectives

Import and prepare a retail sales dataset.

Clean and format the data for analysis.

Create PivotTables for business analysis.

Use advanced Excel lookup and logical formulas.

Create meaningful charts and visualizations.

Build an interactive dashboard using Slicers and Timeline.

Generate useful business insights.

Document the complete analysis workflow.

🗂️ Workbook Structure

Sheet               Purpose

SALES_DATA      Sales transaction data
PIVOT TABLE     PivotTables and summarized analysis
ANALYSIS        Advanced formulas and lookup analysis
DASHBOARD       Interactive dashboard and visualizations
DOCUMENTATION   Project methodology and instructions

📥 Dataset

The retail sales dataset contains fields such as: - Order ID - Order
Date - Customer ID - Customer Name - Region - Category - Product -
Salesperson - Quantity - Unit Price - Discount - Payment Method -
Sales - Cost - Profit

🔧 Tasks Completed

1. Dataset Selection & Import

Imported the retail sales dataset into Excel.

Organized the data in the SALES_DATA worksheet.

Checked headers and data consistency.

Prepared the dataset for analysis.

2. Data Cleaning & Preparation

Checked and removed duplicate records.

Checked missing or blank values.

Verified and corrected data types.

Formatted Order Date correctly.

Applied currency formatting to Sales, Cost, Profit and Unit Price.

Applied percentage formatting to Discount.

Verified numerical fields such as Quantity and Sales.

3. PivotTable Analysis

PivotTables were created for: - Total Sales by Region - Profit by
Category - Salesperson Performance - Product Performance - Monthly Sales
Trend

4. Advanced Excel Formulas

VLOOKUP

Used to retrieve information based on a lookup value.

=VLOOKUP(B4,SALES_DATA!C:D,2,0)

INDEX + MATCH

Used to find a product's standard price.

=INDEX(SALES_DATA!G:G,MATCH(B9,SALES_DATA!J:J,0))

IF + AND

Used to evaluate multiple conditions.

=IF(AND(condition1,condition2),"YES","NO")

IFERROR

Used to handle lookup errors.

=IFERROR(VLOOKUP(B4,SALES_DATA!C:D,2,0),"NOT FOUND")

📈 Data Visualization

Charts created include: - Sales by Region -- Column Chart - Profit
by Category -- Bar Chart - Monthly Sales Trend -- Line Chart -
Salesperson Performance -- Column Chart - Category/Product
Contribution -- Chart visualization

Conditional Formatting was used to highlight important values and
performance levels.

🎛️ Interactive Dashboard

KPI Cards

Total Sales

Total Profit

Total Orders

Average Order Value

Slicers

Relevant interactive filters include: - Region - Category - Product -
Salesperson - Payment Method

Timeline

An OrderDate Timeline was added to analyze sales by month and year.
Selecting a period dynamically filters connected PivotTables and charts.

🔍 Key Business Insights

The dashboard helps identify: - Highest-performing region by sales. -
Most profitable product category. - Top-performing salespeople. -
Best-selling products. - Monthly sales trends. - High-value customers or
transactions. - Changes in sales and profit when filters are applied.

🧹 Data Quality Checks

Before final submission, the workbook was checked for: - Duplicate
records - Missing values - Correct date formats - Correct numeric
formats - Correct formulas - PivotTable accuracy - Chart accuracy -
Slicer functionality - Timeline functionality - Formula errors such as
#REF!, #N/A, #VALUE! and #SPILL!

📊 Dashboard Features

The final dashboard provides: - KPI presentation - Interactive charts -
PivotCharts - Slicers - OrderDate Timeline - Conditional Formatting -
Business insights - Interactive filtering

📝 Documentation

The DOCUMENTATION worksheet explains: - Project objective - Dataset
information - Data cleaning - PivotTable analysis - Advanced formulas -
Visualization - Dashboard features - Slicers and Timeline - Key
insights - Conclusion

📁 Recommended File Name

The practical exam requires the final file to follow this naming
convention:

YourName_ExcelDashboard.xlsx

Example:

PathanSahil_ExcelDashboard.xlsx

🏁 Conclusion

The Retail Sales Performance Dashboard converts raw sales
transactions into an interactive Excel analytical solution. It
demonstrates practical skills in data cleaning, PivotTables, VLOOKUP,
INDEX-MATCH, IF/AND, IFERROR, Conditional Formatting, charts, Slicers,
Timeline, dashboard design and business data analysis.

The dashboard provides an easy way to understand sales performance and
support data-driven business decisions.

👨‍💻 Author

Pathan Sahil
Project: Retail Sales Performance Dashboard
Tool Used: Microsoft Excel
