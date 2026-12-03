Excel Pro 2 – Sales Analysis Workbook

An Excel workbook that walks through a complete analysis of 200 sales orders: from raw data to KPIs, pivot tables, charts, descriptive statistics, regression, growth tracking, customer segmentation, and what-if scenarios.

File: Excel_pro_2.xlsx | Sheets: 10 | Records: 200 orders (Apr 2024 – Apr 2025)

Table of Contents
Overview
Workbook Structure
Key Results
Excel Features Demonstrated
How to Use
Known Issues & Suggested Fixes
Further Reading
Overview

The workbook is built around a single source table (Dataset) of customer orders. Every other sheet derives from it to demonstrate a specific Excel analysis technique.

Source columns: Customer_ID, Customer_Name, Region, Product_Category, Sales, Quantity, Discount, Order_Date, Profit (full definitions in DATA_DICTIONARY.md)

Regions: Central, East, North, South, West
Categories: Books, Clothing, Electronics, Furniture, Office Supplies
Customers: 30 IDs (CUST001–CUST030)
Workbook Structure
#	Sheet	Purpose
1	Dataset	Raw order data (200 rows). Source for all other sheets.
2	conditional formating	Total purchase per customer (30 rows) with a Top 10 highlight rule on the totals.
3	WHAT_IF(Scenario Summary)	Scenario Manager report with three profit scenarios, plus a simple profit-increase calculator.
4	linear regression	Regression output: Profit vs. Sales (Data Analysis ToolPak).
5	descriptive statistic	Descriptive statistics for Profit (mean, median, SD, skew, etc.).
6	monthly sales growth	Monthly sales totals and month-over-month growth % (formula-driven).
7	timestamp	Copy of the dataset with a =NOW() timestamp column.
8	high value customer	IF/AND classification of each order as High Value or Regular, plus an INDEX/MATCH customer lookup.
9	pivot table	Pivot: Sum of Sales by Region (rows) × Product Category (columns), with a bar chart.
10	charts	KPI formulas, supporting pivot tables, and three charts (bar, pie, line).
Sheet details

conditional formating – Two columns (Customer Id, Totel Purchease) with a total row (=SUM(B2:B31)). Conditional formatting highlights the top 10 values in A2:B31.

WHAT_IF(Scenario Summary) – Changing cell $B$3, result cell $B$4:

Scenario	Changing value	Resulting profit
Current	0.10	75,115.71
Low profit	0.08	73,749.97
Medium profit	0.12	76,481.45
High profit	1.20	150,231.42

Below it: Profit (68,287.01) × Profit increase (10%) → Adjusted profit via =C13*(1+C14).

linear regression – Model: Profit = −1.03 + 0.3509 × Sales

Metric	Value
R²	0.598
Adjusted R²	0.596
Standard error	86.28
Observations	200
Significance F	4.6e-41

Sales is a highly significant predictor (p < 0.001); the intercept is not significant.

high value customer – Rule in column J: =IF(AND(Sales > 1200, Profit > 400), "High Value", "Regular") Cell K1 holds a Customer ID; L5:L7 use INDEX/MATCH to return that customer's name, sales, and profit.

charts – KPI block (Total Sales, Total Profit, Total Quantity, Average Discount, Total Orders) computed directly from Dataset, alongside pivots by Product Category, Region, and Year, driving a bar chart, pie chart, and line chart.

Key Results
KPI	Value
Total Sales	195,217.76
Total Profit	68,287.01
Orders	200
Mean profit per order	341.44
Median profit per order	332.26
Profit range	64.63 – 769.46

Sales by region: West (44,084) > Central (43,468) > South (40,249) > North (34,975) > East (32,442)

Sales by category: Books (47,002) > Clothing (41,928) > Electronics (41,044) > Furniture (36,613) > Office Supplies (28,631)

Sales by year: 2024 → 145,429 | 2025 → 49,788 (partial year)

Excel Features Demonstrated
Pivot tables and pivot charts
Bar, pie, and line charts
Conditional formatting (Top 10 rule)
Scenario Manager (What-If Analysis)
Data Analysis ToolPak: Regression and Descriptive Statistics
Logical functions: IF, AND
Lookup functions: INDEX, MATCH
Aggregates: SUM, AVERAGE, COUNTA
Dynamic date/time: NOW()
Growth-rate formulas
How to Use
Open Excel_pro_2.xlsx in Microsoft Excel (desktop recommended; the ToolPak outputs and Scenario Summary are static values).
Start with the Dataset sheet to understand the source data.
Explore each analysis sheet in the order listed above.
To refresh pivot tables after editing data: Data → Refresh All.
To test the customer lookup, change the Customer ID in high value customer!K1.
To rerun the regression or statistics: Data → Data Analysis (enable the ToolPak under File → Options → Add-ins if missing).
Known Issues & Suggested Fixes
Area	Issue	Suggestion
monthly sales growth C15	Formula is =E16/B15-1, pointing to an empty cell; the last growth value is also off by one row throughout (C3 uses B4/B3-1, i.e., growth of the next month).	Use =B4/B3-1 in row 4 (current ÷ previous − 1) and drop the stray formula.
monthly sales growth	The final Apr row (3,212.17) is a partial month, which distorts the trend.	Exclude or flag it.
timestamp	NOW() recalculates on every open, so the value is not a true record time. Dimensions extend to row 486 though data ends at row 201.	Use a static timestamp (Ctrl+;) or clear unused rows.
high value customer	Header cell K1 contains the lookup value CUST010, and the lookup cells have no labels.	Add labels such as "Customer ID", "Name", "Sales", "Profit".
Scenario Summary	"High profit" scenario uses 1.2 (likely meant 0.12 or 0.2), doubling the result.	Verify the intended value.
Pivot tables	Include a (blank) row/column from an over-extended range.	Re-point the source to Dataset!A1:I201.
conditional formating	Typos in sheet name and headers ("formating", "Totel Purchease").	Rename to "conditional formatting", "Total Purchase".
Dataset	Customer_ID and Customer_Name don't map one-to-one (e.g., CUST014 appears under different names).	Treat as synthetic data, or clean before real-world use.
Further Reading
Excel pivot tables
Scenario Manager
Load the Analysis ToolPak
