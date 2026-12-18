# Real-World Excel Practice Workbook – Retail Sales Analysis

## Project Overview

The **Real-World Excel Practice Workbook** is an end-to-end Microsoft Excel project based on a retail sales business scenario. The project was created to practice Excel functions, data analysis, data management, reporting and interactive dashboard development using a structured retail sales dataset.

The workbook contains sales transactions, customer information, product details, returns, targets and multiple practice worksheets. It combines Excel formulas and business analysis techniques to demonstrate how raw sales data can be transformed into meaningful business insights.

This project covers beginner, intermediate and advanced Excel concepts, with a focus on practical business applications.

## Project Objectives

- Practice Excel functions using a realistic business dataset.
- Perform sales and order analysis.
- Apply logical, mathematical, text and date functions.
- Understand lookup and dynamic array formulas.
- Perform sorting, filtering and data validation.
- Apply conditional formatting to highlight important information.
- Create PivotTables and PivotCharts.
- Analyze sales performance by region, product, category and sales channel.
- Build interactive reporting using slicers.
- Explore a macro-enabled search-box feature.
- Present business insights through reports and dashboards.

## Dataset Overview

The workbook uses a synthetic retail sales dataset designed to resemble a real-world retail business environment.

Dashboard Image:
<img src="Retail Sales Dashboard Image.png" width="100%"><br><br>
Search Box Filter Image:
<img src="Search Box With Filter.png" width="100%"><br><br>


| Dataset | Records / Description |
|---|---|
| Sales_Data | 1,500 sales order records |
| Customers | 250 customer records |
| Products | 17 product records |
| Returns | Return transactions and refund details |
| Targets | Sales target information |

The sales dataset includes fields such as:

- Order_ID
- Order_Date
- Customer_ID
- Product_ID
- Quantity
- Unit_Price
- Discount_%
- Sales_Amount
- Payment_Method
- Sales_Channel
- Ship_Date
- Order_Status
- Sales_Rep
- Region_Entered
- City_Entered
- Product_Cost
- Estimated_Profit

The data covers the period from January 2024 to December 2026.

## Workbook Structure

The workbook is organized into multiple worksheets, each designed for a particular Excel practice or analysis task.

| Worksheet | Purpose |
|---|---|
| Start_Here | Project introduction and suggested workflow |
| Sales_Data | Main retail sales dataset |
| Logical Functions | Logical and conditional formula exercises |
| TEXT FUNCTIONS | Text manipulation and cleaning functions |
| DATE | Date and time calculations |
| Products | Product master data |
| Customers | Customer information |
| Returns | Return and refund information |
| Targets | Sales target information |
| Conditional Formatting | Conditional formatting practice |
| PIVOT TABLES QUESTIONS | PivotTable practice questions |
| DATA VALIDATION | Data validation exercises |
| RoundMath | Mathematical and rounding functions |
| Filter And Sort | Sorting, filtering and dynamic array exercises |
| Search Box | Search-box practice and related calculations |
| PIVOT TABLES AND REPORT | PivotTable summaries and business reporting |
| DashBoard | Dashboard worksheet |
| Final_Report | KPI and final reporting section |

## Excel Functions and Concepts Covered

### 1. Logical Functions
- IF
- IFS
- AND
- OR
- COUNTIF
- COUNTIFS
- SUMIF
- SUMIFS

### 2. Text Functions
- LEFT
- RIGHT
- MID
- LEN
- TRIM
- CLEAN
- UPPER
- LOWER
- PROPER
- CONCAT and text combination exercises

### 3. Date and Time Functions
- TODAY
- YEAR
- MONTH
- DAY
- DATEDIF
- NETWORKDAYS
- EOMONTH
- Date difference and delivery-time calculations
- Month, quarter and year analysis

### 4. Lookup Functions
- VLOOKUP
- HLOOKUP
- XLOOKUP
- IFERROR
- Product and customer information retrieval

### 5. Mathematical Functions
- SUM
- PRODUCT
- ABS
- MOD
- ROUND
- ROUNDUP
- ROUNDDOWN

### 6. Dynamic Array Functions
- FILTER
- SORT
- SORTBY
- UNIQUE

### 7. Data Management
- Sorting data in ascending and descending order
- Filtering records using multiple conditions
- Data validation
- Input restrictions
- Conditional formatting
- Duplicate and data-quality checks

## PivotTable and Business Analysis

PivotTables were used to summarize and analyze sales information from different business perspectives.

The analysis includes:

- Monthly sales performance
- Sales and profit comparison by region
- Sales and order comparison by channel
- Sales representative performance
- Month-wise and region-wise sales comparison
- Product and category performance
- Order-status distribution
- Return and refund analysis

PivotCharts and slicers are used to make reporting more interactive. Slicers allow users to filter relevant reports by available business dimensions.

## Dashboard and Reporting

The project includes a dashboard worksheet and a separate PivotTable reporting worksheet.

The intended dashboard analysis includes:

- Total Sales
- Total Orders
- Average Order Value
- Total Quantity
- Profit-related KPIs, after validating product costs
- Monthly Sales Trend
- Regional Sales Performance
- Product Category Analysis
- Sales Channel Analysis
- Top-Selling Products
- Sales Representative Performance
- Order Status Distribution

The dashboard is intended to provide a consolidated view of retail sales performance and support interactive exploration through slicers.

## Search Box Functionality – Important Technical Requirement

The workbook includes a search-box practice section with macro-enabled Excel functionality.

**Important:** To use the search-box functionality that depends on VBA macros, the workbook must remain in **Excel Macro-Enabled Workbook (.xlsm)** format.

Do not save the workbook as `.xlsx` if you want to retain its VBA project and macro functionality.

### How to use the workbook

1. Download the `.xlsm` file from GitHub.
2. Open it using the Microsoft Excel desktop application.
3. If Excel displays a security warning, enable macros only if you trust the workbook and its source.
4. Enable the required content to use the VBA-dependent search-box feature.
5. Use the search box according to the instructions provided in the worksheet.

### Important compatibility information

- Microsoft Excel desktop is recommended.
- VBA macros may not run in Excel for the web.
- Google Sheets does not support Excel VBA macros.
- Excel may block macros in files downloaded from the internet. Follow your organization's security policy and only enable trusted files.
- Modern Excel functions such as XLOOKUP, FILTER, SORT and UNIQUE require a compatible Excel version, such as Microsoft 365 or Excel 2021 and later.

The search-box feature and other workbook functionality may not work correctly if the file is converted to a non-macro-enabled format.

## Key Business Insights

Based on the current sales dataset:

| Business Metric | Result |
|---|---:|
| Total Sales | 32,458,312.93 |
| Total Orders | 1,500 |
| Average Order Value | 21,638.88 |
| Total Quantity Sold | 3,695 |
| Returned Orders | 118 |
| Average Discount | 7.50% |
| Highest Sales Region | West |
| Highest Sales Channel | Website |
| Highest Sales Product | Laptop |
| Highest Sales Category | Electronics |
| Top Sales Representative | Aarav |

### Important Findings

1. The West region generated the highest sales among the five regions.
2. Website transactions contributed the highest sales among the four sales channels.
3. Electronics was the leading product category, contributing approximately 53.06% of total recorded sales.
4. Laptop was the highest-revenue product.
5. Aarav was the leading sales representative by recorded sales amount.
6. Delivered orders represented approximately 81.67% of all order records.
7. Returned orders represented approximately 7.87% of all order records.
8. The dataset contains 3,695 units across 1,500 orders.

**Data-quality limitation:** The Product_Cost lookup formulas currently contain broken references in the uploaded workbook. Estimated_Profit therefore matches Sales_Amount and is not a valid measure of actual profit until the lookup and calculation are corrected.

## What I Learned From This Project

Through this project, I practiced and developed my understanding of:

- Working with structured datasets in Excel.
- Applying formulas to real-world business problems.
- Using lookup functions to connect related datasets.
- Cleaning and manipulating text data.
- Performing date-based calculations.
- Building dynamic reports using FILTER, SORT and UNIQUE.
- Applying conditional formatting and data validation.
- Summarizing data using PivotTables.
- Creating business-oriented charts and reports.
- Designing interactive reporting using slicers.
- Understanding the role of VBA and macro-enabled Excel files.
- Identifying data-quality issues that can affect business KPIs.

## Conclusion

This project demonstrates how Microsoft Excel can be used as a practical business analytics tool.

Starting with a retail sales dataset, I explored different Excel functions, performed data manipulation and calculations, summarized information using PivotTables, and developed a reporting structure for analyzing business performance.

The project helped me strengthen my Excel skills and understand how formulas, data analysis, PivotTables, charts, slicers and VBA-related features can work together in a business reporting environment.

It also highlights the importance of validating source data and formulas before using calculated metrics to make business decisions.

## Tools and Technologies

- Microsoft Excel
- Excel Formulas and Functions
- PivotTables
- PivotCharts
- Slicers
- Conditional Formatting
- Data Validation
- Dynamic Array Functions
- VBA / Macro-enabled Excel (.xlsm)

## How to Use This Project

1. Download the Excel workbook.
2. Open it in a compatible Microsoft Excel desktop version.
3. Start with the `Start_Here` worksheet.
4. Explore the main `Sales_Data` worksheet.
5. Review the formula-practice worksheets.
6. Explore the PivotTable and reporting worksheets.
7. Open the `Search Box` worksheet and follow its instructions.
8. Use the dashboard and slicers where available.

**Recommended file format:** `.xlsm` (Excel Macro-Enabled Workbook).

---

**Project Name:** Real-World Excel Practice Workbook – Retail Sales Analysis

**Project Category:** Microsoft Excel | Data Analysis | Business Reporting | Dashboard Development

**Dataset Type:** Synthetic Retail Sales Dataset

**Purpose:** Excel learning, practical analysis and portfolio development.

NAME:KHAN SAQUIB ALAM
EMAIL:khansaquib765@gmail.com

