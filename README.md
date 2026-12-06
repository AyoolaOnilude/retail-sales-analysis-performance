<div align="center">

# Retail Sales Performance Analysis

### From raw transactions to a documented Excel business-intelligence workflow

![Excel](https://img.shields.io/badge/Microsoft%20Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![Power Query](https://img.shields.io/badge/Power%20Query-742774?style=for-the-badge)
![Power Pivot](https://img.shields.io/badge/Power%20Pivot-1F6FEB?style=for-the-badge)
![Portfolio Case Study](https://img.shields.io/badge/Portfolio-Case%20Study-20A39E?style=for-the-badge)

</div>

This portfolio case study documents how four retail data tables were cleaned, modelled and analysed in Excel to assess revenue, product and location performance, payment preferences, monthly trends and salesperson contributions. It follows the source article by Ayoola Onilude and uses only the methods and results published there.

> **Workbook scope:** The linked article does not provide the original transaction-level Excel workbook or raw rows. The included [Excel companion workbook](Project%20Files/Retail_Sales_Analysis_Companion.xlsx) organises the reported aggregate figures, documented methods and findings. It does not claim to be the original refreshable model, PivotTable file or interactive dashboard, and no transaction records have been invented.

![Static portfolio illustration of selected published metrics and findings. This is not a screenshot of the original Excel dashboard.](Images/dashboard-overview.png)

## Table of Contents

- [Project Overview](#project-overview)
- [Objectives](#objectives)
- [Dataset](#dataset)
- [Data Cleaning](#data-cleaning)
- [Analysis](#analysis)
- [Pivot Tables](#pivot-tables)
- [Dashboard](#dashboard)
- [Key Insights](#key-insights)
- [Recommendations](#recommendations)
- [Tools Used](#tools-used)
- [Conclusion](#conclusion)

## Project Overview

![01 Project Overview](https://img.shields.io/badge/01-Project%20Overview-1F6FEB?style=for-the-badge)

The project turns inconsistent retail records into a structured analysis for business decision-making. The documented workflow uses Power Query for preparation, Power Pivot and the Excel Data Model for relationships and measures, PivotTables for analysis, and an Excel dashboard for reporting.

**Business questions addressed** include which products and countries generated the most revenue, which products sold the most boxes, how often customers used each payment method, how revenue varied by month, and how revenue differed by salesperson.

**Project write-up:** [From Raw Retail Transactions to Business Intelligence: An End-to-End Sales Performance Analysis Using Excel and Power Query](https://medium.com/@haryohorlaoni/from-raw-retail-transactions-to-business-intelligence-an-end-to-end-sales-performance-analysis-a5b184b8779a).

## Objectives

![02 Objectives](https://img.shields.io/badge/02-Objectives-1F6FEB?style=for-the-badge)

- Prepare a consistent, analysis-ready set of retail transaction tables.
- Track revenue, quantity and transaction counts across products, locations, payment methods and months.
- Build an interactive Excel reporting experience with Year, Payment Method and Sales Channel slicers.
- Translate the documented findings into practical inventory, market, promotion and sales-management recommendations.

## Dataset

![03 Dataset](https://img.shields.io/badge/03-Dataset-1F6FEB?style=for-the-badge)

The project began with **250 retail transaction records** covering **2024 and 2025** across **five countries**. The four source tables were:

| Source table | Role described in the project |
| --- | --- |
| `Retail_Sales` | Transaction-level records, including sale, salesperson, country, location, product, date, quantity, unit price, discount, payment method and sales channel. |
| `Products` | Product IDs, product names, categories and cost-per-box information. |
| `Location` | Location IDs, branch/store names, regions and countries. |
| `SalesPerson` | Sales representatives, names and teams. |

The source article reports these final table sizes after cleaning: **Retail_Sales: 246 rows; SalesPerson: 14; Location: 13; Products: 12**. The salesperson teams were Alpha, Beta, Gamma and Delta. The five product categories were Beverages, Food, Dairy, Household and Personal Care. The write-up names four countries in its findings; the fifth is not named in the reported results.

## Data Cleaning

![04 Data Cleaning](https://img.shields.io/badge/04-Data%20Cleaning-1F6FEB?style=for-the-badge)

Power Query was used to prepare the source tables. The documented steps were:

1. Import `Location`, `Products`, `Retail_Sales` and `SalesPerson` into Power Query.
2. Trim and clean text fields, standardise capitalisation, and correct inconsistent names and labels. Examples include `nigeria`/`Nigeria`, `UK`/`United Kingdom`, and `Drink`/`Beverages`.
3. Use Replace Values and a Conditional Column to map inconsistent category labels to the project's standard categories.
4. Assign date and numeric data types to the relevant fields.
5. Remove four duplicate transaction records, reducing the reported transaction count from 250 to 246.
6. Merge retail sales with product details using a Left Outer Join on product name, adding the described cost-per-box and category fields.
7. Load the cleaned tables into the Excel Data Model.

**Source-definition note:** The article lists `Unit_Price` among the sales fields and separately describes a gross-revenue custom column as `Quantity × Cost per box`, followed by `Actual Revenue = Revenue − (Revenue × Discount_Rate)`. This repository preserves those statements as published rather than resolving the field distinction without the underlying workbook.

![Documented workflow from source tables through Excel reporting and recommendations](Images/analysis-workflow.png)

## Analysis

![05 Analysis](https://img.shields.io/badge/05-Analysis-1F6FEB?style=for-the-badge)

The Excel Data Model used `Retail_Sales` as the central fact table, linked one-to-many to `SalesPerson` by salesperson ID, `Products` by product ID, `Location` by location ID, and `Calendar` by date. The Calendar table contained **731 daily records** with Year, Month Number, Month, `MMM-YYYY` and Day of Week fields.

The measures documented in the article were:

```DAX
Total Revenue = SUM(Retail_Sales[Actual Revenue])
Total Quantity Sold = SUM(Retail_Sales[Quantity])
Total Transactions = COUNT(Retail_Sales[Sale_ID])
Previous Year Revenue = CALCULATE([Total Revenue], SAMEPERIODLASTYEAR(Calendar[Date]))
```

The reported headline KPIs were **$49,134,250 total revenue**, **$23.34 million previous-year revenue**, **246 transactions** and **4,805 boxes sold**. Revenue is described as after discounts.

## Pivot Tables

![06 Pivot Tables](https://img.shields.io/badge/06-Pivot%20Tables-1F6FEB?style=for-the-badge)

The documented PivotTable analysis examined:

- Total revenue after discounts.
- Revenue by product and product sales volume.
- Revenue by location.
- Transaction counts by payment method.
- Revenue by salesperson.
- Monthly revenue trends.

The PivotTables grouped measures by the descriptive fields in the Data Model, allowing performance to be compared without manually recalculating each segment. The companion workbook records the published grouped results; it does not reproduce refreshable PivotTables because the source transaction rows were not part of the published materials.

## Dashboard

![07 Dashboard](https://img.shields.io/badge/07-Dashboard-1F6FEB?style=for-the-badge)

The article describes an interactive Excel dashboard with KPI cards for total revenue, previous-year revenue, transactions and quantity sold. Its visualisations covered revenue by product, revenue by location, transactions by payment method and monthly revenue. Slicers for **Year**, **Payment Method** and **Sales Channel** were connected to the reports through the Data Model.

The image above is a static portfolio illustration recreated from the article's reported figures. It is **not** a captured screenshot of the original workbook or a functional dashboard.

## Key Insights

![08 Key Insights](https://img.shields.io/badge/08-Key%20Insights-1F6FEB?style=for-the-badge)

- **Revenue and volume leaders differed.** Dangote Sugar 50kg generated the highest reported product revenue at **$11,528,250** (approximately **23%** of total revenue). Bournvita 500g led product volume at **465 boxes**. The next four reported volume leaders were Dangote Sugar 50kg (420), Peak Milk 400g (365), Power Oil 5L (325) and Ariel Detergent 1kg (305).
- **India led the reported country results.** It generated **$13,866,125**, approximately **28%** of total revenue. South Africa followed at approximately **$10.1 million** (about **21%**). The source also reported approximately **$8.6 million** for the UK and **$7.9 million** for Nigeria.
- **Payment counts were close.** Transfer was most frequent with **67 of 246 transactions** (approximately **27%**), followed by POS (66), Credit (57) and Cash (56).
- **Reported salesperson revenues varied.** John Smith had the highest reported revenue at **$4,560,500** (approximately **9.3%** of total); Aisha Mohammed was reported at approximately **$2.06 million**. The article describes the difference as about **2.2×**.
- **Monthly revenue was uneven.** February was reported as the strongest month at approximately **$6.7 million**, followed by August at approximately **$6.0 million**. October–December together contributed approximately **$5.6 million**, or **11.4%** of total revenue.

Figures described as approximate remain approximate here. No values are supplied for unreported products, the fifth country, individual months other than those named, or other salespeople.

## Recommendations

![09 Recommendations](https://img.shields.io/badge/09-Recommendations-1F6FEB?style=for-the-badge)

The article's recommendations, based on its findings, were to:

- Prioritise availability and replenishment monitoring for Dangote Sugar 50kg, tracking stock-out days and product fill rates.
- Test bundles or quantity-based promotions to increase revenue contribution from high-volume Bournvita 500g, using revenue per box to assess performance.
- Investigate demand, availability, pricing and promotions in lower-revenue markets, including Nigeria.
- Use stronger and weaker monthly periods to guide inventory planning and targeted promotions.
- Use sales performance comparisons to identify practices or training opportunities, while considering assigned locations, sales opportunities and product mix rather than revenue alone.

## Tools Used

![10 Tools Used](https://img.shields.io/badge/10-Tools%20Used-1F6FEB?style=for-the-badge)

- **Microsoft Excel** for the analytical workbook and dashboard.
- **Power Query** for import, cleaning, standardisation, merging and calculated columns.
- **Power Pivot / Excel Data Model** for the star schema, table relationships and measures.
- **PivotTables** for grouped performance analysis.
- **DAX** for revenue, quantity, transactions and previous-year revenue measures.
- **Excel charts and slicers** for dashboard reporting and filtering.

## Conclusion

![11 Conclusion](https://img.shields.io/badge/11-Conclusion-1F6FEB?style=for-the-badge)

The documented project shows an end-to-end Excel workflow: clean and standardise four source tables, create a date-aware star-schema model, define measures, analyse performance with PivotTables and present results in an interactive dashboard. Its findings distinguish product revenue from volume and highlight differences by market, payment method, salesperson and month. The recommendations connect those findings to stock availability, promotions, market review and sales development.

### Repository files

- [Excel documentation companion workbook](Project%20Files/Retail_Sales_Analysis_Companion.xlsx)
- [Dashboard-style findings illustration](Images/dashboard-overview.png)
- [Dashboard illustration HTML source](Images/dashboard-overview.html)
- [Analysis workflow diagram](Images/analysis-workflow.png)
- [Workflow diagram source](Images/analysis-workflow.mmd)
- [Workbook generator script](scripts/generate_companion.py)

### Source

All project-specific methods and reported results in this repository are based on the [original Medium article by Ayoola Onilude](https://medium.com/@haryohorlaoni/from-raw-retail-transactions-to-business-intelligence-an-end-to-end-sales-performance-analysis-a5b184b8779a). This repository is a portfolio documentation companion and is not presented as the original Excel file.
