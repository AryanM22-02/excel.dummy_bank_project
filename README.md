# Bank Sales Performance Analysis - Excel Dashboard

![Dashboard Overview](images/dashboard_overview.png)

## Project Overview

This project presents an interactive Microsoft Excel dashboard built from a 1,000-row dummy sales dataset. The workbook transforms transaction-level records into management-ready performance views using structured tables, PivotTables, PivotCharts, slicers, lookup formulas and KPI logic.

The analysis covers revenue performance, quarterly movement, product categories, sales representatives, geographic regions, payment methods, customer types, sales channels and discount behaviour.


## Project Files

- [Open the Excel workbook](data/Bank_Sales_Analysis_Workbook.xlsx)
- [View the dashboard PDF](dashboard/Bank_Sales_Dashboard.pdf)
- [Read the full project report](documentation/Bank_Sales_Project_Report.pdf)
- [Open the editable project report](documentation/Bank_Sales_Project_Report.docx)

## Project Highlights

| Metric | Result |
|---|---:|
| Total records | 1,000 |
| Total revenue | 5,019,265.23 |
| Revenue target | 4,800,000.00 |
| Target variance | +219,265.23 (+4.57%) |
| Target achievement rate | 104.57% |
| Total quantity sold | 25,355 |
| Average transaction value | 5,019.27 |
| Average discount | 15.24% |
| Best sales representative | David (1,141,737.36) |
| Highest-revenue region | North (1,369,612.51) |
| Highest-revenue category | Clothing (1,313,474.36) |
| Top-performing product ID | 1099 (101,773.87) |

## Business Questions Answered

- How much revenue was generated and was the annual target achieved?
- Which quarter produced the strongest and weakest performance?
- Which regions and representatives contributed the most revenue?
- Which categories and individual products led sales?
- How do new and returning customers compare?
- Which payment methods and sales channels generate the most revenue?
- Does higher discounting correspond with stronger category revenue?
- What actions should management prioritise based on the analysis?

## Dataset

The workbook contains a structured transaction table with the following fields:

- Product ID
- Sale Date
- Sales Representative
- Region
- Sales Amount
- Quantity Sold
- Product Category
- Unit Cost
- Unit Price
- Customer Type
- Discount
- Payment Method
- Sales Channel

## Tools and Techniques

- Microsoft Excel
- Excel Tables
- PivotTables
- PivotCharts
- Interactive slicers
- KPI cards
- Line charts
- Column and stacked-column charts
- Pie chart
- Combination chart
- Conditional status indicators
- Target and variance analysis
- Product and category ranking
- SWOT analysis

## Excel Formulas Used

| Function or technique | Application in the workbook |
|---|---|
| `SUM` | Total revenue and quantity calculations |
| `XLOOKUP` | Product-category mapping and retrieval of ranked items |
| `GETPIVOTDATA` | Dynamic extraction of PivotTable values for KPIs |
| `IFS` with `AND` | Multi-condition target logic for selected regions and quarters |
| `MAX` and `MIN` | Identification of leading and underperforming values |
| `COUNTA` | Counting selected slicer items or populated cells |
| `IF` and `IFERROR` | KPI status logic and safe handling of unavailable prior-period values |
| `ROUND` | Presentation-ready percentages and variance values |
| Text concatenation using `&` | Dynamic management statements and KPI narratives |

## Dashboard Components

The dashboard contains:

- Quarterly revenue trend
- Category sales-volume trend
- Revenue by payment method and region
- Revenue by category and sales channel
- Customer-type revenue split
- Revenue by sales representative
- Discount impact on revenue
- Revenue and target KPI cards
- Top representative, product and category cards
- Quarter, region, product-category, customer-type, representative and payment-method slicers
- SWOT summary for management interpretation

## Key Findings

- Revenue of **5,019,265.23** exceeded the target by **219,265.23**, equal to a **4.57% positive variance**.
- Q4 was the strongest quarter at **1,320,505.26**, recovering **11.41%** from Q3.
- David was the highest-performing representative with **1,141,737.36** in sales.
- North generated the highest regional revenue at **1,369,612.51**.
- Clothing was the highest-revenue category, while Food generated the lowest category revenue.
- Product ID 1099 was the strongest individual product with **101,773.87** in revenue.
- Credit Card was the leading payment method by revenue.
- Retail slightly outperformed Online, while New and Returning customer revenue was almost evenly balanced.

## Quality-Control Notes

Before publishing the workbook as a final portfolio piece, the following corrections are recommended:

- Rename the displayed target metric to **Target Variance** when showing 4.57%; use **104.57%** for Target Achievement.
- Update the leading-category KPI to **Clothing**, which leads by both revenue and quantity in the underlying data.
- Review the three records dated 1 January 2024 because the dashboard is titled Annual Report 2023.
- Standardise spelling, labels and number formats across KPI cards and the SWOT panel.

## Repository Structure

```text
Bank_Sales_Analytics_GitHub_Project/
├── README.md
├── data/
│   └── Bank_Sales_Analysis_Workbook.xlsx
├── dashboard/
│   └── Bank_Sales_Dashboard.pdf
├── documentation/
│   ├── Bank_Sales_Project_Report.pdf
│   └── Bank_Sales_Project_Report.docx
└── images/
    ├── dashboard_overview.png
    ├── source_data_preview.png
    ├── pivot_analysis_overview.png
    ├── product_analysis_preview.png
    ├── quarterly_revenue_trend.png
    ├── revenue_by_category.png
    ├── revenue_by_region.png
    ├── revenue_by_sales_rep.png
    └── revenue_by_payment_method.png
```

## How to Use

1. Download or clone the repository.
2. Open `data/Bank_Sales_Analysis_Workbook.xlsx` in Microsoft Excel.
3. Refresh PivotTables if prompted.
4. Open the Dashboard sheet.
5. Use the slicers to filter quarters, regions, categories, customer types, representatives and payment methods.
6. Review the detailed methodology and recommendations in `documentation/Bank_Sales_Project_Report.pdf`.

## Author

**Aryan Mehta**  
Data Analytics Portfolio Project  
Microsoft Excel | PivotTables | Interactive Dashboarding | Business Analysis
