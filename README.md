Sales Data Aggregation using SUMIFS & Wildcards in Excel
Overview
This project demonstrates how to use advanced Microsoft Excel formulas to aggregate dynamic sales data. By combining the SUMIFS function with wildcard characters (*), this model allows analysts to query, filter, and sum transaction totals based on partial text matches across complex product catalogs.

Business Problem
In retail and corporate sales reporting, product descriptions and stock-keeping units (SKUs) often vary across data sources or contain nested sub-categories. Standard exact-match lookup functions fail when trying to summarize data across dynamic product variations.

This template solves that issue by enabling automated summary reporting without needing to manually re-categorize or clean raw source data.

Key Features & Formula Logic
Dynamic Partial Matching: Uses * wildcards to group items containing specific keywords regardless of prefix or suffix.

Multi-Criteria Summary: Leverages SUMIFS to handle multiple criteria across regions, dates, and product segments.

Automated Dashboard: Reduces manual data entry and minimizes reporting errors.

Core Formula Example
Excel
=SUMIFS(Sales_Amount_Range, Product_Name_Range, "*" & Target_Keyword & "*")
Repository Structure
Plaintext
├── sales_data_analysis.xlsx    # Main Excel workbook containing raw data and dynamic dashboard
├── screenshots/                 # Folder containing visual previews of the dashboard/formulas
└── README.md                    # Project documentation
How to Use
Clone or download this repository.

Open sales_data_analysis.xlsx in Microsoft Excel 2019 or newer.

Modify the search key criteria in the summary table to see dynamic sales aggregation update automatically.

Author
Musawwir — Data Analyst
