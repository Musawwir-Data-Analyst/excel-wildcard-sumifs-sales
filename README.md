# Sales Data Aggregation Using SUMIFS & Wildcards in Excel

## 📊 Project Overview

This project demonstrates how **Microsoft Excel's SUMIFS function and wildcard matching** can be used to dynamically aggregate sales data.

## 🎯 Business Problem

Sales data can contain detailed or inconsistent product descriptions, making exact-match analysis difficult.

This project provides a flexible approach to **group and aggregate related products without manually re-categorizing the source data**, enabling faster and more efficient sales reporting.

## 🛠️ Tools & Techniques

* **Microsoft Excel**
* `SUMIFS`
* Wildcard matching (`*`)
* Multi-criteria analysis
* Dynamic sales aggregation
  
## 🔑 Key Features

### Dynamic Partial Matching

Uses the `*` wildcard to identify products containing a specific keyword, regardless of additional text before or after the keyword.

### Multi-Criteria Aggregation

Uses `SUMIFS` to calculate sales totals based on multiple criteria such as product, region, date, or segment.

### Automated Reporting

Summary results update automatically when search criteria are changed, reducing manual effort and reporting errors.

## 🧮 Core Formula

```excel
=SUMIFS(Sales_Amount_Range, Product_Name_Range, "*" & Target_Keyword & "*")
```

The `*` wildcard allows Excel to match the target keyword anywhere within the product description.

## 📂 Project Files

* 📊 **[View / Download Excel Workbook](https://github.com/Musawwir-Data-Analyst/excel-wildcard-sumifs-sales/blob/main/USING%20WILDCARD%20%26%20SUMIFS%20TO%20CALCULATE%20SALES.xlsx)**
* 🖼️ **[View PNG Screenshots](https://github.com/Musawwir-Data-Analyst/excel-wildcard-sumifs-sales/blob/main/USING%20WILDCARD%20%26%20SUMIFS%20TO%20CALCULATE%20SALES.png)**

## 📁 Repository Structure

```text
├── sales_data_analysis.xlsx
├── formula.png
│   └── analysis.png
└── README.md
```

## 💡 Skills Demonstrated

* Excel data analysis
* Advanced Excel formulas
* SUMIFS & wildcard functions
* Data aggregation
* Dynamic reporting
* Data visualization
* Business problem solving

## 👤 Author

**Musawwir Aftab**
*Data Analyst*
