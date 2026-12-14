# VBA-Retail-Analytics
### Retail Sales & Profitability - Automated Analytics System

![Retail Sales & Profitability Animated Dashboard](VBA_Retail_Sales_Dashboard.svg)

An Excel VBA-based retail analytics system designed to automate data processing, data cleaning, business analysis, interactive dashboard generation, and reporting.

This project transforms raw retail transaction data into structured, analysis-ready information and actionable business insights through an integrated Excel VBA automation workflow.

====

## Project Overview

Project Overview
VBA Retail Analytics is an Excel-based analytics system developed using Visual Basic for Applications (VBA). It integrates data processing, analytical calculations, interactive visualization, and automated reporting into a single workbook. The system provides an end-to-end workflow, from raw transaction data to structured analytical outputs, with a modular VBA architecture designed to support efficient and consistent data management.

## Business Objectives

The dashboard is designed to help retail businesses understand which products, branches, and sales channels contribute most to revenue and profitability. It helps management evaluate whether business performance is supported by strong contributions across different segments or depends heavily on particular products or locations. By providing insights into revenue, gross profit, gross margin, and transaction outcomes, the dashboard supports better decisions regarding product prioritization, sales strategies, and business operations.

## Key Features

- **Automated Data Import:** Imports transaction data from multiple CSV files.
- **Data Validation:** Validates workbook structure and checks transaction data against predefined rules.
- **Data Cleaning:** Identifies and excludes duplicate transactions and invalid records while standardizing inconsistent values.
- **Data Transformation:** Generates calculated fields to prepare data for analysis.
- **Business Analytics:** Calculates key sales, profitability, and operational performance metrics.
- **Interactive Dashboard:** Presents business performance through KPI cards, charts, and interactive filters.
- **Automated Reporting:** Generates structured PDF reports containing analytical results.
- **Process Logging:** Records system activities and data processing results for traceability.

## Data Processing Workflow

The intended workflow is:

```text
Retail Transaction Dataset
          |
          v
Import CSV Files (VBA)
          |
          v
Validate & Clean Data (VBA)
          |
          v
Transform Transaction Data (VBA)
          |
          v
Perform Business Analysis (VBA)
          |
          v
Build / Refresh Dashboard (VBA)
          |
          v
Generate PDF Report (VBA)
          |
          v
Retail Sales & Profitability Dashboard
```

## Dataset

The project uses a retail transaction dataset containing:

| Dataset Information | Description                       |
| ------------------- | --------------------------------- |
| Total Records       | 10,000 transactions               |
| Number of Columns   | 22                                |
| File Format         | CSV                               |
| Number of Files     | 5                                 |
| Records per File    | 2,000                             |

The transaction data is divided into five CSV files, which are imported and processed by the system.

## Data Quality & Cleaning

A total of 30 records are excluded during data cleaning.

| Data Quality Issue | Records |
|---|---:|
| Duplicate transaction IDs | 15 |
| Invalid dates | 5 |
| Invalid quantities | 5 |
| Invalid discounts | 5 |
| **Total excluded** | **30** |

After cleaning, **9,970 valid records** are retained for analysis. The system also standardizes inconsistent category names and preserves missing values where appropriate.

## Dashboard & Business Insights

The dashboard provides an overview of retail sales and profitability through four KPI cards and six visualizations.

### Dashboard Visualizations

- Monthly Revenue Trend
- Revenue by Sales Channel
- Revenue by Branch
- Revenue by Category
- Top 10 Products by Revenue
- Order Distribution by Status

### Key Performance Indicators

| KPI | Result |
|---|---:|
| Recognized Revenue | IDR 7,806,948,800 |
| Gross Profit | IDR 2,314,277,667 |
| Gross Margin | 29.64% |
| Completed Orders | 9,339 |

### Key Business Insights

- **Top Revenue Product:** Phone Stand, generating approximately IDR 991.27 million.
- **Highest Gross Margin Product:** Storage Box, with a gross margin of 41.78%.
- **Leading Customer Segment:** Consumer, contributing approximately IDR 5.40 billion.
- **Sales Channel Contribution:** In-Store contributes 63.9% of total revenue, while Online contributes 36.1%.

These findings help management compare business segment performance and identify areas that may require further attention.

## VBA Architecture

The system consists of ten modular VBA components:

| Module | Responsibility |
|---|---|
| `modMain` | Main process control |
| `modImport` | CSV data importing |
| `modValidation` | Data and workbook validation |
| `modCleaning` | Data cleaning |
| `modTransformation` | Data transformation |
| `modDataRules` | Validation and cleaning rules |
| `modAnalysis` | KPI and analytical calculations |
| `modDashboard` | Dashboard updates |
| `modReporting` | PDF report generation |
| `modLogger` | Process logging |

## Workbook Structure

| Worksheet | Purpose |
|---|---|
| `HOME` | Main system interface |
| `DASHBOARD` | Interactive dashboard |
| `REPORT` | Business report |
| `RAW_DATA` | Imported transaction data |
| `CLEAN_DATA` | Cleaned transaction data |
| `DATA_QUALITY` | Data quality results |
| `ANALYSIS` | Analytical calculations |
| `PIVOT_TABLE` | Aggregated analytical data |
| `PROCESS_LOG` | Processing history |
| `CLEANING_LOG` | Cleaning history |

The supporting worksheets are hidden to maintain a clean user interface.

## Tools & Technologies

- Microsoft Excel
- Visual Basic for Applications (VBA)
- CSV
- Excel Charts
- PDF Export

## Requirements & How to Use

**Requirements:** Microsoft Excel desktop application with VBA macros enabled.

1. Download or clone the repository.
2. Open `Retail_Sales_Analytics_System.xlsm`.
3. Enable macros when prompted.
4. Ensure the five CSV files are available in the expected input directory.
5. Open the `HOME` worksheet and click **PROCESS DATA**.
6. Click **RUN ANALYTICS** to update the dashboard.
7. Click **GENERATE REPORT** to export the PDF report.

## Project Demo

[Watch Project Demo](Project_Demo.mp4)
