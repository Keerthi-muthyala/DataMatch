
# DataMatch – Intelligent File Comparison & Reconciliation System

## Project Overview

DataMatch is a Python-based file comparison and reconciliation application designed to compare two Excel or CSV files and identify matching records, mismatches, missing records, and duplicate entries.

The application helps simplify data reconciliation by generating detailed reports and highlighting records that require manual review.

## Key Features

- Upload Excel and CSV files.
- Compare records using a common Order_ID.
- Identify matched and mismatched records.
- Detect missing records in either file.
- Identify duplicate Order_ID values.
- Generate detailed mismatch reports.
- Flag duplicate records for manual review.
- Display reconciliation metrics and charts.
- Export formatted Excel reports with multiple worksheets.

## Technologies Used

- Python
- Pandas
- Streamlit
- OpenPyXL

## Application Workflow

1. Upload Orders and Payments files.
2. Read and validate uploaded data.
3. Identify duplicate records.
4. Compare records using Order_ID.
5. Classify records by reconciliation status.
6. Display summary metrics and detailed reports.
7. Download the generated Excel report.

## Excel Report Sheets

The downloadable report includes:

- Summary
- Complete Report
- Exceptions
- Mismatch Details
- Duplicate Review

## Run Locally

Install the required packages:

```bash
pip install streamlit pandas openpyxl
```

Run the application:

```bash
streamlit run streamlit_app.py
```

## Live Application

https://datamatch-reconciliation.streamlit.app

## Project Purpose

This project demonstrates practical applications of Python programming, data processing, file handling, validation, exception detection, and automated reporting.

## Future Enhancements

- Configurable matching columns.
- Advanced duplicate review decisions.
- Support for larger datasets.
- Additional report customization.
