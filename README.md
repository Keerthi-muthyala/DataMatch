# DataMatch – Universal File Comparison & Reconciliation System

DataMatch is a Python-based application for comparing two Excel or CSV files and identifying matching records, mismatches, missing records, and duplicate keys. It helps make data reconciliation easier by bringing comparison results and review items into one place.

**Live Demo:** https://datamatch-reconciliation.streamlit.app  
**GitHub Repository:** https://github.com/Keerthi-muthyala/DataMatch

## Features

- Upload two Excel (`.xlsx` or `.xls`) or CSV (`.csv`) files.
- Preview both files before comparison.
- Select matching key columns independently from each file.
- Automatically compare common columns with matching names.
- Identify matched and mismatched records.
- Find records missing from either file.
- Detect duplicate matching keys and flag them for manual review.
- View reconciliation metrics in an interactive dashboard.
- Download a formatted Excel reconciliation report.
- Keep the original uploaded files unchanged.

## Technologies Used

- Python
- Pandas
- Streamlit
- OpenPyXL
- xlrd (for legacy `.xls` files)

## How It Works

1. Upload two Excel or CSV files.
2. Preview both datasets.
3. Select the matching key column in each file.
4. Click **Compare Files**.
5. Review the dashboard and detailed comparison results.
6. Download the Excel reconciliation report.

## Excel Report

The generated workbook contains five sheets:

1. Summary
2. Complete Report
3. Exceptions
4. Mismatch Details
5. Duplicate Review

## Run Locally

Install the project dependencies:

```bash
pip install -r requirements.txt
```

Start the Streamlit application:

```bash
streamlit run streamlit_app.py
```

## Important Notes

- Excel files are read from their first worksheet.
- Additional columns are compared when their names match in both files.
- Duplicate matching keys are excluded from automatic comparison and flagged for manual review.
- Original uploaded files are not modified.

## Deployment

The application is deployed using Streamlit Community Cloud.

## Author

**Muthyala Keerthi**  
GitHub: https://github.com/Keerthi-muthyala
