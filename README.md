DataMatch – Universal File Comparison & Reconciliation System

DataMatch is a Python-based application that compares two Excel or CSV files and identifies matching records, mismatches, missing records, and duplicates.

Features

- Upload two Excel or CSV files.
- Preview uploaded files before comparison.
- Select matching columns independently from each file.
- Automatically identify common columns for comparison.
- Detect matched and mismatched records.
- Identify records missing from either file.
- Detect duplicate matching keys for manual review.
- Display reconciliation metrics through an interactive dashboard.
- Generate downloadable, formatted Excel reports.

Technologies Used

- Python
- Pandas
- Streamlit
- OpenPyXL

How It Works

1. Upload two Excel or CSV files.
2. Preview both datasets.
3. Select the matching column in each file.
4. Click Compare Files.
5. Review the dashboard and detailed reports.
6. Download the Excel reconciliation report.

Excel Report

The generated workbook contains five sheets:

1. Summary
2. Complete Report
3. Exceptions
4. Mismatch Details
5. Duplicate Review

Run Locally

Install the dependencies:

pip install -r requirements.txt

Start the application:

streamlit run streamlit_app.py

Important Notes

- Excel files are read from their first worksheet.
- Other columns are compared when their names match in both files.
- Duplicate matching keys are excluded from automatic comparison and flagged for manual review.
- Original uploaded files are not modified.

Deployment

Deployed using Streamlit Community Cloud.

Author

Muthyala Keerthi

GitHub: https://github.com/Keerthi-muthyala