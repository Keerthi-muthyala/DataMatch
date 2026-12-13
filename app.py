
import streamlit as st
import pandas as pd
import io
import math
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference


# --------------------------------------------------
# PAGE CONFIGURATION
# --------------------------------------------------
st.title("DataMatch - Main App")
st.success("app.py is executing!")

st.set_page_config(
    page_title="DataMatch | File Reconciliation",
    page_icon="📊",
    layout="wide"
)


# --------------------------------------------------
# FILE LOADING AND VALIDATION
# --------------------------------------------------

def load_file(uploaded_file):

    file_bytes = uploaded_file.getvalue()
    file_name = uploaded_file.name.lower()

    try:
        if file_name.endswith(".csv"):
            df = pd.read_csv(io.BytesIO(file_bytes))

        elif file_name.endswith(".xlsx"):
            df = pd.read_excel(io.BytesIO(file_bytes), engine="openpyxl")

        else:
            raise ValueError("Only CSV and XLSX files are supported.")

        if df.empty:
            raise ValueError("The uploaded file is empty.")

        if len(df.columns) == 0:
            raise ValueError("No columns were found in the file.")

        df.columns = [str(col).strip() for col in df.columns]

        if len(set(df.columns)) != len(df.columns):
            raise ValueError(
                "Duplicate column names found. Please correct the file headers."
            )

        return df

    except Exception as error:
        raise ValueError(f"Could not read {uploaded_file.name}: {error}")


# --------------------------------------------------
# VALUE COMPARISON
# --------------------------------------------------

def values_match(value1, value2):

    if pd.isna(value1) and pd.isna(value2):
        return True

    if pd.isna(value1) or pd.isna(value2):
        return False

    try:
        number1 = float(value1)
        number2 = float(value2)

        if math.isfinite(number1) and math.isfinite(number2):
            return math.isclose(
                number1,
                number2,
                rel_tol=1e-9,
                abs_tol=1e-9
            )

    except (ValueError, TypeError, OverflowError):
        pass

    return str(value1).strip() == str(value2).strip()


# --------------------------------------------------
# DUPLICATE DETECTION
# --------------------------------------------------

def detect_duplicates(df, key_column, source_name):

    review_records = []

    # Repeated ID detection
    duplicate_mask = df.duplicated(
        subset=[key_column],
        keep=False
    )

    duplicate_rows = df[duplicate_mask]

    if not duplicate_rows.empty:

        counts = duplicate_rows[key_column].value_counts(dropna=False)

        for key_value, count in counts.items():

            review_records.append({
                "Source_File": source_name,
                "Duplicate_Type": "Repeated ID",
                "Record_ID": key_value,
                "Occurrence_Count": int(count),
                "Review_Status": "Needs Review"
            })

    # Missing ID detection
    missing_key_rows = df[df[key_column].isna()]

    if not missing_key_rows.empty:

        review_records.append({
            "Source_File": source_name,
            "Duplicate_Type": "Missing ID",
            "Record_ID": "Missing",
            "Occurrence_Count": len(missing_key_rows),
            "Review_Status": "Needs Review"
        })

    # Exact duplicate row detection
    exact_mask = df.duplicated(keep=False)
    exact_rows = df[exact_mask]

    if not exact_rows.empty:

        exact_counts = exact_rows.groupby(
            list(df.columns),
            dropna=False
        ).size()

        for _, count in exact_counts.items():

            review_records.append({
                "Source_File": source_name,
                "Duplicate_Type": "Exact Duplicate Row",
                "Record_ID": "See source file",
                "Occurrence_Count": int(count),
                "Review_Status": "Needs Review"
            })

    return pd.DataFrame(review_records)


# --------------------------------------------------
# MAIN COMPARISON ENGINE
# --------------------------------------------------

def compare_files(
    orders,
    payments,
    key_column,
    compare_columns
):

    # Identify repeated IDs
    orders_duplicate_ids = set(
        orders.loc[
            orders.duplicated(key_column, keep=False)
            & orders[key_column].notna(),
            key_column
        ].tolist()
    )

    payments_duplicate_ids = set(
        payments.loc[
            payments.duplicated(key_column, keep=False)
            & payments[key_column].notna(),
            key_column
        ].tolist()
    )

    # Exclude repeated IDs and missing IDs from automatic matching
    orders_clean = orders[
        ~orders[key_column].isin(orders_duplicate_ids)
        & orders[key_column].notna()
    ].copy()

    payments_clean = payments[
        ~payments[key_column].isin(payments_duplicate_ids)
        & payments[key_column].notna()
    ].copy()

    # Outer merge keeps records from both files
    merged = pd.merge(
        orders_clean,
        payments_clean,
        on=key_column,
        how="outer",
        suffixes=("_Orders", "_Payments"),
        indicator=True
    )

    statuses = []
    mismatched_columns = []

    for _, row in merged.iterrows():

        differences = []

        if row["_merge"] == "left_only":
            status = "Missing Payment"

        elif row["_merge"] == "right_only":
            status = "Missing Order"

        else:

            for column in compare_columns:

                order_column = column + "_Orders"
                payment_column = column + "_Payments"

                if not values_match(
                    row[order_column],
                    row[payment_column]
                ):
                    differences.append(column)

            if differences:
                status = "Mismatch"
            else:
                status = "Matched"

        statuses.append(status)
        mismatched_columns.append(differences)

    merged["Mismatched_Columns"] = mismatched_columns
    merged["Status"] = statuses

    merged.drop(columns=["_merge"], inplace=True)

    return merged


# --------------------------------------------------
# EXCEL REPORT GENERATION
# --------------------------------------------------

def create_excel_report(
    summary_df,
    complete_report,
    exceptions_report,
    duplicate_review
):

    output = io.BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        summary_df.to_excel(
            writer,
            sheet_name="Summary",
            index=False
        )

        complete_report.to_excel(
            writer,
            sheet_name="Complete Report",
            index=False
        )

        exceptions_report.to_excel(
            writer,
            sheet_name="Exceptions Report",
            index=False
        )

        duplicate_review.to_excel(
            writer,
            sheet_name="Duplicate Review",
            index=False
        )

        workbook = writer.book

        for worksheet in workbook.worksheets:

            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

            for column_cells in worksheet.columns:

                max_length = 0
                column_letter = column_cells[0].column_letter

                for cell in column_cells:

                    if cell.value is not None:
                        max_length = max(
                            max_length,
                            len(str(cell.value))
                        )

                worksheet.column_dimensions[
                    column_letter
                ].width = min(max_length + 3, 35)

        # Add a chart to the Summary sheet
        summary_sheet = workbook["Summary"]

        chart = BarChart()
        chart.title = "Reconciliation Results"
        chart.y_axis.title = "Number of Records"
        chart.x_axis.title = "Status"

        data = Reference(
            summary_sheet,
            min_col=2,
            min_row=1,
            max_row=5
        )

        categories = Reference(
            summary_sheet,
            min_col=1,
            min_row=2,
            max_row=5
        )

        chart.add_data(data, titles_from_data=True)
        chart.set_categories(categories)

        summary_sheet.add_chart(chart, "D2")

    output.seek(0)

    return output.getvalue()


# --------------------------------------------------
# STREAMLIT USER INTERFACE
# --------------------------------------------------

st.title("📊 DataMatch")
st.subheader("Intelligent File Comparison & Reconciliation System")

st.write(
    "Compare two Excel or CSV files, identify mismatches, "
    "find missing records, and review duplicates."
)

st.divider()

st.markdown("### Step 1: Upload your files")

col1, col2 = st.columns(2)

with col1:

    orders_file = st.file_uploader(
        "Upload Orders File",
        type=["csv", "xlsx"],
        key="orders_upload"
    )

with col2:

    payments_file = st.file_uploader(
        "Upload Payments File",
        type=["csv", "xlsx"],
        key="payments_upload"
    )


# --------------------------------------------------
# LOAD UPLOADED FILES
# --------------------------------------------------

orders_df = None
payments_df = None

if orders_file is not None:

    try:
        orders_df = load_file(orders_file)
        st.success("Orders file loaded successfully!")

    except Exception as error:
        st.error(str(error))

if payments_file is not None:

    try:
        payments_df = load_file(payments_file)
        st.success("Payments file loaded successfully!")

    except Exception as error:
        st.error(str(error))


# --------------------------------------------------
# FILE PREVIEW AND COMPARISON OPTIONS
# --------------------------------------------------

if orders_df is not None and payments_df is not None:

    st.divider()
    st.markdown("### Step 2: Review uploaded files")

    preview_col1, preview_col2 = st.columns(2)

    with preview_col1:
        st.write("**Orders Preview**")
        st.dataframe(orders_df.head(5), use_container_width=True)

    with preview_col2:
        st.write("**Payments Preview**")
        st.dataframe(payments_df.head(5), use_container_width=True)

    common_columns = [
        column
        for column in orders_df.columns
        if column in payments_df.columns
    ]

    if not common_columns:

        st.error(
            "No common columns were found. "
            "Both files need a matching ID column."
        )

    else:

        st.markdown("### Step 3: Configure comparison")

        key_column = st.selectbox(
            "Select the common ID column",
            common_columns
        )

        available_compare_columns = [
            column
            for column in common_columns
            if column != key_column
        ]

        compare_columns = st.multiselect(
            "Select columns to compare",
            available_compare_columns,
            default=available_compare_columns
        )

        st.caption(
            "Repeated IDs and records with missing IDs are flagged "
            "for review rather than automatically matched."
        )

        if st.button(
            "Compare Files",
            type="primary",
            use_container_width=True
        ):

            try:

                comparison = compare_files(
                    orders_df,
                    payments_df,
                    key_column,
                    compare_columns
                )

                orders_duplicates = detect_duplicates(
                    orders_df,
                    key_column,
                    "Orders"
                )

                payments_duplicates = detect_duplicates(
                    payments_df,
                    key_column,
                    "Payments"
                )

                duplicate_review = pd.concat(
                    [
                        orders_duplicates,
                        payments_duplicates
                    ],
                    ignore_index=True
                )

                if duplicate_review.empty:

                    duplicate_review = pd.DataFrame(
                        columns=[
                            "Source_File",
                            "Duplicate_Type",
                            "Record_ID",
                            "Occurrence_Count",
                            "Review_Status"
                        ]
                    )

                counts = comparison["Status"].value_counts()

                matched = int(counts.get("Matched", 0))
                mismatched = int(counts.get("Mismatch", 0))
                missing_payment = int(
                    counts.get("Missing Payment", 0)
                )
                missing_order = int(
                    counts.get("Missing Order", 0)
                )

                summary_df = pd.DataFrame({
                    "Status": [
                        "Matched",
                        "Mismatch",
                        "Missing Payment",
                        "Missing Order"
                    ],
                    "Record_Count": [
                        matched,
                        mismatched,
                        missing_payment,
                        missing_order
                    ]
                })

                exceptions_report = comparison[
                    comparison["Status"] != "Matched"
                ].copy()

                report_bytes = create_excel_report(
                    summary_df,
                    comparison,
                    exceptions_report,
                    duplicate_review
                )

                st.session_state["datamatch_results"] = {
                    "summary": summary_df,
                    "comparison": comparison,
                    "exceptions": exceptions_report,
                    "duplicates": duplicate_review,
                    "report": report_bytes
                }

                st.success("File comparison completed successfully!")

            except Exception as error:

                st.error(
                    f"Comparison failed: {error}"
                )


# --------------------------------------------------
# DISPLAY RESULTS
# --------------------------------------------------

if "datamatch_results" in st.session_state:

    results = st.session_state["datamatch_results"]

    summary_df = results["summary"]
    comparison = results["comparison"]
    exceptions_report = results["exceptions"]
    duplicate_review = results["duplicates"]

    st.divider()
    st.markdown("## Step 4: Reconciliation Results")

    summary_counts = dict(
        zip(
            summary_df["Status"],
            summary_df["Record_Count"]
        )
    )

    metric1, metric2, metric3, metric4 = st.columns(4)

    metric1.metric(
        "Matched",
        summary_counts["Matched"]
    )

    metric2.metric(
        "Mismatched",
        summary_counts["Mismatch"]
    )

    metric3.metric(
        "Missing Payments",
        summary_counts["Missing Payment"]
    )

    metric4.metric(
        "Missing Orders",
        summary_counts["Missing Order"]
    )

    st.markdown("### Comparison Chart")

    chart_data = summary_df.set_index("Status")

    st.bar_chart(chart_data)

    st.markdown("### Complete Comparison Report")

    st.dataframe(
        comparison,
        use_container_width=True,
        hide_index=True
    )

    st.markdown("### Exceptions Report")

    if exceptions_report.empty:
        st.success("No comparison exceptions found.")

    else:
        st.dataframe(
            exceptions_report,
            use_container_width=True,
            hide_index=True
        )

    st.markdown("### Duplicate Review Report")

    if duplicate_review.empty:

        st.success("No duplicate or missing ID issues found.")

    else:

        st.warning(
            "Records need manual review. Original records have not been deleted."
        )

        st.dataframe(
            duplicate_review,
            use_container_width=True,
            hide_index=True
        )

    st.divider()
    st.markdown("### Step 5: Download Excel Report")

    st.download_button(
        label="Download DataMatch Excel Report",
        data=results["report"],
        file_name="DataMatch_Reconciliation_Report.xlsx",
        mime=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        use_container_width=True
    )


# --------------------------------------------------
# FOOTER
# --------------------------------------------------

st.divider()

st.caption(
    "DataMatch | File Comparison & Reconciliation System"
)
