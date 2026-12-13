
import io
import pandas as pd
import streamlit as st
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------
# PAGE SETUP AND DESIGN
# ---------------------------------------------------------
st.set_page_config(
    page_title="DataMatch | Reconciliation",
    page_icon="📊",
    layout="wide"
)

st.markdown("""
<style>
.stApp { background-color: #F7F9FC; color: #172B4D; }
.block-container { padding-top: 2rem; }
.main-title { color: #17365D; font-size: 34px; font-weight: 800; }
.subtitle { color: #64748B; font-size: 16px; margin-bottom: 8px; }
.section-title {
    color: #17365D; font-size: 20px; font-weight: 700;
    border-bottom: 2px solid #DCE7F5; padding-bottom: 8px;
    margin-top: 22px; margin-bottom: 12px;
}
.info-card {
    background: #FFFFFF; border: 1px solid #DCE7F5;
    border-radius: 10px; padding: 16px; margin: 10px 0;
}
div[data-testid="stMetric"] {
    background: #FFFFFF; border: 1px solid #DCE7F5;
    padding: 14px; border-radius: 10px;
}
</style>
""", unsafe_allow_html=True)

st.markdown(
    '<div class="main-title">📊 DataMatch</div>',
    unsafe_allow_html=True
)

st.markdown(
    '<div class="subtitle">Intelligent File Comparison & Reconciliation System</div>',
    unsafe_allow_html=True
)

st.markdown(
    '<div style="color:#1D5FA7;font-size:13px;font-weight:600;">'
    'DATA VALIDATION | RECONCILIATION | EXCEPTION REPORTING</div>',
    unsafe_allow_html=True
)

# ---------------------------------------------------------
# HELPER FUNCTIONS
# ---------------------------------------------------------

def read_uploaded_file(uploaded_file):
    file_name = uploaded_file.name.lower()

    if file_name.endswith(".csv"):
        return pd.read_csv(uploaded_file)

    if file_name.endswith((".xlsx", ".xls")):
        return pd.read_excel(uploaded_file)

    raise ValueError("Unsupported file type. Upload CSV or Excel.")


def clean_column_names(df):
    df = df.copy()
    df.columns = [str(column).strip() for column in df.columns]
    return df


def build_duplicate_report(orders, payments):
    duplicate_frames = []

    for source_name, df in [
        ("Orders", orders),
        ("Payments", payments)
    ]:
        duplicated = df[
            df["Order_ID"].duplicated(keep=False)
        ].copy()

        if not duplicated.empty:
            counts = duplicated.groupby(
                "Order_ID"
            )["Order_ID"].transform("size")

            duplicated.insert(0, "Source", source_name)
            duplicated["Occurrence_Count"] = counts
            duplicated["Review_Status"] = "Needs Review"

            duplicate_frames.append(duplicated)

    if duplicate_frames:
        return pd.concat(
            duplicate_frames,
            ignore_index=True
        )

    return pd.DataFrame(
        columns=[
            "Source",
            "Order_ID",
            "Occurrence_Count",
            "Review_Status"
        ]
    )


def compare_files(orders, payments):

    # Exclude all occurrences of duplicate IDs
    orders_unique = orders.drop_duplicates(
        subset=["Order_ID"],
        keep=False
    ).copy()

    payments_unique = payments.drop_duplicates(
        subset=["Order_ID"],
        keep=False
    ).copy()

    merged = orders_unique.merge(
        payments_unique,
        on="Order_ID",
        how="outer",
        suffixes=("_Order", "_Payment"),
        indicator=True
    )

    order_columns = [
        c for c in orders.columns if c != "Order_ID"
    ]

    payment_columns = [
        c for c in payments.columns if c != "Order_ID"
    ]

    common_columns = [
        c for c in order_columns if c in payment_columns
    ]

    statuses = []
    mismatch_columns_per_row = []

    for _, row in merged.iterrows():

        if row["_merge"] == "left_only":
            statuses.append("Missing Payment")
            mismatch_columns_per_row.append([])

        elif row["_merge"] == "right_only":
            statuses.append("Missing Order")
            mismatch_columns_per_row.append([])

        else:
            mismatches = []

            for column in common_columns:

                left_value = row.get(
                    f"{column}_Order"
                )

                right_value = row.get(
                    f"{column}_Payment"
                )

                left_missing = pd.isna(left_value)
                right_missing = pd.isna(right_value)

                if left_missing and right_missing:
                    continue

                if (
                    left_missing != right_missing
                    or left_value != right_value
                ):
                    mismatches.append(column)

            mismatch_columns_per_row.append(mismatches)

            if mismatches:
                statuses.append("Mismatch")
            else:
                statuses.append("Matched")

    merged["Mismatched_Columns"] = mismatch_columns_per_row
    merged["Status"] = statuses

    merged = merged.drop(columns=["_merge"])

    mismatch_rows = []

    for _, row in merged.iterrows():

        for column in row["Mismatched_Columns"]:

            mismatch_rows.append({
                "Order_ID": row["Order_ID"],
                "Column": column,
                "Orders_Value": row.get(
                    f"{column}_Order"
                ),
                "Payments_Value": row.get(
                    f"{column}_Payment"
                )
            })

    mismatch_report = pd.DataFrame(
        mismatch_rows,
        columns=[
            "Order_ID",
            "Column",
            "Orders_Value",
            "Payments_Value"
        ]
    )

    return merged, mismatch_report


def create_summary(report, duplicate_report):

    if report.empty:
        counts = {}
    else:
        counts = report["Status"].value_counts()

    return pd.DataFrame([
        {
            "Metric": "Records Compared",
            "Value": len(report)
        },
        {
            "Metric": "Matched",
            "Value": int(counts.get("Matched", 0))
        },
        {
            "Metric": "Mismatched",
            "Value": int(counts.get("Mismatch", 0))
        },
        {
            "Metric": "Missing Payment",
            "Value": int(counts.get("Missing Payment", 0))
        },
        {
            "Metric": "Missing Order",
            "Value": int(counts.get("Missing Order", 0))
        },
        {
            "Metric": "Duplicate Rows Requiring Review",
            "Value": len(duplicate_report)
        }
    ])


def create_excel_report(sheets):

    output = io.BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        for sheet_name, dataframe in sheets.items():
            dataframe.to_excel(
                writer,
                sheet_name=sheet_name,
                index=False
            )

        workbook = writer.book

        header_fill = PatternFill(
            fill_type="solid",
            fgColor="17365D"
        )

        header_font = Font(
            color="FFFFFF",
            bold=True
        )

        exception_fill = PatternFill(
            fill_type="solid",
            fgColor="FCE4D6"
        )

        for worksheet in workbook.worksheets:

            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

            for cell in worksheet[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(
                    horizontal="center"
                )

            for column_cells in worksheet.columns:

                max_length = 0

                column_letter = get_column_letter(
                    column_cells[0].column
                )

                for cell in column_cells:
                    value = (
                        "" if cell.value is None
                        else str(cell.value)
                    )

                    max_length = max(
                        max_length,
                        len(value)
                    )

                worksheet.column_dimensions[
                    column_letter
                ].width = min(
                    max(max_length + 2, 12),
                    35
                )

            if worksheet.title == "Complete Report":

                headers = {
                    cell.value: cell.column
                    for cell in worksheet[1]
                }

                status_column = headers.get("Status")

                if status_column:

                    for row_number in range(
                        2,
                        worksheet.max_row + 1
                    ):

                        status = worksheet.cell(
                            row=row_number,
                            column=status_column
                        ).value

                        if status != "Matched":

                            for cell in worksheet[row_number]:
                                cell.fill = exception_fill

    output.seek(0)

    return output.getvalue()


# ---------------------------------------------------------
# FILE UPLOAD
# ---------------------------------------------------------

st.markdown(
    '<div class="section-title">1. Upload Files</div>',
    unsafe_allow_html=True
)

left_column, right_column = st.columns(2)

with left_column:

    orders_file = st.file_uploader(
        "Orders File",
        type=["xlsx", "xls", "csv"],
        help="Upload the Orders Excel or CSV file."
    )

with right_column:

    payments_file = st.file_uploader(
        "Payments File",
        type=["xlsx", "xls", "csv"],
        help="Upload the Payments Excel or CSV file."
    )


# ---------------------------------------------------------
# VALIDATION AND RECONCILIATION
# ---------------------------------------------------------

if orders_file is not None and payments_file is not None:

    try:

        orders_df = clean_column_names(
            read_uploaded_file(orders_file)
        )

        payments_df = clean_column_names(
            read_uploaded_file(payments_file)
        )

        st.success("Both files loaded successfully!")

        # FILE PREVIEW

        st.markdown(
            '<div class="section-title">2. File Preview</div>',
            unsafe_allow_html=True
        )

        preview_left, preview_right = st.columns(2)

        with preview_left:

            st.markdown("**Orders Preview**")

            st.dataframe(
                orders_df.head(10),
                use_container_width=True,
                hide_index=True
            )

        with preview_right:

            st.markdown("**Payments Preview**")

            st.dataframe(
                payments_df.head(10),
                use_container_width=True,
                hide_index=True
            )

        # INPUT VALIDATION

        if "Order_ID" not in orders_df.columns:
            st.error(
                "The Orders file must contain an 'Order_ID' column."
            )
            st.stop()

        if "Order_ID" not in payments_df.columns:
            st.error(
                "The Payments file must contain an 'Order_ID' column."
            )
            st.stop()

        if (
            orders_df["Order_ID"].isna().any()
            or payments_df["Order_ID"].isna().any()
        ):
            st.error(
                "Order_ID contains blank values. "
                "Please correct the files and upload again."
            )
            st.stop()

        # GENERATE REPORTS

        duplicate_report = build_duplicate_report(
            orders_df,
            payments_df
        )

        report, mismatch_report = compare_files(
            orders_df,
            payments_df
        )

        exceptions_report = report[
            report["Status"] != "Matched"
        ].copy()

        summary = create_summary(
            report,
            duplicate_report
        )

        # -------------------------------------------------
        # DASHBOARD
        # -------------------------------------------------

        st.markdown(
            '<div class="section-title">3. Reconciliation Dashboard</div>',
            unsafe_allow_html=True
        )

        if report.empty:
            status_counts = {}
        else:
            status_counts = report["Status"].value_counts()

        metrics = [
            (
                "Matched",
                int(status_counts.get("Matched", 0))
            ),
            (
                "Mismatched",
                int(status_counts.get("Mismatch", 0))
            ),
            (
                "Missing Payment",
                int(status_counts.get("Missing Payment", 0))
            ),
            (
                "Missing Order",
                int(status_counts.get("Missing Order", 0))
            ),
            (
                "Duplicate Rows",
                len(duplicate_report)
            )
        ]

        metric_columns = st.columns(5)

        for metric_column, (label, value) in zip(
            metric_columns,
            metrics
        ):
            metric_column.metric(label, value)

        if not report.empty:

            chart_data = pd.DataFrame({
                "Status": [
                    "Matched",
                    "Mismatch",
                    "Missing Payment",
                    "Missing Order"
                ],
                "Records": [
                    int(status_counts.get("Matched", 0)),
                    int(status_counts.get("Mismatch", 0)),
                    int(status_counts.get("Missing Payment", 0)),
                    int(status_counts.get("Missing Order", 0))
                ]
            }).set_index("Status")

            st.bar_chart(chart_data)

        # -------------------------------------------------
        # COMPLETE REPORT
        # -------------------------------------------------

        st.markdown(
            '<div class="section-title">4. Complete Comparison Report</div>',
            unsafe_allow_html=True
        )

        st.dataframe(
            report,
            use_container_width=True,
            hide_index=True
        )

        # -------------------------------------------------
        # MISMATCH ANALYSIS
        # -------------------------------------------------

        st.markdown(
            '<div class="section-title">5. Detailed Mismatch Analysis</div>',
            unsafe_allow_html=True
        )

        if mismatch_report.empty:

            st.success("No mismatches found.")

        else:

            st.dataframe(
                mismatch_report,
                use_container_width=True,
                hide_index=True
            )

        # -------------------------------------------------
        # EXCEPTIONS REPORT
        # -------------------------------------------------

        st.markdown(
            '<div class="section-title">6. Exceptions Report</div>',
            unsafe_allow_html=True
        )

        if exceptions_report.empty:

            st.success("No exceptions found.")

        else:

            st.dataframe(
                exceptions_report,
                use_container_width=True,
                hide_index=True
            )

        # -------------------------------------------------
        # DUPLICATE REVIEW
        # -------------------------------------------------

        st.markdown(
            '<div class="section-title">7. Duplicate Review Report</div>',
            unsafe_allow_html=True
        )

        if duplicate_report.empty:

            st.success("No duplicate records found.")

        else:

            st.warning(
                "Duplicate records require manual review. "
                "Original uploaded files remain unchanged."
            )

            st.dataframe(
                duplicate_report,
                use_container_width=True,
                hide_index=True
            )

        # -------------------------------------------------
        # EXCEL REPORT
        # -------------------------------------------------

        st.markdown(
            '<div class="section-title">8. Download Reconciliation Report</div>',
            unsafe_allow_html=True
        )

        excel_data = create_excel_report({
            "Summary": summary,
            "Complete Report": report,
            "Exceptions": exceptions_report,
            "Mismatch Details": mismatch_report,
            "Duplicate Review": duplicate_report
        })

        st.markdown("""
        <div class="info-card">
            <b>Excel report is ready.</b>
            <p style="color:#64748B;">
                Download the multi-sheet reconciliation report below.
            </p>
        </div>
        """, unsafe_allow_html=True)

        st.download_button(
            label="Download Excel Report",
            data=excel_data,
            file_name="DataMatch_Reconciliation_Report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as error:

        st.error(
            f"Unable to process the uploaded files: {error}"
        )

else:

    st.info(
        "Upload both the Orders and Payments files "
        "to begin reconciliation."
    )


# ---------------------------------------------------------
# FOOTER
# ---------------------------------------------------------

st.markdown("---")

st.caption(
    "DataMatch | Intelligent File Comparison & Reconciliation System"
)
