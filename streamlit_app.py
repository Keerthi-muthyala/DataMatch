
import streamlit as st
import pandas as pd
import io

from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# =========================================================
# 1. PAGE CONFIGURATION
# =========================================================

st.set_page_config(
    page_title="DataMatch | Reconciliation System",
    page_icon="📊",
    layout="wide"
)


# =========================================================
# 2. PROFESSIONAL LIGHT THEME
# =========================================================

st.markdown("""
<style>

.stApp {
    background-color: #F5F8FC;
    color: #243247;
}

[data-testid="stHeader"] {
    background-color: #FFFFFF;
}

.block-container {
    max-width: 1250px;
    padding-top: 2rem;
    padding-bottom: 3rem;
}

.main-title {
    color: #15345B;
    font-size: 36px;
    font-weight: 800;
}

.subtitle {
    color: #64748B;
    font-size: 15px;
}

.section-title {
    color: #15345B;
    font-size: 21px;
    font-weight: 700;
    margin-top: 22px;
    margin-bottom: 12px;
}

.metric-card {
    background-color: #FFFFFF;
    border: 1px solid #E1EAF4;
    border-radius: 12px;
    padding: 20px;
    min-height: 110px;
    box-shadow: 0 3px 12px rgba(24,55,90,0.05);
}

.metric-label {
    color: #64748B;
    font-size: 13px;
    font-weight: 600;
}

.metric-value {
    color: #15345B;
    font-size: 29px;
    font-weight: 800;
    margin-top: 8px;
}

.info-card {
    background-color: #FFFFFF;
    border: 1px solid #E1EAF4;
    border-radius: 12px;
    padding: 18px;
}

.stButton > button {
    background-color: #1D5FA7;
    color: white;
    border-radius: 8px;
    border: none;
    font-weight: 600;
}

.stButton > button:hover {
    background-color: #164B85;
    color: white;
}

.stDownloadButton > button {
    background-color: #167A63;
    color: white;
    border-radius: 8px;
    border: none;
    font-weight: 600;
}

.stDownloadButton > button:hover {
    background-color: #10634F;
    color: white;
}

div[data-testid="stFileUploader"] {
    background-color: #FFFFFF;
    border: 1px dashed #A9C5E5;
    border-radius: 12px;
    padding: 12px;
}

</style>
""", unsafe_allow_html=True)


# =========================================================
# 3. HELPER FUNCTIONS
# =========================================================

def read_file(uploaded_file):

    try:

        uploaded_file.seek(0)
        filename = uploaded_file.name.lower()

        if filename.endswith(".csv"):
            return pd.read_csv(uploaded_file)

        if filename.endswith((".xlsx", ".xls")):
            return pd.read_excel(uploaded_file)

        raise ValueError("Unsupported file format.")

    except Exception as error:

        st.error(
            f"Could not read {uploaded_file.name}: {error}"
        )

        st.stop()


def normalize(value):

    if pd.isna(value):
        return None

    if isinstance(value, str):
        return value.strip()

    return value


def make_duplicate_report(
    orders,
    payments,
    common_columns
):

    orders_mask = orders["Order_ID"].duplicated(
        keep=False
    )

    payments_mask = payments["Order_ID"].duplicated(
        keep=False
    )

    orders_duplicates = orders[orders_mask].copy()
    payments_duplicates = payments[payments_mask].copy()

    duplicate_frames = []

    if not orders_duplicates.empty:

        orders_duplicates["Source"] = "Orders"

        orders_duplicates["Occurrence_Count"] = (
            orders_duplicates.groupby(
                "Order_ID"
            )["Order_ID"].transform("size")
        )

        orders_duplicates["Review_Status"] = "Needs Review"

        duplicate_frames.append(orders_duplicates)

    if not payments_duplicates.empty:

        payments_duplicates["Source"] = "Payments"

        payments_duplicates["Occurrence_Count"] = (
            payments_duplicates.groupby(
                "Order_ID"
            )["Order_ID"].transform("size")
        )

        payments_duplicates["Review_Status"] = "Needs Review"

        duplicate_frames.append(payments_duplicates)

    duplicate_columns = (
        ["Source", "Order_ID"]
        + common_columns
        + ["Occurrence_Count", "Review_Status"]
    )

    if duplicate_frames:

        duplicate_report = pd.concat(
            duplicate_frames,
            ignore_index=True
        )

        duplicate_report = duplicate_report[
            duplicate_columns
        ]

    else:

        duplicate_report = pd.DataFrame(
            columns=duplicate_columns
        )

    clean_orders = orders[~orders_mask].copy()
    clean_payments = payments[~payments_mask].copy()

    return (
        duplicate_report,
        clean_orders,
        clean_payments
    )


def build_comparison(
    orders,
    payments,
    common_columns
):

    merged = pd.merge(
        orders,
        payments,
        on="Order_ID",
        how="outer",
        suffixes=("_Order", "_Payment"),
        indicator=True
    )

    statuses = []
    mismatch_lists = []
    mismatch_details = []

    for _, row in merged.iterrows():

        if row["_merge"] == "left_only":

            statuses.append("Missing Payment")
            mismatch_lists.append([])
            continue

        if row["_merge"] == "right_only":

            statuses.append("Missing Order")
            mismatch_lists.append([])
            continue

        current_mismatches = []

        for column in common_columns:

            order_value = normalize(
                row[column + "_Order"]
            )

            payment_value = normalize(
                row[column + "_Payment"]
            )

            if order_value != payment_value:

                current_mismatches.append(column)

                mismatch_details.append({
                    "Order_ID": row["Order_ID"],
                    "Mismatched_Column": column,
                    "Orders_Value": order_value,
                    "Payments_Value": payment_value
                })

        mismatch_lists.append(current_mismatches)

        if current_mismatches:
            statuses.append("Mismatch")
        else:
            statuses.append("Matched")

    merged["Mismatched_Columns"] = mismatch_lists
    merged["Status"] = statuses

    merged.drop(
        columns=["_merge"],
        inplace=True
    )

    report_columns = (
        ["Order_ID"]
        + [column + "_Order" for column in common_columns]
        + [column + "_Payment" for column in common_columns]
        + ["Mismatched_Columns", "Status"]
    )

    report = merged[report_columns].copy()

    mismatch_report = pd.DataFrame(
        mismatch_details,
        columns=[
            "Order_ID",
            "Mismatched_Column",
            "Orders_Value",
            "Payments_Value"
        ]
    )

    exceptions_report = report[
        report["Status"] != "Matched"
    ].copy()

    return report, mismatch_report, exceptions_report


def make_summary(
    report,
    duplicate_report
):

    matched = int(
        (report["Status"] == "Matched").sum()
    )

    mismatched = int(
        (report["Status"] == "Mismatch").sum()
    )

    missing_payment = int(
        (report["Status"] == "Missing Payment").sum()
    )

    missing_order = int(
        (report["Status"] == "Missing Order").sum()
    )

    duplicates = len(duplicate_report)

    total = len(report) + duplicates

    summary = pd.DataFrame({
        "Metric": [
            "Total Records Processed",
            "Matched",
            "Mismatched",
            "Missing Payment",
            "Missing Order",
            "Duplicate Records"
        ],
        "Count": [
            total,
            matched,
            mismatched,
            missing_payment,
            missing_order,
            duplicates
        ]
    })

    return summary, {
        "Total Records Processed": total,
        "Matched": matched,
        "Mismatched": mismatched,
        "Missing Payment": missing_payment,
        "Missing Order": missing_order,
        "Duplicate Records": duplicates
    }


def format_excel(dataframes):

    output = io.BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        for sheet_name, dataframe in dataframes.items():

            dataframe.to_excel(
                writer,
                sheet_name=sheet_name,
                index=False
            )

            worksheet = writer.sheets[sheet_name]

            header_fill = PatternFill(
                fill_type="solid",
                fgColor="17365D"
            )

            header_font = Font(
                color="FFFFFF",
                bold=True
            )

            for cell in worksheet[1]:

                cell.fill = header_fill
                cell.font = header_font

                cell.alignment = Alignment(
                    horizontal="center",
                    vertical="center"
                )

            worksheet.freeze_panes = "A2"

            worksheet.auto_filter.ref = worksheet.dimensions

            for column_cells in worksheet.columns:

                max_length = 0

                letter = get_column_letter(
                    column_cells[0].column
                )

                for cell in column_cells:

                    if cell.value is not None:

                        max_length = max(
                            max_length,
                            len(str(cell.value))
                        )

                worksheet.column_dimensions[
                    letter
                ].width = min(max_length + 4, 40)

            headers = [
                cell.value for cell in worksheet[1]
            ]

            if "Status" in headers:

                status_index = headers.index("Status") + 1

                for row_number in range(
                    2,
                    worksheet.max_row + 1
                ):

                    status = worksheet.cell(
                        row=row_number,
                        column=status_index
                    ).value

                    if status and status != "Matched":

                        for cell in worksheet[row_number]:

                            cell.fill = PatternFill(
                                fill_type="solid",
                                fgColor="FFF2CC"
                            )

            if "Review_Status" in headers:

                review_index = (
                    headers.index("Review_Status") + 1
                )

                for row_number in range(
                    2,
                    worksheet.max_row + 1
                ):

                    review_status = worksheet.cell(
                        row=row_number,
                        column=review_index
                    ).value

                    if review_status == "Needs Review":

                        for cell in worksheet[row_number]:

                            cell.fill = PatternFill(
                                fill_type="solid",
                                fgColor="FCE4D6"
                            )

    output.seek(0)

    return output.getvalue()


# =========================================================
# 4. APPLICATION HEADER
# =========================================================

st.markdown("""
<div style="
    background-color:#FFFFFF;
    padding:25px;
    border:1px solid #E1EAF4;
    border-radius:14px;
    margin-bottom:25px;
">

    <div class="main-title">📊 DataMatch</div>

    <div class="subtitle">
        Intelligent File Comparison & Reconciliation System
    </div>

    <div style="
        margin-top:15px;
        color:#1D5FA7;
        font-size:13px;
        font-weight:600;
    ">
        DATA VALIDATION | RECONCILIATION | EXCEPTION REPORTING
    </div>

</div>
""", unsafe_allow_html=True)


# =========================================================
# 5. FILE UPLOAD SECTION
# =========================================================

st.markdown(
    '<div class="section-title">1. Upload Files</div>',
    unsafe_allow_html=True
)

col1, col2 = st.columns(2)

with col1:

    st.markdown("**Orders File**")

    orders_file = st.file_uploader(
        "Upload Orders Excel or CSV",
        type=["xlsx", "xls", "csv"],
        key="orders_upload"
    )

with col2:

    st.markdown("**Payments File**")

    payments_file = st.file_uploader(
        "Upload Payments Excel or CSV",
        type=["xlsx", "xls", "csv"],
        key="payments_upload"
    )


# =========================================================
# 6. RUN RECONCILIATION
# =========================================================

if st.button(
    "Run Reconciliation",
    use_container_width=True
):

    if orders_file is None or payments_file is None:

        st.warning("Please upload both files.")

    else:

        orders = read_file(orders_file)
        payments = read_file(payments_file)

        if orders.empty or payments.empty:

            st.error(
                "One or both uploaded files contain no records."
            )

            st.stop()

        if "Order_ID" not in orders.columns:

            st.error(
                "Order_ID column is missing in Orders file."
            )

            st.stop()

        if "Order_ID" not in payments.columns:

            st.error(
                "Order_ID column is missing in Payments file."
            )

            st.stop()

        # Work on copies
        orders = orders.copy()
        payments = payments.copy()

        # Normalize identifier values
        orders["Order_ID"] = (
            orders["Order_ID"].astype("string").str.strip()
        )

        payments["Order_ID"] = (
            payments["Order_ID"].astype("string").str.strip()
        )

        # Check blank identifiers
        invalid_orders = (
            orders["Order_ID"].isna()
            | orders["Order_ID"].eq("")
        )

        invalid_payments = (
            payments["Order_ID"].isna()
            | payments["Order_ID"].eq("")
        )

        if invalid_orders.any() or invalid_payments.any():

            st.error(
                "Blank Order_ID values found. "
                "Please correct the files before comparing."
            )

            st.stop()

        # Find common comparison columns
        common_columns = [
            column
            for column in orders.columns
            if column in payments.columns
            and column != "Order_ID"
        ]

        # Detect duplicates and prepare clean files
        (
            duplicate_report,
            clean_orders,
            clean_payments
        ) = make_duplicate_report(
            orders,
            payments,
            common_columns
        )

        # Run comparison
        (
            report,
            mismatch_report,
            exceptions_report
        ) = build_comparison(
            clean_orders,
            clean_payments,
            common_columns
        )

        # Create summary
        summary, counts = make_summary(
            report,
            duplicate_report
        )

        # =================================================
        # 7. DASHBOARD
        # =================================================

        st.markdown("---")

        st.markdown(
            '<div class="section-title">'
            '2. Reconciliation Dashboard'
            '</div>',
            unsafe_allow_html=True
        )

        metrics = list(counts.items())

        metric_columns = st.columns(3)

        for index, (label, value) in enumerate(metrics):

            with metric_columns[index % 3]:

                st.markdown(
                    f"""
                    <div class="metric-card">
                        <div class="metric-label">{label}</div>
                        <div class="metric-value">{value:,}</div>
                    </div>
                    """,
                    unsafe_allow_html=True
                )

        # =================================================
        # 8. RECONCILIATION CHART
        # =================================================

        st.markdown(
            '<div class="section-title">'
            '3. Reconciliation Summary'
            '</div>',
            unsafe_allow_html=True
        )

        chart_data = pd.DataFrame({
            "Status": [
                "Matched",
                "Mismatch",
                "Missing Payment",
                "Missing Order",
                "Duplicates"
            ],
            "Records": [
                counts["Matched"],
                counts["Mismatched"],
                counts["Missing Payment"],
                counts["Missing Order"],
                counts["Duplicate Records"]
            ]
        })

        st.bar_chart(
            chart_data.set_index("Status")
        )

        # =================================================
        # 9. COMPLETE COMPARISON REPORT
        # =================================================

        st.markdown(
            '<div class="section-title">'
            '4. Complete Comparison Report'
            '</div>',
            unsafe_allow_html=True
        )

        st.dataframe(
            report,
            use_container_width=True,
            hide_index=True
        )

        # =================================================
        # 10. MISMATCH ANALYSIS
        # =================================================

        st.markdown(
            '<div class="section-title">'
            '5. Detailed Mismatch Analysis'
            '</div>',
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

        # =================================================
        # 11. EXCEPTIONS REPORT
        # =================================================

        st.markdown(
            '<div class="section-title">'
            '6. Exceptions Report'
            '</div>',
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

        # =================================================
        # 12. DUPLICATE REVIEW
        # =================================================

        st.markdown(
            '<div class="section-title">'
            '7. Duplicate Review Report'
            '</div>',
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

        # =================================================
        # 13. EXCEL REPORT
        # =================================================

        
st.markdown(
    '<div class="section-title">'
    '8. Download Reconciliation Report'
    '</div>',
    unsafe_allow_html=True
)

excel_data = format_excel({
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
        Your reconciliation report is ready to download.
    </p>
</div>
""", unsafe_allow_html=True)

st.download_button(
    label="Download Excel Report",
    data=excel_data,
    file_name="DataMatch_Reconciliation_Report.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

st.markdown("---")
st.caption("DataMatch | Intelligent File Comparison & Reconciliation System")
