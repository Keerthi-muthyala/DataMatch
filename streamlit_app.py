
import streamlit as st
import pandas as pd
import io
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ==========================================================
# PAGE CONFIGURATION
# ==========================================================

st.set_page_config(
    page_title="DataMatch | Reconciliation System",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed"
)


# ==========================================================
# PROFESSIONAL LIGHT THEME
# ==========================================================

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
    padding-top: 2rem;
    padding-bottom: 3rem;
    max-width: 1250px;
}

.main-title {
    color: #15345B;
    font-size: 35px;
    font-weight: 800;
    margin-bottom: 0px;
}

.subtitle {
    color: #64748B;
    font-size: 15px;
    margin-top: 5px;
}

.section-title {
    color: #15345B;
    font-size: 21px;
    font-weight: 700;
    margin-top: 20px;
    margin-bottom: 12px;
}

.metric-card {
    background-color: #FFFFFF;
    border: 1px solid #E1EAF4;
    border-radius: 12px;
    padding: 19px 15px;
    box-shadow: 0 3px 12px rgba(24, 55, 90, 0.05);
    min-height: 112px;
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
    margin-top: 7px;
}

.info-card {
    background-color: #FFFFFF;
    border: 1px solid #E1EAF4;
    border-radius: 12px;
    padding: 18px;
    margin-bottom: 12px;
}

div[data-testid="stFileUploader"] {
    background-color: #FFFFFF;
    border: 1px dashed #A9C5E5;
    border-radius: 12px;
    padding: 12px;
}

.stButton > button {
    background-color: #1D5FA7;
    color: white;
    border: none;
    border-radius: 8px;
    font-weight: 600;
    padding: 10px 22px;
}

.stButton > button:hover {
    background-color: #164B85;
    color: white;
}

.stDownloadButton > button {
    background-color: #167A63;
    color: white;
    border: none;
    border-radius: 8px;
    font-weight: 600;
}

.stDownloadButton > button:hover {
    background-color: #10634F;
    color: white;
}

div[data-testid="stDataFrame"] {
    background-color: white;
    border-radius: 10px;
}

hr {
    border-color: #E1EAF4;
}

</style>
""", unsafe_allow_html=True)


# ==========================================================
# HEADER
# ==========================================================

st.markdown("""
<div style="background-color:#FFFFFF;
            padding:25px;
            border:1px solid #E1EAF4;
            border-radius:14px;
            margin-bottom:25px;">

    <div class="main-title">📊 DataMatch</div>

    <div class="subtitle">
        Intelligent File Comparison & Reconciliation System
    </div>

    <div style="margin-top:15px;
                color:#1D5FA7;
                font-size:13px;
                font-weight:600;">
        DATA VALIDATION &nbsp; | &nbsp;
        RECONCILIATION &nbsp; | &nbsp;
        EXCEPTION REPORTING
    </div>

</div>
""", unsafe_allow_html=True)


# ==========================================================
# HELPER FUNCTIONS
# ==========================================================

def read_file(uploaded_file):

    if uploaded_file is None:
        return None

    file_name = uploaded_file.name.lower()

    try:
        if file_name.endswith(".csv"):
            return pd.read_csv(uploaded_file)

        elif file_name.endswith(".xlsx") or file_name.endswith(".xls"):
            return pd.read_excel(uploaded_file)

        else:
            raise ValueError("Unsupported file format.")

    except Exception as error:
        raise ValueError(
            f"Unable to read {uploaded_file.name}: {error}"
        )


def normalize(value):

    if pd.isna(value):
        return None

    if isinstance(value, str):
        return value.strip()

    return value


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

            # Header formatting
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

            # Freeze header row
            worksheet.freeze_panes = "A2"

            # Add filters
            if worksheet.max_row >= 1:
                worksheet.auto_filter.ref = worksheet.dimensions

            # Auto-size columns
            for column_cells in worksheet.columns:

                max_length = 0
                column_letter = get_column_letter(
                    column_cells[0].column
                )

                for cell in column_cells:

                    if cell.value is not None:
                        max_length = max(
                            max_length,
                            len(str(cell.value))
                        )

                worksheet.column_dimensions[
                    column_letter
                ].width = min(max_length + 4, 40)

            # Highlight non-matched records
            headers = [
                cell.value for cell in worksheet[1]
            ]

            if "Status" in headers:

                status_column = headers.index("Status") + 1

                for row in range(2, worksheet.max_row + 1):

                    status = worksheet.cell(
                        row=row,
                        column=status_column
                    ).value

                    if status and status != "Matched":

                        for cell in worksheet[row]:

                            cell.fill = PatternFill(
                                fill_type="solid",
                                fgColor="FFF2CC"
                            )

            # Highlight duplicate review records
            if "Review_Status" in headers:

                review_column = headers.index(
                    "Review_Status"
                ) + 1

                for row in range(2, worksheet.max_row + 1):

                    status = worksheet.cell(
                        row=row,
                        column=review_column
                    ).value

                    if status == "Needs Review":

                        for cell in worksheet[row]:

                            cell.fill = PatternFill(
                                fill_type="solid",
                                fgColor="FCE4D6"
                            )

    output.seek(0)

    return output.getvalue()


# ==========================================================
# FILE UPLOAD SECTION
# ==========================================================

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


# ==========================================================
# COMPARISON PROCESS
# ==========================================================

if st.button(
    "Run Reconciliation",
    use_container_width=True
):

    if orders_file is None or payments_file is None:

        st.warning(
            "Please upload both Orders and Payments files."
        )

    else:

        try:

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

            # Work on copies; original uploaded files stay unchanged
            orders = orders.copy()
            payments = payments.copy()

            # Normalize the key so numeric and text IDs can match
            orders["Order_ID"] = (
                orders["Order_ID"]
                .astype("string")
                .str.strip()
            )

            payments["Order_ID"] = (
                payments["Order_ID"]
                .astype("string")
                .str.strip()
            )

            # Reject blank identifiers
            if (
                orders["Order_ID"].isna().any()
                or payments["Order_ID"].isna().any()
                or orders["Order_ID"].eq("").any()
                or payments["Order_ID"].eq("").any()
            ):

                st.error(
                    "Blank Order_ID values were found. "
                    "Please correct the files and upload again."
                )

                st.stop()

            # Identify common non-key columns
            common_columns = [
                column
                for column in orders.columns
                if column in payments.columns
                and column != "Order_ID"
            ]

            if not common_columns:

                st.warning(
                    "No common columns were found for comparison "
                    "besides Order_ID."
                )

            # ==================================================
            # DUPLICATE DETECTION
            # ==================================================

            orders_duplicate_mask = orders[
                "Order_ID"
            ].duplicated(keep=False)

            payments_duplicate_mask = payments[
                "Order_ID"
            ].duplicated(keep=False)

            orders_duplicates = orders[
                orders_duplicate_mask
            ].copy()

            payments_duplicates = payments[
                payments_duplicate_mask
            ].copy()

            duplicate_reports = []

            if not orders_duplicates.empty:

                orders_duplicates["Source"] = "Orders"

                orders_duplicates[
                    "Occurrence_Count"
                ] = orders_duplicates.groupby(
                    "Order_ID"
                )["Order_ID"].transform("size")

                orders_duplicates[
                    "Review_Status"
                ] = "Needs Review"

                duplicate_reports.append(
                    orders_duplicates
                )

            if not payments_duplicates.empty:

                payments_duplicates["Source"] = "Payments"

                payments_duplicates[
                    "Occurrence_Count"
                ] = payments_duplicates.groupby(
                    "Order_ID"
                )["Order_ID"].transform("size")

                payments_duplicates[
                    "Review_Status"
                ] = "Needs Review"

                duplicate_reports.append(
                    payments_duplicates
                )

            if duplicate_reports:

                duplicate_report = pd.concat(
                    duplicate_reports,
                    ignore_index=True
                )

                duplicate_report = duplicate_report[
                    ["Source", "Order_ID"]
                    + common_columns
                    + ["Occurrence_Count", "Review_Status"]
                ]

            else:

                duplicate_report = pd.DataFrame(
                    columns=[
                        "Source",
                        "Order_ID"
                    ] + common_columns + [
                        "Occurrence_Count",
                        "Review_Status"
                    ]
                )

            # Exclude all repeated IDs from comparison
            # so ambiguous records are manually reviewed
            orders_clean = orders[
                ~orders_duplicate_mask
            ].copy()

            payments_clean = payments[
                ~payments_duplicate_mask
            ].copy()

            # ==================================================
            # RECONCILIATION ENGINE
            # ==================================================

            report = pd.merge(
                orders_clean,
                payments_clean,
                on="Order_ID",
                how="outer",
                suffixes=("_Order", "_Payment"),
                indicator=True
            )

            mismatch_columns = []

            for column in common_columns:

                order_column = column + "_Order"
                payment_column = column + "_Payment"

                report[order_column] = report[
                    order_column
                ].astype(object)

                report[payment_column] = report[
                    payment_column
                ].astype(object)

                mismatch_columns.append(column)

            detailed_mismatches = []

            statuses = []

            for _, row in report.iterrows():

                if row["_merge"] == "left_only":

                    statuses.append("Missing Payment")
                    continue

                elif row["_merge"] == "right_only":

                    statuses.append("Missing Order")
                    continue

                mismatches = []

                for column in common_columns:

                    order_value = normalize(
                        row[column + "_Order"]
                    )

                    payment_value = normalize(
                        row[column + "_Payment"]
                    )

                    if order_value != payment_value:

                        mismatches.append(column)

                        detailed_mismatches.append({
                            "Order_ID": row["Order_ID"],
                            "Mismatched_Column": column,
                            "Orders_Value": order_value,
                            "Payments_Value": payment_value
                        })

                if mismatches:

                    statuses.append("Mismatch")

                else:

                    statuses.append("Matched")

            report["Mismatched_Columns"] = [
                [
                    item["Mismatched_Column"]
                    for item in detailed_mismatches
                    if item["Order_ID"] == order_id
                ]
                for order_id in report["Order_ID"]
            ]

            report["Status"] = statuses

            report.drop(
                columns=["_merge"],
                inplace=True
            )

            # Put important columns in a clear order
            report = report[
                ["Order_ID"]
                + [
                    column + "_Order"
                    for column in common_columns
                ]
                + [
                    column + "_Payment"
                    for column in common_columns
                ]
                + ["Mismatched_Columns", "Status"]
            ]

            mismatch_report = pd.DataFrame(
                detailed_mismatches,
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

            # ==================================================
            # SUMMARY
            # ==================================================

            matched_count = int(
                (report["Status"] == "Matched").sum()
            )

            mismatch_count = int(
                (report["Status"] == "Mismatch").sum()
            )

            missing_payment_count = int(
                (report["Status"] == "Missing Payment").sum()
            )

            missing_order_count = int(
                (report["Status"] == "Missing Order").sum()
            )

            duplicate_count = len(duplicate_report)

            total_processed = (
                len(report) + duplicate_count
            )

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
                    total_processed,
                    matched_count,
                    mismatch_count,
                    missing_payment_count,
                    missing_order_count,
                    duplicate_count
                ]
            })

            # ==================================================
            # DASHBOARD
            # ==================================================

            st.markdown("---")

            st.markdown(
                '<div class="section-title">'
                '2. Reconciliation Dashboard'
                '</div>',
                unsafe_allow_html=True
            )

            metrics = [
                ("Total Records Processed", total_processed),
                ("Matched", matched_count),
                ("Mismatched", mismatch_count),
                ("Missing Payment", missing_payment_count),
                ("Missing Order", missing_order_count),
                ("Duplicate Records", duplicate_count)
            ]

            metric_columns = st.columns(3)

            for index, (label, value) in enumerate(metrics):

                with metric_columns[index % 3]:

                    st.markdown(
                        f"""
                        <div class="metric-card">
                            <div class="metric-label">
                                {label}
                            </div>
                            <div class="metric-value">
                                {value:,}
                            </div>
                        </div>
                        """,
                        unsafe_allow_html=True
                    )

            # ==================================================
            # CHART
            # ==================================================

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
                    matched_count,
                    mismatch_count,
                    missing_pa