
import streamlit as st
import pandas as pd
import io

from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference


# PAGE CONFIGURATION
st.set_page_config(
    page_title="DataMatch",
    page_icon="📊",
    layout="wide"
)


# APPLICATION HEADER
st.title("DataMatch")
st.subheader("Intelligent File Comparison & Reconciliation System")

st.write(
    "Upload two Excel or CSV files to identify matched records, "
    "mismatches, missing records and duplicates."
)

st.divider()


# LOAD AND VALIDATE FILES
def load_file(uploaded_file, file_name):

    try:
        uploaded_file.seek(0)

        if uploaded_file.name.lower().endswith(".csv"):
            df = pd.read_csv(uploaded_file)
        else:
            df = pd.read_excel(
                uploaded_file,
                engine="openpyxl"
            )

        if df.empty:
            raise ValueError("The uploaded file is empty.")

        df.columns = df.columns.astype(str).str.strip()

        if "Order_ID" not in df.columns:
            raise ValueError(
                "Required column 'Order_ID' is missing."
            )

        if df["Order_ID"].isna().any():
            raise ValueError(
                "Order_ID contains empty values. Please correct the file."
            )

        st.success(f"{file_name} loaded successfully!")

        return df

    except Exception as error:
        raise ValueError(
            f"Could not read {file_name}: {error}"
        )


# DUPLICATE DETECTION
def find_duplicates(df, source_name):

    duplicate_rows = []

    repeated_ids = df[
        df.duplicated(
            subset=["Order_ID"],
            keep=False
        )
    ]

    if not repeated_ids.empty:

        for order_id, group in repeated_ids.groupby(
            "Order_ID",
            dropna=False
        ):

            duplicate_rows.append({
                "Source_File": source_name,
                "Duplicate_Type": "Repeated Order_ID",
                "Order_ID": order_id,
                "Occurrence_Count": len(group),
                "Review_Status": "Needs Review",
                "Record_Details": group.to_json(
                    orient="records",
                    default_handler=str
                )
            })

    exact_duplicates = df[
        df.duplicated(keep=False)
    ]

    if not exact_duplicates.empty:

        for _, row in exact_duplicates.iterrows():

            duplicate_rows.append({
                "Source_File": source_name,
                "Duplicate_Type": "Exact Duplicate",
                "Order_ID": row["Order_ID"],
                "Occurrence_Count": len(exact_duplicates),
                "Review_Status": "Needs Review",
                "Record_Details": str(row.to_dict())
            })

    return duplicate_rows


# COMPARE FILES
def compare_files(orders, payments):

    orders = orders.copy()
    payments = payments.copy()

    orders["Order_ID"] = orders["Order_ID"].astype(str).str.strip()
    payments["Order_ID"] = payments["Order_ID"].astype(str).str.strip()

    if (orders["Order_ID"] == "").any():
        raise ValueError("Orders contains an empty Order_ID.")

    if (payments["Order_ID"] == "").any():
        raise ValueError("Payments contains an empty Order_ID.")

    duplicate_report = []

    duplicate_report.extend(
        find_duplicates(orders, "Orders")
    )

    duplicate_report.extend(
        find_duplicates(payments, "Payments")
    )

    duplicate_orders = orders[
        orders.duplicated(
            subset=["Order_ID"],
            keep=False
        )
    ]

    duplicate_payments = payments[
        payments.duplicated(
            subset=["Order_ID"],
            keep=False
        )
    ]

    # Exclude repeated IDs from automatic comparison.
    # They remain available in the duplicate review report.

    clean_orders = orders.drop_duplicates(
        subset=["Order_ID"],
        keep=False
    )

    clean_payments = payments.drop_duplicates(
        subset=["Order_ID"],
        keep=False
    )

    common_columns = [
        col for col in orders.columns
        if col in payments.columns and col != "Order_ID"
    ]

    report = pd.merge(
        clean_orders,
        clean_payments,
        on="Order_ID",
        how="outer",
        suffixes=("_Order", "_Payment"),
        indicator=True
    )

    statuses = []
    mismatch_columns = []

    for _, row in report.iterrows():

        if row["_merge"] == "left_only":
            statuses.append("Missing Payment")
            mismatch_columns.append("")

        elif row["_merge"] == "right_only":
            statuses.append("Missing Order")
            mismatch_columns.append("")

        else:

            mismatches = []

            for column in common_columns:

                order_value = row[f"{column}_Order"]
                payment_value = row[f"{column}_Payment"]

                if pd.isna(order_value) and pd.isna(payment_value):
                    continue

                if pd.isna(order_value) or pd.isna(payment_value):
                    mismatches.append(column)

                elif order_value != payment_value:
                    mismatches.append(column)

            if mismatches:
                statuses.append("Mismatch")
            else:
                statuses.append("Matched")

            mismatch_columns.append(", ".join(mismatches))

    report["Mismatched_Columns"] = mismatch_columns
    report["Status"] = statuses

    report.drop(columns=["_merge"], inplace=True)

    duplicate_report_df = pd.DataFrame(
        duplicate_report,
        columns=[
            "Source_File",
            "Duplicate_Type",
            "Order_ID",
            "Occurrence_Count",
            "Review_Status",
            "Record_Details"
        ]
    )

    return report, duplicate_report_df, common_columns


# CREATE EXCEL REPORT
def create_excel_report(
    report,
    duplicate_report,
    summary
):

    output = io.BytesIO()

    exceptions = report[
        report["Status"] != "Matched"
    ]

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        summary.to_excel(
            writer,
            sheet_name="Summary",
            index=False
        )

        report.to_excel(
            writer,
            sheet_name="Complete Report",
            index=False
        )

        exceptions.to_excel(
            writer,
            sheet_name="Exceptions Report",
            index=False
        )

        duplicate_report.to_excel(
            writer,
            sheet_name="Duplicate Review",
            index=False
        )

    output.seek(0)

    return output


# FILE UPLOAD SECTION
st.header("Upload Files")

col1, col2 = st.columns(2)

with col1:

    st.subheader("Orders File")

    orders_file = st.file_uploader(
        "Upload Orders Excel or CSV",
        type=["xlsx", "xls", "csv"],
        key="orders_upload"
    )

with col2:

    st.subheader("Payments File")

    payments_file = st.file_uploader(
        "Upload Payments Excel or CSV",
        type=["xlsx", "xls", "csv"],
        key="payments_upload"
    )


# COMPARISON BUTTON
if orders_file is not None and payments_file is not None:

    st.success("Both files have been selected.")

    if st.button(
        "Compare Files",
        type="primary",
        use_container_width=True
    ):

        try:

            with st.spinner("Comparing files. Please wait..."):

                orders_df = load_file(
                    orders_file,
                    "Orders File"
                )

                payments_df = load_file(
                    payments_file,
                    "Payments File"
                )

                report, duplicate_report, common_columns = compare_files(
                    orders_df,
                    payments_df
                )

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

                repeated_ids = int(
                    (duplicate_report["Duplicate_Type"] == "Repeated Order_ID").sum()
                )

                exact_duplicates = int(
                    (duplicate_report["Duplicate_Type"] == "Exact Duplicate").sum()
                )

                summary = pd.DataFrame({
                    "Metric": [
                        "Total Comparison Records",
                        "Matched Records",
                        "Mismatched Records",
                        "Missing Payment",
                        "Missing Order",
                        "Duplicate Review Entries",
                        "Exact Duplicate Entries"
                    ],
                    "Count": [
                        len(report),
                        matched,
                        mismatched,
                        missing_payment,
                        missing_order,
                        repeated_ids,
                        exact_duplicates
                    ]
                })

                excel_report = create_excel_report(
                    report,
                    duplicate_report,
                    summary
                )

            st.success("Comparison completed successfully!")

            # SUMMARY
            st.header("Comparison Summary")

            metric_columns = st.columns(5)

            metric_columns[0].metric(
                "Total Records",
                len(report)
            )

            metric_columns[1].metric(
                "Matched",
                matched
            )

            metric_columns[2].metric(
                "Mismatched",
                mismatched
            )

            metric_columns[3].metric(
                "Missing Payment",
                missing_payment
            )

            metric_columns[4].metric(
                "Missing Order",
                missing_order
            )

            # CHART
            st.subheader("Comparison Chart")

            chart_data = summary.iloc[1:5].set_index("Metric")

            st.bar_chart(chart_data)

            # COMPLETE REPORT
            st.header("Complete Comparison Report")

            st.dataframe(
                report,
                use_container_width=True,
                hide_index=True
            )

            # EXCEPTIONS
            st.header("Exceptions Report")

            exceptions = report[
                report["Status"] != "Matched"
            ]

            st.dataframe(
                exceptions,
                use_container_width=True,
                hide_index=True
            )

            # DUPLICATE REVIEW
            st.header("Duplicate Review Report")

            if not duplicate_report.empty:

                st.warning(
                    "Duplicate records need human review. "
                    "Original records have not been deleted."
                )

                st.dataframe(
                    duplicate_report,
                    use_container_width=True,
                    hide_index=True
                )

            else:

                st.info("No duplicates were detected.")

            # DOWNLOAD
            st.header("Download Excel Report")

            st.download_button(
                label="Download DataMatch Excel Report",
                data=excel_report,
                file_name="DataMatch_Report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        except Exception as error:

            st.error(
                "Something went wrong while processing the files."
            )

            st.exception(error)

else:

    st.info(
        "Please upload both Orders and Payments files "
        "to start the comparison."
    )

    st.caption(
        "Supported formats: Excel (.xlsx, .xls) and CSV (.csv)"
    )
