import streamlit as st
import pandas as pd
import io
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference



st.set_page_config(
    page_title="DataMatch",
    page_icon="📊",
    layout="wide"
)

st.title("📊 DataMatch")
st.subheader("Intelligent File Comparison & Reconciliation System")

st.write(
    "Upload two Excel or CSV files to identify matching records, "
    "mismatches, missing records and duplicates."
)


def load_file(uploaded_file):
    if uploaded_file.name.lower().endswith(".csv"):
        return pd.read_csv(uploaded_file)
    return pd.read_excel(uploaded_file)


def compare_files(orders, payments):
    key = "Order_ID"

    if key not in orders.columns or key not in payments.columns:
        raise ValueError("Both files must contain an Order_ID column.")

    if orders.empty or payments.empty:
        raise ValueError("One or both uploaded files are empty.")

    if orders[key].isna().any() or payments[key].isna().any():
        raise ValueError("Order_ID cannot contain empty values.")

    orders = orders.copy()
    payments = payments.copy()

    orders["_DM_KEY"] = orders[key].astype(str).str.strip()
    payments["_DM_KEY"] = payments[key].astype(str).str.strip()

    # Find repeated IDs before comparison
    duplicate_rows = []

    for source, df in [("Orders", orders), ("Payments", payments)]:
        counts = df["_DM_KEY"].value_counts()
        for record_id, count in counts[counts > 1].items():
            duplicate_rows.append({
                "Source": source,
                "Order_ID": record_id,
                "Occurrence_Count": int(count),
                "Review_Status": "Needs Review"
            })

    duplicates = pd.DataFrame(
        duplicate_rows,
        columns=[
            "Source", "Order_ID",
            "Occurrence_Count", "Review_Status"
        ]
    )

    # Exclude repeated IDs from automatic comparison
    repeated_ids = set(duplicates["Order_ID"]) if not duplicates.empty else set()

    clean_orders = orders[~orders["_DM_KEY"].isin(repeated_ids)]
    clean_payments = payments[~payments["_DM_KEY"].isin(repeated_ids)]

    common_columns = [
        col for col in orders.columns
        if col in payments.columns
        and col not in [key, "_DM_KEY"]
    ]

    merged = pd.merge(
        clean_orders,
        clean_payments,
        on="_DM_KEY",
        how="outer",
        suffixes=("_Order", "_Payment"),
        indicator=True
    )

    results = []

    for _, row in merged.iterrows():
        mismatches = []

        if row["_merge"] == "left_only":
            status = "Missing Payment"

        elif row["_merge"] == "right_only":
            status = "Missing Order"

        else:
            for col in common_columns:
                left = row[f"{col}_Order"]
                right = row[f"{col}_Payment"]

                both_missing = pd.isna(left) and pd.isna(right)

                if not both_missing and (
                    pd.isna(left) or pd.isna(right) or left != right
                ):
                    mismatches.append(col)

            status = "Mismatch" if mismatches else "Matched"

        result = {
            "Order_ID": row["_DM_KEY"],
            "Mismatched_Columns": ", ".join(mismatches),
            "Status": status
        }

        for col in common_columns:
            result[f"{col}_Order"] = row.get(f"{col}_Order")
            result[f"{col}_Payment"] = row.get(f"{col}_Payment")

        results.append(result)

    report = pd.DataFrame(results)

    # Summary
    status_order = [
        "Matched", "Mismatch",
        "Missing Payment", "Missing Order"
    ]

    counts = report["Status"].value_counts()

    summary = pd.DataFrame({
        "Status": status_order,
        "Count": [int(counts.get(s, 0)) for s in status_order]
    })

    mismatch_rows = report[report["Status"] == "Mismatch"]

    mismatch_analysis = []
    for col in common_columns:
        count = mismatch_rows["Mismatched_Columns"].apply(
            lambda value: col in value.split(", ")
        ).sum()

        if count:
            mismatch_analysis.append({
                "Column": col,
                "Mismatch_Count": int(count)
            })

    mismatch_summary = pd.DataFrame(
        mismatch_analysis,
        columns=["Column", "Mismatch_Count"]
    )

    return report, duplicates, summary, mismatch_summary


def create_excel_report(report, duplicates, summary, mismatch_summary):
    output = io.BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Summary", index=False)
        report.to_excel(writer, sheet_name="Complete Report", index=False)

        report[report["Status"] != "Matched"].to_excel(
            writer, sheet_name="Exceptions Report", index=False
        )

        duplicates.to_excel(
            writer, sheet_name="Duplicate Review", index=False
        )

        mismatch_summary.to_excel(
            writer,
            sheet_name="Summary",
            index=False,
            startcol=3
        )

    output.seek(0)

    # Add a chart to the Summary worksheet
    workbook = load_workbook(output)
    worksheet = workbook["Summary"]

    if len(summary) > 0:
        chart = BarChart()
        chart.title = "Comparison Results"
        chart.y_axis.title = "Number of Records"
        chart.x_axis.title = "Status"

        data = Reference(
            worksheet,
            min_col=2,
            min_row=1,
            max_row=len(summary) + 1
        )
        categories = Reference(
            worksheet,
            min_col=1,
            min_row=2,
            max_row=len(summary) + 1
        )

        chart.add_data(data, titles_from_data=True)
        chart.set_categories(categories)
        worksheet.add_chart(chart, "G2")

    final_output = io.BytesIO()
    workbook.save(final_output)
    final_output.seek(0)

    return final_output


# File upload section
st.header("Upload Your Files")

col1, col2 = st.columns(2)

with col1:
    orders_file = st.file_uploader(
        "Upload Orders File",
        type=["csv", "xlsx"],
        key="orders"
    )

with col2:
    payments_file = st.file_uploader(
        "Upload Payments File",
        type=["csv", "xlsx"],
        key="payments"
    )

if st.button("🔍 Compare Files", type="primary"):

    if orders_file is None or payments_file is None:
        st.error("Please upload both files first.")

    else:
        try:
            orders_df = load_file(orders_file)
            payments_df = load_file(payments_file)

            report, duplicates, summary, mismatch_summary = compare_files(
                orders_df, payments_df
            )

            st.success("Files compared successfully!")

            st.header("Comparison Summary")

            metrics = st.columns(4)

            for i, row in summary.iterrows():
                metrics[i].metric(row["Status"], row["Count"])

            st.header("Comparison Graph")
            st.bar_chart(summary.set_index("Status"))

            st.header("Complete Comparison Report")
            st.dataframe(report, use_container_width=True)

            st.header("Exceptions Report")
            st.dataframe(
                report[report["Status"] != "Matched"],
                use_container_width=True
            )

            st.header("Duplicate Review")
            if duplicates.empty:
                st.info("No repeated Order_ID values found.")
            else:
                st.warning("Repeated IDs need human review.")
                st.dataframe(duplicates, use_container_width=True)

            st.header("Mismatch Analysis")
            st.dataframe(mismatch_summary, use_container_width=True)

            excel_file = create_excel_report(
                report, duplicates, summary, mismatch_summary
            )

            st.download_button(
                label="📥 Download Excel Report",
                data=excel_file,
                file_name="DataMatch_Report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        except Exception as error:
            st.error(f"Error: {error}")k
