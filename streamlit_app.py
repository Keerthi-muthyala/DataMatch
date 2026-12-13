
import streamlit as st
import pandas as pd
import io

st.set_page_config(page_title="DataMatch", layout="wide")

st.title("📊 DataMatch")
st.caption("Intelligent File Comparison & Reconciliation System")

st.subheader("1. Upload Files")

orders_file = st.file_uploader("Upload Orders file", type=["csv", "xlsx"], key="orders")
payments_file = st.file_uploader("Upload Payments file", type=["csv", "xlsx"], key="payments")


def read_file(file):
    if file.name.lower().endswith(".csv"):
        return pd.read_csv(file)
    return pd.read_excel(file)


def normalize(value):
    if pd.isna(value):
        return None
    if isinstance(value, str):
        return value.strip()
    return value


if orders_file and payments_file:
    try:
        orders = read_file(orders_file)
        payments = read_file(payments_file)

        st.success("Both files loaded successfully!")

        if "Order_ID" not in orders.columns or "Order_ID" not in payments.columns:
            st.error("Order_ID must exist in both files.")
            st.stop()

        orders["Order_ID"] = orders["Order_ID"].astype("string").str.strip()
        payments["Order_ID"] = payments["Order_ID"].astype("string").str.strip()

        st.subheader("2. Duplicate Detection")

        orders_dup = orders[orders.duplicated("Order_ID", keep=False)].copy()
        payments_dup = payments[payments.duplicated("Order_ID", keep=False)].copy()

        orders_dup["Source"] = "Orders"
        payments_dup["Source"] = "Payments"

        for df in [orders_dup, payments_dup]:
            if not df.empty:
                df["Occurrence_Count"] = df.groupby("Order_ID")["Order_ID"].transform("size")
                df["Review_Status"] = "Needs Review"

        duplicate_report = pd.concat(
            [orders_dup, payments_dup], ignore_index=True, sort=False
        )

        if duplicate_report.empty:
            st.success("No duplicate IDs found!")
        else:
            st.warning(f"{len(duplicate_report)} duplicate records need review.")
            st.dataframe(duplicate_report, use_container_width=True)

        orders_clean = orders.drop_duplicates("Order_ID", keep=False).copy()
        payments_clean = payments.drop_duplicates("Order_ID", keep=False).copy()

        compare_columns = [
            c for c in orders.columns
            if c != "Order_ID" and c in payments.columns
        ]

        report = pd.merge(
            orders_clean,
            payments_clean,
            on="Order_ID",
            how="outer",
            suffixes=("_Order", "_Payment"),
            indicator=True
        )

        mismatch_details = []

        def get_status(row):
            if row["_merge"] == "left_only":
                return "Missing Payment"
            if row["_merge"] == "right_only":
                return "Missing Order"

            differences = []

            for col in compare_columns:
                a = normalize(row[f"{col}_Order"])
                b = normalize(row[f"{col}_Payment"])

                if a != b:
                    differences.append(col)
                    mismatch_details.append({
                        "Order_ID": row["Order_ID"],
                        "Mismatched_Column": col,
                        "Orders_Value": a,
                        "Payments_Value": b
                    })

            return "Mismatch" if differences else "Matched"

        report["Status"] = report.apply(get_status, axis=1)
        report.drop(columns=["_merge"], inplace=True)

        mismatch_report = pd.DataFrame(mismatch_details)
        exceptions = report[report["Status"] != "Matched"]

        counts = report["Status"].value_counts()

        matched = int(counts.get("Matched", 0))
        mismatched = int(counts.get("Mismatch", 0))
        missing_payment = int(counts.get("Missing Payment", 0))
        missing_order = int(counts.get("Missing Order", 0))
        duplicate_count = len(duplicate_report)
        total_processed = len(report) + duplicate_count

        st.divider()
        st.header("3. Reconciliation Dashboard")

        c1, c2, c3 = st.columns(3)
        c1.metric("Total Records Processed", total_processed)
        c2.metric("Matched", matched)
        c3.metric("Mismatched", mismatched)

        c4, c5, c6 = st.columns(3)
        c4.metric("Missing Payment", missing_payment)
        c5.metric("Missing Order", missing_order)
        c6.metric("Duplicate Records", duplicate_count)

        chart_data = pd.DataFrame({
            "Status": [
                "Matched", "Mismatch",
                "Missing Payment", "Missing Order",
                "Duplicate Review"
            ],
            "Records": [
                matched, mismatched, missing_payment,
                missing_order, duplicate_count
            ]
        })

        st.subheader("4. Status Distribution")
        st.bar_chart(chart_data.set_index("Status"))

        st.subheader("5. Complete Comparison Report")
        st.dataframe(report, use_container_width=True)

        st.subheader("6. Detailed Mismatch Analysis")
        if mismatch_report.empty:
            st.success("No mismatches found!")
        else:
            st.dataframe(mismatch_report, use_container_width=True)

        st.subheader("7. Exceptions Report")
        st.dataframe(exceptions, use_container_width=True)

        st.subheader("8. Duplicate Review Report")
        st.dataframe(duplicate_report, use_container_width=True)

        st.subheader("9. Download Excel Report")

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
                total_processed, matched, mismatched,
                missing_payment, missing_order, duplicate_count
            ]
        })

        output = io.BytesIO()

        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            summary.to_excel(writer, sheet_name="Summary", index=False)
            report.to_excel(writer, sheet_name="Complete Report", index=False)
            exceptions.to_excel(writer, sheet_name="Exceptions", index=False)
            mismatch_report.to_excel(writer, sheet_name="Mismatch Details", index=False)
            duplicate_report.to_excel(writer, sheet_name="Duplicate Review", index=False)

        st.download_button(
            "📥 Download DataMatch Excel Report",
            data=output.getvalue(),
            file_name="DataMatch_Report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        st.error(f"Error: {e}")

else:
    st.info("Upload both Orders and Payments files to begin.")
