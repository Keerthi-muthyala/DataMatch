
import streamlit as st
import pandas as pd
import io

st.set_page_config(
    page_title="DataMatch",
    page_icon="📊",
    layout="wide"
)

st.title("DataMatch")
st.caption("Intelligent File Comparison & Reconciliation System")

st.subheader("1. Upload your files")

orders_file = st.file_uploader(
    "Upload Orders file",
    type=["csv", "xlsx"],
    key="orders"
)

payments_file = st.file_uploader(
    "Upload Payments file",
    type=["csv", "xlsx"],
    key="payments"
)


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
        orders_df = read_file(orders_file)
        payments_df = read_file(payments_file)

        st.success("Both files loaded successfully!")

        st.subheader("2. File Preview")

        col1, col2 = st.columns(2)

        with col1:
            st.write("Orders")
            st.dataframe(orders_df.head())

        with col2:
            st.write("Payments")
            st.dataframe(payments_df.head())

        if "Order_ID" not in orders_df.columns:
            st.error("Order_ID column is missing from Orders.")
            st.stop()

        if "Order_ID" not in payments_df.columns:
            st.error("Order_ID column is missing from Payments.")
            st.stop()

        compare_columns = [
            col for col in orders_df.columns
            if col != "Order_ID" and col in payments_df.columns
        ]

        if not compare_columns:
            st.error("No common columns available for comparison.")
            st.stop()

        if orders_df["Order_ID"].isna().any():
            st.error("Orders contains empty Order_ID values.")
            st.stop()

        if payments_df["Order_ID"].isna().any():
            st.error("Payments contains empty Order_ID values.")
            st.stop()

        if orders_df["Order_ID"].duplicated().any():
            st.error("Duplicate Order_ID values found in Orders. Review duplicates before comparison.")
            st.stop()

        if payments_df["Order_ID"].duplicated().any():
            st.error("Duplicate Order_ID values found in Payments. Review duplicates before comparison.")
            st.stop()

        st.subheader("3. Reconciliation")

        report = pd.merge(
            orders_df,
            payments_df,
            on="Order_ID",
            how="outer",
            suffixes=("_Order", "_Payment"),
            indicator=True
        )

        def check_status(row):
            if row["_merge"] == "left_only":
                return "Missing Payment"

            if row["_merge"] == "right_only":
                return "Missing Order"

            for col in compare_columns:
                order_value = normalize(row[f"{col}_Order"])
                payment_value = normalize(row[f"{col}_Payment"])

                if order_value != payment_value:
                    return "Mismatch"

            return "Matched"

        report["Status"] = report.apply(check_status, axis=1)
        report.drop(columns=["_merge"], inplace=True)

        matched = (report["Status"] == "Matched").sum()
        mismatched = (report["Status"] == "Mismatch").sum()
        missing_payment = (report["Status"] == "Missing Payment").sum()
        missing_order = (report["Status"] == "Missing Order").sum()

        st.subheader("4. Reconciliation Summary")

        a, b, c, d = st.columns(4)

        a.metric("Matched", int(matched))
        b.metric("Mismatched", int(mismatched))
        c.metric("Missing Payment", int(missing_payment))
        d.metric("Missing Order", int(missing_order))

        st.subheader("5. Complete Comparison Report")
        st.dataframe(report, use_container_width=True)

        st.subheader("6. Exceptions Report")

        exceptions = report[
            report["Status"] != "Matched"
        ]

        st.dataframe(exceptions, use_container_width=True)

        output = io.BytesIO()

        with pd.ExcelWriter(output, engine="openpyxl") as writer:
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

        st.download_button(
            label="Download Reconciliation Report",
            data=output.getvalue(),
            file_name="DataMatch_Report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as error:
        st.error(f"An error occurred: {error}")

else:
    st.info("Please upload both Orders and Payments files to begin.")
