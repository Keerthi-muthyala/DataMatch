import streamlit as st
import pandas as pd

st.set_page_config(page_title="DataMatch Test")

st.title("DataMatch - Upload Test")

orders = st.file_uploader(
    "Upload Orders File",
    type=["csv", "xlsx"]
)

payments = st.file_uploader(
    "Upload Payments File",
    type=["csv", "xlsx"]
)

def read_file(file):
    if file.name.endswith(".csv"):
        return pd.read_csv(file)
    return pd.read_excel(file)

if orders is not None:
    try:
        df1 = read_file(orders)
        st.success("Orders file uploaded and read successfully!")
        st.write("Orders preview")
        st.dataframe(df1.head())
    except Exception as e:
        st.error(f"Orders error: {e}")

if payments is not None:
    try:
        df2 = read_file(payments)
        st.success("Payments file uploaded and read successfully!")
        st.write("Payments preview")
        st.dataframe(df2.head())
    except Exception as e:
        st.error(f"Payments error: {e}")
