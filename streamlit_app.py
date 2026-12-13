import streamlit as st
import pandas as pd

st.set_page_config(page_title="DataMatch")

st.title("DataMatch")
st.success("Application is running!")

st.subheader("Upload your files")

orders = st.file_uploader(
    "Upload Orders file",
    type=["csv", "xlsx"],
    key="orders"
)

payments = st.file_uploader(
    "Upload Payments file",
    type=["csv", "xlsx"],
    key="payments"
)

def read_file(file):
    if file.name.endswith(".csv"):
        return pd.read_csv(file)
    return pd.read_excel(file)

if orders is not None:
    try:
        orders_df = read_file(orders)
        st.success("Orders file loaded successfully!")
        st.write("Orders Preview")
        st.dataframe(orders_df.head())
    except Exception as e:
        st.error(f"Orders file error: {e}")

if payments is not None:
    try:
        payments_df = read_file(payments)
        st.success("Payments file loaded successfully!")
        st.write("Payments Preview")
        st.dataframe(payments_df.head())
    except Exception as e:
        st.error(f"Payments file error: {e}")