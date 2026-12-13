import streamlit as st

st.set_page_config(page_title="DataMatch")

st.title("DataMatch")
st.success("Application is running!")

st.subheader("Upload your files")

orders = st.file_uploader(
    "Upload Orders file",
    type=["csv", "xlsx"]
)

payments = st.file_uploader(
    "Upload Payments file",
    type=["csv", "xlsx"]
)