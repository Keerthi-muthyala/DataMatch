
import streamlit as st

st.set_page_config(
    page_title="DataMatch Upload Test",
    layout="centered"
)

st.title("DataMatch - Upload Diagnostic")

st.write("Testing file upload functionality.")

uploaded_file = st.file_uploader(
    "Choose an Excel or CSV file",
    type=["csv", "xlsx"]
)

if uploaded_file is not None:
    st.success("File received successfully!")

    st.write("Filename:", uploaded_file.name)
    st.write("File size:", uploaded_file.size, "bytes")
