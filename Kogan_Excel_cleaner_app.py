import streamlit as st
import pandas as pd
import re
from io import BytesIO

st.title("Kogan Excel Cleaner")

uploaded_file = st.file_uploader("Upload Excel file", type=["xlsx"])

if uploaded_file:

    df = pd.read_excel(uploaded_file)

    # remove first 2 columns
    df = df.iloc[:, 2:]

    # clean price
    def clean_price(text):
        if pd.isna(text):
            return ""
        m = re.search(r"\$\d+\.\d+", str(text))
        return m.group(0) if m else ""

    df["Price"] = df["Price"].apply(clean_price)

    # extract Listing ID from image URL
    def extract_id(url):
        if pd.isna(url):
            return ""
        m = re.search(r"/images/[^/]+/([^/]+)/", str(url))
        return m.group(1) if m else ""

    df["Listing ID"] = df["Image Url"].apply(extract_id)

    df = df.drop(columns=["Image Url"], errors="ignore")

    st.success("File cleaned successfully!")

    st.dataframe(df)

    # create excel file in memory
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False)

    st.download_button(
        label="Download Clean Excel",
        data=output.getvalue(),
        file_name="kogan_cleaned.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
