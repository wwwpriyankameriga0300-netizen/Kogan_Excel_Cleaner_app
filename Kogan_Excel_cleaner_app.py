import streamlit as st
import pandas as pd
import re
from io import BytesIO

st.title("Kogan Excel Cleaner")

uploaded_file = st.file_uploader("Upload Excel file", type=["xlsx"])

if uploaded_file:

    df = pd.read_excel(uploaded_file)

    # remove first 2 scraper columns
    df = df.iloc[:, 2:]

    # clean column names
    df.columns = df.columns.str.strip()

    # ---------- CLEAN PRICE ----------
    def clean_price(text):
        if pd.isna(text):
            return ""
        text = str(text)
        m = re.search(r"\$\d+(?:\.\d+)?", text)   # handles $28 or $28.99
        return m.group(0) if m else ""

    if "Price" in df.columns:
        df["Price"] = df["Price"].apply(clean_price)

    # ---------- FIND IMAGE COLUMN ----------
    image_col = None
    for col in df.columns:
        if "image" in col.lower():
            image_col = col
            break

    # ---------- EXTRACT LISTING ID ----------
    def extract_id(url):
        if pd.isna(url):
            return ""
        url = str(url)
        m = re.search(r"/([A-Z0-9\-]+)\.", url)
        return m.group(1) if m else ""

    if image_col:
        df["Listing ID"] = df[image_col].apply(extract_id)
        df = df.drop(columns=[image_col], errors="ignore")
    else:
        st.error("Image URL column not found in the uploaded file.")
        st.stop()

    # reorder columns for cleaner output
    cols = ["Product Name", "Price", "Listing ID"]
    existing_cols = [c for c in cols if c in df.columns]
    df = df[existing_cols]

    st.success("File cleaned successfully!")

    st.dataframe(df)

    # create downloadable Excel
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False)

    st.download_button(
        label="Download Clean Excel",
        data=output.getvalue(),
        file_name="kogan_cleaned.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
