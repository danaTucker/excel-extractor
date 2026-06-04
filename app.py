import io
from datetime import datetime, timedelta

import pandas as pd
import streamlit as st

st.set_page_config(page_title="Excel Extractor", layout="wide")
st.title("Excel Extractor")

# 0-indexed column positions matching Excel letters
COL_A  = 0   # Country: US / UK / AU
COL_D  = 3   # Trade category (required qualifier for all rules)
COL_J  = 9   # Numeric threshold (US>49, UK>34)
COL_K  = 10  # 1 or 2
COL_U  = 20  # 0.50
COL_AH = 33  # Date: more than 30 days before upload

COL_D_VALUES = {
    "US TRADE",
    "US TRADE DEI",
    "AUS TRADE",
    "UK TRADE",
    "UK DEI",
    "US COMING SOON (FORMERLY JLG/EXP)",
    "UK IRISH PUBLISHER/CONTENT",
}

uploaded_file = st.file_uploader("Upload an Excel file", type=["xlsx", "xls"])

if uploaded_file:
    sheet_names = pd.ExcelFile(uploaded_file).sheet_names
    sheet = st.selectbox("Select sheet", sheet_names)

    uploaded_file.seek(0)
    df = pd.read_excel(uploaded_file, sheet_name=sheet)

    if len(df.columns) <= COL_AH:
        st.error(
            f"This sheet only has {len(df.columns)} columns — "
            f"at least 34 are required (through column AH)."
        )
        st.stop()

    with st.expander("Column mapping — click to verify"):
        for letter, idx, label in [
            ("A",  COL_A,  "country"),
            ("D",  COL_D,  "trade category"),
            ("J",  COL_J,  "score threshold"),
            ("K",  COL_K,  "status 1 or 2"),
            ("U",  COL_U,  "rate = 0.50"),
            ("AH", COL_AH, "date >30 days ago"),
        ]:
            st.write(f"**Col {letter}** ({label}) → `{df.columns[idx]}`")

    upload_date = datetime.today()
    cutoff_date = upload_date - timedelta(days=30)

    col_a  = df.iloc[:, COL_A].fillna("").astype(str).str.strip().str.upper()
    col_d  = df.iloc[:, COL_D].fillna("").astype(str).str.strip().str.upper()
    col_j  = pd.to_numeric(df.iloc[:, COL_J], errors="coerce")
    col_k  = pd.to_numeric(df.iloc[:, COL_K], errors="coerce")
    col_u  = pd.to_numeric(df.iloc[:, COL_U], errors="coerce")
    col_ah = pd.to_datetime(df.iloc[:, COL_AH], errors="coerce")

    mask_d  = col_d.isin(COL_D_VALUES)  # required for all rows
    mask_k  = col_k.isin([1, 2])
    mask_us = (col_a == "US") & (col_j > 49)
    mask_uk = (col_a == "UK") & (col_j > 34)
    mask_au = (col_a == "AU")
    mask_ah = col_ah < cutoff_date
    mask_u  = col_u.round(2) == 0.50

    # Row included if Col D qualifies AND it satisfies ANY one other condition
    mask_any = mask_d & (mask_k | mask_us | mask_uk | mask_au | mask_ah | mask_u)
    filtered = df[mask_any]

    st.subheader("Condition breakdown (rows matching each rule, before Col D filter)")
    c1, c2, c3, c4, c5, c6, c7 = st.columns(7)
    c1.metric("D = valid category", f"{mask_d.sum():,}")
    c2.metric("K = 1 or 2",         f"{mask_k.sum():,}")
    c3.metric("A=US & J>49",        f"{mask_us.sum():,}")
    c4.metric("A=UK & J>34",        f"{mask_uk.sum():,}")
    c5.metric("A=AU",               f"{mask_au.sum():,}")
    c6.metric("AH >30 days ago",    f"{mask_ah.sum():,}")
    c7.metric("U = 0.50",           f"{mask_u.sum():,}")

    st.subheader(f"Matching rows — {len(filtered):,} of {len(df):,}")

    if filtered.empty:
        st.info("No rows matched any filter. Check the column mapping above.")
    else:
        st.dataframe(filtered, use_container_width=True)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        filtered.to_excel(writer, index=False, sheet_name="Filtered")
    output.seek(0)

    st.download_button(
        label=f"Download {len(filtered):,} matching rows as Excel",
        data=output,
        file_name="filtered_data.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        disabled=filtered.empty,
    )
