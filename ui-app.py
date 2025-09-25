# app.py
import streamlit as st
import pandas as pd

st.set_page_config(page_title="Excel Merger", layout="wide")
st.title("📊 Excel Merger (Preserve First 2 Rows)")

uploaded_files = st.file_uploader(
    "Upload multiple Excel files (.xls, .xlsx)", 
    type=["xls", "xlsx"], 
    accept_multiple_files=True
)

if uploaded_files:
    st.success(f"{len(uploaded_files)} files uploaded")

    if st.button("Merge Files"):
        dfs = []
        max_cols = 0

        # Read first file fully (no header)
        first_raw = pd.read_excel(uploaded_files[0], header=None)
        header_rows = first_raw.iloc[:2].copy()
        data_first = first_raw.iloc[2:].copy()
        dfs.append(data_first)

        # Read the rest (skip first 2 rows)
        for f in uploaded_files[1:]:
            raw = pd.read_excel(f, skiprows=2, header=None)
            dfs.append(raw)

        # Find max number of columns
        max_cols = max([df.shape[1] for df in [header_rows] + dfs])

        def reindex_cols(df, max_cols):
            return df.reindex(columns=range(max_cols))

        header_rows = reindex_cols(header_rows, max_cols)
        dfs = [reindex_cols(df, max_cols) for df in dfs]

        # Merge everything
        combined = pd.concat([header_rows] + dfs, ignore_index=True)

        # Preview
        st.subheader("Preview of merged file")
        st.dataframe(combined.head(20))

        # Download
        out_file = "merged.xlsx"
        combined.to_excel(out_file, index=False, header=False)

        with open(out_file, "rb") as f:
            st.download_button(
                label="💾 Download merged.xlsx",
                data=f,
                file_name="merged.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
