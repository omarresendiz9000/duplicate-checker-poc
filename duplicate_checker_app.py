import io
from typing import List, Optional, Tuple

import pandas as pd
import streamlit as st

st.set_page_config(page_title="Store-PC9 Duplicate Checker", layout="wide")


# -------------------------------------------------
# Helpers
# -------------------------------------------------

def normalize_col_name(value: str) -> str:
    return str(value).strip().lower().replace(" ", "_")


def find_column(columns: List[str], candidates: List[str]) -> Optional[str]:
    normalized = {normalize_col_name(col): col for col in columns}
    for candidate in candidates:
        key = normalize_col_name(candidate)
        if key in normalized:
            return normalized[key]
    return None


def load_file(uploaded_file) -> pd.DataFrame:
    file_name = uploaded_file.name.lower()
    if file_name.endswith(".csv"):
        return pd.read_csv(uploaded_file, dtype=str)
    return pd.read_excel(uploaded_file, dtype=str)


def clean_text(value) -> str:
    if pd.isna(value):
        return ""
    return str(value).strip()


def build_duplicate_report(df: pd.DataFrame, pc9_col: str, store_col: str) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    working = df.copy()
    working[pc9_col] = working[pc9_col].map(clean_text)
    working[store_col] = working[store_col].map(clean_text)
    working["duplicate_key"] = working[pc9_col] + "|" + working[store_col]

    key_counts = (
        working.groupby("duplicate_key", dropna=False)
        .size()
        .reset_index(name="duplicate_count")
    )

    working = working.merge(key_counts, on="duplicate_key", how="left")
    working["status"] = working["duplicate_count"].apply(
        lambda x: "Duplicate" if x > 1 else "Unique"
    )

    duplicates_only = working[working["duplicate_count"] > 1].copy()

    summary = (
        duplicates_only[[pc9_col, store_col, "duplicate_key", "duplicate_count"]]
        .drop_duplicates()
        .sort_values(["duplicate_count", pc9_col, store_col], ascending=[False, True, True])
    )

    return working, duplicates_only, summary


def build_pc9_lov(duplicates_only: pd.DataFrame, pc9_col: str) -> str:
    unique_pc9s = (
        duplicates_only[pc9_col]
        .dropna()
        .astype(str)
        .str.strip()
        .replace("", pd.NA)
        .dropna()
        .drop_duplicates()
        .tolist()
    )
    return ", ".join(unique_pc9s)


def to_excel_bytes(all_rows: pd.DataFrame, duplicates_only: pd.DataFrame, summary: pd.DataFrame, lov_text: str) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        all_rows.to_excel(writer, index=False, sheet_name="All Rows Reviewed")
        duplicates_only.to_excel(writer, index=False, sheet_name="Duplicates Only")
        summary.to_excel(writer, index=False, sheet_name="Duplicate Summary")
        pd.DataFrame({"pc9_lov_for_ia_filter": [lov_text]}).to_excel(
            writer, index=False, sheet_name="IA Filter List"
        )
    buffer.seek(0)
    return buffer.getvalue()


# -------------------------------------------------
# UI
# -------------------------------------------------

st.title("Store-PC9 Duplicate Checker")
st.caption(
    "Upload an IA export file, detect Store + PC9 duplicates, and generate an IA-ready PC9 list."
)

with st.expander("How this app helps", expanded=True):
    st.markdown(
        """
        - Detects duplicates using **PC9 + Store** as a combined key
        - Flags every row as **Duplicate** or **Unique**
        - Produces a **duplicate summary**
        - Generates a **PC9 list of values** you can use for IA filtering
        - Exports the results into a single Excel workbook
        """
    )

uploaded_file = st.file_uploader(
    "Upload Excel or CSV file",
    type=["xlsx", "xls", "csv"],
)

if uploaded_file:
    try:
        df = load_file(uploaded_file)
    except Exception as exc:
        st.error(f"Unable to read the file: {exc}")
        st.stop()

    if df.empty:
        st.warning("The uploaded file is empty.")
        st.stop()

    st.subheader("Step 1 - Review detected columns")
    st.write("Preview of uploaded data:")
    st.dataframe(df.head(20), use_container_width=True)

    suggested_pc9 = find_column(
        list(df.columns),
        ["PC9 ID", "PC9", "pc9_id", "style_color_id", "style-color_id"],
    )
    suggested_store = find_column(
        list(df.columns),
        ["Store ID", "Store", "store_id", "store_code", "location_id"],
    )

    col1, col2 = st.columns(2)
    with col1:
        pc9_col = st.selectbox(
            "Select the PC9 column",
            options=list(df.columns),
            index=list(df.columns).index(suggested_pc9) if suggested_pc9 in df.columns else 0,
        )
    with col2:
        store_col = st.selectbox(
            "Select the Store column",
            options=list(df.columns),
            index=list(df.columns).index(suggested_store) if suggested_store in df.columns else 0,
        )

    if st.button("Analyze duplicates", type="primary"):
        all_rows, duplicates_only, summary = build_duplicate_report(df, pc9_col, store_col)
        lov_text = build_pc9_lov(duplicates_only, pc9_col)

        total_rows = len(all_rows)
        total_duplicate_rows = len(duplicates_only)
        total_duplicate_keys = len(summary)
        unique_pc9_count = len([x for x in lov_text.split(", ") if x.strip()]) if lov_text else 0

        st.subheader("Step 2 - Results")
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Rows reviewed", total_rows)
        m2.metric("Duplicate rows", total_duplicate_rows)
        m3.metric("Duplicate Store-PC9 keys", total_duplicate_keys)
        m4.metric("Unique duplicate PC9s", unique_pc9_count)

        if duplicates_only.empty:
            st.success("No Store-PC9 duplicates were found.")
        else:
            st.warning("Duplicates found. Review the summary and PC9 list below.")

        st.markdown("### Duplicate summary")
        st.dataframe(summary, use_container_width=True)

        st.markdown("### Duplicate rows")
        st.dataframe(duplicates_only, use_container_width=True)

        st.markdown("### IA-ready PC9 list")
        st.text_area("Copy this into IA filter", value=lov_text, height=140)

        excel_bytes = to_excel_bytes(all_rows, duplicates_only, summary, lov_text)
        st.download_button(
            label="Download analysis workbook",
            data=excel_bytes,
            file_name="duplicate_analysis_output.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

        csv_bytes = summary.to_csv(index=False).encode("utf-8")
        st.download_button(
            label="Download duplicate summary CSV",
            data=csv_bytes,
            file_name="duplicate_summary.csv",
            mime="text/csv",
        )
else:
    st.info("Upload a file to begin.")

st.markdown("---")
st.caption("Version 1.0 - built for IA Order Batching duplicate review")
