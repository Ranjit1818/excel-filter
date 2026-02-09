import io
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Excel Cleaner", page_icon="🧹", layout="wide")
st.title("🧹 Excel Cleaner — Preview 10 rows, process full file")

# ---------------- Helpers ----------------
def load_preview(file_bytes: bytes) -> pd.DataFrame:
    """Read only first 10 rows for fast preview."""
    with io.BytesIO(file_bytes) as buf:
        df = pd.read_excel(buf, nrows=10, engine="openpyxl")
    return df

def load_full(file_bytes: bytes) -> pd.DataFrame:
    """Read full Excel for actual processing."""
    with io.BytesIO(file_bytes) as buf:
        df = pd.read_excel(buf, engine="openpyxl")
    return df

def clean_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Apply your cleaning logic to a full DataFrame."""
    # Enforce dtypes if columns exist
    for col, dtype in {"Name": "string", "Address": "string"}.items():
        if col in df.columns:
            df[col] = df[col].astype(dtype)

    # Mixed date column handling
    date_col = "JoinDate(mixed formats)"
    if date_col in df.columns:
        df[date_col] = pd.to_datetime(df[date_col], errors="coerce", dayfirst=True)
        df[date_col] = df[date_col].dt.strftime("%d/%m/%Y")

    # Drop NA in key columns if they exist
    subset_cols = [c for c in ["Name", "Address"] if c in df.columns]
    if subset_cols:
        df.dropna(subset=subset_cols, inplace=True)

    # Drop duplicates
    df.drop_duplicates(inplace=True)

    return df

def to_excel_bytes(df: pd.DataFrame, sheet_name="CleanedData") -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
    buf.seek(0)
    return buf.getvalue()

# ---------------- UI ----------------
uploaded = st.file_uploader("Upload Excel (.xlsx)", type=["xlsx"])

if not uploaded:
    st.info("Upload an Excel file to begin.")
    st.stop()

# Cache the raw bytes so we can read twice (preview + full)
file_bytes = uploaded.read()
if not file_bytes:
    st.error("Uploaded file is empty.")
    st.stop()

# Preview — fast (10 rows only)
try:
    preview_df = load_preview(file_bytes)
    st.subheader("Preview (first 10 rows)")
    st.dataframe(preview_df, use_container_width=True)
except Exception as e:
    st.error(f"Failed to preview Excel (first 10 rows): {e}")
    st.stop()

st.divider()

# Optional: column removal UI based on the full schema
# We load the full file once here to drive the UI
try:
    schema_df = load_full(file_bytes)
    st.subheader("Select columns to drop")
    cols = list(schema_df.columns)
    drop_cols = st.multiselect("Columns to remove from final output", options=cols, default=[])
except Exception as e:
    st.error(f"Failed to read full file for schema: {e}")
    st.stop()

# Process & Download (full file)
process_btn = st.button("Process full file and prepare download", type="primary")

if process_btn:
    try:
        full_df = load_full(file_bytes)              # read full
        cleaned_df = clean_dataframe(full_df)        # clean full
        # Apply user column removals
        cleaned_df = cleaned_df.drop(columns=drop_cols, errors="ignore")

        # Show a small preview of the final output
        st.success("Processing complete. Showing first 10 rows of the final output:")
        st.dataframe(cleaned_df.head(10), use_container_width=True)

        # Build downloadable Excel
        xlsx_bytes = to_excel_bytes(cleaned_df)
        st.download_button(
            label="⬇️ Download cleaned Excel (full rows)",
            data=xlsx_bytes,
            file_name="cleaned_data.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        st.error(f"Processing failed: {e}")
