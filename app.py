import io
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Excel Cleaner", page_icon="", layout="wide")

st.title("Upload, Clean, and Download")
st.caption("Upload an Excel file, clean dates, remove empty/duplicate rows, and drop columns interactively.")

# ---------- Utilities ----------
def load_and_clean(file) -> pd.DataFrame:
    """
    Loads the Excel file as per your original logic, but safely:
    - Reads only relevant columns if found
    - Parses 'JoinDate(mixed formats)' with dayfirst=True
    - Drops rows with missing Name/Address (if they exist)
    - Drops duplicates
    """
    # Try to read the full sheet, then subset columns if available
    df = pd.read_excel(file, engine="openpyxl")

    # If specific columns exist, enforce dtypes for them
    for col, dtype in {"Name": "string", "Address": "string"}.items():
        if col in df.columns:
            df[col] = df[col].astype(dtype)

    # Handle the mixed date column if present
    date_col = "JoinDate(mixed formats)"
    if date_col in df.columns:
        df[date_col] = pd.to_datetime(df[date_col], errors="coerce", dayfirst=True)
        # Format to dd/mm/YYYY as you wanted
        df[date_col] = df[date_col].dt.strftime("%d/%m/%Y")

    # Drop rows with missing Name/Address if those columns exist
    subset_cols = [c for c in ["Name", "Address"] if c in df.columns]
    if subset_cols:
        df.dropna(subset=subset_cols, inplace=True)

    # Drop duplicate rows
    df.drop_duplicates(inplace=True)

    return df


def to_excel_bytes(df: pd.DataFrame, sheet_name="CleanedData") -> bytes:
    """Return an .xlsx file (as bytes) from a DataFrame."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
    buf.seek(0)
    return buf.getvalue()


# ---------- Sidebar ----------
with st.sidebar:
    st.header("Settings")
    st.markdown(
        """
        **How to use:**
        1. Upload an `.xlsx` file  
        2. Review the preview  
        3. Use **Delete buttons** or **Multi-select** to drop columns  
        4. Click **Download cleaned Excel**
        """
    )

# ---------- Main UI ----------
uploaded = st.file_uploader("Upload Excel (.xlsx)", type=["xlsx"])

if not uploaded:
    st.info("Please upload an Excel file to begin.")
    st.stop()

# Load & clean with your logic
try:
    base_df = load_and_clean(uploaded)
except Exception as e:
    st.error(f"Failed to read/clean Excel: {e}")
    st.stop()

st.success("File loaded successfully!")
st.write("**Preview (first 50 rows):**")
st.dataframe(base_df.head(50), use_container_width=True)

# Maintain state of removed columns
if "removed_cols" not in st.session_state:
    st.session_state.removed_cols = set()

# Tabs for two ways to remove columns
tab1, tab2 = st.tabs(["🗑️ Delete Buttons", "✅ Multi-select"])

with tab1:
    st.subheader("Delete columns with buttons")
    st.caption("Click **Delete** to remove a column. Use **Reset** to restore all.")

    # A responsive grid of column + delete button
    cols_per_row = 3
    col_names = list(base_df.columns)

    # Reset button
    if st.button("Reset removed columns", type="secondary"):
        st.session_state.removed_cols = set()

    for i in range(0, len(col_names), cols_per_row):
        row_cols = st.columns(cols_per_row)
        for j, c in enumerate(col_names[i : i + cols_per_row]):
            with row_cols[j]:
                st.markdown(f"**{c}**")
                disabled = c in st.session_state.removed_cols
                if st.button(
                    "Delete",
                    key=f"del_btn_{c}",
                    disabled=disabled,
                    type="primary",
                    help="Remove this column from the output",
                ):
                    st.session_state.removed_cols.add(c)

with tab2:
    st.subheader("Choose columns to keep (multi-select)")
    st.caption("Select the columns to include in the final output.")
    default_keep = [c for c in base_df.columns if c not in st.session_state.removed_cols]
    keep_cols = st.multiselect(
        "Columns to keep",
        options=list(base_df.columns),
        default=default_keep,
    )
    # Sync removed set with this multi-select choice
    st.session_state.removed_cols = set(base_df.columns) - set(keep_cols)

# Apply removals
output_df = base_df.drop(columns=list(st.session_state.removed_cols), errors="ignore")

st.divider()
st.subheader("Output preview")
st.caption(f"Columns removed: {sorted(st.session_state.removed_cols) if st.session_state.removed_cols else 'None'}")
st.dataframe(output_df.head(50), use_container_width=True)

# Download
excel_bytes = to_excel_bytes(output_df)
st.download_button(
    label="⬇️ Download cleaned Excel",
    data=excel_bytes,
    file_name="cleaned_data.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
