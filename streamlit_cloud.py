# app.py
import io
import os
import csv
import time
import tempfile
from typing import Optional, List, Dict

import duckdb
import pandas as pd
import streamlit as st
from openpyxl import load_workbook

st.set_page_config(page_title="Excel → Template Writer", page_icon="📄", layout="wide")
st.title("Excel Filter → Write into Existing Template")

# ------------------------------ Utilities ------------------------------

def save_upload_to_disk(uploaded_file) -> str:
    """Save uploaded file to a temp path and return the path."""
    ext = os.path.splitext(uploaded_file.name)[1].lower()
    tmp_dir = tempfile.mkdtemp(prefix="duckxl_")
    out_path = os.path.join(tmp_dir, f"source{ext}")
    with open(out_path, "wb") as f:
        f.write(uploaded_file.getbuffer())
    return out_path

def excel_to_csv_stream(xlsx_path: str) -> str:
    """
    Convert Excel (.xlsx/.xls) to CSV by streaming rows (low memory).
    NOTE: Excel parsing itself can be slow for huge files; this happens only once.
    """
    from openpyxl import load_workbook

    csv_path = os.path.join(os.path.dirname(xlsx_path), "source.csv")
    wb = load_workbook(xlsx_path, read_only=True, data_only=True)
    ws = wb.active  # first sheet by default
    with open(csv_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        for row in ws.iter_rows(values_only=True):
            writer.writerow(["" if v is None else v for v in row])
    wb.close()
    return csv_path

def init_duckdb_view(data_path: str, view_name: str = "input_data"):
    """Create an in-memory DuckDB connection and expose the file as a view."""
    con = duckdb.connect(database=":memory:")
    ext = os.path.splitext(data_path)[1].lower()
    if ext in [".csv", ".tsv"]:
        delim = "," if ext == ".csv" else "\t"
        con.execute(
            f"""
            CREATE OR REPLACE VIEW {view_name} AS
            SELECT * FROM read_csv_auto('{data_path}', delim='{delim}', header=True);
            """
        )
    elif ext in [".parquet", ".pq"]:
        con.execute(
            f"CREATE OR REPLACE VIEW {view_name} AS SELECT * FROM read_parquet('{data_path}');"
        )
    else:
        raise ValueError(f"Unsupported data extension for DuckDB: {ext}")
    return con

def get_columns(con, view_name="input_data") -> List[str]:
    return list(con.execute(f"SELECT * FROM {view_name} LIMIT 0").df().columns)

def get_preview(con, view_name="input_data", limit=10) -> pd.DataFrame:
    return con.execute(f"SELECT * FROM {view_name} LIMIT {limit}").df()

def quote_ident(name: str) -> str:
    """Quote SQL identifiers safely for DuckDB."""
    return '"' + name.replace('"', '""') + '"'

# --------------- Heuristics for header-based detection ------------------

def _norm(s: str) -> str:
    return "".join(ch.lower() for ch in s if ch.isalnum())

def auto_detect_base_cols(all_cols: List[str]) -> Dict[str, Optional[str]]:
    """
    Find explicit First/Last or a likely Full Name; also find city/state/country by header names.
    """
    normalized = {_norm(c): c for c in all_cols}

    def pick(cands):
        for c in cands:
            if c in normalized:
                return normalized[c]
        return None

    first_col = pick(["firstname", "first", "givenname", "given_name"])
    last_col  = pick(["lastname", "last", "surname", "familyname", "family_name"])
    full_col  = pick([
        "name", "fullname", "full_name", "employeename", "employee_name",
        "staffname", "personname", "clientname", "customername"
    ])
    city_col    = pick(["city", "town"])
    state_col   = pick(["state", "province", "region", "st"])
    country_col = pick(["country", "nation"])

    return dict(
        first_col=first_col,
        last_col=last_col,
        full_col=full_col,
        city_col=city_col,
        state_col=state_col,
        country_col=country_col,
    )

# ------------------ Auto-detect a DOB/date-like column ------------------

DATE_FORMATS = [
    # Common separators
    "%m/%d/%Y", "%d/%m/%Y", "%Y/%m/%d",
    "%Y-%m-%d", "%d-%m-%Y", "%m-%d-%Y",
    "%Y.%m.%d", "%d.%m.%Y", "%m.%d.%Y",
    "%d %m %Y", "%m %d %Y",
    # Month names
    "%b %d, %Y", "%d %b, %Y", "%b %d %Y", "%d %b %Y",
    "%B %d, %Y", "%d %B, %Y", "%B %d %Y", "%d %B %Y",
    # With time parts
    "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S",
    "%d/%m/%Y %H:%M:%S", "%m/%d/%Y %H:%M:%S",
    "%d-%m-%Y %H:%M:%S", "%m-%d-%Y %H:%M:%S",
]

def detect_date_col_duckdb(con, view_name="input_data", sample_rows=500) -> Optional[str]:
    """
    Return the column name that most looks like a date (auto-detected).
    Uses cast-to-VARCHAR for try_strptime to avoid binder errors and
    a plausible date window to reject false positives (e.g., Pincode/IDs).
    """
    cols = get_columns(con, view_name)
    if not cols:
        return None

    blocked_names = {
        "name","firstname","lastname","givenname","surname",
        "city","state","country","email","phone","mobile","contact",
        "pincode","postalcode","zipcode","zip","pin",
        "employeeid","empid","id","userid","user_id","salary","amount"
    }
    def norm(s): return "".join(ch.lower() for ch in s if ch.isalnum())
    candidates = [c for c in cols if norm(c) not in blocked_names]

    best_col, best_rate = None, 0.0

    for c in candidates:
        qcol = quote_ident(c)

        # Candidate expressions (in order):
        # 1) true TIMESTAMP/DATE
        as_ts = f"try_cast({qcol} AS TIMESTAMP)"

        # 2) Excel serial numbers (days since 1899-12-30)
        excel_serial = (
            f"CASE WHEN try_cast({qcol} AS INTEGER) IS NOT NULL "
            f"      AND try_cast({qcol} AS INTEGER) BETWEEN 1 AND 100000 "
            f"THEN ((DATE '1899-12-30' + try_cast({qcol} AS INTEGER))::TIMESTAMP) "
            f"ELSE NULL END"
        )

        # 3) Many string patterns (always cast to VARCHAR)
        strfmts = [f"try_strptime(CAST({qcol} AS VARCHAR), '{fmt}')" for fmt in DATE_FORMATS]

        dt_coalesced = "coalesce(" + ", ".join([as_ts, excel_serial] + strfmts) + ")"

        # Count only plausible dates to avoid pincode/ID false positives
        sql = (
            "SELECT "
            "SUM(CASE WHEN dt BETWEEN TIMESTAMP '1900-01-01' AND TIMESTAMP '2100-12-31' "
            "          THEN 1 ELSE 0 END) AS hits, "
            "COUNT(*) AS n "
            "FROM ( "
            f"  SELECT {dt_coalesced} AS dt FROM (SELECT {qcol} FROM {view_name} LIMIT {sample_rows}) "
            ") s"
        )
        hits, n = con.execute(sql).fetchone()
        rate = (hits or 0) / (n or 1)

        if rate > best_rate:
            best_rate, best_col = rate, c

    # Accept only if at least half the sample parses as a plausible date
    return best_col if best_rate >= 0.5 else None

# ---------------- State expansion (IN) as CASE expression ---------------

STATE_MAP = {
    # States
    "AP": "Andhra Pradesh", "AR": "Arunachal Pradesh", "AS": "Assam",
    "BR": "Bihar", "CG": "Chhattisgarh", "CT": "Chhattisgarh",
    "GA": "Goa", "GJ": "Gujarat", "HR": "Haryana", "HP": "Himachal Pradesh",
    "JH": "Jharkhand", "JK": "Jammu and Kashmir", "KA": "Karnataka", "KAR": "Karnataka",
    "KL": "Kerala", "MP": "Madhya Pradesh", "MH": "Maharashtra",
    "MN": "Manipur", "ML": "Meghalaya", "MZ": "Mizoram", "NL": "Nagaland",
    "OR": "Odisha", "OD": "Odisha", "PB": "Punjab", "RJ": "Rajasthan",
    "SK": "Sikkim", "TN": "Tamil Nadu", "TS": "Telangana", "TG": "Telangana",
    "TR": "Tripura", "UP": "Uttar Pradesh", "UK": "Uttarakhand", "UA": "Uttarakhand",
    "WB": "West Bengal",
    # Union Territories
    "AN": "Andaman and Nicobar Islands", "CH": "Chandigarh", "DL": "Delhi",
    "DN": "Dadra and Nagar Haveli and Daman and Diu", "DD": "Dadra and Nagar Haveli and Daman and Diu",
    "DNHDD": "Dadra and Nagar Haveli and Daman and Diu", "LD": "Lakshadweep",
    "PY": "Puducherry", "LA": "Ladakh",
}

def state_full_case_expr(colname: str) -> str:
    """
    Build CASE expression to convert codes like 'KA' to 'Karnataka'.
    If no mapping, returns trimmed original (unchanged casing).
    """
    q = quote_ident(colname)
    base = f"upper(trim({q}))"
    whens = [f"WHEN {base} = '{code}' THEN '{full}'" for code, full in STATE_MAP.items()]
    return "CASE " + " ".join(whens) + f" ELSE trim({q}) END AS \"state\""

# --------------- Build the final template SELECT (auto) -----------------

def build_template_query_auto(con, view_name="input_data") -> str:
    """
    Emit the fixed template columns:
      First name | last name | DOBmm/dd/yyyy | city | state
    with:
      • Auto name split (comma/space/dot/underscore/hyphen)
      • Auto DOB detection + mm/dd/YYYY
      • State code expansion
    """
    cols = get_columns(con, view_name)
    cols_set = set(cols)
    detected = auto_detect_base_cols(cols)

    def present(c): return (c is not None) and (c in cols_set)
    def text(c): return f"coalesce(trim({quote_ident(c)}), '')"

    # ---------- First / last name ----------
    if present(detected["first_col"]) and present(detected["last_col"]):
        first_expr = f'{text(detected["first_col"])} AS "First name"'
        last_expr  = f'{text(detected["last_col"])} AS "last name"'
    elif present(detected["full_col"]):
        full = quote_ident(detected["full_col"])

        # Normalize separators: dot/underscore/hyphen → space; collapse multiple spaces
        full_sep_norm = (
            f"trim(regexp_replace(regexp_replace({full}, '[._-]+', ' '), '\\s+', ' '))"
        )

        # First name: prefer after-comma (Last, First). If no comma, first token of normalized string.
        fn_after_comma = f"nullif(regexp_extract(trim({full}), ',\\s*(.+)$', 1), '')"
        fn_first_token = f"nullif(regexp_extract({full_sep_norm}, '^(\\S+)', 1), '')"
        first_expr = f'coalesce({fn_after_comma}, {fn_first_token}, \'\') AS "First name"'

        # Last name: prefer before-comma. If no comma, last token of normalized string (only if a space exists).
        ln_before_comma = f"nullif(regexp_extract(trim({full}), '^(.*?),', 1), '')"
        ln_last_token   = f"nullif(regexp_extract({full_sep_norm}, '^(?:.*\\s)?(\\S+)$', 1), '')"
        last_expr = (
            "CASE "
            f"WHEN {ln_before_comma} IS NOT NULL THEN {ln_before_comma} "
            f"WHEN strpos({full_sep_norm}, ' ') > 0 THEN {ln_last_token} "
            "ELSE '' END AS \"last name\""
        )
    else:
        first_expr = "'' AS \"First name\""
        last_expr  = "'' AS \"last name\""

    # ---------- DOB detection & normalization ----------
    # Try explicit header-based guess first
    dob_col_by_name = None
    for key in ["dob", "dateofbirth", "birthdate", "birth_date", "dateof_birth", "birth"]:
        candidate = next((c for c in cols if _norm(c) == key), None)
        if candidate:
            dob_col_by_name = candidate
            break

    # If not found, detect by sampling values
    dob_col = dob_col_by_name or detect_date_col_duckdb(con, view_name=view_name, sample_rows=500)

    if dob_col:
        qdob = quote_ident(dob_col)

        # Candidates in priority order:
        # 1) true TIMESTAMP/DATE cast
        as_ts = f"try_cast({qdob} AS TIMESTAMP)"

        # 2) Excel serial: DATE + INTEGER → DATE, then ::TIMESTAMP
        excel_serial = (
            f"CASE WHEN try_cast({qdob} AS INTEGER) IS NOT NULL "
            f"      AND try_cast({qdob} AS INTEGER) BETWEEN 1 AND 100000 "
            f"THEN ((DATE '1899-12-30' + try_cast({qdob} AS INTEGER))::TIMESTAMP) "
            f"ELSE NULL END"
        )

        # 3) Strings in many formats (cast to VARCHAR)
        strfmts = [f"try_strptime(CAST({qdob} AS VARCHAR), '{fmt}')" for fmt in DATE_FORMATS]

        dt_coalesced = "coalesce(" + ", ".join([as_ts, excel_serial] + strfmts) + ")"
        dob_expr = f"strftime({dt_coalesced}, '%m/%d/%Y') AS \"DOBmm/dd/yyyy\""
    else:
        dob_expr = "'' AS \"DOBmm/dd/yyyy\""  # none detected

    # ---------- city / state ----------
    city_expr    = f'{text(detected["city_col"])} AS "city"'    if present(detected["city_col"])    else "'' AS \"city\""
    state_expr   = state_full_case_expr(detected["state_col"])  if present(detected["state_col"])   else "'' AS \"state\""

    select_clause = ", ".join([first_expr, last_expr, dob_expr, city_expr, state_expr])
    return f"SELECT {select_clause} FROM {view_name}"

# ----------------- Write to Excel (in-memory, via upload) ---------------

def write_df_into_existing_workbook_bytes(
    df: pd.DataFrame,
    dest_bytes: bytes,
    sheet_name: str = "Template",
    header_row: int = 1,
    mode: str = "overwrite",   # "overwrite" or "append"
    strict_columns: bool = False,
    case_sensitive: bool = False,  # CHANGED: case-insensitive match if False
) -> bytes:
    """
    Write a DataFrame into an uploaded destination workbook by matching existing headers.
    Returns the updated workbook as bytes (no filesystem writes).
    """
    if df.empty:
        # still write headers if needed, but nothing to write below
        pass

    # Load workbook from bytes
    in_buf = io.BytesIO(dest_bytes)
    wb = load_workbook(in_buf)

    # Get or create sheet
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.create_sheet(sheet_name)

    # Build header map: {normalized_header_text -> column_index}
    header_map: Dict[str, int] = {}
    max_col = ws.max_column if ws.max_column > 0 else 1

    def norm_header(s: str) -> str:
        s = "" if s is None else str(s).strip()
        return s if case_sensitive else s.lower()

    for col in range(1, max_col + 1):
        val = ws.cell(row=header_row, column=col).value
        if val is None:
            continue
        header_map[norm_header(val)] = col

    # If no headers present, initialize headers from df (exact order)
    if not header_map:
        for j, col_name in enumerate(df.columns, start=1):
            ws.cell(row=header_row, column=j, value=col_name)
        header_map = {norm_header(col_name): j for j, col_name in enumerate(df.columns, start=1)}
        max_col = len(df.columns)

    # Determine present/missing columns by matching
    df_cols = list(df.columns)
    norm_df_cols = [norm_header(c) for c in df_cols]
    present_pairs = [(c, header_map[nc]) for c, nc in zip(df_cols, norm_df_cols) if nc in header_map]
    missing_in_template = [c for c, nc in zip(df_cols, norm_df_cols) if nc not in header_map]

    if strict_columns and missing_in_template:
        raise ValueError("The template is missing required columns: " + ", ".join(missing_in_template))

    if not present_pairs:
        raise ValueError(
            "None of the DataFrame columns match the template headers. "
            "Check header row and column names (and case sensitivity)."
        )

    # Determine start row
    if mode == "overwrite":
        start_row = header_row + 1
        # Clear existing data rows (only for present columns)
        last_row = ws.max_row
        if last_row > header_row:
            for r in range(header_row + 1, last_row + 1):
                for _, cidx in present_pairs:
                    ws.cell(row=r, column=cidx, value=None)
    elif mode == "append":
        # Find last data row by scanning matching columns (from bottom up)
        last_data_row = header_row
        max_scan_row = ws.max_row
        for r in range(max_scan_row, header_row, -1):
            row_has_data = any(
                ws.cell(row=r, column=cidx).value not in (None, "")
                for _, cidx in present_pairs
            )
            if row_has_data:
                last_data_row = r
                break
        start_row = last_data_row + 1
    else:
        raise ValueError("mode must be 'overwrite' or 'append'")

    # Safety: Excel row limit (1,048,576 including header)
    if start_row + len(df) - 1 > 1_048_576:
        raise ValueError("Data exceeds Excel's row limit (1,048,576 rows). Reduce rows or split the file.")

    # Write rows
    for i, row in df.iterrows():
        excel_row = start_row + i
        for col_name, cidx in present_pairs:
            ws.cell(row=excel_row, column=cidx, value=row[col_name])

    # Save workbook back to bytes
    out_buf = io.BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue()

# ------------------------------ UI & Flow -------------------------------

with st.sidebar:
    st.header("Settings")
    st.markdown(
        "- Upload **source** (transformed with DuckDB) and **destination** Excel.\n"
        "- The write matches by **destination sheet headers** (default: row 1).\n"
        "- Use **append** to add rows or **overwrite** to clear and replace rows under headers."
    )

# --------- Uploads
src_upload = st.file_uploader("Upload SOURCE file (.xlsx, .xls, .csv, .parquet)", type=["xlsx", "xls", "csv", "parquet"])
dst_upload = st.file_uploader("Upload DESTINATION Excel (.xlsx)", type=["xlsx"])

if not src_upload or not dst_upload:
    st.info("Upload both the SOURCE and DESTINATION files to begin.")
    st.stop()

# Persist and convert Excel→CSV once (streaming) if needed
src_path = save_upload_to_disk(src_upload)
ext = os.path.splitext(src_path)[1].lower()
if ext in [".xlsx", ".xls"]:
    with st.spinner("Converting Excel to CSV (streaming)…"):
        t0 = time.time()
        data_path = excel_to_csv_stream(src_path)
        st.success(f"Converted in {time.time() - t0:.1f} seconds.")
else:
    data_path = src_path

# Initialize DuckDB view from source
con = init_duckdb_view(data_path, view_name="input_data")

# Raw preview
st.subheader("Raw preview (first 10 rows)")
st.dataframe(get_preview(con, limit=10), use_container_width=True)

st.divider()
st.subheader("Template preview (first 10 rows)")

# Build transformed template SQL
template_sql = build_template_query_auto(con, view_name="input_data")
st.code(template_sql, language="sql")

try:
    preview_df = con.execute(f"SELECT * FROM ({template_sql}) t LIMIT 10").df()
    st.dataframe(preview_df, use_container_width=True)
except Exception as e:
    st.error(f"Failed to preview transformed data: {e}")
    st.stop()

# ------------------------- Write to uploaded destination -------------------------

st.divider()
st.subheader("Write into uploaded destination Excel")

sheet_name = st.text_input("Destination sheet name", value="Template")
write_mode = st.radio("Write mode", options=["Overwrite (clear & replace)", "Append (add rows)"], index=0)
strict_columns = st.checkbox("Require ALL output columns to exist in destination (strict)", value=False)
header_row = st.number_input("Header row number in destination sheet", min_value=1, value=1, step=1)
case_sensitive = st.checkbox("Case-sensitive header match", value=False)

if st.button("📝 Update Destination", type="primary"):
    try:
        # Build DataFrame from the transformed query
        df_out = con.execute(template_sql).df()

        mode_val = "overwrite" if write_mode.startswith("Overwrite") else "append"

        t0 = time.time()
        updated_bytes = write_df_into_existing_workbook_bytes(
            df_out,
            dest_bytes=dst_upload.getvalue(),  # write in memory into uploaded file
            sheet_name=sheet_name,
            header_row=int(header_row),
            mode=mode_val,
            strict_columns=strict_columns,
            case_sensitive=case_sensitive,
        )
        elapsed = time.time() - t0

        st.success(
            f"✔ Wrote {df_out.shape[0]} rows to uploaded destination "
            f"[sheet: {sheet_name}] in {mode_val} mode. ({elapsed:.2f}s)"
        )
      
        dest_filename = dst_upload.name if dst_upload and dst_upload.name else "destination.xlsx"

        st.download_button(
            label=f"Download updated {dest_filename}",
            data=updated_bytes,
            file_name=dest_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

    except ValueError as ve:
        st.error(str(ve))
    except PermissionError:
        st.error("Permission denied (unlikely on cloud).")
    except Exception as e:
        st.error(f"Failed to write: {e}")