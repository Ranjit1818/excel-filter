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

# ------------------------- Write to Excel helper -------------------------

def write_df_to_template_excel(
    df: pd.DataFrame,
    template_path: str,
    sheet_name: str = "Template",
    header_row: int = 1,
    mode: str = "overwrite",   # "overwrite" or "append"
    strict_columns: bool = False,  # if True, error when template missing any df column
):
    """
    Write a DataFrame into an existing Excel workbook/sheet by matching columns via header names.
    - The template sheet must have headers on 'header_row' (default 1).
    - If 'overwrite', clears existing data below the header then writes df rows.
    - If 'append', finds the first empty row after existing data then appends df rows.
    - If 'strict_columns' is True, raises an error if any df column isn't present in the template.
      Otherwise, silently skips missing columns.
    """
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Template file not found: {template_path}")

    if not template_path.lower().endswith(".xlsx"):
        raise ValueError("The template must be an .xlsx file (openpyxl does not support .xls).")

    # Excel row limit safety (1,048,576 including header)
    if len(df) > 1_048_575:
        raise ValueError("Data exceeds Excel's row limit (1,048,576). Reduce rows or split the file.")

    wb = load_workbook(template_path)
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.create_sheet(sheet_name)

    # Build header map: {header_text -> column_index}
    header_map: Dict[str, int] = {}
    max_col = ws.max_column if ws.max_column > 0 else 1
    for col in range(1, max_col + 1):
        val = ws.cell(row=header_row, column=col).value
        if val is None:
            continue
        header_map[str(val).strip()] = col

    # If sheet is empty / no headers present, initialize headers from df
    if not header_map:
        for j, col_name in enumerate(df.columns, start=1):
            ws.cell(row=header_row, column=j, value=col_name)
        header_map = {col_name: j for j, col_name in enumerate(df.columns, start=1)}
        max_col = len(df.columns)

    df_cols = list(df.columns)
    missing_in_template = [c for c in df_cols if c not in header_map]
    present_cols = [c for c in df_cols if c in header_map]

    if strict_columns and missing_in_template:
        raise ValueError("The template is missing required columns: " + ", ".join(missing_in_template))

    if not present_cols:
        raise ValueError(
            "None of the DataFrame columns exist in the template headers. "
            "Ensure your template's first row contains matching column names."
        )

    # Determine start row
    if mode == "overwrite":
        start_row = header_row + 1
        # Clear existing data rows (only in present columns)
        last_row = ws.max_row
        if last_row > header_row:
            for r in range(header_row + 1, last_row + 1):
                for col_name in present_cols:
                    cidx = header_map[col_name]
                    ws.cell(row=r, column=cidx, value=None)
    elif mode == "append":
        # Find last data row by checking the last non-empty value across present columns
        last_data_row = header_row
        max_scan_row = ws.max_row
        for r in range(max_scan_row, header_row, -1):
            row_has_data = any(
                ws.cell(row=r, column=header_map[col_name]).value not in (None, "")
                for col_name in present_cols
            )
            if row_has_data:
                last_data_row = r
                break
        start_row = last_data_row + 1
    else:
        raise ValueError("mode must be 'overwrite' or 'append'")

    # Write rows
    for i, row in df.iterrows():
        excel_row = start_row + i
        for col_name in present_cols:
            cidx = header_map[col_name]
            ws.cell(row=excel_row, column=cidx, value=row[col_name])

    wb.save(template_path)

# ------------------------------ UI & Flow -------------------------------

with st.sidebar:
    st.header("Settings")
    st.markdown(
        "- For very large inputs, the app may convert Excel → CSV once for speed.\n"
        "- The write operation matches columns by the template's header row (default row 1)."
    )

uploaded = st.file_uploader("Upload file (.xlsx, .xls, .csv, .parquet)", type=["xlsx", "xls", "csv", "parquet"])
if not uploaded:
    st.info("Upload a file to begin.")
    st.stop()

# Persist and convert Excel→CSV once (streaming) if needed
src_path = save_upload_to_disk(uploaded)
ext = os.path.splitext(src_path)[1].lower()
if ext in [".xlsx", ".xls"]:
    with st.spinner("Converting Excel to CSV (streaming)…"):
        t0 = time.time()
        data_path = excel_to_csv_stream(src_path)
        st.success(f"Converted in {time.time() - t0:.1f} seconds.")
else:
    data_path = src_path

# Initialize DuckDB view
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
    st.dataframe(con.execute(f"SELECT * FROM ({template_sql}) t LIMIT 10").df(), use_container_width=True)
except Exception as e:
    st.error(f"Failed to preview transformed data: {e}")
    st.stop()

# ------------------------- Write to existing Excel -------------------------

st.divider()
st.subheader("Write into existing Excel template")

template_path = st.text_input("Path to existing .xlsx template (absolute or relative)")
sheet_name = st.text_input("Sheet name to write into", value="Template")
write_mode = st.radio("Write mode", options=["Overwrite sheet (clear & replace)", "Append rows to the end"], index=0)
strict_columns = st.checkbox("Require ALL output columns to exist in template (strict)", value=False)
header_row = st.number_input("Header row number in template", min_value=1, value=1, step=1)

if st.button("📝 Write to Excel file", type="primary"):
    try:
        # Build DataFrame from the transformed query
        df_out = con.execute(template_sql).df()

        if not template_path:
            st.error("Please provide a valid .xlsx file path.")
            st.stop()

        mode_val = "overwrite" if write_mode.startswith("Overwrite") else "append"

        # Safety: Excel row limit
        total_rows = df_out.shape[0]
        if mode_val == "append":
            # We don't know existing rows exactly; still warn if DF itself is near limit
            if total_rows >= 1_048_575:
                st.error("Too many rows to append into Excel (limit 1,048,576).")
                st.stop()
        else:
            if total_rows > 1_048_575:
                st.error("Too many rows to write into Excel (limit 1,048,576 including header).")
                st.stop()

        t0 = time.time()
        write_df_to_template_excel(
            df_out,
            template_path=template_path,
            sheet_name=sheet_name,
            header_row=int(header_row),
            mode=mode_val,
            strict_columns=strict_columns,
        )
        st.success(
            f"✔ Wrote {total_rows} rows to '{template_path}' "
            f"[sheet: {sheet_name}] in {mode_val} mode. ({time.time() - t0:.2f}s)"
        )
        st.info("If the file was open in Excel, close it and try again.")

    except FileNotFoundError:
        st.error(f"Template not found at: {template_path}")
    except PermissionError:
        st.error("Permission denied. Is the file open in Excel or write-protected?")
    except ValueError as ve:
        st.error(str(ve))
    except Exception as e:
        st.error(f"Failed to write: {e}")