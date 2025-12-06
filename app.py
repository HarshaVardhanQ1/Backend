#!/usr/bin/env python3
"""
Flask backend wrapping the extract_common_with_row_sums logic.

POST /process
  - form-data: file (csv, xls, xlsx)
  - returns: ZIP attachment containing:
      - Bookings_Values.xlsx
      - cancelled_values.xlsx
      - book_cancelled_wise.xlsx
"""
from __future__ import annotations
import io
import csv
import re
import zipfile
import tempfile
import logging
from pathlib import Path
from typing import List, Optional

from flask import Flask, request, jsonify, send_file
from flask_cors import CORS
import joblib  # included per your request (unused here, available if you load models)
import pandas as pd
from werkzeug.utils import secure_filename

# ---------- config ----------
ALLOWED_EXT = {"csv", "xls", "xlsx"}
MAX_CONTENT_LENGTH = 50 * 1024 * 1024  # 50 MB upload limit

app = Flask(__name__)
CORS(app)  # In production restrict origins to your Netlify domain
app.config["MAX_CONTENT_LENGTH"] = MAX_CONTENT_LENGTH

logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")

# ---------- Amount candidates (unchanged) ----------
AMOUNT_COLUMNS_REQUESTED = [
    "fare",
    "additional fare",
    "disc",
    "ext cmsn disc",
    "ext.cmsn/disc",
    "ext cmsn/disc",
    "ext cmsn",
    "gst",
    "convenience charges",
    "net fare",
    "cancellation charges",
    "cust rfnd",
    "agnt rfnd",
    "cmsn",
    "tds amount",
    "offer discount",
    "cancellation revenue",
    "agent payable amount",
    "net amount",
    "tcs amount",
    "tds 194o",
    "final net amount",
    "transaction id",
]

# ---------- helpers (adapted from your original) ----------

def normalize_header(s: Optional[str]) -> str:
    if s is None:
        return ""
    s = str(s).strip().lower()
    s = re.sub(r"[^\w\s]", " ", s)
    s = re.sub(r"\s+", " ", s)
    return s.strip()

def read_csv_rows_from_path(path: Path) -> List[List[str]]:
    with path.open(newline="", encoding="utf-8", errors="replace") as f:
        reader = csv.reader(f)
        return [list(r) for r in reader]

def read_rows_from_excel_filelike(filelike) -> List[List[str]]:
    # read first sheet into pandas, convert to rows (header row + data rows)
    df = pd.read_excel(filelike, sheet_name=0, dtype=str)
    df = df.fillna("")
    rows = [list(df.columns.astype(str))]
    for _, r in df.iterrows():
        rows.append([str(x) for x in r.tolist()])
    return rows

def find_header_indices(rows: List[List[str]]) -> List[int]:
    idxs = []
    for i, row in enumerate(rows):
        low = " ".join(((c or "").strip().lower() for c in row))
        if ("journey date" in low or "journey" in low) and ((" number" in low) or ("number " in low) or ("pnr" in low) or low.endswith("number")):
            idxs.append(i)
    # fallback if strict detection fails: look for 'pnr' or 'number' tokens
    if len(idxs) < 2:
        for i, row in enumerate(rows):
            low = " ".join(((c or "").strip().lower() for c in row))
            if "pnr" in low or " number" in low or "number " in low:
                if i not in idxs:
                    idxs.append(i)
    return sorted(idxs)

def make_uniform_rows(data_rows: List[List[str]], header_len: int) -> List[List[str]]:
    out = []
    for r in data_rows:
        if len(r) < header_len:
            r2 = r + [""] * (header_len - len(r))
        elif len(r) > header_len:
            r2 = r[: header_len - 1] + [" ".join(map(str, r[header_len - 1 :]))]
        else:
            r2 = r
        r2 = [("" if (c is None or str(c).strip().lower() in ("none", "nan")) else str(c).strip()) for c in r2]
        out.append(r2)
    return out

def build_df_from_block(header_row: List[str], data_rows: List[List[str]]) -> pd.DataFrame:
    header = [ (c or "").strip() for c in header_row ]
    uniform = make_uniform_rows(data_rows, len(header))
    df = pd.DataFrame(uniform, columns=header)
    df = df.replace({None: "", "None": "", "none": "", "nan": ""})
    return df

def find_number_column(df: pd.DataFrame) -> Optional[str]:
    # 1) exact "number"
    for c in df.columns:
        if normalize_header(c) == "number":
            return c
    # 2) contains number or pnr
    for c in df.columns:
        nh = normalize_header(c)
        if "number" in nh.split() or "pnr" in nh.split():
            return c
    # 3) fallback: column with many digit-containing values
    best, best_score = None, -1
    for c in df.columns:
        vals = df[c].astype(str).dropna().head(500)
        score = sum(1 for v in vals if re.search(r"\d", v))
        if score > best_score:
            best_score = score
            best = c
    return best

def parse_amount(cell: Optional[str]) -> float:
    if cell is None:
        return 0.0
    s = str(cell).strip()
    if s == "" or s.lower() in ("none","nan"):
        return 0.0
    s = s.replace("\u2212", "-")
    s = re.sub(r"[^\d\-\.,()eE\+]", "", s)
    if s == "" or s in ("-", ".", ","):
        return 0.0
    negative = "(" in s and ")" in s
    s = s.replace("(", "").replace(")", "")
    s = s.replace(",", "")
    s = s.strip()
    try:
        val = float(s)
        return -val if negative else val
    except Exception:
        m = re.search(r"-?\d+(\.\d+)?(e[+\-]?\d+)?", s, flags=re.IGNORECASE)
        return float(m.group(0)) if m else 0.0

def find_columns_by_candidates_list(df: pd.DataFrame, candidates: List[str]) -> List[str]:
    wanted_norms = { normalize_header(cand) for cand in candidates }
    matched = []
    for c in df.columns:
        if normalize_header(c) in wanted_norms:
            matched.append(c)
    if matched:
        return matched
    for c in df.columns:
        cn = normalize_header(c)
        for cand in candidates:
            if normalize_header(cand).replace(" ", "") in cn.replace(" ", ""):
                if c not in matched:
                    matched.append(c)
    return matched

def build_amt_totals_row(df: pd.DataFrame, amount_candidates: List[str]) -> Optional[dict]:
    if df is None or df.empty:
        return None
    cols = list(df.columns)
    totals_row = {c: "" for c in cols}
    first_col = cols[0] if cols else ""
    totals_row[first_col] = "AMOUNTS_TOTAL"
    matched_cols = find_columns_by_candidates_list(df, amount_candidates)
    if not matched_cols:
        return totals_row
    for c in matched_cols:
        nc = normalize_header(c)
        if "transaction" in nc or nc.endswith("id") or "txn" in nc:
            totals_row[c] = ""  # do not sum IDs
            continue
        try:
            s = df[c].astype(str).apply(parse_amount).sum()
            totals_row[c] = round(float(s), 2)
        except Exception:
            totals_row[c] = ""
    return totals_row

def try_get_excel_engine() -> Optional[str]:
    try:
        import xlsxwriter  # noqa: F401
        return "xlsxwriter"
    except Exception:
        try:
            import openpyxl  # noqa: F401
            return "openpyxl"
        except Exception:
            return None

# ---------- core processing: from rows to three in-memory xlsx files ----------
def process_rows_and_return_xlsx_bytes(rows: List[List[str]]):
    header_idxs = find_header_indices(rows)
    if not header_idxs or len(header_idxs) < 2:
        raise ValueError("Could not find two table headers (bookings + cancellations). Check CSV/Excel format.")

    t1_idx, t2_idx = header_idxs[0], header_idxs[1]

    header1 = rows[t1_idx]
    data1 = rows[t1_idx+1 : t2_idx]
    df1 = build_df_from_block(header1, data1)

    header2 = rows[t2_idx]
    later = [i for i in header_idxs if i > t2_idx]
    t2_end = later[0] if later else None
    data2 = rows[t2_idx+1 : t2_end] if t2_end is not None else rows[t2_idx+1 :]
    df2 = build_df_from_block(header2, data2)

    num_col1 = find_number_column(df1)
    num_col2 = find_number_column(df2)
    if not num_col1 or not num_col2:
        raise ValueError("Failed to detect Number/PNR column in one or both tables.")

    set1 = set(df1[num_col1].astype(str).str.strip().replace("nan", ""))
    set2 = set(df2[num_col2].astype(str).str.strip().replace("nan", ""))
    common_numbers = {s for s in set1.intersection(set2) if s and s.strip() != ""}

    bookings_common = df1[df1[num_col1].astype(str).str.strip().isin(common_numbers)].copy()
    cancellations_common = df2[df2[num_col2].astype(str).str.strip().isin(common_numbers)].copy()

    for df in (bookings_common, cancellations_common):
        for col in ("numeric_cols_used", "numeric_sum"):
            if col in df.columns:
                df.drop(columns=[col], inplace=True)

    bookings_totals_row = build_amt_totals_row(bookings_common, AMOUNT_COLUMNS_REQUESTED)
    cancellations_totals_row = build_amt_totals_row(cancellations_common, AMOUNT_COLUMNS_REQUESTED)

    def append_single_totals_row(df: pd.DataFrame, totals_row: Optional[dict]) -> pd.DataFrame:
        if totals_row is None:
            return df
        cols = list(df.columns)
        totals_df = pd.DataFrame([totals_row], columns=cols)
        combined = pd.concat([df, pd.DataFrame([[""]*len(cols)], columns=cols), totals_df], ignore_index=True, sort=False)
        return combined

    bookings_final = append_single_totals_row(bookings_common.copy(), bookings_totals_row)
    cancellations_final = append_single_totals_row(cancellations_common.copy(), cancellations_totals_row)

    # Combined book-cancelled-wise
    bdf = bookings_common.copy()
    cdf = cancellations_common.copy()
    bdf["record_type"] = "Booking"
    cdf["record_type"] = "Cancellation"
    union_cols = list(dict.fromkeys(bdf.columns.tolist() + cdf.columns.tolist()))

    combined_rows = []
    for num in sorted(common_numbers):
        brows = bdf[bdf[num_col1].astype(str).str.strip() == str(num)]
        for _, r in brows.iterrows():
            combined_rows.append(r.to_dict())
        crows = cdf[cdf[num_col2].astype(str).str.strip() == str(num)]
        for _, r in crows.iterrows():
            combined_rows.append(r.to_dict())

    combined_df = pd.DataFrame(combined_rows, columns=union_cols) if combined_rows else pd.DataFrame(columns=union_cols)

    # Write each DataFrame to an in-memory xlsx (BytesIO) and return bytes
    engine = try_get_excel_engine()
    if not engine:
        raise RuntimeError("No Excel engine found. Install xlsxwriter or openpyxl.")

    outputs = {}
    # Bookings
    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine=engine) as writer:
        bookings_final.to_excel(writer, sheet_name="Bookings", index=False)
    bio.seek(0)
    outputs["Bookings_Values.xlsx"] = bio.read()

    # Cancellations
    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine=engine) as writer:
        cancellations_final.to_excel(writer, sheet_name="Cancellations", index=False)
    bio.seek(0)
    outputs["cancelled_values.xlsx"] = bio.read()

    # Combined
    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine=engine) as writer:
        combined_df.to_excel(writer, sheet_name="Book_Cancelled_Wise", index=False)
    bio.seek(0)
    outputs["book_cancelled_wise.xlsx"] = bio.read()

    return outputs

# ---------- Flask routes ----------
@app.route("/", methods=["GET"])
def index():
    return jsonify({"status": "ready", "message": "Upload a CSV/XLS/XLSX to /process"}), 200

@app.route("/process", methods=["POST"])
def process_endpoint():
    if "file" not in request.files:
        return jsonify({"error": "No file provided (field name 'file' expected)."}), 400
    file = request.files["file"]
    if file.filename == "":
        return jsonify({"error": "Empty filename"}), 400

    fname = secure_filename(file.filename)
    ext = fname.rsplit(".", 1)[-1].lower() if "." in fname else ""
    if ext not in ALLOWED_EXT:
        return jsonify({"error": f"Unsupported file extension: .{ext}"}), 400

    # Read rows either from CSV or Excel
    try:
        if ext in ("xls", "xlsx"):
            # pandas can accept file-like objects directly
            rows = read_rows_from_excel_filelike(file)
        else:
            # Save to a temp file because csv.reader expects a file-like text buffer
            with tempfile.NamedTemporaryFile(suffix=".csv", delete=False) as tmp:
                tmp_name = tmp.name
                file.stream.seek(0)
                tmp.write(file.read())
            rows = read_csv_rows_from_path(Path(tmp_name))
            Path(tmp_name).unlink(missing_ok=True)
    except Exception as e:
        logging.exception("Failed to read uploaded file")
        return jsonify({"error": f"Failed to read uploaded file: {str(e)}"}), 400

    # Process rows -> get in-memory xlsx bytes
    try:
        outputs = process_rows_and_return_xlsx_bytes(rows)
    except Exception as e:
        logging.exception("Processing failed")
        return jsonify({"error": f"Processing failed: {str(e)}"}), 500

    # Build ZIP in-memory and return
    zip_bio = io.BytesIO()
    with zipfile.ZipFile(zip_bio, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name, data in outputs.items():
            zf.writestr(name, data)
    zip_bio.seek(0)

    return send_file(
        zip_bio,
        mimetype="application/zip",
        as_attachment=True,
        download_name="results.zip"
    )

# ---------- run ----------
if __name__ == "__main__":
    port = int(__import__("os").environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)
