"""
Zero-RAM Streaming Sale & Purchase Excel Builder Engine.
Implements the 4-file upload-to-master-Excel pipeline (Cols A to BR)
with disk-backed SQLite deduplication and constant-memory xlsxwriter output.
Designed to stay strictly under 50 MB Peak RAM on Render (512 MB limit).
"""

import os
import re
import gc
import csv
import gzip
import json
import math
import time
import uuid
import sqlite3
import tempfile
from datetime import datetime, date
from html.parser import HTMLParser
from typing import Any, Callable, Dict, Iterator, List, Optional, Tuple

try:
    import psutil
    HAS_PSUTIL = True
except ImportError:
    HAS_PSUTIL = False

try:
    import python_calamine
    HAS_CALAMINE = True
except ImportError:
    HAS_CALAMINE = False

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

try:
    import xlrd
    HAS_XLRD = True
except ImportError:
    HAS_XLRD = False

try:
    import xlsxwriter
    HAS_XLSXWRITER = True
except ImportError:
    HAS_XLSXWRITER = False


# ==============================================================================
# OUTPUT COLUMN HEADERS (EXACT A TO BR ORDER — 70 COLUMNS)
# ==============================================================================
SALE_OUTPUT_HEADERS = [
    "No.", "Invoice No", "TYPE", "Invoice Date", "Warehouse Name",
    "Warehouse Code", "GST No", "Order ID", "Item Asin", "Item SKU",
    "Item Name", "HSN Number", "Quantity", "Item Cost", "Gross",
    "IGST", "CGST", "SGST", "IGST Amt", "CGST Amt", "SGST Amt",
    "Invoice", "Reason", "Zoho Status", "invoice id", "State Code",
    "SALE UNIQUE ID", "Quantity", "Item Cost", "Gross",
    "IGST", "CGST", "SGST", "IGST Amt", "CGST Amt", "SGST Amt",
    "Invoice", "STATE CODE"
]

PURCHASE_OUTPUT_HEADERS = [
    "No.", "Invoice No", "Warehouse Name", "Warehouse Code", "GST No",
    "Order ID", "Item Asin", "Item SKU", "Item Name", "HSN Number",
    "Quantity", "Item cost", "Gross", "IGST", "CGST", "SGST",
    "IGST Amt", "CGST Amt", "SGST Amt", "Invoice", "PURCHASE UNIQUE ID",
    "Quantity", "Item cost", "Gross", "IGST", "CGST", "SGST",
    "IGST Amt", "CGST Amt", "SGST Amt", "Total Amt"
]

MASTER_HEADERS = SALE_OUTPUT_HEADERS + [""] + PURCHASE_OUTPUT_HEADERS

SALE_JSON_KEYS = [
    "no", "invoice_no", "type", "invoice_date", "warehouse_name",
    "warehouse_code", "gst_no", "order_id", "item_asin", "item_sku",
    "item_name", "hsn_number", "quantity", "item_cost", "gross",
    "igst", "cgst", "sgst", "igst_amt", "cgst_amt", "sgst_amt",
    "invoice", "reason", "zoho_status", "invoice_id", "state_code",
    "sale_unique_id", "calc_qty", "calc_cost", "calc_gross",
    "calc_igst", "calc_cgst", "calc_sgst", "calc_igst_amt",
    "calc_cgst_amt", "calc_sgst_amt", "calc_invoice", "state_code_short"
]

PURCHASE_JSON_KEYS = [
    "no", "invoice_no", "warehouse_name", "warehouse_code", "gst_no",
    "order_id", "item_asin", "item_sku", "item_name", "hsn_number",
    "quantity", "item_cost", "gross", "igst", "cgst", "sgst",
    "igst_amt", "cgst_amt", "sgst_amt", "invoice", "purchase_unique_id",
    "calc_qty", "calc_cost", "calc_gross", "calc_igst", "calc_cgst",
    "calc_sgst", "calc_igst_amt", "calc_cgst_amt", "calc_sgst_amt",
    "calc_total_amt"
]

SALE_SELECT_SQL = """
    SELECT
        invoice_no, type, invoice_date, warehouse_name, warehouse_code,
        gst_no, order_id, item_asin, item_sku, item_name, hsn_number,
        quantity, item_cost, gross, igst, cgst, sgst,
        igst_amt, cgst_amt, sgst_amt, invoice, reason, zoho_status,
        invoice_id, state_code, unique_id,
        calc_qty, calc_cost, calc_gross, calc_igst, calc_cgst,
        calc_sgst, calc_igst_amt, calc_cgst_amt, calc_sgst_amt,
        calc_invoice, state_code_short
    FROM sale ORDER BY seq ASC
"""

PURCHASE_SELECT_SQL = """
    SELECT
        invoice_no, warehouse_name, warehouse_code, gst_no, order_id,
        item_asin, item_sku, item_name, hsn_number,
        quantity, item_cost, gross, igst, cgst, sgst,
        igst_amt, cgst_amt, sgst_amt, invoice, unique_id,
        calc_qty, calc_cost, calc_gross, calc_igst, calc_cgst,
        calc_sgst, calc_igst_amt, calc_cgst_amt, calc_sgst_amt,
        calc_total_amt
    FROM purchase ORDER BY seq ASC
"""

RE_STATE_SHORT = re.compile(r"\(([A-Za-z0-9]+)\)")
RE_TRAILING_DOT_ZERO = re.compile(r"^(-?\d+)\.0+$")


# ==============================================================================
# DATA CLEANING & CALCULATION HELPERS
# ==============================================================================
def safe_str(val: Any) -> str:
    """Trim whitespace, format dates cleanly, and strip trailing '.0' from numeric IDs."""
    if val is None:
        return ""
    if isinstance(val, datetime):
        return val.strftime("%d/%m/%Y")
    if isinstance(val, date):
        return val.strftime("%d/%m/%Y")
    if isinstance(val, bool):
        return str(val)
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        if math.isnan(val) or math.isinf(val):
            return ""
        if val.is_integer():
            return str(int(val))
        return str(val).strip()

    s = str(val).strip()
    if not s:
        return ""
    m = RE_TRAILING_DOT_ZERO.match(s)
    if m:
        return m.group(1)
    return s


def safe_float(val: Any) -> float:
    """Convert cell value to float; empty or invalid values return 0.0."""
    if val is None or isinstance(val, bool):
        return 0.0
    if isinstance(val, (int, float)):
        f = float(val)
        return 0.0 if (math.isnan(f) or math.isinf(f)) else f
    s = str(val).strip().replace(",", "")
    if not s:
        return 0.0
    try:
        f = float(s)
        return 0.0 if (math.isnan(f) or math.isinf(f)) else f
    except (ValueError, TypeError):
        return 0.0


def roundup2(val: float) -> float:
    """Equivalent to Excel ROUNDUP(val, 2), guarded against IEEE-754 float noise."""
    if val == 0.0:
        return 0.0
    scaled = round(val * 100.0, 9)
    return math.ceil(scaled) / 100.0


def extract_state_short(state_code: str) -> str:
    """Extract '(GJ)' from 'Gujarat(GJ)'."""
    if not state_code:
        return ""
    m = RE_STATE_SHORT.search(state_code)
    return f"({m.group(1)})" if m else ""


def get_financial_year(dt: Optional[datetime] = None) -> str:
    """Return Indian Financial Year string e.g. '2026-27'."""
    now = dt or datetime.now()
    if now.month >= 4:
        return f"{now.year}-{(now.year + 1) % 100:02d}"
    return f"{now.year - 1}-{now.year % 100:02d}"


def build_unique_headers(raw_headers: List[Any], one_based_blank: bool = True) -> List[str]:
    """
    Build deduplicated header list matching upload_process_flow.txt rules:
    - Blank headers become 'Col_<1-based index>' (or 0-based if specified)
    - Duplicate headers get '_2', '_3', ... suffix
    """
    seen: Dict[str, int] = {}
    result: List[str] = []
    for idx, cell in enumerate(raw_headers):
        base = safe_str(cell)
        if not base:
            base = f"Col_{idx + 1 if one_based_blank else idx}"
        count = seen.get(base, 0) + 1
        seen[base] = count
        if count == 1:
            result.append(base)
        else:
            result.append(f"{base}_{count}")
    return result


# ==============================================================================
# HTML-DISGUISED .XLS FALLBACK PARSER (FOR LINUX / RENDER WITHOUT EXCEL COM)
# ==============================================================================
class _HTMLTableParser(HTMLParser):
    """Lightweight HTML table parser for portal exports saved with .xls extension."""

    def __init__(self):
        super().__init__()
        self.rows: List[List[str]] = []
        self._in_tr = False
        self._in_cell = False
        self._current_row: List[str] = []
        self._current_cell: List[str] = []

    def handle_starttag(self, tag: str, attrs):
        t = tag.lower()
        if t == "tr":
            self._in_tr = True
            self._current_row = []
        elif t in ("td", "th") and self._in_tr:
            self._in_cell = True
            self._current_cell = []

    def handle_endtag(self, tag: str):
        t = tag.lower()
        if t in ("td", "th") and self._in_cell:
            self._current_row.append("".join(self._current_cell).strip())
            self._in_cell = False
        elif t == "tr" and self._in_tr:
            self.rows.append(self._current_row)
            self._in_tr = False

    def handle_data(self, data: str):
        if self._in_cell:
            self._current_cell.append(data)


def _is_html_like_file(filepath: str) -> bool:
    """Detect HTML/XML-disguised .xls files by peeking at the first 512 bytes."""
    try:
        with open(filepath, "rb") as f:
            head = f.read(512).lstrip().lower()
        return head.startswith((b"<html", b"<!doctype", b"<table", b"<?xml"))
    except Exception:
        return False


def _is_row_non_empty(row: Any) -> bool:
    """Check whether any cell in a row has non-whitespace content."""
    for cell in row:
        if cell is None:
            continue
        if isinstance(cell, (int, float)):
            return True
        if str(cell).strip() != "":
            return True
    return False


# ==============================================================================
# STREAMING EXCEL READER (CALAMINE -> OPENPYXL -> XLRD -> HTML FALLBACK)
# ==============================================================================
def stream_excel_rows(filepath: str) -> Iterator[Tuple[List[str], Dict[str, int], List[Any]]]:
    """
    Stream Excel rows starting from Row 3 (using Row 2 as header, skipping Row 1).
    Yields (headers, header_index_map, row_values) for each non-empty data row.
    """
    ext = os.path.splitext(filepath)[1].lower()

    def _iter_raw_rows() -> Iterator[List[Any]]:
        # 1. Try python-calamine first (fastest, lowest RAM, supports .xlsx/.xlsm/.xls)
        if HAS_CALAMINE and not _is_html_like_file(filepath):
            wb = None
            sheet = None
            try:
                wb = python_calamine.CalamineWorkbook.from_path(filepath)
                sheet = wb.get_sheet_by_name(wb.sheet_names[0])
                for r in sheet.iter_rows():
                    yield list(r)
                return
            except Exception:
                pass
            finally:
                del sheet
                del wb
                gc.collect()

        # 2. Try openpyxl read-only for .xlsx / .xlsm
        if HAS_OPENPYXL and ext in (".xlsx", ".xlsm") and not _is_html_like_file(filepath):
            wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
            try:
                ws = wb.active
                for r in ws.iter_rows(values_only=True):
                    yield list(r)
                return
            finally:
                wb.close()

        # 3. Try xlrd for legacy .xls
        if HAS_XLRD and ext == ".xls" and not _is_html_like_file(filepath):
            try:
                book = xlrd.open_workbook(filepath, ignore_workbook_corruption=True)
                sheet = book.sheet_by_index(0)
                for r_idx in range(sheet.nrows):
                    yield sheet.row_values(r_idx)
                return
            except Exception:
                pass

        # 4. HTML-disguised .xls fallback (replaces Windows COM repair on Linux)
        if _is_html_like_file(filepath):
            parser = _HTMLTableParser()
            with open(filepath, "r", encoding="utf-8", errors="replace") as f:
                while True:
                    chunk = f.read(65536)
                    if not chunk:
                        break
                    parser.feed(chunk)
            parser.close()
            for r in parser.rows:
                yield r
            return

        raise ValueError(f"Unable to read Excel file '{os.path.basename(filepath)}'. Unsupported or corrupted format.")

    headers: Optional[List[str]] = None
    header_map: Dict[str, int] = {}
    is_xls = ext == ".xls"

    for row_idx, raw_row in enumerate(_iter_raw_rows()):
        # Row 1 (index 0) is skipped per specification
        if row_idx == 0:
            continue
        # Row 2 (index 1) is the Header row
        if row_idx == 1:
            headers = build_unique_headers(raw_row, one_based_blank=not is_xls)
            header_map = {h: i for i, h in enumerate(headers)}
            continue
        # Row 3+ (index >= 2) are data rows; skip completely blank rows
        if headers is not None and _is_row_non_empty(raw_row):
            yield headers, header_map, raw_row


def _resolve_col_idx(header_map: Dict[str, int], lower_map: Dict[str, int], *candidates: str) -> Optional[int]:
    """Resolve column index once per file: exact match first, then case-insensitive."""
    for name in candidates:
        idx = header_map.get(name)
        if idx is not None:
            return idx
    for name in candidates:
        idx = lower_map.get(name.strip().lower())
        if idx is not None:
            return idx
    return None


def _val_at(row: List[Any], idx: Optional[int]) -> Any:
    """Safely read row[idx] if idx is resolved and within row bounds."""
    if idx is not None and idx < len(row):
        return row[idx]
    return None


SALE_INSERT_SQL = """
    INSERT OR IGNORE INTO sale (
        unique_id, invoice_no, type, invoice_date, warehouse_name,
        warehouse_code, gst_no, order_id, item_asin, item_sku,
        item_name, hsn_number, quantity, item_cost, gross,
        igst, cgst, sgst, igst_amt, cgst_amt, sgst_amt,
        invoice, reason, zoho_status, invoice_id, state_code,
        calc_qty, calc_cost, calc_gross, calc_igst, calc_cgst,
        calc_sgst, calc_igst_amt, calc_cgst_amt, calc_sgst_amt,
        calc_invoice, state_code_short
    ) VALUES (
        ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
        ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
        ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
        ?, ?, ?, ?, ?, ?, ?
    )
"""

PURCHASE_INSERT_SQL = """
    INSERT OR IGNORE INTO purchase (
        unique_id, invoice_no, warehouse_name, warehouse_code, gst_no,
        order_id, item_asin, item_sku, item_name, hsn_number,
        quantity, item_cost, gross, igst, cgst, sgst,
        igst_amt, cgst_amt, sgst_amt, invoice,
        calc_qty, calc_cost, calc_gross, calc_igst, calc_cgst,
        calc_sgst, calc_igst_amt, calc_cgst_amt, calc_sgst_amt, calc_total_amt
    ) VALUES (
        ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
        ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
        ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
    )
"""


def _export_json_gz(
    conn: sqlite3.Connection,
    output_filepath: str,
    financial_year: str,
    sale_new: int,
    purchase_new: int,
    sale_dups: int,
    pur_dups: int,
    progress_cb: Callable[[int, str], None],
    update_peak_cb: Callable[[], None]
):
    """Stream Sale & Purchase datasets into a gzip-compressed JSON file (.json.gz)."""
    progress_cb(75, "Streaming Sale & Purchase records to JSON.GZ...")
    total_records = max(1, sale_new + purchase_new)
    written = 0

    meta_header = {
        "financial_year": financial_year,
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "counts": {
            "sale": sale_new,
            "purchase": purchase_new,
            "sale_duplicates": sale_dups,
            "purchase_duplicates": pur_dups
        },
        "headers": {
            "sale": SALE_OUTPUT_HEADERS,
            "purchase": PURCHASE_OUTPUT_HEADERS
        }
    }

    with gzip.open(output_filepath, "wt", encoding="utf-8", compresslevel=6) as gz:
        gz.write("{\n")
        for key_name in ("financial_year", "generated_at", "counts", "headers"):
            gz.write(f'  {json.dumps(key_name)}: {json.dumps(meta_header[key_name], ensure_ascii=False)},\n')

        # Stream Sale array
        gz.write('  "sale": [\n')
        sale_cur = conn.cursor()
        sale_cur.execute(SALE_SELECT_SQL)
        for idx, s_row in enumerate(sale_cur):
            vals = [idx + 1] + list(s_row)
            obj = dict(zip(SALE_JSON_KEYS, vals))
            obj["sheet_name"] = financial_year
            prefix = "    " if idx == 0 else ",\n    "
            gz.write(prefix)
            gz.write(json.dumps(obj, ensure_ascii=False))
            written += 1
            if written % 5000 == 0:
                update_peak_cb()
                progress_cb(75 + int((written / total_records) * 20), f"Compressing JSON.GZ ({written:,} / {total_records:,})...")
        sale_cur.close()
        gz.write("\n  ],\n")

        # Stream Purchase array
        gz.write('  "purchase": [\n')
        pur_cur = conn.cursor()
        pur_cur.execute(PURCHASE_SELECT_SQL)
        for idx, p_row in enumerate(pur_cur):
            vals = [idx + 1] + list(p_row)
            obj = dict(zip(PURCHASE_JSON_KEYS, vals))
            obj["sheet_name"] = financial_year
            prefix = "    " if idx == 0 else ",\n    "
            gz.write(prefix)
            gz.write(json.dumps(obj, ensure_ascii=False))
            written += 1
            if written % 5000 == 0:
                update_peak_cb()
                progress_cb(75 + int((written / total_records) * 20), f"Compressing JSON.GZ ({written:,} / {total_records:,})...")
        pur_cur.close()
        gz.write("\n  ]\n}\n")


def _export_csv_or_xlsx(
    conn: sqlite3.Connection,
    output_filepath: str,
    financial_year: str,
    sale_new: int,
    purchase_new: int,
    is_csv: bool,
    progress_cb: Callable[[int, str], None],
    update_peak_cb: Callable[[], None]
):
    """Stream A:BR side-by-side output to CSV or constant-memory XLSX."""
    max_rows = max(sale_new, purchase_new)
    sale_cur = conn.cursor()
    pur_cur = conn.cursor()
    sale_cur.execute(SALE_SELECT_SQL)
    pur_cur.execute(PURCHASE_SELECT_SQL)

    empty_sale = [""] * 38
    empty_pur = [""] * 31

    if is_csv:
        progress_cb(75, "Streaming Master CSV (Cols A to BR)...")
        with open(output_filepath, "w", newline="", encoding="utf-8") as f_csv:
            writer = csv.writer(f_csv)
            writer.writerow(MASTER_HEADERS)
            for idx in range(max_rows):
                s_row = sale_cur.fetchone()
                p_row = pur_cur.fetchone()
                sale_part = ([idx + 1] + list(s_row)) if s_row is not None else empty_sale
                pur_part = ([idx + 1] + list(p_row)) if p_row is not None else empty_pur
                writer.writerow(sale_part + [""] + pur_part)
                if idx % 5000 == 0:
                    update_peak_cb()
                    if max_rows > 0:
                        progress_cb(75 + int((idx / max_rows) * 20), f"Writing CSV rows ({idx:,} / {max_rows:,})...")
    else:
        if not HAS_XLSXWRITER:
            raise RuntimeError("xlsxwriter is required for constant-memory Excel export.")
        progress_cb(75, "Writing Master Excel (Cols A to BR, Constant-Memory)...")
        wb = xlsxwriter.Workbook(output_filepath, {"constant_memory": True})
        ws = wb.add_worksheet(financial_year[:31])
        header_fmt = wb.add_format({"bold": True, "bg_color": "#F1F5F9", "border": 1})
        ws.write_row(0, 0, MASTER_HEADERS, header_fmt)
        for idx in range(max_rows):
            s_row = sale_cur.fetchone()
            p_row = pur_cur.fetchone()
            sale_part = ([idx + 1] + list(s_row)) if s_row is not None else empty_sale
            pur_part = ([idx + 1] + list(p_row)) if p_row is not None else empty_pur
            ws.write_row(idx + 1, 0, sale_part + [""] + pur_part)
            if idx % 5000 == 0:
                update_peak_cb()
                if max_rows > 0:
                    progress_cb(75 + int((idx / max_rows) * 20), f"Writing Excel rows ({idx:,} / {max_rows:,})...")
        wb.close()

    sale_cur.close()
    pur_cur.close()


# ==============================================================================
# MASTER ZERO-RAM STREAMING PIPELINE
# ==============================================================================
def build_sale_purchase_master_excel(
    sale_summary_path: str,
    sale_details_path: str,
    purchase_details_path: str,
    output_filepath: str,
    purchase_summary_path: Optional[str] = None,
    output_format: str = "json.gz",
    progress_callback: Optional[Callable[[int, str], None]] = None
) -> Dict[str, Any]:
    """
    Process Sale Summary + Sale Details + Purchase Details (with Purchase Summary
    validated/accepted in UI but skipped in data loop per spec) into
    JSON.GZ (default), CSV, or XLSX using disk-backed SQLite streaming.
    """
    fmt = (output_format or "json.gz").strip().lower()
    if fmt not in ("json.gz", "csv", "xlsx"):
        raise ValueError(f"Unsupported output_format: {output_format}. Supported: json.gz, csv, xlsx")
    if fmt == "xlsx" and not HAS_XLSXWRITER:
        raise RuntimeError("xlsxwriter is required for constant-memory Excel export.")

    start_time = time.time()
    process = psutil.Process(os.getpid()) if HAS_PSUTIL else None
    peak_ram_bytes = process.memory_info().rss if process else 0

    def _update_peak():
        nonlocal peak_ram_bytes
        if process:
            peak_ram_bytes = max(peak_ram_bytes, process.memory_info().rss)

    def _progress(pct: int, stage: str):
        if progress_callback:
            progress_callback(pct, stage)

    temp_db_path = os.path.join(tempfile.gettempdir(), f"sp_engine_{uuid.uuid4().hex}.db")
    conn = sqlite3.connect(temp_db_path)
    cur = conn.cursor()

    # Cap SQLite RAM cache to ~8 MB and use temp files on disk
    cur.execute("PRAGMA journal_mode = OFF;")
    cur.execute("PRAGMA synchronous = OFF;")
    cur.execute("PRAGMA temp_store = FILE;")
    cur.execute("PRAGMA cache_size = -8000;")

    attempted_sales = 0
    sale_new = 0
    attempted_purchases = 0
    purchase_new = 0
    sale_summary_count = 0
    financial_year = get_financial_year()

    try:
        # ------------------------------------------------------------------
        # SCHEMA SETUP (DISK-BACKED SQLITE)
        # ------------------------------------------------------------------
        cur.execute("""
            CREATE TABLE sale_lookup (
                lookup_key TEXT PRIMARY KEY,
                invoice_type TEXT,
                invoice_id TEXT,
                state_code TEXT,
                channel TEXT
            );
        """)

        cur.execute("""
            CREATE TABLE sale (
                seq INTEGER PRIMARY KEY AUTOINCREMENT,
                unique_id TEXT UNIQUE,
                invoice_no TEXT,
                type TEXT,
                invoice_date TEXT,
                warehouse_name TEXT,
                warehouse_code TEXT,
                gst_no TEXT,
                order_id TEXT,
                item_asin TEXT,
                item_sku TEXT,
                item_name TEXT,
                hsn_number TEXT,
                quantity REAL,
                item_cost REAL,
                gross REAL,
                igst REAL,
                cgst REAL,
                sgst REAL,
                igst_amt REAL,
                cgst_amt REAL,
                sgst_amt REAL,
                invoice REAL,
                reason TEXT,
                zoho_status TEXT,
                invoice_id TEXT,
                state_code TEXT,
                calc_qty REAL,
                calc_cost REAL,
                calc_gross REAL,
                calc_igst REAL,
                calc_cgst REAL,
                calc_sgst REAL,
                calc_igst_amt REAL,
                calc_cgst_amt REAL,
                calc_sgst_amt REAL,
                calc_invoice REAL,
                state_code_short TEXT
            );
        """)

        cur.execute("""
            CREATE TABLE purchase (
                seq INTEGER PRIMARY KEY AUTOINCREMENT,
                unique_id TEXT UNIQUE,
                invoice_no TEXT,
                warehouse_name TEXT,
                warehouse_code TEXT,
                gst_no TEXT,
                order_id TEXT,
                item_asin TEXT,
                item_sku TEXT,
                item_name TEXT,
                hsn_number TEXT,
                quantity REAL,
                item_cost REAL,
                gross REAL,
                igst REAL,
                cgst REAL,
                sgst REAL,
                igst_amt REAL,
                cgst_amt REAL,
                sgst_amt REAL,
                invoice REAL,
                calc_qty REAL,
                calc_cost REAL,
                calc_gross REAL,
                calc_igst REAL,
                calc_cgst REAL,
                calc_sgst REAL,
                calc_igst_amt REAL,
                calc_cgst_amt REAL,
                calc_sgst_amt REAL,
                calc_total_amt REAL
            );
        """)
        conn.commit()

        # ------------------------------------------------------------------
        # STEP 1: STREAM SALE SUMMARY -> SQLITE LOOKUP TABLE
        # ------------------------------------------------------------------
        _progress(10, "Indexing Sale Summary lookup table (Zero-RAM)...")
        lookup_batch: List[Tuple[str, str, str, str, str]] = []
        ss_idx: Optional[Dict[str, Optional[int]]] = None

        for headers, hmap, row in stream_excel_rows(sale_summary_path):
            if ss_idx is None:
                lmap = {h.strip().lower(): i for i, h in enumerate(headers)}
                ss_idx = {
                    "key": _resolve_col_idx(hmap, lmap, "New Invoice No.", "New Invoice No", "New invoice No."),
                    "type": _resolve_col_idx(hmap, lmap, "Invoice Type"),
                    "id": _resolve_col_idx(hmap, lmap, "Invoice No", "Invoice No."),
                    "state": _resolve_col_idx(hmap, lmap, "State Code"),
                    "channel": _resolve_col_idx(hmap, lmap, "Channel"),
                }

            key_val = safe_str(_val_at(row, ss_idx["key"]))
            if not key_val:
                continue

            lookup_batch.append((
                key_val,
                safe_str(_val_at(row, ss_idx["type"])),
                safe_str(_val_at(row, ss_idx["id"])),
                safe_str(_val_at(row, ss_idx["state"])),
                safe_str(_val_at(row, ss_idx["channel"])),
            ))
            if len(lookup_batch) >= 5000:
                cur.executemany(
                    "INSERT OR REPLACE INTO sale_lookup VALUES (?, ?, ?, ?, ?)",
                    lookup_batch
                )
                sale_summary_count += len(lookup_batch)
                lookup_batch.clear()
                _update_peak()

        if lookup_batch:
            cur.executemany(
                "INSERT OR REPLACE INTO sale_lookup VALUES (?, ?, ?, ?, ?)",
                lookup_batch
            )
            sale_summary_count += len(lookup_batch)
            lookup_batch.clear()
        conn.commit()
        _update_peak()

        # purchase_summary_path is intentionally not parsed into RAM because
        # purchase_lookup is unused in Purchase output (Cols AN to BR).

        # ------------------------------------------------------------------
        # STEP 2: STREAM SALE DETAILS + VLOOKUP + CURRENT-BATCH DEDUP
        # ------------------------------------------------------------------
        _progress(30, "Processing Sale Details & VLOOKUP...")
        sale_batch: List[Tuple[Any, ...]] = []
        sd_idx: Optional[Dict[str, Optional[int]]] = None
        lookup_cache: Dict[str, Tuple[str, str, str]] = {}

        for headers, hmap, row in stream_excel_rows(sale_details_path):
            if sd_idx is None:
                lmap = {h.strip().lower(): i for i, h in enumerate(headers)}
                sd_idx = {
                    "invoice_no": _resolve_col_idx(hmap, lmap, "Invoice No"),
                    "invoice_date": _resolve_col_idx(hmap, lmap, "Invoice Date"),
                    "warehouse_name": _resolve_col_idx(hmap, lmap, "Warehouse Name"),
                    "warehouse_code": _resolve_col_idx(hmap, lmap, "Warehouse Code"),
                    "gst_no": _resolve_col_idx(hmap, lmap, "GST No"),
                    "order_id": _resolve_col_idx(hmap, lmap, "Order ID"),
                    "item_asin": _resolve_col_idx(hmap, lmap, "Item Asin"),
                    "item_sku": _resolve_col_idx(hmap, lmap, "Item SKU"),
                    "item_name": _resolve_col_idx(hmap, lmap, "Item Name"),
                    "hsn_number": _resolve_col_idx(hmap, lmap, "HSN Number"),
                    "quantity": _resolve_col_idx(hmap, lmap, "Quantity"),
                    "item_cost": _resolve_col_idx(hmap, lmap, "Item Cost", "Item cost"),
                    "gross": _resolve_col_idx(hmap, lmap, "Gross"),
                    "igst": _resolve_col_idx(hmap, lmap, "IGST"),
                    "cgst": _resolve_col_idx(hmap, lmap, "CGST"),
                    "sgst": _resolve_col_idx(hmap, lmap, "SGST"),
                    "igst_amt": _resolve_col_idx(hmap, lmap, "IGST Amt"),
                    "cgst_amt": _resolve_col_idx(hmap, lmap, "CGST Amt"),
                    "sgst_amt": _resolve_col_idx(hmap, lmap, "SGST Amt"),
                    "invoice": _resolve_col_idx(hmap, lmap, "Invoice"),
                    "reason": _resolve_col_idx(hmap, lmap, "Reason"),
                    "zoho_status": _resolve_col_idx(hmap, lmap, "Zoho Status"),
                }

            attempted_sales += 1
            invoice_no = safe_str(_val_at(row, sd_idx["invoice_no"]))
            order_id = safe_str(_val_at(row, sd_idx["order_id"]))
            item_asin = safe_str(_val_at(row, sd_idx["item_asin"]))
            item_sku = safe_str(_val_at(row, sd_idx["item_sku"]))

            # VLOOKUP against sale_lookup
            if invoice_no in lookup_cache:
                s_type, s_inv_id, s_state = lookup_cache[invoice_no]
            else:
                cur.execute(
                    "SELECT invoice_type, invoice_id, state_code FROM sale_lookup WHERE lookup_key = ?",
                    (invoice_no,)
                )
                found = cur.fetchone()
                if found:
                    s_type, s_inv_id, s_state = found[0] or "", found[1] or "", found[2] or ""
                else:
                    s_type, s_inv_id, s_state = "", "", ""
                if len(lookup_cache) < 20000:
                    lookup_cache[invoice_no] = (s_type, s_inv_id, s_state)

            invoice_date = safe_str(_val_at(row, sd_idx["invoice_date"]))
            warehouse_name = safe_str(_val_at(row, sd_idx["warehouse_name"]))
            warehouse_code = safe_str(_val_at(row, sd_idx["warehouse_code"]))
            gst_no = safe_str(_val_at(row, sd_idx["gst_no"]))
            item_name = safe_str(_val_at(row, sd_idx["item_name"]))
            hsn_number = safe_str(_val_at(row, sd_idx["hsn_number"]))

            quantity = safe_float(_val_at(row, sd_idx["quantity"]))
            item_cost = safe_float(_val_at(row, sd_idx["item_cost"]))
            gross = safe_float(_val_at(row, sd_idx["gross"]))
            igst = safe_float(_val_at(row, sd_idx["igst"]))
            cgst = safe_float(_val_at(row, sd_idx["cgst"]))
            sgst = safe_float(_val_at(row, sd_idx["sgst"]))
            igst_amt = safe_float(_val_at(row, sd_idx["igst_amt"]))
            cgst_amt = safe_float(_val_at(row, sd_idx["cgst_amt"]))
            sgst_amt = safe_float(_val_at(row, sd_idx["sgst_amt"]))
            invoice = safe_float(_val_at(row, sd_idx["invoice"]))
            reason = safe_str(_val_at(row, sd_idx["reason"]))
            zoho_status = safe_str(_val_at(row, sd_idx["zoho_status"]))

            sale_unique_id = f"{invoice_no}-{order_id}-{item_asin}-{item_sku}"

            calc_qty = quantity
            calc_cost = item_cost
            calc_gross = roundup2(calc_qty * calc_cost)
            calc_igst = igst
            calc_cgst = cgst
            calc_sgst = sgst
            calc_igst_amt = roundup2(calc_gross * calc_igst / 100.0) if calc_igst != 0.0 else 0.0
            calc_cgst_amt = roundup2(calc_gross * calc_cgst / 100.0) if calc_cgst != 0.0 else 0.0
            calc_sgst_amt = roundup2(calc_gross * calc_sgst / 100.0) if calc_sgst != 0.0 else 0.0
            calc_invoice = roundup2(calc_gross + calc_igst_amt + calc_cgst_amt + calc_sgst_amt)
            state_code_short = extract_state_short(s_state)

            sale_batch.append((
                sale_unique_id, invoice_no, s_type, invoice_date, warehouse_name,
                warehouse_code, gst_no, order_id, item_asin, item_sku,
                item_name, hsn_number, quantity, item_cost, gross,
                igst, cgst, sgst, igst_amt, cgst_amt, sgst_amt,
                invoice, reason, zoho_status, s_inv_id, s_state,
                calc_qty, calc_cost, calc_gross, calc_igst, calc_cgst,
                calc_sgst, calc_igst_amt, calc_cgst_amt, calc_sgst_amt,
                calc_invoice, state_code_short
            ))

            if len(sale_batch) >= 5000:
                cur.executemany(SALE_INSERT_SQL, sale_batch)
                sale_batch.clear()
                _update_peak()

        if sale_batch:
            cur.executemany(SALE_INSERT_SQL, sale_batch)
            sale_batch.clear()
        conn.commit()
        lookup_cache.clear()
        cur.execute("DROP TABLE sale_lookup;")
        conn.commit()
        gc.collect()
        _update_peak()

        cur.execute("SELECT COUNT(*) FROM sale;")
        sale_new = cur.fetchone()[0]

        # ------------------------------------------------------------------
        # STEP 3: STREAM PURCHASE DETAILS + COST DETECTION + DEDUP
        # ------------------------------------------------------------------
        _progress(55, "Processing Purchase Details & Cost Detection...")
        pur_batch: List[Tuple[Any, ...]] = []
        pd_idx: Optional[Dict[str, Optional[int]]] = None

        for headers, hmap, row in stream_excel_rows(purchase_details_path):
            if pd_idx is None:
                lmap = {h.strip().lower(): i for i, h in enumerate(headers)}
                cost_fallback = next((i for i, h in enumerate(headers) if "cost" in h.lower()), None)
                pd_idx = {
                    "invoice_no": _resolve_col_idx(hmap, lmap, "Invoice No"),
                    "warehouse_name": _resolve_col_idx(hmap, lmap, "Warehouse Name"),
                    "warehouse_code": _resolve_col_idx(hmap, lmap, "Warehouse Code"),
                    "gst_no": _resolve_col_idx(hmap, lmap, "GST No"),
                    "order_id": _resolve_col_idx(hmap, lmap, "Order ID"),
                    "item_asin": _resolve_col_idx(hmap, lmap, "Item Asin"),
                    "item_sku": _resolve_col_idx(hmap, lmap, "Item SKU"),
                    "item_name": _resolve_col_idx(hmap, lmap, "Item Name"),
                    "hsn_number": _resolve_col_idx(hmap, lmap, "HSN Number"),
                    "quantity": _resolve_col_idx(hmap, lmap, "Quantity"),
                    "qty2": hmap.get("Quantity_2"),
                    "item_cost": _resolve_col_idx(hmap, lmap, "Item cost", "Item Cost"),
                    "cost_fallback": cost_fallback,
                    "gross": _resolve_col_idx(hmap, lmap, "Gross"),
                    "igst": _resolve_col_idx(hmap, lmap, "IGST"),
                    "cgst": _resolve_col_idx(hmap, lmap, "CGST"),
                    "sgst": _resolve_col_idx(hmap, lmap, "SGST"),
                    "igst_amt": _resolve_col_idx(hmap, lmap, "IGST Amt"),
                    "cgst_amt": _resolve_col_idx(hmap, lmap, "CGST Amt"),
                    "sgst_amt": _resolve_col_idx(hmap, lmap, "SGST Amt"),
                    "invoice": _resolve_col_idx(hmap, lmap, "Invoice"),
                }

            attempted_purchases += 1
            invoice_no = safe_str(_val_at(row, pd_idx["invoice_no"]))
            order_id = safe_str(_val_at(row, pd_idx["order_id"]))
            item_asin = safe_str(_val_at(row, pd_idx["item_asin"]))
            item_sku = safe_str(_val_at(row, pd_idx["item_sku"]))

            warehouse_name = safe_str(_val_at(row, pd_idx["warehouse_name"]))
            warehouse_code = safe_str(_val_at(row, pd_idx["warehouse_code"]))
            gst_no = safe_str(_val_at(row, pd_idx["gst_no"]))
            item_name = safe_str(_val_at(row, pd_idx["item_name"]))
            hsn_number = safe_str(_val_at(row, pd_idx["hsn_number"]))

            quantity = safe_float(_val_at(row, pd_idx["quantity"]))

            # Priority item_cost detection: Quantity_2 -> Item cost / Item Cost -> first 'cost' header
            raw_cost = _val_at(row, pd_idx["qty2"])
            if raw_cost is not None and safe_str(raw_cost) != "":
                item_cost = safe_float(raw_cost)
            else:
                item_cost = safe_float(_val_at(row, pd_idx["item_cost"]))
            if item_cost == 0.0:
                item_cost = safe_float(_val_at(row, pd_idx["cost_fallback"]))

            gross = safe_float(_val_at(row, pd_idx["gross"]))
            igst = safe_float(_val_at(row, pd_idx["igst"]))
            cgst = safe_float(_val_at(row, pd_idx["cgst"]))
            sgst = safe_float(_val_at(row, pd_idx["sgst"]))
            igst_amt = safe_float(_val_at(row, pd_idx["igst_amt"]))
            cgst_amt = safe_float(_val_at(row, pd_idx["cgst_amt"]))
            sgst_amt = safe_float(_val_at(row, pd_idx["sgst_amt"]))
            invoice = safe_float(_val_at(row, pd_idx["invoice"]))

            purchase_unique_id = f"{invoice_no}-{order_id}-{item_asin}-{item_sku}"

            calc_qty = quantity
            calc_cost = item_cost
            calc_gross = roundup2(calc_qty * calc_cost)
            calc_igst = igst
            calc_cgst = cgst
            calc_sgst = sgst
            calc_igst_amt = roundup2(calc_gross * calc_igst / 100.0) if calc_igst != 0.0 else 0.0
            calc_cgst_amt = roundup2(calc_gross * calc_cgst / 100.0) if calc_cgst != 0.0 else 0.0
            calc_sgst_amt = roundup2(calc_gross * calc_sgst / 100.0) if calc_sgst != 0.0 else 0.0
            calc_total_amt = roundup2(calc_gross + calc_igst_amt + calc_cgst_amt + calc_sgst_amt)

            pur_batch.append((
                purchase_unique_id, invoice_no, warehouse_name, warehouse_code, gst_no,
                order_id, item_asin, item_sku, item_name, hsn_number,
                quantity, item_cost, gross, igst, cgst, sgst,
                igst_amt, cgst_amt, sgst_amt, invoice,
                calc_qty, calc_cost, calc_gross, calc_igst, calc_cgst,
                calc_sgst, calc_igst_amt, calc_cgst_amt, calc_sgst_amt, calc_total_amt
            ))

            if len(pur_batch) >= 5000:
                cur.executemany(PURCHASE_INSERT_SQL, pur_batch)
                pur_batch.clear()
                _update_peak()

        if pur_batch:
            cur.executemany(PURCHASE_INSERT_SQL, pur_batch)
            pur_batch.clear()
        conn.commit()
        gc.collect()
        _update_peak()

        cur.execute("SELECT COUNT(*) FROM purchase;")
        purchase_new = cur.fetchone()[0]

        # ------------------------------------------------------------------
        # STEP 4: STREAM EXPORT (JSON.GZ / CSV / XLSX)
        # ------------------------------------------------------------------
        sale_dups = max(0, attempted_sales - sale_new)
        pur_dups = max(0, attempted_purchases - purchase_new)

        if fmt == "json.gz":
            _export_json_gz(
                conn=conn,
                output_filepath=output_filepath,
                financial_year=financial_year,
                sale_new=sale_new,
                purchase_new=purchase_new,
                sale_dups=sale_dups,
                pur_dups=pur_dups,
                progress_cb=_progress,
                update_peak_cb=_update_peak,
            )
        else:
            _export_csv_or_xlsx(
                conn=conn,
                output_filepath=output_filepath,
                financial_year=financial_year,
                sale_new=sale_new,
                purchase_new=purchase_new,
                is_csv=(fmt == "csv"),
                progress_cb=_progress,
                update_peak_cb=_update_peak,
            )

        _update_peak()
        _progress(98, "Finalizing output & cleaning temp storage...")

    finally:
        try:
            conn.close()
        except Exception:
            pass
        if os.path.exists(temp_db_path):
            try:
                os.remove(temp_db_path)
            except Exception:
                pass
        gc.collect()

    _update_peak()
    peak_ram_mb = round(peak_ram_bytes / (1024 * 1024), 2)
    duration = round(time.time() - start_time, 2)
    output_size_bytes = os.path.getsize(output_filepath) if os.path.exists(output_filepath) else 0

    return {
        "financial_year": financial_year,
        "output_format": fmt,
        "output_size_bytes": output_size_bytes,
        "sale_summary_rows": sale_summary_count,
        "sale_attempted": attempted_sales,
        "sale_count": sale_new,
        "sale_duplicates": max(0, attempted_sales - sale_new),
        "purchase_attempted": attempted_purchases,
        "purchase_count": purchase_new,
        "purchase_duplicates": max(0, attempted_purchases - purchase_new),
        "total_output_rows": max(sale_new, purchase_new),
        "total_columns": len(MASTER_HEADERS),
        "memory_peak_mb": peak_ram_mb,
        "duration_seconds": duration,
        "purchase_summary_received": bool(purchase_summary_path)
    }
