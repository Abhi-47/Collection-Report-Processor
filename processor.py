"""Core parsing, formatting, Excel export, and A4 print-HTML generation for Collection Reports."""

from __future__ import annotations

import csv
import html
import os
import re
import tempfile
import zipfile
from copy import copy
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Callable, Iterable, List, Optional
from xml.etree import ElementTree as ET

from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.worksheet import Worksheet


# ---------------------------------------------------------------------------
# Indian currency words helper (replaces custom Excel UDF _xludf.rsinwords)
# ---------------------------------------------------------------------------

_ONES = [
    "", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine",
    "Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen",
    "Seventeen", "Eighteen", "Nineteen",
]
_TENS = [
    "", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety",
]


def _two_digits(n: int) -> str:
    if n < 20:
        return _ONES[n]
    tens, ones = divmod(n, 10)
    return _TENS[tens] + (f" {_ONES[ones]}" if ones else "")


def _three_digits(n: int) -> str:
    hundreds, rem = divmod(n, 100)
    parts: list[str] = []
    if hundreds:
        parts.append(f"{_ONES[hundreds]} Hundred")
    if rem:
        parts.append(_two_digits(rem))
    return " ".join(parts)


def int_to_indian_words(n: int) -> str:
    if n == 0:
        return "Zero"
    parts: list[str] = []
    if n < 0:
        parts.append("Minus")
        n = -n

    crore, n = divmod(n, 10_000_000)
    lakh, n = divmod(n, 100_000)
    thousand, n = divmod(n, 1_000)

    if crore:
        # Recursively handle very large crore counts cleanly
        parts.append(f"{int_to_indian_words(crore)} Crore")
    if lakh:
        parts.append(f"{_two_digits(lakh)} Lakh")
    if thousand:
        parts.append(f"{_two_digits(thousand)} Thousand")
    if n:
        parts.append(_three_digits(n))
    return " ".join(parts)


def amount_to_indian_rupees_words(amount: float | int | Decimal) -> str:
    """Return uppercase Indian Rupee wording e.g. 'RUPEES FORTY TWO THOUSAND ONLY'."""
    try:
        dec = Decimal(str(amount)).quantize(Decimal("0.01"))
    except (InvalidOperation, ValueError):
        dec = Decimal("0.00")

    neg = dec < 0
    dec = abs(dec)
    rupees = int(dec)
    paise = int((dec - rupees) * 100)

    prefix = "MINUS " if neg else ""
    words = int_to_indian_words(rupees)
    if paise:
        paise_words = int_to_indian_words(paise)
        return f"{prefix}RUPEES {words} AND {paise_words} PAISE ONLY".upper()
    return f"{prefix}RUPEES {words} ONLY".upper()


# ---------------------------------------------------------------------------
# Data models
# ---------------------------------------------------------------------------

@dataclass
class CollectionRecord:
    recovery_date: str
    co_name: str
    group_name: str
    group_id: str
    member_name: str
    total_amount: float
    receipt_number: str
    ledger_name: str
    transaction_mode: str = ""
    loan_date: str = ""
    loan_no: str = ""
    principal_amount: float = 0.0
    interest_amount: float = 0.0
    invoice_no: str = ""
    raw_index: int = 0


@dataclass
class ParsedReport:
    source_path: str
    org_name: str = "SAMPADA ENTREPRENEURSHIP AND LIVELIHOODS FOUNDATION."
    branch_name: str = ""
    district: str = ""
    report_title: str = "Collection Report"
    edc: str = ""
    from_date: str = ""
    to_date: str = ""
    records: list[CollectionRecord] = field(default_factory=list)
    source_format: str = "unknown"

    @property
    def co_names(self) -> list[str]:
        return sorted({r.co_name for r in self.records if r.co_name})

    @property
    def ledger_names(self) -> list[str]:
        return sort_ledger_names({r.ledger_name for r in self.records if r.ledger_name})

    def records_for_co(self, co_name: str) -> list[CollectionRecord]:
        return [r for r in self.records if r.co_name == co_name]

    def total_amount(self, records: Optional[Iterable[CollectionRecord]] = None) -> float:
        items = self.records if records is None else records
        return round(sum(r.total_amount for r in items), 2)

    def has_decimals(self, records: Optional[Iterable[CollectionRecord]] = None) -> bool:
        items = self.records if records is None else records
        return any(abs(r.total_amount - round(r.total_amount)) > 1e-6 for r in items)


@dataclass
class ExportOptions:
    output_dir: str
    mode: str = "separate"  # "separate" (1 file per CO), "combined", "both"
    selected_cos: Optional[list[str]] = None
    sort_by: str = "receipt"  # "receipt", "group", "original"
    org_name: Optional[str] = None
    branch_name: Optional[str] = None
    district: Optional[str] = None
    report_title: Optional[str] = None
    include_meta_row6: bool = False
    orientation: str = "portrait"  # "portrait" | "landscape"
    fit_one_page: bool = True
    paper_size: str = "A4"
    template_path: Optional[str] = None
    combined_filename: Optional[str] = None
    keep_formula_mode: bool = True


# ---------------------------------------------------------------------------
# Text & parsing helpers
# ---------------------------------------------------------------------------

def _clean_text(val: object) -> str:
    if val is None:
        return ""
    s = str(val)
    s = html.unescape(s)
    s = s.replace("\xa0", " ").replace("\u200b", "")
    return " ".join(s.split())


def _clean_id_text(val: object) -> str:
    """Keep leading zeros and exact alphanumeric characters for IDs / Receipt numbers."""
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    s = str(val)
    s = html.unescape(s).replace("\xa0", " ").replace("\u200b", "").strip()
    return s


def _parse_amount(val: object) -> float:
    s = _clean_text(val).replace(",", "").replace("₹", "").replace("Rs.", "").replace("Rs", "").strip()
    if not s or s in {"-", "--"}:
        return 0.0
    try:
        return float(s)
    except ValueError:
        m = re.search(r"-?\d+(?:\.\d+)?", s)
        return float(m.group(0)) if m else 0.0


def _norm_header(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", _clean_text(text).lower()).strip()


def _receipt_sort_key(rec: str) -> tuple[int, int, str]:
    s = _clean_id_text(rec)
    if s.isdigit():
        return (0, int(s), s)
    m = re.search(r"\d+", s)
    if m:
        return (1, int(m.group(0)), s)
    return (2, 0, s.lower())


def is_cash_ledger(name: str) -> bool:
    return "cash" in _clean_text(name).lower()


def is_phonepe_ledger(name: str) -> bool:
    low = _clean_text(name).lower()
    return any(k in low for k in ("phonepe", "phone pe", "phone pay", "upi", "gpay"))


def ledger_display_label(ledger_name: str) -> str:
    if is_cash_ledger(ledger_name):
        return "Cash Rs:-"
    if is_phonepe_ledger(ledger_name):
        return "Phone Pay :-"
    return f"{ledger_name} :-"


def sort_ledger_names(names: Iterable[str]) -> list[str]:
    unique = sorted({_clean_text(n) for n in names if _clean_text(n)})

    def _key(n: str) -> tuple[int, str]:
        if is_cash_ledger(n):
            return (0, n.lower())
        if is_phonepe_ledger(n):
            return (1, n.lower())
        return (2, n.lower())

    return sorted(unique, key=_key)


def _ensure_standard_ledgers(report_ledgers: list[str], mode_by_ledger: dict[str, str]) -> list[tuple[str, str]]:
    """
    Returns ordered list of (display_label, exact_ledger_name_for_match).
    Always keeps Cash Rs:- and Phone Pay :- slots if present (or empty placeholders
    matching the sample template when the file contains those standard ledgers).
    """
    cash_ledgers = [l for l in report_ledgers if is_cash_ledger(l)]
    phone_ledgers = [l for l in report_ledgers if not is_cash_ledger(l) and is_phonepe_ledger(l)]
    other_ledgers = [l for l in report_ledgers if l not in cash_ledgers and l not in phone_ledgers]

    rows: list[tuple[str, str]] = []
    if cash_ledgers:
        for i, l in enumerate(cash_ledgers):
            label = "Cash Rs:-" if len(cash_ledgers) == 1 else f"Cash ({l}):-"
            rows.append((label, l))
    else:
        rows.append(("Cash Rs:-", "CASH"))

    if phone_ledgers:
        for i, l in enumerate(phone_ledgers):
            label = "Phone Pay :-" if len(phone_ledgers) == 1 else f"Phone Pay ({l}):-"
            rows.append((label, l))
    else:
        rows.append(("Phone Pay :-", "PHONEPE"))

    for l in other_ledgers:
        rows.append((f"{l} :-", l))

    return rows


# ---------------------------------------------------------------------------
# Generic table extraction (HTML-as-XLS, XLSX, binary XLS, CSV)
# ---------------------------------------------------------------------------

_HEADER_ALIASES = {
    "recovery_date": ["recovery date", "rec date", "collection date", "date"],
    "co_name": ["co name", "co", "credit officer", "field officer", "staff name", "officer name"],
    "group_name": ["group name", "center name", "centre name", "jlg name", "group"],
    "group_id": ["group id", "center id", "centre id", "grp id"],
    "member_name": ["member name", "client name", "customer name", "borrower name", "member"],
    "loan_date": ["loan dt", "loan date", "disbursement date", "disb date"],
    "loan_no": ["loan no", "loan number", "loan id", "account no"],
    "principal_amount": ["principal amount", "principal", "prin amt"],
    "interest_amount": ["interest amount", "interest", "int amt"],
    "total_amount": ["total collection amount", "total collection", "total amount", "collection amount", "amount"],
    "receipt_number": ["receipt number", "receipt no", "rcpt no", "voucher no"],
    "transaction_mode": ["transaction mode", "trans mode", "payment mode", "mode"],
    "ledger_name": ["ledger name", "ledger", "bank cash ledger", "account head"],
    "invoice_no": ["invoiceno", "invoice no", "invoice number"],
}


def _map_columns(header_row: list[str]) -> dict[str, int]:
    col_map: dict[str, int] = {}
    normed = [_norm_header(c) for c in header_row]
    # First pass: exact alias match
    for key, aliases in _HEADER_ALIASES.items():
        for alias in aliases:
            for idx, h in enumerate(normed):
                if h == alias and idx not in col_map.values():
                    col_map[key] = idx
                    break
            if key in col_map:
                break
    # Second pass: substring match for unmatched fields
    for key, aliases in _HEADER_ALIASES.items():
        if key in col_map:
            continue
        for alias in aliases:
            for idx, h in enumerate(normed):
                if alias and alias in h and idx not in col_map.values():
                    col_map[key] = idx
                    break
            if key in col_map:
                break
    return col_map


def _read_html_table_rows(raw_bytes: bytes) -> list[list[str]]:
    text = None
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = raw_bytes.decode("utf-8", errors="replace")

    soup = BeautifulSoup(text, "html.parser")
    tables = soup.find_all("table")
    if not tables:
        return []

    # Pick the table with the most rows
    table = max(tables, key=lambda t: len(t.find_all("tr")))
    rows: list[list[str]] = []
    for tr in table.find_all("tr"):
        cells = tr.find_all(["td", "th"])
        if not cells:
            continue
        row: list[str] = []
        for cell in cells:
            # Preserve exact text with nbsp replaced carefully
            val = cell.get_text(separator=" ", strip=False)
            val = val.replace("\xa0", " ").strip()
            row.append(val)
        rows.append(row)
    return rows


def _read_xlsx_rows(path: str) -> list[list[object]]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb.active
        rows: list[list[object]] = []
        for r in ws.iter_rows(values_only=True):
            rows.append([("" if v is None else v) for v in r])
        return rows
    finally:
        wb.close()


def _read_xls_binary_rows(path: str) -> list[list[object]]:
    import xlrd  # lazy import

    book = xlrd.open_workbook(path)
    sheet = book.sheet_by_index(0)
    rows: list[list[object]] = []
    for r in range(sheet.nrows):
        row: list[object] = []
        for c in range(sheet.ncols):
            cell = sheet.cell(r, c)
            if cell.ctype == xlrd.XL_CELL_DATE:
                dt = xlrd.xldate_as_datetime(cell.value, book.datemode)
                row.append(dt.strftime("%d %b %Y"))
            elif cell.ctype == xlrd.XL_CELL_NUMBER:
                if float(cell.value).is_integer():
                    row.append(int(cell.value))
                else:
                    row.append(cell.value)
            else:
                row.append(str(cell.value))
        rows.append(row)
    return rows


def _read_csv_rows(raw_bytes: bytes) -> list[list[str]]:
    text = None
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = raw_bytes.decode("utf-8", errors="replace")

    sample = text[:4096]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",\t;|")
    except csv.Error:
        dialect = csv.excel
    return [row for row in csv.reader(text.splitlines(), dialect=dialect)]


def _looks_like_html(head: bytes) -> bool:
    low = head.lstrip().lower()
    return any(tag in low for tag in (b"<table", b"<html", b"<!doctype html", b"<tr", b"<meta", b"<body"))


def _extract_metadata(meta_rows: list[list[object]], report: ParsedReport) -> None:
    non_empty_lines: list[list[str]] = []
    for r in meta_rows:
        cleaned = [_clean_text(c) for c in r if _clean_text(c)]
        if cleaned:
            non_empty_lines.append(cleaned)

    if len(non_empty_lines) >= 1 and len(non_empty_lines[0]) == 1:
        report.org_name = non_empty_lines[0][0]
    if len(non_empty_lines) >= 2 and len(non_empty_lines[1]) == 1:
        report.branch_name = non_empty_lines[1][0]
    if len(non_empty_lines) >= 3 and len(non_empty_lines[2]) == 1:
        report.district = non_empty_lines[2][0]
    if len(non_empty_lines) >= 4 and len(non_empty_lines[3]) == 1:
        report.report_title = non_empty_lines[3][0]

    # Parse key-value metadata like EDC : | 013-BEED | From Date : | 25/12/2026 | To Date : | 25/12/2026
    for line in non_empty_lines:
        for i, cell in enumerate(line):
            low = cell.lower().rstrip(" :")
            if low == "edc" and i + 1 < len(line):
                report.edc = line[i + 1]
            elif low == "from date" and i + 1 < len(line):
                report.from_date = line[i + 1]
            elif low == "to date" and i + 1 < len(line):
                report.to_date = line[i + 1]
            elif low.startswith("edc") and ":" in cell:
                val = cell.split(":", 1)[1].strip()
                if val:
                    report.edc = val
            elif low.startswith("from date") and ":" in cell:
                val = cell.split(":", 1)[1].strip()
                if val:
                    report.from_date = val
            elif low.startswith("to date") and ":" in cell:
                val = cell.split(":", 1)[1].strip()
                if val:
                    report.to_date = val


def _format_cell_date(val: object) -> str:
    if isinstance(val, datetime):
        return val.strftime("%d %b %Y")
    return _clean_text(val)


def _parse_excel_date(date_str: str) -> object:
    """Parse date string into a real Excel date object (falls back to original string)."""
    s = _clean_text(date_str)
    for fmt in ("%d %b %Y", "%d-%b-%y", "%d-%b-%Y", "%d %B %Y", "%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return s


def parse_raw_file(file_path: str) -> ParsedReport:
    """Dynamically detect and parse HTML-table .xls, real .xls, .xlsx/.xlsm, or .csv raw report."""
    path = Path(file_path)
    if not path.is_file():
        raise FileNotFoundError(f"File not found: {file_path}")

    with open(path, "rb") as f:
        raw_bytes = f.read()

    head = raw_bytes[:2048]
    ext = path.suffix.lower()
    rows: list[list[object]]
    fmt: str

    if head.startswith(b"PK\x03\x04"):
        fmt = "xlsx"
        rows = _read_xlsx_rows(str(path))
    elif _looks_like_html(head) or ext in (".html", ".htm"):
        fmt = "html_xls"
        rows = _read_html_table_rows(raw_bytes)
    elif head.startswith(b"\xd0\xcf\x11\xe0"):
        fmt = "binary_xls"
        rows = _read_xls_binary_rows(str(path))
    elif ext in (".csv", ".tsv", ".txt"):
        fmt = "csv"
        rows = _read_csv_rows(raw_bytes)
    else:
        # Fallback: try HTML first, then CSV
        html_rows = _read_html_table_rows(raw_bytes)
        if html_rows:
            fmt = "html_xls"
            rows = html_rows
        else:
            fmt = "csv"
            rows = _read_csv_rows(raw_bytes)

    if not rows:
        raise ValueError("No table rows could be read from the selected file.")

    # Dynamically locate the column header row (scan top 25 rows)
    header_idx = -1
    col_map: dict[str, int] = {}
    best_score = 0
    for idx, r in enumerate(rows[:25]):
        m = _map_columns([_clean_text(c) for c in r])
        score = len(m)
        if score > best_score and (
            "member_name" in m or "total_amount" in m or "co_name" in m
        ):
            best_score = score
            header_idx = idx
            col_map = m

    if header_idx < 0 or best_score < 4:
        raise ValueError(
            "Could not detect Collection Report columns in this file. "
            "Expected headers such as Recovery Date, CO Name, Group Name, Member Name, "
            "Total Collection Amount, Receipt Number, Ledger Name."
        )

    report = ParsedReport(source_path=str(path), source_format=fmt)
    _extract_metadata(rows[:header_idx], report)

    def _get(r: list[object], key: str) -> object:
        idx = col_map.get(key)
        if idx is None or idx >= len(r):
            return ""
        return r[idx]

    records: list[CollectionRecord] = []
    for raw_i, r in enumerate(rows[header_idx + 1 :], start=1):
        # Skip blank spacer rows and trailing colspan rows
        non_empty = [_clean_text(c) for c in r if _clean_text(c)]
        if len(non_empty) < 3:
            continue

        member = _clean_text(_get(r, "member_name"))
        co = _clean_text(_get(r, "co_name"))
        rec_date = _format_cell_date(_get(r, "recovery_date"))
        amt = _parse_amount(_get(r, "total_amount"))

        # Skip summary/total rows if present at bottom of raw file
        if member.lower() in {"total", "grand total"} or rec_date.lower() in {"total", "grand total"}:
            continue
        if not member and not co and amt == 0.0:
            continue

        # Fallback if raw file has no CO Name column
        if not co:
            co = "ALL"

        ledger = _clean_text(_get(r, "ledger_name"))
        if not ledger:
            mode = _clean_text(_get(r, "transaction_mode"))
            ledger = mode if mode else "CASH"

        rec = CollectionRecord(
            recovery_date=rec_date,
            co_name=co,
            group_name=_clean_text(_get(r, "group_name")),
            group_id=_clean_id_text(_get(r, "group_id")),
            member_name=member,
            total_amount=amt,
            receipt_number=_clean_id_text(_get(r, "receipt_number")),
            ledger_name=ledger,
            transaction_mode=_clean_text(_get(r, "transaction_mode")),
            loan_date=_format_cell_date(_get(r, "loan_date")),
            loan_no=_clean_id_text(_get(r, "loan_no")),
            principal_amount=_parse_amount(_get(r, "principal_amount")),
            interest_amount=_parse_amount(_get(r, "interest_amount")),
            invoice_no=_clean_id_text(_get(r, "invoice_no")),
            raw_index=raw_i,
        )
        records.append(rec)

    if not records:
        raise ValueError("No collection data rows were found below the column headers.")

    report.records = records

    # Infer short branch name from EDC (e.g. "013-BEED" -> "BEED") to match reference format
    if report.edc and "-" in report.edc:
        edc_branch = report.edc.split("-", 1)[1].strip()
        if edc_branch:
            report.branch_name = edc_branch

    # Infer date tag if missing in metadata
    if not report.from_date and records[0].recovery_date:
        report.from_date = records[0].recovery_date
    if not report.to_date and report.from_date:
        report.to_date = report.from_date

    return report


# ---------------------------------------------------------------------------
# Date/filename utilities
# ---------------------------------------------------------------------------

def report_date_tag(report: ParsedReport) -> str:
    raw = report.from_date or (report.records[0].recovery_date if report.records else "")
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%d %b %Y", "%d %B %Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(raw.strip(), fmt).strftime("%Y%m%d")
        except ValueError:
            continue
    return datetime.now().strftime("%Y%m%d")


def _safe_filename(name: str, max_len: int = 60) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", name).strip(" ._")
    cleaned = re.sub(r"\s+", "_", cleaned)
    return (cleaned[:max_len].strip(" ._")) or "Report"


def _safe_sheet_title(name: str, existing: set[str]) -> str:
    # Excel forbids: \ / ? * [ ] : and max length is 31
    cleaned = re.sub(r'[\\/?*\[\]:]+', " ", name)
    cleaned = " ".join(cleaned.split()).strip("'")
    if not cleaned:
        cleaned = "Sheet"
    base = cleaned[:31]
    candidate = base
    n = 2
    while candidate.lower() in {e.lower() for e in existing}:
        suffix = f"_{n}"
        candidate = base[: 31 - len(suffix)] + suffix
        n += 1
    existing.add(candidate)
    return candidate


def _sort_records(records: list[CollectionRecord], sort_by: str) -> list[CollectionRecord]:
    if sort_by == "original":
        return sorted(records, key=lambda r: r.raw_index)
    if sort_by == "group":
        return sorted(
            records,
            key=lambda r: (
                r.group_name.lower(),
                _receipt_sort_key(r.receipt_number),
                r.member_name.lower(),
                r.raw_index,
            ),
        )
    # Default: receipt number -> group -> member
    return sorted(
        records,
        key=lambda r: (
            _receipt_sort_key(r.receipt_number),
            r.group_name.lower(),
            r.member_name.lower(),
            r.raw_index,
        ),
    )


# ---------------------------------------------------------------------------
# Excel styling & print-format copying
# ---------------------------------------------------------------------------

_PAPER_SIZE_MAP = {
    "A4": Worksheet.PAPERSIZE_A4,
    "LETTER": Worksheet.PAPERSIZE_LETTER,
    "LEGAL": Worksheet.PAPERSIZE_LEGAL,
}

_THIN = Side(border_style="thin", color="000000")
_MEDIUM = Side(border_style="medium", color="000000")

_CELL_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_MED_BOTTOM_BORDER = Border(bottom=_MEDIUM)
_NO_BORDER = Border()

_FONT_NAME = "Aptos Narrow"

# Exact Excel "Narrow Margins" preset shown in user's Print dialog (1.91 cm = 0.75 in top/bottom, 0.25 in left/right)
_REF_MARGINS = dict(
    left=0.25,
    right=0.25,
    top=0.75,
    bottom=0.75,
    header=0.3,
    footer=0.3,
)

# Column widths tuned from reference workbook so ALL-CAPS names & PHONEPE SHIRURKASAR never clip
_REF_COL_WIDTHS = {
    "A": 12.5,
    "B": 25.0,
    "C": 12.5,
    "D": 28.0,
    "E": 12.5,
    "F": 10.5,
    "G": 22.0,
}


def _copy_print_setup_from_template(ws: Worksheet, template_path: str) -> bool:
    """Copy exact print setup, margins, scaling, print options & column widths from a reference .xlsx."""
    try:
        tpl_wb = openpyxl.load_workbook(template_path, data_only=False)
    except Exception:
        return False
    try:
        tpl_ws = tpl_wb.active

        # Page setup
        ps = tpl_ws.page_setup
        if ps.paperSize is not None:
            ws.page_setup.paperSize = ps.paperSize
        if ps.orientation is not None:
            ws.page_setup.orientation = ps.orientation
        if ps.fitToWidth is not None:
            ws.page_setup.fitToWidth = ps.fitToWidth
        if ps.fitToHeight is not None:
            ws.page_setup.fitToHeight = ps.fitToHeight
        if ps.scale is not None:
            ws.page_setup.scale = ps.scale
        if ps.blackAndWhite is not None:
            ws.page_setup.blackAndWhite = ps.blackAndWhite

        ws.sheet_properties.pageSetUpPr.fitToPage = bool(
            tpl_ws.sheet_properties.pageSetUpPr.fitToPage
        )

        # Margins
        pm = tpl_ws.page_margins
        ws.page_margins = PageMargins(
            left=pm.left,
            right=pm.right,
            top=pm.top,
            bottom=pm.bottom,
            header=pm.header,
            footer=pm.footer,
        )

        # Print options
        po = tpl_ws.print_options
        ws.print_options.horizontalCentered = po.horizontalCentered
        ws.print_options.verticalCentered = po.verticalCentered
        ws.print_options.gridLines = po.gridLines
        ws.print_options.headings = po.headings

        # Column widths A..G
        for col_idx in range(1, 8):
            letter = get_column_letter(col_idx)
            dim = tpl_ws.column_dimensions.get(letter)
            if dim and dim.width:
                ws.column_dimensions[letter].width = dim.width

        # Copy header fonts/fills for rows 1..7 if template has them
        for r in range(1, 8):
            src_cell = tpl_ws.cell(r, 1)
            if src_cell.font:
                ws.cell(r, 1).font = copy(src_cell.font)
            if tpl_ws.row_dimensions[r].height:
                ws.row_dimensions[r].height = tpl_ws.row_dimensions[r].height

        # Header row 7 styling from template
        for c in range(1, 8):
            src = tpl_ws.cell(7, c)
            dst = ws.cell(7, c)
            if src.font:
                dst.font = copy(src.font)
            if src.fill and src.fill.fill_type:
                dst.fill = copy(src.fill)
            if src.alignment:
                dst.alignment = copy(src.alignment)
            if src.border:
                dst.border = copy(src.border)

        # Headers / footers
        if tpl_ws.oddHeader:
            ws.oddHeader.left.text = tpl_ws.oddHeader.left.text
            ws.oddHeader.center.text = tpl_ws.oddHeader.center.text
            ws.oddHeader.right.text = tpl_ws.oddHeader.right.text
        if tpl_ws.oddFooter:
            ws.oddFooter.left.text = tpl_ws.oddFooter.left.text
            ws.oddFooter.center.text = tpl_ws.oddFooter.center.text
            ws.oddFooter.right.text = tpl_ws.oddFooter.right.text

        return True
    finally:
        tpl_wb.close()


def _estimate_row_height(texts_and_widths: list[tuple[str, float]], base_height: float = 15.0) -> float:
    max_lines = 1
    for text, width in texts_and_widths:
        if not text:
            continue
        # Conservative factor for ALL-CAPS Aptos Narrow names/ledgers so text never clips vertically
        eff_chars = max(8, int(width * 0.96))
        lines = 0
        for part in str(text).split("\n"):
            lines += max(1, (len(part) + eff_chars - 1) // eff_chars)
        if lines > max_lines:
            max_lines = lines
    if max_lines == 1:
        return base_height
    return max(base_height, max_lines * 15.0 + 3)


def _auto_fit_columns(ws: Worksheet, records: list[CollectionRecord], col_widths: dict[str, float]) -> None:
    """Apply reference-proportioned column widths, widening B/D/G cleanly for ALL-CAPS names."""
    for letter in ("A", "B", "C", "D", "E", "F", "G"):
        ws.column_dimensions[letter].width = col_widths.get(letter, _REF_COL_WIDTHS[letter])

    if records:
        longest_group = max(len(r.group_name) for r in records)
        longest_member = max(len(r.member_name) for r in records)
        longest_ledger = max(len(r.ledger_name) for r in records)
        ws.column_dimensions["B"].width = min(32.0, max(_REF_COL_WIDTHS["B"], longest_group * 1.05 + 2.0))
        ws.column_dimensions["D"].width = min(36.0, max(_REF_COL_WIDTHS["D"], longest_member * 1.05 + 2.0))
        ws.column_dimensions["G"].width = min(28.0, max(_REF_COL_WIDTHS["G"], longest_ledger * 1.12 + 2.0))


def populate_co_sheet(
    ws: Worksheet,
    report: ParsedReport,
    co_name: str,
    records: list[CollectionRecord],
    options: ExportOptions,
) -> dict[str, object]:
    """Build one formatted, print-ready worksheet matching the exact reference workbook layout & styling."""
    sorted_recs = _sort_records(records, options.sort_by)

    org_name = (options.org_name if options.org_name is not None else report.org_name).strip()
    branch_name = (options.branch_name if options.branch_name is not None else report.branch_name).strip()
    district = (options.district if options.district is not None else report.district).strip()
    report_title = (options.report_title if options.report_title is not None else report.report_title).strip()

    use_decimals = report.has_decimals(sorted_recs)
    amt_fmt = "#,##0.00" if use_decimals else "General"

    # Hide on-screen gridlines (exact match to reference showGridLines="0")
    ws.views.sheetView[0].showGridLines = False

    # Column widths matching reference workbook
    _auto_fit_columns(ws, sorted_recs, _REF_COL_WIDTHS)

    # ------------------------------------------------------------------
    # Rows 1–6: Exact merged header block (A1:G1 .. A6:G6), thin border on EVERY row!
    # ------------------------------------------------------------------
    for r in range(1, 7):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
        for col in range(1, 8):
            ws.cell(r, col).border = Border(
                left=_THIN if col == 1 else None,
                right=_THIN if col == 7 else None,
                top=_THIN,
                bottom=_THIN,
            )

    c1 = ws.cell(1, 1, org_name)
    c1.font = Font(name=_FONT_NAME, size=18, bold=True)
    c1.alignment = Alignment(horizontal="center", vertical=None, wrap_text=True)
    ws.row_dimensions[1].height = 24.0

    c2 = ws.cell(2, 1, branch_name)
    c2.font = Font(name=_FONT_NAME, size=12, bold=True)
    c2.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 15.75

    c3 = ws.cell(3, 1, district)
    c3.font = Font(name=_FONT_NAME, size=12, bold=True)
    c3.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[3].height = 15.75

    c4 = ws.cell(4, 1, report_title)
    c4.font = Font(name=_FONT_NAME, size=12, bold=True)
    c4.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[4].height = 15.75

    c5 = ws.cell(5, 1, f"CO NAME :- {co_name}")
    c5.font = Font(name=_FONT_NAME, size=11, bold=True)
    c5.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[5].height = 15.0

    row6_text = ""
    if options.include_meta_row6:
        bits = []
        if report.edc:
            bits.append(f"EDC : {report.edc}")
        if report.from_date:
            date_lbl = report.from_date
            if report.to_date and report.to_date != report.from_date:
                date_lbl = f"{report.from_date} to {report.to_date}"
            bits.append(f"Date : {date_lbl}")
        row6_text = "    |    ".join(bits)

    c6 = ws.cell(6, 1, row6_text or None)
    c6.font = Font(name=_FONT_NAME, size=11, bold=True)
    c6.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[6].height = 15.0

    # ------------------------------------------------------------------
    # Row 7: Column headers (exact reference: Aptos Narrow 11pt NOT bold, NO fill, thin border)
    # ------------------------------------------------------------------
    headers = [
        "Recovery Date",
        "Group Name",
        "Group ID",
        "Member Name",
        "Total Collection Amount",
        "Receipt Number",
        "Ledger Name",
    ]
    ws.row_dimensions[7].height = 44.0
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(7, col_idx, h)
        cell.font = Font(name=_FONT_NAME, size=11, bold=False)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _CELL_BORDER

    # ------------------------------------------------------------------
    # Rows 8..last_data_row: Collection records (exact Aptos Narrow 11pt regular, thin border, NO fill)
    # ------------------------------------------------------------------
    data_start = 8
    cur_row = data_start
    for rec in sorted_recs:
        amt_val = int(round(rec.total_amount)) if not use_decimals else round(rec.total_amount, 2)
        date_val = _parse_excel_date(rec.recovery_date)

        cells_data = [
            (date_val, "d-mmm-yy"),
            (rec.group_name, "General"),
            (rec.group_id, "@"),
            (rec.member_name, "General"),
            (amt_val, amt_fmt),
            (rec.receipt_number, "@"),
            (rec.ledger_name, "General"),
        ]
        for col_idx, (val, num_fmt) in enumerate(cells_data, start=1):
            c = ws.cell(cur_row, col_idx, val)
            c.font = Font(name=_FONT_NAME, size=11, bold=False)
            c.alignment = Alignment(horizontal=None, vertical=None, wrap_text=True)
            c.border = _CELL_BORDER
            c.number_format = num_fmt

        ws.row_dimensions[cur_row].height = _estimate_row_height(
            [
                (rec.group_name, ws.column_dimensions["B"].width or _REF_COL_WIDTHS["B"]),
                (rec.member_name, ws.column_dimensions["D"].width or _REF_COL_WIDTHS["D"]),
                (rec.ledger_name, ws.column_dimensions["G"].width or _REF_COL_WIDTHS["G"]),
            ],
            base_height=15.0,
        )
        cur_row += 1

    last_data_row = cur_row - 1

    # ------------------------------------------------------------------
    # Summary block (exact match to reference workbook rows 32–39!)
    # ------------------------------------------------------------------
    all_ledgers = report.ledger_names
    ledger_slots = _ensure_standard_ledgers(all_ledgers, {})

    total_top_row = cur_row
    ledger_first_row = total_top_row + 1
    ledger_last_row = ledger_first_row + len(ledger_slots) - 1
    grand_total_row = ledger_last_row + 1

    # Row R: TOTAL row (pure white, thin border on ALL 7 cells, D right-aligned indent=1, E =B{gt})
    ws.row_dimensions[total_top_row].height = 15.0
    for col_idx in range(1, 8):
        c = ws.cell(total_top_row, col_idx)
        c.font = Font(name=_FONT_NAME, size=11, bold=False)
        c.alignment = Alignment(wrap_text=True) if col_idx < 7 else Alignment()
        c.border = _CELL_BORDER

    lbl_total = ws.cell(total_top_row, 4, "TOTAL")
    lbl_total.font = Font(name=_FONT_NAME, size=11, bold=True)
    lbl_total.alignment = Alignment(horizontal="right", vertical=None, wrap_text=True, indent=1)

    val_total_top = ws.cell(total_top_row, 5, f"=B{grand_total_row}")
    val_total_top.font = Font(name=_FONT_NAME, size=11, bold=True)
    val_total_top.alignment = Alignment(horizontal=None, vertical=None, wrap_text=True)
    val_total_top.number_format = amt_fmt

    # Dynamic Ledger Breakdown Rows (Cash Rs:-, Phone Pay :-, plus any extra ledgers)
    # NO borders except bottom=medium on B{last_ledger_row} ONLY!
    # C{r} is UNMERGED (exact reference merge list) so text overflows cleanly across D:G.
    ledger_breakdown: dict[str, float] = {}
    for offset, (label, ledger_key) in enumerate(ledger_slots):
        r = ledger_first_row + offset
        matching = [rec for rec in sorted_recs if rec.ledger_name == ledger_key]
        subtotal = round(sum(rec.total_amount for rec in matching), 2)
        ledger_breakdown[label] = subtotal

        receipts = sorted(
            {rec.receipt_number for rec in matching if rec.receipt_number},
            key=_receipt_sort_key,
        )
        # Exact reference TEXTJOIN separator: ","
        receipts_str = ",".join(receipts)

        ws.row_dimensions[r].height = 15.75

        c_lbl = ws.cell(r, 1, label)
        c_lbl.font = Font(name=_FONT_NAME, size=11, bold=True)
        c_lbl.alignment = Alignment(horizontal="left")

        escaped_key = ledger_key.replace('"', '""')
        formula = f'=SUMIF(G{data_start}:G{last_data_row},"{escaped_key}",E{data_start}:E{last_data_row})'
        c_amt = ws.cell(r, 2, formula)
        c_amt.font = Font(name=_FONT_NAME, size=11, bold=True)
        c_amt.alignment = Alignment(horizontal="left")
        c_amt.number_format = amt_fmt
        if r == ledger_last_row:
            c_amt.border = _MED_BOTTOM_BORDER

        c_rcpt = ws.cell(r, 3, receipts_str)
        c_rcpt.font = Font(name=_FONT_NAME, size=11, bold=True)
        c_rcpt.alignment = Alignment(horizontal="left")

    # Grand Total Row (Total :- | =SUM(...) [12pt bold] | C:G merged words [11pt bold left])
    actual_total = round(sum(rec.total_amount for rec in sorted_recs), 2)
    words_str = amount_to_indian_rupees_words(actual_total)

    ws.merge_cells(start_row=grand_total_row, start_column=3, end_row=grand_total_row, end_column=7)
    ws.row_dimensions[grand_total_row].height = 15.75

    c_gt_lbl = ws.cell(grand_total_row, 1, "Total :-")
    c_gt_lbl.font = Font(name=_FONT_NAME, size=11, bold=True)
    c_gt_lbl.alignment = Alignment(horizontal="left")

    c_gt_amt = ws.cell(grand_total_row, 2, f"=SUM(B{ledger_first_row}:B{ledger_last_row})")
    c_gt_amt.font = Font(name=_FONT_NAME, size=12, bold=True)
    c_gt_amt.alignment = Alignment(horizontal="left")
    c_gt_amt.number_format = amt_fmt

    c_words = ws.cell(grand_total_row, 3, words_str)
    c_words.font = Font(name=_FONT_NAME, size=11, bold=True)
    c_words.alignment = Alignment(horizontal="left", wrap_text=True)

    # Expand row height ONLY if words string is very long and wraps
    combined_width_c_to_g = sum(
        (ws.column_dimensions[get_column_letter(i)].width or 12.0) for i in range(3, 8)
    )
    ws.row_dimensions[grand_total_row].height = _estimate_row_height(
        [(words_str, combined_width_c_to_g)], base_height=15.75
    )

    # 3 blank spacer rows (exact rows 36–38 in reference)
    ws.row_dimensions[grand_total_row + 1].height = 15.0
    ws.row_dimensions[grand_total_row + 2].height = 15.0
    ws.row_dimensions[grand_total_row + 3].height = 15.0

    # Signature row (exact merges B:D left-aligned, E:F center-aligned, NO borders!)
    sig_row = grand_total_row + 4
    ws.row_dimensions[sig_row].height = 15.0

    ws.merge_cells(start_row=sig_row, start_column=2, end_row=sig_row, end_column=4)
    ws.merge_cells(start_row=sig_row, start_column=5, end_row=sig_row, end_column=6)

    sig_dep = ws.cell(sig_row, 2, "Sign of Depositor")
    sig_dep.font = Font(name=_FONT_NAME, size=11, bold=True)
    sig_dep.alignment = Alignment(horizontal="left", vertical="center")

    sig_bm = ws.cell(sig_row, 5, "Sign Of BM")
    sig_bm.font = Font(name=_FONT_NAME, size=11, bold=True)
    sig_bm.alignment = Alignment(horizontal="center", vertical="center")

    # ------------------------------------------------------------------
    # Print Format Setup (copy from template if provided, else EXACT reference page setup)
    # ------------------------------------------------------------------
    copied = False
    if options.template_path and os.path.isfile(options.template_path):
        copied = _copy_print_setup_from_template(ws, options.template_path)

    if not copied:
        ws.page_setup.paperSize = _PAPER_SIZE_MAP.get(options.paper_size.upper(), Worksheet.PAPERSIZE_A4)
        ws.page_setup.orientation = (
            Worksheet.ORIENTATION_LANDSCAPE
            if options.orientation.lower() == "landscape"
            else Worksheet.ORIENTATION_PORTRAIT
        )
        # Match user's exact Print Settings: Fit All Columns on One Page (fitToWidth=1, fitToHeight=0 or 1)
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1 if options.fit_one_page else 0
        ws.page_setup.scale = None
        ws.page_margins = PageMargins(**_REF_MARGINS)
        ws.print_options.gridLines = False

    ws.print_area = f"A1:G{sig_row}"
    ws.print_title_rows = "1:7"

    return {
        "co_name": co_name,
        "count": len(sorted_recs),
        "total": actual_total,
        "breakdown": ledger_breakdown,
        "words": words_str,
        "last_row": sig_row,
        "cached_values": {
            f"E{total_top_row}": int(round(actual_total)) if not use_decimals else round(actual_total, 2),
            f"B{grand_total_row}": int(round(actual_total)) if not use_decimals else round(actual_total, 2),
            **{
                f"B{ledger_first_row + offset}": (
                    int(round(ledger_breakdown[label]))
                    if not use_decimals
                    else round(ledger_breakdown[label], 2)
                )
                for offset, (label, _key) in enumerate(ledger_slots)
            },
        },
    }


def _inject_cached_formula_values(xlsx_path: Path, sheet_cached_values: list[dict[str, float | int]]) -> None:
    """
    Write cached <v> numeric results into formula cells inside the saved .xlsx XML.
    Ensures non-Excel viewers (preview panes, mobile Excel, openpyxl data_only=True)
    immediately show real totals instead of 0 or blank while keeping live Excel formulas.
    """
    if not sheet_cached_values or not any(sheet_cached_values):
        return

    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ET.register_namespace("", ns_main)
    ET.register_namespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")

    tmp_fd, tmp_name = tempfile.mkstemp(suffix=".xlsx", dir=str(xlsx_path.parent))
    os.close(tmp_fd)
    tmp_path = Path(tmp_name)

    try:
        with zipfile.ZipFile(xlsx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                m = re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", item.filename)
                if m:
                    idx = int(m.group(1)) - 1
                    if 0 <= idx < len(sheet_cached_values) and sheet_cached_values[idx]:
                        values_map = sheet_cached_values[idx]
                        root = ET.fromstring(data)
                        for c_elem in root.iter(f"{{{ns_main}}}c"):
                            ref = c_elem.attrib.get("r")
                            if ref in values_map:
                                f_elem = c_elem.find(f"{{{ns_main}}}f")
                                if f_elem is not None:
                                    # Remove explicit string type if present so Excel treats <v> as number
                                    if c_elem.attrib.get("t") in ("str", "s", "inlineStr"):
                                        del c_elem.attrib["t"]
                                    v_elem = c_elem.find(f"{{{ns_main}}}v")
                                    if v_elem is None:
                                        v_elem = ET.SubElement(c_elem, f"{{{ns_main}}}v")
                                    v_elem.text = str(values_map[ref])
                        data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                zout.writestr(item, data)
        os.replace(tmp_path, xlsx_path)
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass


# ---------------------------------------------------------------------------
# Export entry points
# ---------------------------------------------------------------------------

def generate_reports(
    report: ParsedReport,
    options: ExportOptions,
    progress_cb: Optional[Callable[[str], None]] = None,
) -> tuple[list[str], list[dict[str, object]]]:
    """Generate formatted .xlsx file(s) according to options. Returns (output_files, summaries)."""
    out_dir = Path(options.output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    selected = options.selected_cos if options.selected_cos is not None else report.co_names
    if not selected:
        raise ValueError("Please select at least one CO Name to process.")

    date_tag = report_date_tag(report)
    output_files: list[str] = []
    summaries: list[dict[str, object]] = []

    if options.mode in ("combined", "both"):
        wb = openpyxl.Workbook()
        first_ws = wb.active
        existing_titles: set[str] = set()
        combined_cached: list[dict[str, float | int]] = []
        active_cos = [(co, report.records_for_co(co)) for co in selected]
        active_cos = [(co, recs) for co, recs in active_cos if recs]

        sheet_plan: list[tuple[str, str, list[CollectionRecord], bool]] = []
        if len(active_cos) > 1:
            all_recs = [r for _co, recs in active_cos for r in recs]
            sheet_plan.append(("ALL CO", "ALL CO", all_recs, False))
        for co, recs in active_cos:
            sheet_plan.append((co, co, recs, True))

        for idx, (sheet_label, co_heading, recs, count_in_summary) in enumerate(sheet_plan):
            title = _safe_sheet_title(sheet_label, existing_titles)
            ws = first_ws if idx == 0 else wb.create_sheet(title=title)
            if idx == 0:
                ws.title = title
            if progress_cb:
                progress_cb(f"Formatting sheet: {co_heading} ({len(recs)} rows)...")
            info = populate_co_sheet(ws, report, co_heading, recs, options)
            combined_cached.append(info["cached_values"])
            if count_in_summary:
                summaries.append(info)

        # Make sure print views and formulas refresh cleanly when opened in Excel/LibreOffice/WPS
        wb.calculation.fullCalcOnLoad = True
        wb.active = 0
        fname = options.combined_filename or f"{date_tag}_CollectionReport_All_CO.xlsx"
        if not fname.lower().endswith(".xlsx"):
            fname += ".xlsx"
        out_path = _unique_writable_path(out_dir / fname)
        wb.save(out_path)
        wb.close()
        _inject_cached_formula_values(out_path, combined_cached)
        output_files.append(str(out_path))

    if options.mode in ("separate", "both"):
        for co in selected:
            recs = report.records_for_co(co)
            if not recs:
                continue
            if progress_cb:
                progress_cb(f"Writing file for: {co} ({len(recs)} rows)...")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = _safe_sheet_title(f"{date_tag}_CollectionReport", set())
            info = populate_co_sheet(ws, report, co, recs, options)
            wb.calculation.fullCalcOnLoad = True
            if options.mode == "separate":
                summaries.append(info)
            fname = f"{date_tag}_CollectionReport_{_safe_filename(co)}.xlsx"
            out_path = _unique_writable_path(out_dir / fname)
            wb.save(out_path)
            wb.close()
            _inject_cached_formula_values(out_path, [info["cached_values"]])
            output_files.append(str(out_path))

    return output_files, summaries


def _unique_writable_path(path: Path) -> Path:
    """Return path if writable, or add a numeric/timestamp suffix if locked open by Excel."""
    if not path.exists():
        return path
    try:
        with open(path, "ab"):
            return path
    except PermissionError:
        stamp = datetime.now().strftime("%H%M%S")
        return path.with_name(f"{path.stem}_{stamp}{path.suffix}")


def save_print_template(template_path: str, options: ExportOptions) -> str:
    """Save a blank reusable .xlsx print-format template matching the exact reference workbook."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PrintTemplate"
    ws.views.sheetView[0].showGridLines = False

    for col, w in _REF_COL_WIDTHS.items():
        ws.column_dimensions[col].width = w

    for r in range(1, 7):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
        for col in range(1, 8):
            ws.cell(r, col).border = Border(
                left=_THIN if col == 1 else None,
                right=_THIN if col == 7 else None,
                top=_THIN,
                bottom=_THIN,
            )

    ws.cell(1, 1, options.org_name or "ORGANIZATION NAME").font = Font(name=_FONT_NAME, size=18, bold=True)
    ws.cell(1, 1).alignment = Alignment(horizontal="center", wrap_text=True)
    ws.row_dimensions[1].height = 24.0

    ws.cell(2, 1, options.branch_name or "BRANCH").font = Font(name=_FONT_NAME, size=12, bold=True)
    ws.cell(2, 1).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 15.75

    ws.cell(3, 1, options.district or "DISTRICT").font = Font(name=_FONT_NAME, size=12, bold=True)
    ws.cell(3, 1).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[3].height = 15.75

    ws.cell(4, 1, options.report_title or "Collection Report").font = Font(name=_FONT_NAME, size=12, bold=True)
    ws.cell(4, 1).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[4].height = 15.75

    ws.cell(5, 1, "CO NAME :- <CO NAME>").font = Font(name=_FONT_NAME, size=11, bold=True)
    ws.cell(5, 1).alignment = Alignment(horizontal="center", vertical="center")

    headers = [
        "Recovery Date",
        "Group Name",
        "Group ID",
        "Member Name",
        "Total Collection Amount",
        "Receipt Number",
        "Ledger Name",
    ]
    ws.row_dimensions[7].height = 44.0
    for col_idx, h in enumerate(headers, start=1):
        c = ws.cell(7, col_idx, h)
        c.font = Font(name=_FONT_NAME, size=11, bold=False)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _CELL_BORDER

    ws.page_setup.paperSize = _PAPER_SIZE_MAP.get(options.paper_size.upper(), Worksheet.PAPERSIZE_A4)
    ws.page_setup.orientation = (
        Worksheet.ORIENTATION_LANDSCAPE
        if options.orientation.lower() == "landscape"
        else Worksheet.ORIENTATION_PORTRAIT
    )
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1 if options.fit_one_page else 0
    ws.page_setup.scale = None
    ws.page_margins = PageMargins(**_REF_MARGINS)
    ws.print_options.gridLines = False

    out = Path(template_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    wb.close()
    return str(out)


# ---------------------------------------------------------------------------
# Print-Ready A4 HTML Preview (one clean page per CO, exact Ctrl+P ready!)
# ---------------------------------------------------------------------------

def generate_print_html(report: ParsedReport, options: ExportOptions) -> str:
    """Create a print-ready A4 HTML document with exact page breaks per CO."""
    selected = options.selected_cos if options.selected_cos is not None else report.co_names
    org = html.escape((options.org_name if options.org_name is not None else report.org_name).strip())
    branch = html.escape((options.branch_name if options.branch_name is not None else report.branch_name).strip())
    district = html.escape((options.district if options.district is not None else report.district).strip())
    title = html.escape((options.report_title if options.report_title is not None else report.report_title).strip())
    orient = "landscape" if options.orientation.lower() == "landscape" else "portrait"
    ledger_slots = _ensure_standard_ledgers(report.ledger_names, {})

    def _fmt_amt(v: float, dec: bool) -> str:
        if dec:
            return f"{v:,.2f}"
        return f"{int(round(v)):,}"

    sections: list[str] = []
    preview_items: list[tuple[str, list[CollectionRecord]]] = []
    active_preview = [(co, _sort_records(report.records_for_co(co), options.sort_by)) for co in selected]
    active_preview = [(co, recs) for co, recs in active_preview if recs]
    if options.mode in ("combined", "both") and len(active_preview) > 1:
        all_preview_recs = _sort_records([r for _co, recs in active_preview for r in recs], options.sort_by)
        preview_items.append(("ALL CO", all_preview_recs))
    preview_items.extend(active_preview)

    for co, recs in preview_items:
        if not recs:
            continue
        use_dec = report.has_decimals(recs)
        total = round(sum(r.total_amount for r in recs), 2)
        words = html.escape(amount_to_indian_rupees_words(total))

        meta_html = ""
        if options.include_meta_row6:
            bits = []
            if report.edc:
                bits.append(f"EDC : {html.escape(report.edc)}")
            if report.from_date:
                dl = html.escape(report.from_date)
                if report.to_date and report.to_date != report.from_date:
                    dl = f"{dl} to {html.escape(report.to_date)}"
                bits.append(f"Date : {dl}")
            if bits:
                meta_html = f'<div class="meta-line">{" &nbsp;|&nbsp; ".join(bits)}</div>'

        rows_html: list[str] = []
        for r in recs:
            d_obj = _parse_excel_date(r.recovery_date)
            d_disp = d_obj.strftime("%d-%b-%y").lstrip("0") if hasattr(d_obj, "strftime") else r.recovery_date
            amt_disp = _fmt_amt(r.total_amount, use_dec).replace(",", "") if not use_dec else _fmt_amt(r.total_amount, use_dec)
            rows_html.append(
                "<tr>"
                f'<td>{html.escape(d_disp)}</td>'
                f'<td>{html.escape(r.group_name)}</td>'
                f'<td>{html.escape(r.group_id)}</td>'
                f'<td>{html.escape(r.member_name)}</td>'
                f'<td class="r">{amt_disp}</td>'
                f'<td>{html.escape(r.receipt_number)}</td>'
                f'<td>{html.escape(r.ledger_name)}</td>'
                "</tr>"
            )

        summary_rows_html: list[str] = [
            f'<tr><td></td><td></td><td></td><td class="r" style="padding-right:10px"><b>TOTAL</b></td>'
            f'<td class="r"><b>{_fmt_amt(total, use_dec).replace(",", "") if not use_dec else _fmt_amt(total, use_dec)}</b></td><td></td><td></td></tr>'
        ]
        for idx_l, (label, key) in enumerate(ledger_slots):
            matched = [r for r in recs if r.ledger_name == key]
            sub = round(sum(r.total_amount for r in matched), 2)
            sub_disp = _fmt_amt(sub, use_dec).replace(",", "") if not use_dec else _fmt_amt(sub, use_dec)
            rcpts = ",".join(
                sorted({r.receipt_number for r in matched if r.receipt_number}, key=_receipt_sort_key)
            )
            amt_cls = "nb med-b" if idx_l == len(ledger_slots) - 1 else "nb"
            summary_rows_html.append(
                "<tr>"
                f'<td class="nb"><b>{html.escape(label)}</b></td>'
                f'<td class="{amt_cls}"><b>{sub_disp}</b></td>'
                f'<td colspan="5" class="nb rcpts"><b>{html.escape(rcpts)}</b></td>'
                "</tr>"
            )

        tot_disp = _fmt_amt(total, use_dec).replace(",", "") if not use_dec else _fmt_amt(total, use_dec)
        summary_rows_html.append(
            "<tr>"
            '<td class="nb"><b>Total :-</b></td>'
            f'<td class="nb" style="font-size:12px"><b>{tot_disp}</b></td>'
            f'<td colspan="5" class="nb"><b>{words}</b></td>'
            "</tr>"
        )

        sections.append(
            '<section class="page">'
            "<table>"
            f'<tr><td colspan="7" class="hdr-org">{org}</td></tr>'
            f'<tr><td colspan="7" class="hdr-sub">{branch}</td></tr>'
            f'<tr><td colspan="7" class="hdr-sub">{district}</td></tr>'
            f'<tr><td colspan="7" class="hdr-sub">{title}</td></tr>'
            f'<tr><td colspan="7" class="hdr-co">CO NAME :- {html.escape(co)}</td></tr>'
            f'<tr><td colspan="7" class="hdr-gap">{meta_html or "&nbsp;"}</td></tr>'
            "<thead><tr>"
            '<th style="width:12%">Recovery Date</th>'
            '<th style="width:23%">Group Name</th>'
            '<th style="width:11%">Group ID</th>'
            '<th style="width:24%">Member Name</th>'
            '<th style="width:10%">Total Collection Amount</th>'
            '<th style="width:9%">Receipt Number</th>'
            '<th style="width:11%">Ledger Name</th>'
            "</tr></thead>"
            "<tbody>"
            + "".join(rows_html)
            + "".join(summary_rows_html)
            + "</tbody></table>"
            '<div class="signatures">'
            '<div class="sig-dep">Sign of Depositor</div>'
            '<div class="sig-bm">Sign Of BM</div>'
            "</div>"
            "</section>"
        )

    doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>Collection Report - Print Preview</title>
<style>
  @page {{ size: A4 {orient}; margin: 19.1mm 6.4mm; }}
  * {{ box-sizing: border-box; }}
  body {{ font-family: "Aptos Narrow", Calibri, Arial, sans-serif; color: #000; background: #e8eaed; margin: 0; padding: 12px; }}
  .toolbar {{ position: sticky; top: 0; background: #1e3a5f; color: #fff; padding: 10px 16px; border-radius: 6px;
              display: flex; align-items: center; justify-content: space-between; margin-bottom: 14px;
              box-shadow: 0 2px 6px rgba(0,0,0,0.2); }}
  .toolbar button {{ background: #22c55e; color: #fff; border: none; padding: 8px 18px; border-radius: 5px;
                     font-size: 14px; font-weight: bold; cursor: pointer; }}
  .toolbar button:hover {{ background: #16a34a; }}
  .page {{ background: #fff; width: {"285mm" if orient == "landscape" else "198mm"};
           margin: 0 auto 18px auto; padding: 6mm; box-shadow: 0 1px 6px rgba(0,0,0,0.18);
           page-break-after: always; }}
  .page:last-of-type {{ page-break-after: auto; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 11px; }}
  th, td {{ border: 1px solid #000; padding: 2px 4px; vertical-align: middle; font-weight: normal; }}
  .hdr-org {{ text-align: center; font-size: 18px; font-weight: bold; padding: 4px; }}
  .hdr-sub {{ text-align: center; font-size: 12px; font-weight: bold; padding: 2px; }}
  .hdr-co {{ text-align: center; font-size: 11px; font-weight: bold; padding: 2px; }}
  .hdr-gap {{ text-align: center; font-size: 10px; padding: 2px; }}
  th {{ text-align: center; font-weight: normal; background: #fff; }}
  td.r {{ text-align: right; white-space: nowrap; }}
  td.nb {{ border: none; padding: 3px 4px; }}
  td.med-b {{ border-bottom: 2px solid #000; }}
  td.rcpts {{ white-space: nowrap; }}
  .signatures {{ display: flex; margin-top: 42px; font-weight: bold; font-size: 11px; }}
  .sig-dep {{ width: 58%; padding-left: 12%; text-align: left; }}
  .sig-bm {{ width: 22%; text-align: center; }}
  @media print {{
    body {{ background: #fff; padding: 0; }}
    .toolbar {{ display: none; }}
    .page {{ width: auto; margin: 0; padding: 0; box-shadow: none; }}
  }}
</style>
</head>
<body>
<div class="toolbar">
  <span><b>Collection Report Print Preview</b> &nbsp;({len(sections)} CO sheet(s) &bull; A4 {orient.title()})</span>
  <button onclick="window.print()">Print / Save as PDF</button>
</div>
{"".join(sections)}
</body>
</html>"""

    out_dir = Path(options.output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    html_path = out_dir / f"{report_date_tag(report)}_CollectionReport_PrintPreview.html"
    html_path.write_text(doc, encoding="utf-8")
    return str(html_path)
