"""Core bank-statement analysis logic.

Reads an Excel (.xlsx/.xls) or PDF bank statement, figures out the
beneficiary / sender name for every transaction from the description column,
detects reversals via reference numbers, labels bank charges and salary files,
and writes an Excel file with an extra name column (translated to English).
"""

from __future__ import annotations

import os
import re
from dataclasses import dataclass
from typing import Callable, List, Optional, Sequence

from .translate import Translator, has_arabic

NAME_COLUMN_HEADER = "Beneficiary / Sender Name"

# ---------------------------------------------------------------------------
# Column detection
# ---------------------------------------------------------------------------


@dataclass
class ColumnMap:
    balance: Optional[int] = None
    debit: Optional[int] = None
    credit: Optional[int] = None
    ttype: Optional[int] = None
    cheque: Optional[int] = None
    ref: Optional[int] = None
    desc: Optional[int] = None
    date: Optional[int] = None


# Header keyword hints (Arabic + English) for each logical column.
_HEADER_HINTS = {
    "balance": ["رصيد", "balance"],
    "debit": ["خصم", "مدين", "debit", "withdraw", "dr"],
    "credit": ["إيداع", "ايداع", "دائن", "credit", "deposit", "cr"],
    "ttype": ["نوع", "type", "transaction type"],
    "cheque": ["شيك", "cheque", "check"],
    "ref": ["مرجع", "reference", "ref"],
    "desc": ["تفاصيل", "بيان", "detail", "description", "narrative", "particular"],
    "date": ["تاريخ", "date"],
}


def detect_columns(headers: Sequence) -> ColumnMap:
    """Map logical columns to indices using header text; fall back to position."""
    cmap = ColumnMap()
    norm = [str(h).strip().lower() if h is not None else "" for h in headers]

    used: set[int] = set()
    for field, hints in _HEADER_HINTS.items():
        for i, h in enumerate(norm):
            if i in used or not h:
                continue
            if any(hint.lower() in h for hint in hints):
                setattr(cmap, field, i)
                used.add(i)
                break

    # Fall back to the known sample layout when description/type are missing.
    if cmap.desc is None and len(headers) >= 8:
        cmap.desc = 7
    if cmap.ttype is None and len(headers) >= 5:
        cmap.ttype = 4
    if cmap.ref is None and len(headers) >= 7:
        cmap.ref = 6
    if cmap.debit is None and len(headers) >= 3:
        cmap.debit = 2
    if cmap.credit is None and len(headers) >= 4:
        cmap.credit = 3
    if cmap.balance is None and len(headers) >= 1:
        cmap.balance = 0
    if cmap.date is None and len(headers) >= 9:
        cmap.date = 8
    return cmap


# ---------------------------------------------------------------------------
# File loading
# ---------------------------------------------------------------------------


def _looks_like_header(row: Sequence) -> bool:
    text = " ".join(str(c) for c in row if c is not None).lower()
    hits = 0
    for hints in _HEADER_HINTS.values():
        if any(hint.lower() in text for hint in hints):
            hits += 1
    return hits >= 3


def load_rows(path: str):
    """Return (headers, data_rows). Supports .xlsx/.xls and .pdf."""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm", ".xls"):
        return _load_excel(path)
    if ext == ".pdf":
        return _load_pdf(path)
    raise ValueError(f"Unsupported file type: {ext}. Please use .xlsx, .xls or .pdf")


def _load_excel(path: str):
    import openpyxl

    wb = openpyxl.load_workbook(path, data_only=True)
    # Prefer a sheet literally named "Input"; otherwise the first sheet.
    ws = wb["Input"] if "Input" in wb.sheetnames else wb[wb.sheetnames[0]]
    all_rows = [list(r) for r in ws.iter_rows(values_only=True)]
    all_rows = [r for r in all_rows if any(c is not None and str(c).strip() for c in r)]
    if not all_rows:
        raise ValueError("The Excel sheet appears to be empty.")

    header_idx = 0
    for i, r in enumerate(all_rows[:10]):
        if _looks_like_header(r):
            header_idx = i
            break
    headers = all_rows[header_idx]
    data = all_rows[header_idx + 1 :]
    return headers, data


def _load_pdf(path: str):
    try:
        import pdfplumber
    except ImportError as exc:
        raise ImportError(
            "Reading PDF files needs the 'pdfplumber' package. Install it with: "
            "pip install pdfplumber"
        ) from exc

    tables: List[List[list]] = []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            for table in page.extract_tables() or []:
                cleaned = [
                    [(c.strip() if isinstance(c, str) else c) for c in row]
                    for row in table
                    if any(c not in (None, "") for c in row)
                ]
                if cleaned:
                    tables.append(cleaned)

    if not tables:
        raise ValueError(
            "Could not find any tables in this PDF. The statement may be scanned "
            "images or use an unusual layout. Try exporting it to Excel instead."
        )

    rows: List[list] = []
    for tbl in tables:
        rows.extend(tbl)

    header_idx = 0
    for i, r in enumerate(rows[:15]):
        if _looks_like_header(r):
            header_idx = i
            break
    headers = rows[header_idx]
    data = rows[header_idx + 1 :]
    return headers, data


# ---------------------------------------------------------------------------
# Name extraction
# ---------------------------------------------------------------------------

BANK_CHARGES = "Bank Charges"
SALARY_PAYABLE = "Salary Payable"

# Keywords that, on the transaction-type column, clearly mark a fee/charge line.
_FEE_TYPE_KEYWORDS = ["رسوم", "عمول", "fee", "charge", "commission"]
_SALARY_TYPE_KEYWORDS = ["رواتب", "payroll", "salary"]

# Description keywords that indicate a pure bank charge when nothing else matches.
_FEE_DESC_KEYWORDS = ["bank charge", "transaction fee", "service charge", "service fee"]

# SWIFT/BIC codes are exactly 8 or 11 chars: 6 letters + 2 or 5 alphanumerics.
_SWIFT_RE = re.compile(r"^[A-Z]{6}[A-Z0-9]{2}(?:[A-Z0-9]{3})?$")
_IBAN_RE = re.compile(r"^[A-Z]{2}\d{2}[A-Z0-9]+$")
_RAQM_RE = re.compile(r"^رقم[\s\d]*$")
_NUMERIC_RE = re.compile(r"^[\d\s.,/:#%*-]+$")


_MADA_PREFIX = "Mada - "


def _is_mada_payment(desc: str) -> bool:
    """True for Mada Card / Mada Atheer POS and ATM transactions."""
    upper = (desc or "").upper()
    return "FROM MADA CARD" in upper or "FROM MADA ATHEER" in upper


def _format_mada_name(name: str, desc: str) -> str:
    if not name or not _is_mada_payment(desc):
        return name
    if name.startswith(_MADA_PREFIX):
        return name
    return f"{_MADA_PREFIX}{name}"


def _is_noise(field: str) -> bool:
    f = (field or "").strip()
    if not f:
        return True
    upper = f.upper()
    if upper.startswith("REF"):
        return True
    if _RAQM_RE.match(f):
        return True
    if _NUMERIC_RE.match(f):
        return True
    if f in {"SAR", ".", "its", "-", "--"}:
        return True
    if upper.startswith("ID#") or upper.startswith("SUB"):
        return True
    if _SWIFT_RE.match(f) or _IBAN_RE.match(f):
        return True
    if "EXCHANGE RATE" in upper:
        return True
    if upper.startswith("VIA ") or "DATE-TIME" in upper:
        return True
    if "VALUE DT" in upper or "VALUE DA" in upper or "SENT DATE" in upper:
        return True
    if upper.startswith("CURRENCY") or upper.startswith("ORG.AMOUNT"):
        return True
    if upper.startswith("FILE :") or upper.startswith("PAY"):
        return True
    if "PURCHASE/" in upper or "EXPENSES/" in upper or upper.endswith("/OTHERS"):
        return True
    if "VAT" in upper and ("AMOUNT" in upper or "%" in upper):
        return True
    if upper.startswith("BILLER ID"):
        return True
    return False


def _after_marker(desc: str, marker: str) -> Optional[str]:
    idx = desc.upper().find(marker.upper())
    if idx == -1:
        return None
    rest = desc[idx + len(marker) :]
    # Stop at the next comma which separates fields.
    return rest.split(",")[0].strip(" :")


def _first_meaningful(fields: List[str]) -> str:
    for f in fields:
        if not _is_noise(f):
            return f.strip()
    return ""


def extract_raw_name(ttype: Optional[str], desc: Optional[str]) -> str:
    """Return the best-guess raw name (may be Arabic) for a transaction row."""
    t = (ttype or "").strip()
    d = (desc or "").strip()
    tl = t.lower()

    # 1. Fixed labels driven by transaction type.
    if any(k in t or k in tl for k in _SALARY_TYPE_KEYWORDS):
        return SALARY_PAYABLE
    if any(k in t or k in tl for k in _FEE_TYPE_KEYWORDS):
        return BANK_CHARGES

    if not d:
        return ""

    fields = [f.strip() for f in d.split(",")]

    # 2. International outgoing transfers: "TO:<name>"
    name = _after_marker(d, "TO:")
    if name:
        return _format_mada_name(name, d)

    # 3. POS purchases: "MCHNAME: <merchant>"
    name = _after_marker(d, "MCHNAME:")
    if name:
        return _format_mada_name(name, d)

    # 4. Card / ATM transactions ("FROM MADA ... , <datetime>, <name>, <city>")
    if _is_mada_payment(d) and len(fields) >= 3:
        name = fields[2].strip()
        if name:
            return _format_mada_name(name, d)

    # 5. Incoming transfers: "FROM <remitter>"
    for f in fields:
        if f.upper().startswith("FROM ") and not _is_mada_payment(f):
            return _format_mada_name(f[5:].strip(), d)

    # 6. Everything else: first meaningful (non-noise) field.
    name = _first_meaningful(fields)
    if name:
        return _format_mada_name(name, d)

    # 7. Last-resort bank-charge detection from the description text.
    if any(k in d.lower() for k in _FEE_DESC_KEYWORDS):
        return BANK_CHARGES
    return ""


# ---------------------------------------------------------------------------
# Reversal detection (opposite-direction reference match)
# ---------------------------------------------------------------------------


def _normalize_ref(value) -> str:
    s = str(value or "")
    s = s.replace("REF", " ").replace("رقم", " ")
    # Keep only alphanumerics; references are codes.
    return re.sub(r"[^A-Za-z0-9]", "", s).upper()


def _to_amount(value) -> float:
    if value is None:
        return 0.0
    try:
        return float(str(value).replace(",", "").strip() or 0)
    except ValueError:
        return 0.0


def detect_reversals(rows: List[list], cmap: ColumnMap) -> set:
    """Return the set of row indices that are reversals.

    Rule (chosen by the user): a reference number that appears on two rows in
    opposite directions (one debit and one credit) of the same amount means
    both rows are reversals of each other.
    """
    if cmap.ref is None:
        return set()

    buckets: dict[str, list] = {}
    for i, row in enumerate(rows):
        ref = _normalize_ref(row[cmap.ref] if cmap.ref < len(row) else "")
        if not ref:
            continue
        debit = _to_amount(row[cmap.debit]) if cmap.debit is not None and cmap.debit < len(row) else 0.0
        credit = _to_amount(row[cmap.credit]) if cmap.credit is not None and cmap.credit < len(row) else 0.0
        buckets.setdefault(ref, []).append((i, debit, credit))

    reversals: set = set()
    for entries in buckets.values():
        if len(entries) < 2:
            continue
        for a in range(len(entries)):
            for b in range(a + 1, len(entries)):
                ia, da, ca = entries[a]
                ib, db, cb = entries[b]
                # One is a debit, the other a credit, of (near) equal magnitude.
                amt_a = da if da > 0 else ca
                amt_b = db if db > 0 else cb
                opposite = (da > 0 and cb > 0) or (ca > 0 and db > 0)
                if opposite and amt_a > 0 and abs(amt_a - amt_b) < 0.01:
                    reversals.add(ia)
                    reversals.add(ib)
    return reversals


# ---------------------------------------------------------------------------
# Orchestration
# ---------------------------------------------------------------------------


def analyze(
    input_path: str,
    output_path: str,
    translate_enabled: bool = True,
    progress: Optional[Callable[[int, int, str], None]] = None,
) -> dict:
    """Analyze a statement file and write the output Excel.

    Returns a small summary dict.
    """
    headers, rows = load_rows(input_path)
    cmap = detect_columns(headers)

    if cmap.desc is None:
        raise ValueError(
            "Could not find a description/details column in this file. "
            "Make sure the statement has a column with transaction details."
        )

    reversals = detect_reversals(rows, cmap)
    translator = Translator(enabled=translate_enabled)

    names: List[str] = []
    total = len(rows)
    for i, row in enumerate(rows):
        ttype = row[cmap.ttype] if cmap.ttype is not None and cmap.ttype < len(row) else None
        desc = row[cmap.desc] if cmap.desc < len(row) else None
        raw = extract_raw_name(ttype, desc)

        # Translate names / Arabic descriptions to English (fixed labels stay as-is).
        if raw in (BANK_CHARGES, SALARY_PAYABLE):
            name = raw
        elif raw and has_arabic(raw):
            name = translator.translate(raw)
        else:
            name = raw

        if i in reversals:
            name = f"{name} (Reversal)".strip() if name else "Reversal"

        names.append(name)
        if progress and (i % 5 == 0 or i == total - 1):
            progress(i + 1, total, name)

    translator.save_cache()
    _write_output(headers, rows, names, output_path)

    return {
        "rows": total,
        "reversals": len(reversals),
        "named": sum(1 for n in names if n and n not in (BANK_CHARGES, SALARY_PAYABLE)),
        "bank_charges": sum(1 for n in names if n == BANK_CHARGES),
        "output_path": output_path,
    }


def _write_output(headers: Sequence, rows: List[list], names: List[str], output_path: str) -> None:
    import openpyxl
    from openpyxl.styles import Font, PatternFill

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Output"

    out_headers = list(headers) + [NAME_COLUMN_HEADER]
    ws.append([("" if h is None else h) for h in out_headers])

    header_fill = PatternFill("solid", fgColor="1F4E78")
    bold_white = Font(bold=True, color="FFFFFF")
    for col in range(1, len(out_headers) + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = bold_white

    name_fill = PatternFill("solid", fgColor="FFF2CC")
    name_col = len(out_headers)
    for r_idx, (row, name) in enumerate(zip(rows, names), start=2):
        for c_idx, value in enumerate(row, start=1):
            ws.cell(row=r_idx, column=c_idx, value=value)
        cell = ws.cell(row=r_idx, column=name_col, value=name)
        cell.fill = name_fill
        cell.font = Font(bold=True)

    # Reasonable column widths.
    for col in range(1, len(out_headers) + 1):
        letter = openpyxl.utils.get_column_letter(col)
        if col == name_col:
            ws.column_dimensions[letter].width = 34
        elif col - 1 < len(headers):
            ws.column_dimensions[letter].width = 16
    ws.freeze_panes = "A2"

    wb.save(output_path)
