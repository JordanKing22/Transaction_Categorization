#!/usr/bin/env python3
"""Categorize client transaction lines against HASP, SAP me2n, and contract pricing.

Pipeline overview (see process_workbook for the orchestration):
  1. Load + normalize the transaction sheet, HASP sheet, and the optional
     me2n / contract-pricing workbooks (the ``load_*`` functions).
  2. Build lookup indexes for fast matching (the ``prepare_*`` functions).
  3. Match each transaction row to HASP lines (``match_transaction``).
  4. Enrich rows with SAP me2n per-PO / per-line data (``build_sap_fields``),
     FBL1N vendor payment data (``fbl1n_enrichment`` module, matched by
     invoice number), and contract pricing (``enrich_with_contract_pricing``,
     keyed by the matched HASP material with transaction-part fallback for
     rows that did not match HASP).
  5. Assign a category + reason to each row (``categorize_row``) and build a
     dated output comment for every category with the key qty/price details
     (``build_output_comment``; Paid comments include FBL1N clearing dates
     and amounts when available).
  6. Write everything to a multi-sheet Excel workbook.

Future SQL note: all source I/O is isolated in the ``load_*`` functions
(the DATA ACCESS LAYER section). Everything downstream consumes plain
DataFrames with the column schemas documented in those loaders' docstrings,
so switching to a SQL database means replacing only the loaders with
queries returning the same columns (and, optionally, swapping the Excel
writer block at the end of ``process_workbook`` for SQL inserts).
"""
from __future__ import annotations
import argparse
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Optional, Tuple, Dict, Any
import numpy as np
import pandas as pd
from openpyxl.styles import Font

# =============================================================================
# CONSTANTS & TOLERANCES
# =============================================================================
PRICE_TOL = 0.01
AMOUNT_TOL = 0.05
QTY_TOL = 1e-9

# Tolerance for "receipt date shortly after invoice date" proximity checks.
DATE_MATCH_TOL_DAYS = 21

# Max HASP lines per (PO, Part) group to attempt the two-line qty-sum search.
MAX_LINES_FOR_PAIR_SEARCH = 12

TODAY = pd.Timestamp.today().normalize()
TODAY_MMDD = TODAY.strftime("%m/%d")

# Match types produced by match_transaction.
MATCH_PO_PART = "PO+PART_AGG"
MATCH_PO_ONLY = "PO_ONLY_FALLBACK"
MATCH_NO_PO = "NO_PO_MATCH"
MATCH_UNRESOLVED = "UNRESOLVED"

# Category labels, with the decision rule that triggers each one (the full
# decision tree lives in categorize_row, evaluated top to bottom).
# NOTE: the dash characters are intentionally inconsistent (en dash "–" for
# H11/H12, hyphen "-" elsewhere) — downstream reports match on these exact
# strings, so do not "fix" them.

# H04: invoice unit price exceeds the contract price (or the HASP unit
#      price when no contract is on file) — vendor overbilled
CAT_H04_INCORRECT_PRICE = "H04 - Incorrect Price"
# H05: HASP matched but quantities disagree: underdelivery, or more received
#      than invoiced on a SINGLE receipt date. Over-receipt spread across
#      later receipt dates (a subsequent shipment aggregated into the PO) is
#      treated as paid/pending instead.
CAT_H05_INCORRECT_QTY = "H05 - Incorrect Quantity"
# H06: PO not found in HASP and not found in SAP me2n
CAT_H06_PO_ISSUE = "H06 - PO Issue"
# H07: SAP ordered qty equals invoice qty but delivery is still open (TBD != 0)
CAT_H07_POD_REQUESTED = "H07 - POD Requested"
# H11 (Review): negative invoice total or AR balance (credit memo suspected),
#      or a negative HASP amount on the matched lines (vendor return/credit)
CAT_H11_OVERPAYMENT = "H11 – Overpayment Requires Review"
# H11 (Additional): HASP unit price exceeds the contract price (or the
#      invoice price when no contract is on file)
CAT_H11_OVERPAYMENT_ADDL = "H11 – Overpayment Requires Additional Review"
# H12: everything lines up AND HASP shows a clearing number backed by a real
#      positive paid amount covering the invoice total (paid, not offset)
CAT_H12_PAID_NOT_OFFSET = "H12 – Paid, Not Offset"
# H13: everything lines up but no clearing number yet (awaiting payment)
CAT_H13_PAYMENT_PENDING = "H13 - Payment Pending"
# H16: goods receipt complete (TBD = 0) but SAP still shows qty to be invoiced
CAT_H16_INVOICE_REQUESTED = "H16 - Invoice Requested"
# H18: me2n shows >2 lines all without material (true blanket/summary PO)
CAT_H18_SUMMARY_PO = "H18 - Summary PO Needs to Move to Summary Accts"
# H20: catch-all when no rule above applies confidently (manual review);
#      also used when the contract price is text like NOVATED/RFQ and the
#      invoice price does not agree with HASP
CAT_H20_REVIEW_NEEDED = "H20 - Review Needed"
# H21: contract price above HASP price — vendor underbilled HASP-side
#      (comment says whether the PO price is ready). An invoice price below
#      the contract while HASP is AT the contract is H04, not ERS.
#      NOT applied when the PO net price matches the contract AND HASP
#      billing is consistent with the contract (scale/format artifact).
CAT_H21_ERS_ADJUSTMENT = "H21 - ERS Adjustment"
# H22: SAP deletion indicator 'L' on the matched line (line deleted/credited)
CAT_H22_CREDIT_NOTE = "H22 - Credit Note Requested"

# Categories counted in the Run_Summary sheet (order preserved from the
# original report; CAT_H11_OVERPAYMENT_ADDL is intentionally not listed).
SUMMARY_CATEGORIES = [
    CAT_H04_INCORRECT_PRICE,
    CAT_H05_INCORRECT_QTY,
    CAT_H06_PO_ISSUE,
    CAT_H07_POD_REQUESTED,
    CAT_H11_OVERPAYMENT,
    CAT_H12_PAID_NOT_OFFSET,
    CAT_H13_PAYMENT_PENDING,
    CAT_H16_INVOICE_REQUESTED,
    CAT_H18_SUMMARY_PO,
    CAT_H21_ERS_ADJUSTMENT,
    CAT_H22_CREDIT_NOTE,
    CAT_H20_REVIEW_NEEDED,
    "REVIEW_NEEDED",
]

# =============================================================================
# INPUT DATA MAPPING — spreadsheet column layouts (edit the letters here
# when a source layout changes; a SQL loader can ignore these entirely)
# =============================================================================
# Output column name -> Excel column letter in the source workbook.
# To remap a source column, change the letter here.
TX_COLUMNS = {
    "PO": "H",
    "Invoice No": "J",
    "Invoice Date": "K",
    "Due Date": "L",
    "Part Number": "M",
    "Qty": "N",
    "UOM": "O",
    "Unit Price": "Q",
    "Total Invoice": "R",
    "AR Balance": "S",
}

HASP_COLUMNS = {
    "PO": "F",
    "Part Number": "H",
    "Qty": "I",
    "UOM": "J",
    "Unit Price": "L",
    "Invoice Amount": "M",
    "Reference Number": "B",
    "Est. Paymt. Date": "Q",
    "Paid Date": "R",
    "Clearing Number": "S",
    "Receipt Date": "AA",
}

CONTRACT_COLUMNS = {
    "Part Number": "B",
    "Contract": "D",
    "Contract Price 2025": "E",
    "Contract Price 2024": "F",
    "Contract Price 2023": "G",
}

# me2n columns are picked by (case-insensitive) header NAME rather than
# position, with partial-name fallback, since SAP export layouts vary.
# {output column name: source header name}
ME2N_COLUMNS = {
    "Purchasing Document": "Purchasing Document",
    "POH": "PO history/release documentation",
    "Document Date": "Document Date",
    "Item": "Item",
    "Material": "Material",
    "Short Text": "Short Text",
    "Order Quantity": "Order Quantity",
    "Still to be delivered (qty)": "Still to be delivered (qty)",
    "Still to be invoiced (qty)": "Still to be invoiced (qty)",
    "Still to be invoiced (val.)": "Still to be invoiced (val.)",
    "Deletion Indicator": "Deletion Indicator",
    "Item Category": "Item Category",
    "Release indicator": "Release indicator",
    "Release Strategy": "Release Strategy",
    "Net price": "Net price",
    "Currency": "Currency",
    "Price Unit": "Price Unit",
    "Delivery Date": "Delivery Date",
}

# Invoice-date windows used to pick the contract price year (checked in order).
CONTRACT_PRICE_WINDOWS = [
    ("Contract Price 2025", pd.Timestamp("2025-04-15"), pd.Timestamp("2026-03-31")),
    ("Contract Price 2024", pd.Timestamp("2024-01-01"), pd.Timestamp("2025-04-14")),
    ("Contract Price 2023", pd.Timestamp("2023-01-01"), pd.Timestamp("2023-12-31")),
]

# =============================================================================
# DATA STRUCTURES
# =============================================================================
@dataclass
class MatchResult:
    found: bool
    match_type: str
    po_found: bool
    candidate_count: int
    hasp_qty_total: Optional[float] = None
    hasp_unit_price: Optional[float] = None
    hasp_invoice_amount: Optional[float] = None
    hasp_receipt_date: Optional[pd.Timestamp] = None
    qty_match: Optional[bool] = None
    price_match: Optional[bool] = None
    amount_match: Optional[bool] = None
    details: str = ""
    match_reason: str = ""
    matched_hasp_rows: str = ""
    matched_hasp_raw_pos: str = ""
    matched_hasp_norm_pos: str = ""
    normalization_recovered_po_match: bool = False
    hasp_reference_numbers: str = ""
    # Per-reference summed amounts aligned 1:1 with hasp_reference_numbers,
    # '' when the matched lines don't warrant a split (see payments_by_reference).
    hasp_payment_amounts: str = ""
    # References (among the matched shipment's) that carry a reversal line:
    # positive qty with a negative invoice amount = shipment returned/canceled.
    hasp_reversal_refs: str = ""
    hasp_paid_dates: str = ""
    hasp_est_payment_dates: str = ""
    hasp_clearing_numbers: str = ""
    hasp_line_count: int = 0
    hasp_blank_part_all: bool = False
    hasp_distinct_part_count: int = 0
    # Matched HASP material, used for contract pricing lookups. Populated only
    # when the matched lines carry exactly one distinct non-blank material.
    hasp_part_norm: str = ""
    hasp_part_raw_text: str = ""
    # Max qty received on any single receipt date among the matched lines —
    # distinguishes genuine same-date over-receipt from later shipments
    # aggregated into the same PO/part group.
    hasp_max_same_date_qty: Optional[float] = None
    # True when the matched lines bill two or more distinct reference
    # numbers against a single goods-receipt date.
    hasp_multi_ref_same_gr_date: bool = False

# =============================================================================
# TEXT / NUMBER NORMALIZATION HELPERS
# =============================================================================

def col_letter_to_index(col_letter: str) -> int:
    """Convert an Excel column letter ('A', 'AA', ...) to a 0-based index."""
    col_letter = col_letter.upper().strip()
    idx = 0
    for ch in col_letter:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1

def columns_by_letter(raw: pd.DataFrame, mapping: Dict[str, str]) -> pd.DataFrame:
    """Build a DataFrame by picking positional columns from `raw` per a
    {output name: Excel column letter} mapping."""
    return pd.DataFrame({
        name: raw.iloc[:, col_letter_to_index(letter)]
        for name, letter in mapping.items()
    })

def norm_text(value) -> str:
    """Uppercase, trim, and collapse internal whitespace. NaN -> ''."""
    if pd.isna(value):
        return ""
    s = str(value).strip().upper()
    return re.sub(r"\s+", " ", s)

def norm_part(value) -> str:
    """Normalize a part number: uppercase and strip dashes/slashes/spaces."""
    s = norm_text(value)
    return re.sub(r"[-/\s]", "", s)

def norm_po(value) -> str:
    """Normalize a PO: keep the left 10 chars, strip dashes/slashes/spaces."""
    s = norm_text(value)
    s = s[:10]
    return re.sub(r"[-/\s]", "", s)

def strip_excel_float_suffix(text: str) -> str:
    """Remove a trailing '.0' (or '.00', ...) that Excel adds when an ID
    column is stored as a float, e.g. '5100123456.0' -> '5100123456'."""
    return re.sub(r"\.0+$", "", text)

def norm_id(value) -> str:
    """norm_text minus the Excel '.0' float artifact — shared normalization
    for identifier columns (PO, clearing number, invoice number)."""
    return strip_excel_float_suffix(norm_text(value))

def to_num(value) -> float:
    """Coerce a cell to float. Handles commas and accounting-style
    parentheses for negatives; anything unparseable becomes NaN."""
    if pd.isna(value) or value == "":
        return np.nan
    if isinstance(value, (int, float, np.number)):
        return float(value)
    s = str(value).strip().replace(",", "")
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    try:
        return float(s)
    except ValueError:
        return np.nan

def num_equal(a, b, tol: float) -> bool:
    if pd.isna(a) or pd.isna(b):
        return False
    return abs(float(a) - float(b)) <= tol

def num_gt(a, b, tol: float) -> bool:
    """NaN-safe: True when a exceeds b by more than tol (NaN -> False)."""
    a, b = to_num(a), to_num(b)
    if pd.isna(a) or pd.isna(b):
        return False
    return (a - b) > tol

def num_lt(a, b, tol: float) -> bool:
    """NaN-safe: True when a falls below b by more than tol (NaN -> False)."""
    return num_gt(b, a, tol)

def parse_dates(series: pd.Series) -> pd.Series:
    return pd.to_datetime(series, errors="coerce")

def is_blank_cell(value) -> bool:
    return pd.isna(value) or str(value).strip() == ""

def safe_join(values) -> str:
    """Join non-blank values with ' & ' (duplicates kept)."""
    cleaned = []
    for v in values:
        if pd.isna(v):
            continue
        s = str(v).strip()
        if s:
            cleaned.append(s)
    return " & ".join(cleaned)

def join_unique_text(values) -> str:
    """Join non-blank values with ' & ', keeping first occurrence of each."""
    unique = []
    seen = set()
    for v in values:
        if pd.isna(v):
            continue
        s = str(v).strip()
        if not s or s in seen:
            continue
        seen.add(s)
        unique.append(s)
    return " & ".join(unique)

def payments_by_reference(refs, amounts, qtys=None) -> Tuple[str, str]:
    """Aggregate matched HASP payment lines per reference number.

    refs and amounts are equal-length iterables taken from the same lines.
    Reference keys are deduplicated on their normalized form (whitespace
    stripped, Excel '.0' float artifact removed) so '5100123456.0' and
    '5100123456' collapse into one reference; amounts are summed within each
    reference bucket (NaN amounts count as 0), first-seen order preserved.

    qtys: optional equal-length quantity iterable from the same lines. When
    given, a reference whose lines contribute no quantity is not part of the
    shipment being invoiced (a fee/adjustment/other-invoice line) and is
    excluded — unless no reference carries quantity at all, in which case all
    are kept. Blank-reference lines without quantity are likewise ignored.

    Returns (refs_text, amounts_text), both ' & '-joined:
      - refs_text: the distinct non-blank normalized references.
      - amounts_text: one summed amount per reference, aligned 1:1 with
        refs_text — or '' when a per-reference split is not warranted
        (fewer than two distinct references, or blank-reference lines mixed
        in, which would misalign amounts against the displayed references).
        Callers fall back to the single summed total when it is '', so when
        the quantity filter excluded a reference the split is kept even for
        a single survivor (the summed total would re-include the excluded
        amounts).
    """
    keys = []
    sums = {}
    qty_sums = {}
    has_blank_ref = False
    qty_list = None if qtys is None else [to_num(q) for q in qtys]
    for i, (r, a) in enumerate(zip(refs, amounts)):
        q = qty_list[i] if qty_list is not None else np.nan
        key = "" if pd.isna(r) else strip_excel_float_suffix(str(r).strip())
        if not key:
            if qty_list is None or (not pd.isna(q) and abs(q) > QTY_TOL):
                has_blank_ref = True
            continue
        if key not in sums:
            keys.append(key)
            sums[key] = 0.0
            qty_sums[key] = 0.0
        amt = to_num(a)
        if not pd.isna(amt):
            sums[key] += amt
        if not pd.isna(q):
            qty_sums[key] += q
    dropped = False
    if qty_list is not None:
        carrying = [k for k in keys if abs(qty_sums[k]) > QTY_TOL]
        if carrying and len(carrying) < len(keys):
            keys = carrying
            dropped = True
    refs_text = " & ".join(keys)
    if has_blank_ref or (len(keys) < 2 and not dropped):
        return refs_text, ""
    return refs_text, " & ".join(str(sums[k]) for k in keys)

def fully_returned_references(refs, qtys, amounts, restrict_to=None) -> str:
    """References whose shipment was FULLY returned/canceled.

    A line with a positive quantity but a negative invoice amount is a
    reversal: its quantity deducts from the reference's running received
    quantity instead of adding. A reference is fully returned when it has at
    least one reversal line and its netted quantity is ~zero — partial
    returns simply net and flow through the normal rules.

    refs/qtys/amounts are equal-length iterables from the same lines.
    restrict_to (a set of normalized reference keys) limits the result to the
    matched shipment's references; None considers every reference.
    Returns the ' & '-joined normalized references, '' when none."""
    net_qty: Dict[str, float] = {}
    has_reversal: Dict[str, bool] = {}
    order = []
    for r, q, a in zip(refs, qtys, amounts):
        key = "" if pd.isna(r) else strip_excel_float_suffix(str(r).strip())
        if not key or (restrict_to is not None and key not in restrict_to):
            continue
        qn, an = to_num(q), to_num(a)
        if pd.isna(qn):
            continue
        reversal = qn > QTY_TOL and (not pd.isna(an)) and an < -AMOUNT_TOL
        if key not in net_qty:
            net_qty[key] = 0.0
            has_reversal[key] = False
            order.append(key)
        net_qty[key] += -qn if reversal else qn
        has_reversal[key] = has_reversal[key] or reversal
    return " & ".join(
        k for k in order if has_reversal[k] and abs(net_qty[k]) <= QTY_TOL
    )


def multiple_refs_same_gr_date(receipt_dates, refs) -> bool:
    """True when any single goods-receipt date among the lines carries two or
    more distinct non-blank reference numbers (undated lines form one
    bucket). Reference keys are normalized like payments_by_reference."""
    refs_by_date: Dict[Any, set] = {}
    for d, r in zip(receipt_dates, refs):
        key = "" if pd.isna(r) else strip_excel_float_suffix(str(r).strip())
        if not key:
            continue
        refs_by_date.setdefault(pd.to_datetime(d, errors="coerce"), set()).add(key)
    return any(len(ks) >= 2 for ks in refs_by_date.values())

def first_nonna(values):
    """First non-NaN value, else NaN (group-aggregation helper)."""
    for v in values:
        if not pd.isna(v):
            return v
    return np.nan

def first_nonblank_norm_text(values) -> str:
    """First value that is non-blank after norm_text, else ''. Deterministic
    representative for a group of raw spellings of the same item."""
    for v in values:
        s = norm_text(v)
        if s:
            return s
    return ""

def sole_distinct_part(values) -> str:
    """The single distinct non-blank value in the group, else '' (blank for
    zero or multiple distinct values — i.e. ambiguous)."""
    distinct = {str(x).strip() for x in pd.Series(values).fillna("") if str(x).strip()}
    return next(iter(distinct)) if len(distinct) == 1 else ""

def join_unique_dates(values) -> str:
    """Join parseable dates as unique 'mm/dd/yy' strings with ' & '."""
    unique = []
    seen = set()
    for v in values:
        if pd.isna(v):
            continue
        dt = pd.to_datetime(v, errors="coerce")
        if pd.isna(dt):
            continue
        s = dt.strftime("%m/%d/%y")
        if s in seen:
            continue
        seen.add(s)
        unique.append(s)
    return " & ".join(unique)

def has_clearing_number(value) -> bool:
    return not pd.isna(value) and str(value).strip() != "" and str(value).strip() != "Pending"

def norm_invoice_key(value) -> str:
    """Invoice key normalization shared across sources: keep only A-Z0-9."""
    s = norm_text(value)
    return re.sub(r"[^A-Z0-9]", "", s)

def invoice_match_key(value) -> str:
    """Cross-source invoice match key: drop the Excel '.0' float artifact
    first (so a numeric '12345.0' becomes '12345', not '123450'), then keep
    only A-Z0-9 so 'INV-001', 'inv 001', and 'INV001' all agree."""
    return norm_invoice_key(norm_id(value))

def is_trueish(value) -> bool:
    if pd.isna(value):
        return False
    return bool(value)

# =============================================================================
# OUTPUT FORMATTING HELPERS
# =============================================================================

def format_currency(value) -> str:
    if pd.isna(value):
        return "$0.00"
    return f"${float(value):,.2f}"


def format_currency_list(value):
    """
    Return amounts as '$x.xx & $y.yy & ...'.
    Accepts:
      - a single number,
      - a list/tuple/Series of numbers,
      - or a string with amounts separated by '&', ',', ';', or '+' (with/without $ and commas).
    """
    def _parse_one(x):
        if pd.isna(x):
            return None
        n = to_num(str(x).strip().removeprefix("$"))
        return None if pd.isna(n) else n

    if isinstance(value, (list, tuple, pd.Series)):
        values = value
    elif isinstance(value, str):
        # split strings like "1000 & 250.5 & 49.99"
        values = re.split(r"\s*(?:&|,|;|\+)\s*", value.strip())
    else:
        values = [value]

    items = [n for n in map(_parse_one, values) if n is not None]
    if not items:
        return "$0.00"
    return " & ".join(format_currency(n) for n in items)


def format_id_list(value) -> str:
    """
    Render reference/clearing numbers for output comments as plain numbers.

    Values arrive either as a single cell or as '&'-joined text
    (e.g. '5100123456.0 & 18342'); each item gets any Excel float artifact
    ('.0' suffix) stripped so IDs read as whole numbers. Returns '' when
    there is nothing to show (callers supply their own fallback text).
    """
    if pd.isna(value):
        return ""
    parts = [p.strip() for p in str(value).split("&")]
    cleaned = [strip_excel_float_suffix(p) for p in parts if p]
    return " & ".join(cleaned)


def format_qty(value) -> str:
    """Render a quantity as a plain number ('5', '2.5'); 'UNKNOWN' when missing."""
    n = to_num(value)
    return f"{n:g}" if not pd.isna(n) else "UNKNOWN"


def currency_or_unknown(value) -> str:
    """Like format_currency, but a missing value reads 'UNKNOWN' instead of $0.00."""
    n = to_num(value)
    return format_currency(n) if not pd.isna(n) else "UNKNOWN"


def po_display(row: pd.Series) -> str:
    """PO text for output comments: normalized PO, else raw, else 'UNKNOWN PO'."""
    po = row.get("PO_norm", "") or row.get("PO", "")
    s = str(po).strip()
    return s if s else "UNKNOWN PO"

# =============================================================================
# DATE PROXIMITY HELPERS (HASP receipt date vs transaction invoice date)
# =============================================================================

def days_after_invoice(receipt_date, invoice_date) -> Optional[int]:
    """Days from invoice date to receipt date, or None if either is missing."""
    rd = pd.to_datetime(receipt_date, errors="coerce")
    idt = pd.to_datetime(invoice_date, errors="coerce")
    if pd.isna(rd) or pd.isna(idt):
        return None
    return (rd - idt).days

def receipt_date_ok(receipt_date, invoice_date) -> bool:
    """Simple check: receipt on or shortly after invoice date
    (within DATE_MATCH_TOL_DAYS)."""
    d = days_after_invoice(receipt_date, invoice_date)
    return (d is not None) and (d >= 0) and (d <= DATE_MATCH_TOL_DAYS)

def pick_line_closest_to_invoice(df: pd.DataFrame, inv_dt) -> pd.DataFrame:
    """
    Choose the row with receipt date closest (but not before) to the invoice
    date, within tolerance. Fallbacks: earliest receipt after invoice; else
    first row. Returns a one-row DataFrame.
    """
    if df.empty:
        return df

    receipt_dt = (
        df["_receipt_dt"] if "_receipt_dt" in df.columns
        else pd.to_datetime(df["Receipt Date"], errors="coerce")
    )
    inv_dt_parsed = pd.to_datetime(inv_dt, errors="coerce")
    if pd.isna(inv_dt_parsed):
        return df.iloc[[0]]
    offsets = (receipt_dt - inv_dt_parsed).dt.days.astype("float")

    # Prefer rows within tolerance (closest offset to 0); else the earliest
    # receipt after the invoice; else the first row.
    within_tol = offsets.between(0, DATE_MATCH_TOL_DAYS)
    if within_tol.any():
        return df.loc[[offsets[within_tol].idxmin()]]
    after = offsets >= 0
    if after.any():
        return df.loc[[offsets[after].idxmin()]]
    return df.iloc[[0]]

# =============================================================================
# ME2N (SAP PURCHASING EXPORT) HELPERS
# =============================================================================
def poh_cell_is_populated(value: Any) -> bool:
    """
    me2n exports sometimes embed a tiny bar chart image in the POH cell.
    Treat any non-empty cell (string after strip) as 'populated'. If text extraction
    failed, we will also infer POH as populated when Document Date exists
    or when delivery/invoice movement quantities are present.
    """
    if pd.isna(value):
        return False
    s = str(value).strip()
    return bool(s)

def normalize_sap_price(net_price: float, price_unit: float) -> float:
    """
    SAP Net Price is typically expressed per Price Unit (e.g., per 100). Normalize to per-1.
    """
    if pd.isna(net_price):
        return np.nan
    pu = to_num(price_unit)
    if pd.isna(pu) or pu == 0:
        return float(net_price)
    return float(net_price) / float(pu)

# =============================================================================
# DATA ACCESS LAYER — Excel loaders (Transactions, HASP, me2n, Contract)
# To move to a SQL database, replace only these load_* functions with
# queries that return DataFrames with the schemas in their docstrings.
# =============================================================================
def validate_po_from_excel_rule(raw_row: pd.Series) -> str:
    """
    Port of the workbook's PO-validity formula:
      - blank row (columns D..V all empty) -> ''
      - PO must be 10 chars, first char 'A' or a digit, remaining 9 digits.
    """
    d_idx = col_letter_to_index("D")
    v_idx = col_letter_to_index("V")
    d_to_v = raw_row.iloc[d_idx : v_idx + 1]
    if all(is_blank_cell(value) for value in d_to_v):
        return ""
    po_value = raw_row.iloc[col_letter_to_index(TX_COLUMNS["PO"])]
    po = norm_text(po_value)  # lightweight normalization; full normalization later
    return "Valid" if re.fullmatch(r"[A0-9]\d{9}", po) else "Invalid"


def load_transaction_sheet(xl: pd.ExcelFile, tx_sheet: Optional[str]) -> Tuple[pd.DataFrame, pd.DataFrame, str]:
    """Load the client transaction sheet and add normalized lookup columns.

    Returns (normalized df, raw df, resolved sheet name).

    A SQL replacement must return the same normalized df with columns:
      PO, Invoice No, Invoice Date / Due Date (datetime), Part Number,
      Qty / Unit Price / Total Invoice / AR Balance (float), UOM,
      _source_row (source row number), PO Raw, PO Raw Text, PO Validity,
      PO_norm (PO text minus Excel '.0'), PO_norm10 (left 10 chars,
      separators stripped — used for SAP lookups), Part_norm,
      Part_raw_text, UOM_norm, InvoiceNo_norm, InvoiceKey_norm
      (invoice_match_key — used for FBL1N lookups),
      PO Normalization Changed (bool),
      Duplicate PO Rows / Duplicate PO Combined Qty / Duplicate PO
      Combined Total (per-(PO_norm, Part_norm) sibling-row aggregates —
      detect orders split across multiple client rows).
    """
    if tx_sheet is None:
        # Skip the other known data sheets that may live in the same workbook.
        reserved = {"HASP", "ME2N", "FBL1N"}
        candidates = [s for s in xl.sheet_names if s.strip().upper() not in reserved]
        if not candidates:
            raise ValueError("Could not find a transaction sheet. Pass --tx-sheet.")
        tx_sheet = candidates[0]
    raw = pd.read_excel(xl, sheet_name=tx_sheet, header=0, engine="openpyxl")

    out = columns_by_letter(raw, TX_COLUMNS)
    out["_source_row"] = raw.index + 2

    # Clean Part Number: keep only text before the first colon.
    # Preserves NaN; leaves non-string values as-is.
    out["Part Number"] = out["Part Number"].map(
        lambda x: x.split(":", 1)[0].strip() if isinstance(x, str) else x
    )

    out["PO Raw"] = out["PO"]
    out["PO Raw Text"] = out["PO"].map(norm_text)
    out["PO Validity"] = raw.apply(validate_po_from_excel_rule, axis=1)

    out["Invoice Date"] = parse_dates(out["Invoice Date"])
    out["Due Date"] = parse_dates(out["Due Date"])
    for col in ["Qty", "Unit Price", "Total Invoice", "AR Balance"]:
        out[col] = out[col].map(to_num)

    # Two PO normalizations: full text minus Excel '.0' artifact, and the
    # stricter left-10 form used for SAP lookups.
    out["PO_norm"] = out["PO"].map(norm_id)
    out["PO_norm10"] = out["PO"].map(norm_po)

    out["Part_norm"] = out["Part Number"].map(norm_part)
    out["Part_raw_text"] = out["Part Number"].map(norm_text)

    out["UOM_norm"] = out["UOM"].map(norm_text)
    out["InvoiceNo_norm"] = out["Invoice No"].map(norm_text)
    out["InvoiceKey_norm"] = out["Invoice No"].map(invoice_match_key)

    out["PO Normalization Changed"] = out["PO Raw Text"] != out["PO_norm"]

    # Sibling-row aggregates per (PO_norm, Part_norm): the same order is
    # sometimes split across multiple client rows that together tie to one
    # HASP order. skipna=False so a NaN qty/total poisons the group sum and
    # the split-order exception in categorize_row never fires on partial
    # data (num_equal treats NaN as not-equal).
    grp = out.groupby(["PO_norm", "Part_norm"], sort=False)
    out["Duplicate PO Rows"] = grp["Qty"].transform("size")
    out["Duplicate PO Combined Qty"] = grp["Qty"].transform(lambda s: s.sum(skipna=False))
    out["Duplicate PO Combined Total"] = grp["Total Invoice"].transform(lambda s: s.sum(skipna=False))
    # Blank keys would cluster unrelated rows into one bogus group.
    blank = (out["PO_norm"] == "") | (out["Part_norm"] == "")
    out.loc[blank, "Duplicate PO Rows"] = 1
    out.loc[blank, "Duplicate PO Combined Qty"] = out.loc[blank, "Qty"]
    out.loc[blank, "Duplicate PO Combined Total"] = out.loc[blank, "Total Invoice"]
    return out, raw, tx_sheet


def load_hasp_sheet(xl: pd.ExcelFile, hasp_sheet: str = "HASP") -> pd.DataFrame:
    """Load the HASP sheet and add normalized lookup columns.

    A SQL replacement must return a DataFrame with columns:
      PO, Part Number, Qty / Unit Price / Invoice Amount (float), UOM,
      Reference Number, Clearing Number,
      Est. Paymt. Date / Paid Date / Receipt Date (datetime),
      _hasp_row (source row number), PO Raw, PO Raw Text,
      PO_norm, Part_norm, UOM_norm, Reference Number_norm,
      Clearing Number_norm (minus Excel '.0'),
      PO Normalization Changed (bool).
    """
    raw = pd.read_excel(xl, sheet_name=hasp_sheet, header=0, engine="openpyxl")

    out = columns_by_letter(raw, HASP_COLUMNS)
    out["_hasp_row"] = raw.index + 2
    out["PO Raw"] = out["PO"]
    out["PO Raw Text"] = out["PO"].map(norm_text)

    out["Receipt Date"] = parse_dates(out["Receipt Date"])
    out["Paid Date"] = parse_dates(out["Paid Date"])
    out["Est. Paymt. Date"] = parse_dates(out["Est. Paymt. Date"])
    for col in ["Qty", "Unit Price", "Invoice Amount"]:
        out[col] = out[col].map(to_num)

    out["PO_norm"] = out["PO"].map(norm_id)
    out["Part_norm"] = out["Part Number"].map(norm_part)
    out["UOM_norm"] = out["UOM"].map(norm_text)
    out["Reference Number_norm"] = out["Reference Number"].map(norm_text)
    out["Clearing Number_norm"] = out["Clearing Number"].map(norm_id)

    out["PO Normalization Changed"] = out["PO Raw Text"] != out["PO_norm"]

    return out


def load_me2n_sheet(me2n_file: Optional[str], me2n_sheet: Optional[str]) -> Optional[pd.DataFrame]:
    """
    Load a SAP me2n export. Columns are picked per ME2N_COLUMNS by
    (case-insensitive) header name rather than position, with partial-name
    fallback, since SAP export layouts vary.

    A SQL replacement must return the ME2N_COLUMNS columns plus the
    normalized ones:
      PO_norm (left-10 PO), Material_norm, Material_part_norm,
      ShortText_norm, POH_raw, POH_populated (bool),
      Deletion Indicator_norm, Item Category_norm, Release indicator_norm,
      Release Strategy_norm, SAP Net Price Normalized (net price per unit),
      with dates parsed and quantities numeric.
    """
    if not me2n_file:
        return None
    xl = pd.ExcelFile(me2n_file, engine="openpyxl")
    if me2n_sheet is None:
        me2n_sheet = xl.sheet_names[0]
    raw = pd.read_excel(xl, sheet_name=me2n_sheet, header=0, engine="openpyxl")

    def pick(colname: str) -> pd.Series:
        # exact (normalized) header match first
        for c in raw.columns:
            if norm_text(c) == norm_text(colname):
                return raw[c]
        # fallback: try partials
        for c in raw.columns:
            if norm_text(colname) in norm_text(c):
                return raw[c]
        return pd.Series([np.nan] * len(raw))

    out = pd.DataFrame({name: pick(header) for name, header in ME2N_COLUMNS.items()})
    # Normalize
    out["PO_norm"] = out["Purchasing Document"].map(norm_po)
    out["Material_norm"] = out["Material"].map(norm_text)
    out["Material_part_norm"] = out["Material"].map(norm_part)  # remove '-', '/', spaces; uppercase
    out["ShortText_norm"] = out["Short Text"].map(norm_text)
    out["POH_raw"] = out["POH"]
    out["POH_populated"] = out["POH"].map(poh_cell_is_populated)
    out["Document Date"] = parse_dates(out["Document Date"])
    out["Delivery Date"] = parse_dates(out["Delivery Date"])
    for col in ["Order Quantity", "Still to be delivered (qty)", "Still to be invoiced (qty)",
                "Still to be invoiced (val.)", "Net price", "Price Unit"]:
        out[col] = out[col].map(to_num)
    out["Deletion Indicator_norm"] = out["Deletion Indicator"].map(norm_text)
    out["Item Category_norm"] = out["Item Category"].map(norm_text)
    out["Release indicator_norm"] = out["Release indicator"].map(norm_text)
    out["Release Strategy_norm"] = out["Release Strategy"].map(norm_text)
    out["SAP Net Price Normalized"] = out.apply(
        lambda r: normalize_sap_price(r.get("Net price"), r.get("Price Unit")), axis=1
    )
    return out


def load_contract_pricing(contract_file: Optional[str], contract_sheet: Optional[str]) -> Optional[pd.DataFrame]:
    """Load the optional contract pricing workbook and normalize part keys.

    A SQL replacement must return a DataFrame with columns:
      Part Number, Contract (str, '' when missing),
      Contract Price 2025 / 2024 / 2023 (float),
      Contract Price 2025/2024/2023 Raw (original cell, preserves text
      values like NOVATED or RFQ that to_num would erase),
      Part_raw_text (norm_text of part; blank-part rows dropped),
      Part_norm (norm_part of part).
    """
    if not contract_file:
        return None
    xl = pd.ExcelFile(contract_file, engine="openpyxl")
    if contract_sheet is None:
        contract_sheet = xl.sheet_names[0]
    raw = pd.read_excel(xl, sheet_name=contract_sheet, header=0, engine="openpyxl")

    out = columns_by_letter(raw, CONTRACT_COLUMNS)

    out["Part_raw_text"] = out["Part Number"].map(norm_text)
    out["Part_norm"] = out["Part Number"].map(norm_part)
    if "Contract" in out.columns:
        out["Contract"] = out["Contract"].map(lambda x: "" if pd.isna(x) else str(x).strip())
    for c in ["Contract Price 2025", "Contract Price 2024", "Contract Price 2023"]:
        out[f"{c} Raw"] = out[c]  # keep text values like NOVATED / RFQ
        out[c] = out[c].map(to_num)

    out = out[~out["Part_raw_text"].eq("")].copy()
    return out

# =============================================================================
# LOOKUP INDEXES (built once from the loaded data)
# =============================================================================

def prepare_hasp_indexes(hasp: pd.DataFrame, relevant_pos: Optional[set] = None) -> dict:
    """Build the HASP lookup structures used by match_transaction:
      - po_set_norm / po_set_raw_text: PO existence sets
      - grp_po_part: aggregate row per (PO_norm, Part_norm) key
      - grp_po_only: aggregate row per PO_norm key (fallback)
      - hasp_lines_by_po_part: raw line groups for subset matching

    Both group levels also carry the matched HASP material (hasp_part_norm /
    hasp_part_raw_text) so contract pricing can be looked up from HASP.

    relevant_pos: when given, the aggregates and line map cover only those
    normalized POs — they are the only keys ever looked up, so skipping the
    rest of the HASP sheet changes nothing but the build time. The PO
    existence sets always cover the full sheet.
    """
    po_set_norm = set(hasp["PO_norm"].dropna().astype(str))
    po_set_raw_text = set(hasp["PO Raw Text"].dropna().astype(str))

    if relevant_pos is not None:
        hasp = hasp[hasp["PO_norm"].isin(relevant_pos)]

    # Signed quantity: reversal lines (positive qty, NEGATIVE invoice amount
    # = shipment returned/canceled) deduct their quantity from the running
    # received qty instead of adding it. All qty totals and the line-level
    # matching quantities below net reversals this way.
    _qty_num = pd.to_numeric(hasp["Qty"], errors="coerce")
    _amt_num = pd.to_numeric(hasp["Invoice Amount"], errors="coerce")
    signed_qty = _qty_num.mask((_qty_num > QTY_TOL) & (_amt_num < -AMOUNT_TOL), -_qty_num)
    hasp = hasp.assign(_qty_signed=signed_qty)

    # Aggregations shared by both key levels (PO+Part and PO-only).
    common_aggs = dict(
        hasp_qty_total=("_qty_signed", "sum"),
        hasp_invoice_amount=("Invoice Amount", "sum"),
        hasp_receipt_date=("Receipt Date", "max"),
        hasp_line_count=("PO_norm", "size"),
        matched_hasp_rows=("_hasp_row", safe_join),
        matched_hasp_raw_pos=("PO Raw", safe_join),
        matched_hasp_norm_pos=("PO_norm", safe_join),
        normalization_recovered_po_match=("PO Normalization Changed", "any"),
        hasp_paid_dates=("Paid Date", join_unique_dates),
        hasp_est_payment_dates=("Est. Paymt. Date", join_unique_dates),
        hasp_clearing_numbers=("Clearing Number_norm", join_unique_text),
        hasp_part_raw_text=("Part Number", first_nonblank_norm_text),
    )

    grp_po_part = (
        hasp.groupby(["PO_norm", "Part_norm"], dropna=False)
        .agg(
            hasp_unit_price=("Unit Price", first_nonna),
            hasp_uoms=("UOM_norm", lambda s: "&".join(sorted(s.dropna().astype(str)))),
            **common_aggs,
        )
        .reset_index()
    )

    grp_po_only = (
        hasp.groupby(["PO_norm"], dropna=False)
        .agg(
            hasp_blank_part_all=("Part_norm", lambda s: all((not str(x).strip()) for x in s.fillna(""))),
            hasp_distinct_part_count=("Part_norm", lambda s: len({str(x).strip() for x in s.fillna("") if str(x).strip()})),
            hasp_part_norm=("Part_norm", sole_distinct_part),
            **common_aggs,
        )
        .reset_index()
    )

    # Per-key extras that named aggs can't express (max same-date qty spans
    # an extra groupby level; the reference aggregates span multiple
    # columns): computed per key level and merged into the aggregate frames.
    def _ref_aggregates(df: pd.DataFrame) -> pd.Series:
        refs_text, amounts_text = payments_by_reference(df["Reference Number"], df["Invoice Amount"], df["Qty"])
        return pd.Series({
            "hasp_reference_numbers": refs_text,
            "hasp_payment_amounts": amounts_text,
            "hasp_reversal_refs": fully_returned_references(
                df["Reference Number"], df["Qty"], df["Invoice Amount"]
            ),
            "hasp_multi_ref_same_gr_date": multiple_refs_same_gr_date(
                df["Receipt Date"], df["Reference Number"]
            ),
        })

    ref_cols = ["hasp_reference_numbers", "hasp_payment_amounts", "hasp_reversal_refs"]
    merged_levels = []
    for keys, grp in ((["PO_norm", "Part_norm"], grp_po_part), (["PO_norm"], grp_po_only)):
        # Max qty received on any single receipt date per group (undated
        # lines form one bucket).
        per_date = (
            hasp.groupby(keys + ["Receipt Date"], dropna=False)["_qty_signed"].sum()
            .groupby(level=keys).max()
            .rename("hasp_max_same_date_qty").reset_index()
        )
        per_ref = (
            hasp.groupby(keys, dropna=False)[["Reference Number", "Invoice Amount", "Receipt Date", "Qty"]]
            .apply(_ref_aggregates).reset_index()
        )
        grp = grp.merge(per_date, on=keys, how="left").merge(per_ref, on=keys, how="left")
        grp[ref_cols] = grp[ref_cols].fillna("")
        grp["hasp_multi_ref_same_gr_date"] = grp["hasp_multi_ref_same_gr_date"].fillna(False).astype(bool)
        merged_levels.append(grp)
    grp_po_part, grp_po_only = merged_levels

    # Build raw line map for per-line matching by (PO_norm, Part_norm).
    # Receipt dates are parsed once here (vectorized) so the per-row subset
    # matching never re-parses them.
    cols_keep = [
        "PO_norm", "PO Raw",
        "Part_norm", "Part Number",
        "Qty", "Unit Price", "Invoice Amount",
        "Receipt Date", "Paid Date", "Est. Paymt. Date", "Clearing Number", "Reference Number",
        "_hasp_row",
    ]
    lines = hasp[cols_keep].copy()
    lines["_receipt_dt"] = pd.to_datetime(lines["Receipt Date"], errors="coerce")
    lines["_qty_f"] = hasp["_qty_signed"]
    hasp_lines_by_po_part = dict(iter(lines.groupby(["PO_norm", "Part_norm"], dropna=False)))
    hasp_lines_by_po = dict(iter(lines.groupby("PO_norm", dropna=False)))

    # Group keys are unique, so the aggregate frames collapse to one row per
    # key — keyed dicts make the per-transaction candidate lookup O(1).
    return {
        "po_set_norm": po_set_norm,
        "po_set_raw_text": po_set_raw_text,
        "grp_po_part": {
            (r["PO_norm"], r["Part_norm"]): r for _, r in grp_po_part.iterrows()
        },
        "grp_po_only": {r["PO_norm"]: r for _, r in grp_po_only.iterrows()},
        "hasp_lines_by_po_part": hasp_lines_by_po_part,
        "hasp_lines_by_po": hasp_lines_by_po,
    }


def prepare_me2n_indexes(me2n: Optional[pd.DataFrame]) -> Optional[pd.DataFrame]:
    """Aggregate me2n lines per PO (line counts, blank-material flags,
    open qty/value totals, price lists, indicator strings)."""
    if me2n is None or me2n.empty:
        return None

    grouped = (
        me2n.groupby("PO_norm", dropna=False)
        .agg(
            sap_line_count=("PO_norm", "size"),
            sap_blank_material_all=("Material_norm", lambda s: all(str(x).strip() == "" for x in s.fillna(""))),
            sap_distinct_material_count=("Material_norm", lambda s: len({str(x).strip() for x in s.fillna("") if str(x).strip()})),
            sap_poh_populated=("POH_populated", "any"),
            sap_has_document_date=("Document Date", lambda s: s.notna().any()),
            sap_tbd_qty_total=("Still to be delivered (qty)", "sum"),
            sap_tbi_qty_total=("Still to be invoiced (qty)", "sum"),
            sap_tbi_val_total=("Still to be invoiced (val.)", "sum"),
            sap_net_price_list=("SAP Net Price Normalized", lambda s: [float(x) for x in s.dropna().tolist()]),
            sap_release_indicators=("Release indicator_norm", join_unique_text),
            sap_release_strategies=("Release Strategy_norm", join_unique_text),
            sap_deletion_indicators=("Deletion Indicator_norm", join_unique_text),
        )
        .reset_index()
    )
    # If POH text extraction failed, infer from Document Date or movement quantities
    grouped["sap_poh_populated"] = (
        grouped["sap_poh_populated"] | grouped["sap_has_document_date"]
        | grouped["sap_tbd_qty_total"].notna() | grouped["sap_tbi_qty_total"].notna()
    )
    return grouped


def prepare_contract_indexes(contract_df: Optional[pd.DataFrame]) -> Optional[Dict[str, pd.DataFrame]]:
    """Build contract lookups keyed by raw part text (preferred) and by
    normalized part (fallback). Returns {"by_raw": df, "by_norm": df}."""
    if contract_df is None or contract_df.empty:
        return None

    def unique_prices(values) -> str:
        nums, seen = [], set()
        for v in values:
            if pd.isna(v):
                continue
            n = round(float(v), 4)
            if n in seen:
                continue
            seen.add(n)
            nums.append(n)
        return " & ".join(f"{n}".rstrip("0").rstrip(".") for n in nums)

    def first_nonnumeric_text(values) -> str:
        # First non-blank raw cell that is genuine text (e.g. NOVATED, RFQ),
        # i.e. not parseable as a number.
        for v in values:
            s = norm_text(v)
            if s and pd.isna(to_num(v)):
                return s
        return ""

    def agg_group(df: pd.DataFrame, key_col: str) -> pd.DataFrame:
        grouped = (
            df.groupby(key_col, dropna=False)
            .agg(
                Contracts=("Contract", join_unique_text) if "Contract" in df.columns else (key_col, lambda s: ""),
                Contract_Line_Count=(key_col, "size"),
                **{
                    "Contract Price 2025": ("Contract Price 2025", first_nonna),
                    "Contract Price 2024": ("Contract Price 2024", first_nonna),
                    "Contract Price 2023": ("Contract Price 2023", first_nonna),
                    "Contract Price 2025 Text": ("Contract Price 2025 Raw", first_nonnumeric_text),
                    "Contract Price 2024 Text": ("Contract Price 2024 Raw", first_nonnumeric_text),
                    "Contract Price 2023 Text": ("Contract Price 2023 Raw", first_nonnumeric_text),
                },
            )
            .reset_index()
        )

        # Build price list + readable price string for this grouped index
        def collect_price_list(row):
            vals = [
                row.get("Contract Price 2025"),
                row.get("Contract Price 2024"),
                row.get("Contract Price 2023"),
            ]
            return [float(v) for v in vals if pd.notna(v)]

        grouped["Contract_Price_List"] = grouped.apply(collect_price_list, axis=1)
        grouped["Contract_Prices"] = grouped["Contract_Price_List"].apply(unique_prices)
        return grouped

    # Drop blank keys so blank/NaN merge keys can never join (e.g. a part
    # like '-' normalizes to '' under norm_part).
    df_raw = contract_df[contract_df["Part_raw_text"].astype(str).str.strip().ne("")]
    df_norm = contract_df[contract_df["Part_norm"].astype(str).str.strip().ne("")]
    idx_raw = agg_group(df_raw, "Part_raw_text")
    idx_norm = agg_group(df_norm, "Part_norm")

    return {"by_raw": idx_raw, "by_norm": idx_norm}

# =============================================================================
# TRANSACTION -> HASP MATCHING
# =============================================================================

def build_line_subset_result(sel_df: pd.DataFrame, base_reason: str,
                             row: pd.Series, norm_recovered_only: bool,
                             match_type: str = MATCH_PO_PART,
                             all_lines_df: Optional[pd.DataFrame] = None) -> MatchResult:
    """Build a MatchResult by aggregating the selected subset of HASP lines.
    sel_df columns are guaranteed by prepare_hasp_indexes' line map.

    match_type=MATCH_PO_ONLY marks a subset chosen from the whole PO's lines
    (part-level match failed): the HASP unit price is not comparable to the
    input part there, so price fields follow the PO-only conventions.

    all_lines_df: the full line pool the subset was chosen from — reversal
    lines (positive qty, negative amount) under the matched references are
    netted there even when the subset itself excluded them."""
    qty = row.get("Qty")
    price = row.get("Unit Price")
    total = row.get("Total Invoice")

    sel_refs = {
        strip_excel_float_suffix(str(r).strip())
        for r in sel_df["Reference Number"]
        if not pd.isna(r) and str(r).strip()
    }
    reversal_pool = all_lines_df if all_lines_df is not None else sel_df
    reversal_refs = fully_returned_references(
        reversal_pool["Reference Number"], reversal_pool["Qty"],
        reversal_pool["Invoice Amount"], restrict_to=sel_refs,
    )

    qty_sum = float(sel_df["_qty_f"].sum())  # signed: reversal lines deduct
    unit_price = first_nonna(sel_df["Unit Price"])
    inv_amt_sum = float(sel_df["Invoice Amount"].sum())
    receipt_date = sel_df["_receipt_dt"].max()

    ref_numbers, payment_amounts = payments_by_reference(
        sel_df["Reference Number"], sel_df["Invoice Amount"], sel_df["Qty"]
    )

    max_same_date_qty = (
        sel_df.groupby(sel_df["_receipt_dt"], dropna=False)["_qty_f"]
        .sum().max()
    )

    recovered_local = bool(
        norm_recovered_only or bool(row.get("PO Normalization Changed", False))
    )

    reason_local = base_reason
    if recovered_local:
        reason_local += " PO normalization likely recovered at least one match that raw text would have missed."

    if match_type == MATCH_PO_ONLY:
        # Part-level match failed: the subset's unit price is not comparable
        # to the input part; material only carried when unambiguous.
        distinct_parts = {str(x).strip() for x in sel_df["Part_norm"].fillna("") if str(x).strip()}
        po_only_part = sole_distinct_part(sel_df["Part_norm"])
        price_fields = dict(
            hasp_unit_price=np.nan,
            price_match=None,
            hasp_blank_part_all=not distinct_parts,
            hasp_distinct_part_count=len(distinct_parts),
            hasp_part_norm=po_only_part,
            hasp_part_raw_text=first_nonblank_norm_text(sel_df["Part Number"]) if po_only_part else "",
            details=f"PO-only match using a subset of HASP lines (count={int(len(sel_df))}); part-level match failed.",
        )
    else:
        price_fields = dict(
            hasp_unit_price=unit_price,
            price_match=num_equal(price, unit_price, PRICE_TOL),
            # All lines in sel_df share one (PO_norm, Part_norm) key by construction
            hasp_part_norm=str(sel_df["Part_norm"].iloc[0] or ""),
            hasp_part_raw_text=first_nonblank_norm_text(sel_df["Part Number"]),
            details=f"Matched on normalized PO + Part using a subset of HASP lines (count={int(len(sel_df))}).",
        )

    return MatchResult(
        found=True,
        match_type=match_type,
        po_found=True,
        candidate_count=int(len(sel_df)),
        hasp_qty_total=qty_sum,
        hasp_invoice_amount=inv_amt_sum,
        hasp_receipt_date=receipt_date,
        qty_match=num_equal(qty, qty_sum, QTY_TOL),
        amount_match=num_equal(total, inv_amt_sum, AMOUNT_TOL),
        match_reason=reason_local,
        matched_hasp_rows=safe_join(sel_df["_hasp_row"]),
        matched_hasp_raw_pos=safe_join(sel_df["PO Raw"]),
        matched_hasp_norm_pos=safe_join(sel_df["PO_norm"]),
        normalization_recovered_po_match=recovered_local,
        hasp_reference_numbers=ref_numbers,
        hasp_payment_amounts=payment_amounts,
        hasp_reversal_refs=reversal_refs,
        hasp_paid_dates=join_unique_dates(sel_df["Paid Date"]),
        hasp_est_payment_dates=join_unique_dates(sel_df["Est. Paymt. Date"]),
        hasp_clearing_numbers=join_unique_text(sel_df["Clearing Number"]),
        hasp_line_count=int(len(sel_df)),
        hasp_max_same_date_qty=max_same_date_qty,
        hasp_multi_ref_same_gr_date=multiple_refs_same_gr_date(
            sel_df["Receipt Date"], sel_df["Reference Number"]
        ),
        **price_fields,
    )


def find_line_subset_match(lines_df: pd.DataFrame, qty, inv_dt) -> Tuple[Optional[pd.DataFrame], str]:
    """
    Subset-aware matching within a (PO, Part) group of HASP lines:
      1. a single line with exact qty (chosen by receipt-date proximity), else
      2. a two-line combination whose qty sum equals the transaction qty
         (only attempted for small groups, to keep it fast), else
      3. a single line with exact qty received BEFORE the invoice date
         (delivered before invoiced — exact qty on the matched part only).
    Attempts 1 and 2 only consider receipts on/after the invoice date.
    Returns (selected lines, reason) or (None, "") when no subset matches.
    """
    df = lines_df

    # Optional filter: only consider receipts on/after the invoice date
    # (_receipt_dt is parsed once in prepare_hasp_indexes)
    if pd.notna(inv_dt):
        df = df[df["_receipt_dt"] >= inv_dt]

    # 1) SINGLE-LINE exact qty match (choose by receipt date proximity);
    # NaN on either side never matches, mirroring num_equal.
    qty_n = to_num(qty)
    if pd.isna(qty_n):
        single_exact = df.iloc[0:0]
    else:
        single_exact = df[(df["_qty_f"] - float(qty_n)).abs() <= QTY_TOL]
    if not single_exact.empty:
        chosen = pick_line_closest_to_invoice(single_exact, inv_dt)
        return chosen, "Matched on normalized PO + Part using single HASP line with exact Qty."

    # 2) TWO-LINE combination whose qty sum equals the transaction qty
    n = len(df)
    if n <= MAX_LINES_FOR_PAIR_SEARCH:
        q_list = df["_qty_f"].tolist()
        idx_list = df.index.tolist()
        best_pair = None
        best_pair_score = float("-inf")

        # score: each line whose receipt date is near the invoice date adds 1
        for i in range(n):
            for j in range(i + 1, n):
                qsum = float(q_list[i] + q_list[j])
                if num_equal(qsum, qty, QTY_TOL):
                    rd_i = df.loc[idx_list[i], "Receipt Date"]
                    rd_j = df.loc[idx_list[j], "Receipt Date"]
                    score = 0.0
                    if receipt_date_ok(rd_i, inv_dt):
                        score += 1.0
                    if receipt_date_ok(rd_j, inv_dt):
                        score += 1.0
                    if score > best_pair_score:
                        best_pair_score = score
                        best_pair = [idx_list[i], idx_list[j]]
            # early exit once we found a perfect (2.0) score
            if best_pair and best_pair_score >= 2.0:
                break

        if best_pair:
            return (
                df.loc[best_pair],
                "Matched on normalized PO + Part using two HASP lines whose Qty sum equals the transaction Qty.",
            )

    # 3) DELIVERED BEFORE INVOICED (last resort): the date filter above
    # excluded receipts before the invoice date, but a PO can be delivered
    # before it is invoiced. Accept one of those lines only on the strictest
    # evidence — a single line with the exact invoice qty. Lines with no
    # receipt date stay excluded (an unknown date is not evidence of early
    # delivery); among several candidates the latest receipt (closest to the
    # invoice date) wins.
    if pd.notna(inv_dt) and not pd.isna(qty_n):
        earlier = lines_df[lines_df["_receipt_dt"] < inv_dt]
        exact = earlier[(earlier["_qty_f"] - float(qty_n)).abs() <= QTY_TOL]
        if not exact.empty:
            chosen = exact.loc[[exact["_receipt_dt"].idxmax()]]
            return chosen, (
                "Matched on normalized PO + Part using a single HASP line with exact Qty "
                "received before the invoice date (delivered before invoiced)."
            )

    return None, ""


def expand_subset_with_same_reference_lines(sel_df: pd.DataFrame, reason: str,
                                            po_lines: Optional[pd.DataFrame],
                                            row: pd.Series) -> Tuple[pd.DataFrame, str]:
    """The transaction's qty x unit price sometimes differs from its invoiced
    total (freight/fees embedded in the total). That is fine when the unit
    price lines up and the amount paid under the matched reference — the
    matched line plus other lines sharing its reference anywhere on the PO —
    equals the invoiced total: those same-reference lines are pulled into the
    match so amounts, payment coverage, and comments compare against what was
    actually paid. Otherwise (any condition failing) the subset is returned
    unchanged. The original lines stay first so part/price fields remain
    anchored to the matched line."""
    qty_n = to_num(row.get("Qty"))
    price_n = to_num(row.get("Unit Price"))
    total_n = to_num(row.get("Total Invoice"))
    if po_lines is None or pd.isna(qty_n) or pd.isna(price_n) or pd.isna(total_n):
        return sel_df, reason
    # Only the embedded-fee shape: the invoiced total is NOT qty x price ...
    if num_equal(qty_n * price_n, total_n, AMOUNT_TOL):
        return sel_df, reason
    # ... the unit price agrees with the matched line ...
    if not num_equal(price_n, first_nonna(sel_df["Unit Price"]), PRICE_TOL):
        return sel_df, reason
    # ... and the plain subset amount does not already tie out.
    if num_equal(total_n, float(sel_df["Invoice Amount"].sum()), AMOUNT_TOL):
        return sel_df, reason

    sel_refs = {
        strip_excel_float_suffix(str(r).strip())
        for r in sel_df["Reference Number"]
        if not pd.isna(r) and str(r).strip()
    }
    if not sel_refs:
        return sel_df, reason
    ref_keys = po_lines["Reference Number"].map(
        lambda r: "" if pd.isna(r) else strip_excel_float_suffix(str(r).strip())
    )
    extras = po_lines[ref_keys.isin(sel_refs) & ~po_lines.index.isin(sel_df.index)]
    if extras.empty:
        return sel_df, reason
    expanded = pd.concat([sel_df, extras])
    # The reference's lines must cover the invoiced total exactly and leave
    # the (reversal-netted) quantity untouched.
    if not num_equal(total_n, float(expanded["Invoice Amount"].sum()), AMOUNT_TOL):
        return sel_df, reason
    if not num_equal(qty_n, float(expanded["_qty_f"].sum()), QTY_TOL):
        return sel_df, reason
    return expanded, reason + (
        " Invoiced total exceeds qty x unit price; lines sharing the matched reference "
        "cover the total exactly and were included in the match."
    )


def find_po_only_reference_match(lines_df: pd.DataFrame, qty, inv_dt) -> Tuple[Optional[pd.DataFrame], str]:
    """
    Reference-level shipment matching for PO-only fallbacks: the whole-PO
    aggregate spans every shipment on the PO (often far beyond the
    DATE_MATCH_TOL_DAYS receipt window), so its qty total fails the
    comparison even when one shipment is the obvious match. A shipment can
    usually be identified by a single GR/reference: pick the reference whose
    lines sum to the exact invoice qty. Among several candidates, one with a
    receipt on/shortly after the invoice date wins.
    Returns (selected lines, reason) or (None, "").
    """
    qty_n = to_num(qty)
    if pd.isna(qty_n):
        return None, ""
    ref_keys = lines_df["Reference Number"].map(
        lambda r: "" if pd.isna(r) else strip_excel_float_suffix(str(r).strip())
    )
    groups = [
        sub for key, sub in lines_df.groupby(ref_keys)
        if key and num_equal(sub["_qty_f"].sum(), float(qty_n), QTY_TOL)
    ]
    if not groups:
        return None, ""
    reason = (
        "PO exists in HASP but part-level match failed; a single HASP reference's lines "
        "match the invoice qty exactly (shipment identified by its GR/reference)."
    )
    chosen = next(
        (g for g in groups if any(receipt_date_ok(d, inv_dt) for d in g["_receipt_dt"])),
        groups[0],
    )
    return chosen, reason


def select_hasp_candidates(po: str, part, indexes: dict) -> Tuple[Optional[pd.Series], str]:
    """Pick the aggregate candidate: (PO + Part) first, then PO-only fallback.
    Group keys are unique, so each level yields at most one row."""
    if str(part or "").strip():
        candidate = indexes.get("grp_po_part", {}).get((po, part))
        if candidate is not None:
            return candidate, MATCH_PO_PART
    return indexes.get("grp_po_only", {}).get(po), MATCH_PO_ONLY


def match_transaction(row: pd.Series, indexes: dict) -> MatchResult:
    """
    PO-centric matching: choose a HASP aggregate by PO (+Part).
    Order of attempts:
      1. PO existence check (NO_PO_MATCH if absent).
      2. Candidate selection: PO+Part aggregate, else PO-only fallback.
      3. For PO+Part: subset-aware line matching (single line / two-line combo).
      4. Otherwise score aggregate candidates by receipt-date proximity.
    """
    po = row.get("PO_norm")
    part = row.get("Part_norm")
    qty = row.get("Qty")
    price = row.get("Unit Price")
    total = row.get("Total Invoice")
    po_raw_text = row.get("PO Raw Text", "")
    inv_dt = pd.to_datetime(row.get("Invoice Date"), errors="coerce")
    po_set_norm = indexes.get("po_set_norm", set())
    po_set_raw_text = indexes.get("po_set_raw_text", set())

    po_found = po in po_set_norm if po else False
    raw_text_found = po_raw_text in po_set_raw_text if po_raw_text else False
    norm_recovered_only = bool(po and po_found and not raw_text_found)

    if not po_found:
        if not po:
            reason = "Blank or missing PO after normalization."
        elif po_raw_text and po_raw_text.endswith(".0"):
            reason = "Raw transaction PO includes trailing .0 formatting artifact, but normalized lookup still failed."
        else:
            reason = "PO not found in HASP after normalization."
        return MatchResult(
            found=False,
            match_type=MATCH_NO_PO,
            po_found=False,
            candidate_count=0,
            details=reason,
            match_reason=reason,
            normalization_recovered_po_match=False,
        )

    best_row, match_type_used = select_hasp_candidates(po, part, indexes)

    if best_row is None:
        reason = "PO exists in HASP, but no candidate survived fallback logic."
        return MatchResult(
            found=False,
            match_type=MATCH_UNRESOLVED,
            po_found=True,
            candidate_count=0,
            details=reason,
            match_reason=reason,
            normalization_recovered_po_match=norm_recovered_only,
        )

    # Subset-aware matching for PO+Part: prefer a single-line exact qty match,
    # else try a small two-line combo, before falling back to aggregates.
    hasp_lines_map = indexes.get("hasp_lines_by_po_part", {})
    if match_type_used == MATCH_PO_PART and hasp_lines_map:
        lines_df = hasp_lines_map.get((po, part))
        if lines_df is not None and not lines_df.empty:
            subset, subset_reason = find_line_subset_match(lines_df, qty, inv_dt)
            if subset is not None:
                subset, subset_reason = expand_subset_with_same_reference_lines(
                    subset, subset_reason, indexes.get("hasp_lines_by_po", {}).get(po), row
                )
                return build_line_subset_result(
                    subset, subset_reason, row, norm_recovered_only, all_lines_df=lines_df
                )

    # PO-only fallback whose whole-PO qty total disagrees with the invoice:
    # try to identify the shipment by a single GR/reference before comparing
    # against the (often multi-shipment) whole-PO aggregate.
    if match_type_used == MATCH_PO_ONLY and not num_equal(qty, best_row.get("hasp_qty_total"), QTY_TOL):
        po_lines = indexes.get("hasp_lines_by_po", {}).get(po)
        if po_lines is not None and not po_lines.empty:
            subset, subset_reason = find_po_only_reference_match(po_lines, qty, inv_dt)
            if subset is not None:
                return build_line_subset_result(
                    subset, subset_reason, row, norm_recovered_only,
                    match_type=MATCH_PO_ONLY, all_lines_df=po_lines,
                )

    recovered = bool(
        norm_recovered_only
        or bool(best_row.get("normalization_recovered_po_match", False))
        or bool(row.get("PO Normalization Changed", False))
    )

    # MatchResult fields shared by the PO+Part and PO-only returns.
    # (hasp_est_payment_dates is intentionally NOT carried for PO-only
    # matches — too ambiguous to quote a planned payment date from them.)
    common = dict(
        found=True,
        po_found=True,
        candidate_count=1,
        hasp_qty_total=best_row.get("hasp_qty_total"),
        hasp_invoice_amount=best_row.get("hasp_invoice_amount"),
        hasp_receipt_date=best_row.get("hasp_receipt_date"),
        qty_match=num_equal(qty, best_row.get("hasp_qty_total"), QTY_TOL),
        amount_match=num_equal(total, best_row.get("hasp_invoice_amount"), AMOUNT_TOL),
        matched_hasp_rows=best_row.get("matched_hasp_rows", ""),
        matched_hasp_raw_pos=best_row.get("matched_hasp_raw_pos", ""),
        matched_hasp_norm_pos=best_row.get("matched_hasp_norm_pos", ""),
        normalization_recovered_po_match=recovered,
        hasp_reference_numbers=best_row.get("hasp_reference_numbers", ""),
        hasp_payment_amounts=str(best_row.get("hasp_payment_amounts", "") or ""),
        hasp_reversal_refs=str(best_row.get("hasp_reversal_refs", "") or ""),
        hasp_paid_dates=best_row.get("hasp_paid_dates", ""),
        hasp_clearing_numbers=best_row.get("hasp_clearing_numbers", ""),
        hasp_line_count=int(best_row.get("hasp_line_count", 0)),
        hasp_max_same_date_qty=best_row.get("hasp_max_same_date_qty"),
        hasp_multi_ref_same_gr_date=bool(best_row.get("hasp_multi_ref_same_gr_date", False)),
    )

    if match_type_used == MATCH_PO_PART:
        reason = "Matched on normalized PO + normalized part number."
        if recovered:
            reason += " PO normalization likely recovered at least one match that raw text would have missed."
        return MatchResult(
            match_type=MATCH_PO_PART,
            hasp_unit_price=best_row.get("hasp_unit_price"),
            price_match=num_equal(price, best_row.get("hasp_unit_price"), PRICE_TOL),
            details=f"Matched on normalized PO + Part. HASP lines aggregated (line count={int(best_row.get('hasp_line_count', 0))}).",
            match_reason=reason,
            hasp_est_payment_dates=best_row.get("hasp_est_payment_dates", ""),
            hasp_part_norm=str(best_row.get("Part_norm", "") or ""),
            hasp_part_raw_text=str(best_row.get("hasp_part_raw_text", "") or ""),
            **common,
        )

    reason = "PO exists in HASP after normalization, but part-level match failed. Likely part mismatch, split, or missing part number."
    if recovered:
        reason += " PO normalization likely recovered the PO match."
    # Material only carried when the PO's HASP lines have a single
    # distinct non-blank part; the raw text must not leak otherwise.
    po_only_part_norm = str(best_row.get("hasp_part_norm", "") or "")
    return MatchResult(
        match_type=MATCH_PO_ONLY,
        hasp_unit_price=np.nan,
        price_match=None,
        details="PO exists in HASP but part-level match failed after normalization.",
        match_reason=reason,
        hasp_blank_part_all=bool(best_row.get("hasp_blank_part_all", False)),
        hasp_distinct_part_count=int(best_row.get("hasp_distinct_part_count", 0)),
        hasp_part_norm=po_only_part_norm,
        hasp_part_raw_text=str(best_row.get("hasp_part_raw_text", "") or "") if po_only_part_norm else "",
        **common,
    )

# =============================================================================
# CONTRACT PRICING ENRICHMENT
# =============================================================================

def contract_price_matches(price, price_list) -> Optional[bool]:
    if pd.isna(price) or price_list is None:
        return None
    if not isinstance(price_list, list) or len(price_list) == 0:
        return None
    return any(num_equal(price, cp, PRICE_TOL) for cp in price_list)


def contract_window_col(row: pd.Series) -> Optional[str]:
    """The CONTRACT_PRICE_WINDOWS price column whose window contains the
    row's invoice date, else None (missing/unparseable date included)."""
    inv_dt = pd.to_datetime(row.get("Invoice Date"), errors="coerce")
    if pd.isna(inv_dt):
        return None
    for price_col, window_start, window_end in CONTRACT_PRICE_WINDOWS:
        if window_start <= inv_dt <= window_end:
            return price_col
    return None


def contract_price_for_invoice_date(row: pd.Series):
    """Pick the contract price whose window contains the invoice date."""
    price_col = contract_window_col(row)
    return row.get(price_col) if price_col else np.nan


def contract_price_status_for_invoice_date(row: pd.Series) -> str:
    """Non-numeric contract price text (e.g. NOVATED, RFQ) for the invoice
    date's window year; falls back to the newest year's text when no window
    matches. '' when the applicable contract price is numeric or absent."""
    price_col = contract_window_col(row)
    if price_col:
        return str(row.get(f"{price_col} Text", "") or "")
    for price_col, _, _ in CONTRACT_PRICE_WINDOWS:  # newest year first
        text = str(row.get(f"{price_col} Text", "") or "")
        if text:
            return text
    return ""


def enrich_with_contract_pricing(
    result_df: pd.DataFrame,
    contract_idx: Optional[Dict[str, pd.DataFrame]]
) -> pd.DataFrame:
    """
    Enrich result_df with contract pricing. Supports contract_idx returned by prepare_contract_indexes:
      {"by_raw": df, "by_norm": df}
    Prefers raw text matching first, then falls back to normalized matching.

    The lookup part is the MATCHED HASP MATERIAL: rows that matched HASP use
    the HASP part number, but only when the matched lines carry exactly one
    distinct non-blank material (ambiguous matches get no contract data).
    Rows with no HASP match fall back to the transaction part number.
    The key used per row is kept in Contract_Lookup_Part_raw/_norm.
    """
    df = result_df.copy()

    # Per-row contract lookup keys (always created, even without contract data)
    def _lookup_keys(r) -> Tuple[str, str]:
        matched = r.get("Match Type") in (MATCH_PO_PART, MATCH_PO_ONLY)
        if matched:
            hasp_norm = str(r.get("HASP Part Norm", "") or "").strip()
            if hasp_norm:
                return str(r.get("HASP Part Raw Text", "") or "").strip(), hasp_norm
            return "", ""  # matched but ambiguous/blank material -> no lookup
        # No HASP match: fall back to the transaction part number
        return str(r.get("Part_raw_text", "") or "").strip(), str(r.get("Part_norm", "") or "").strip()

    keys = df.apply(_lookup_keys, axis=1) if len(df) else pd.Series([], dtype=object)
    df["Contract_Lookup_Part_raw"] = keys.map(lambda t: t[0]).replace("", np.nan) if len(df) else np.nan
    df["Contract_Lookup_Part_norm"] = keys.map(lambda t: t[1]).replace("", np.nan) if len(df) else np.nan

    df["Contract IDs"] = ""
    df["Contract Prices"] = ""
    df["Contract Line Count"] = np.nan
    df["Invoice Matches Contract Price"] = np.nan
    df["HASP Matches Contract Price"] = np.nan
    df["Contract Price (by Invoice Date)"] = np.nan
    df["Contract Price Status (by Invoice Date)"] = ""
    df["Invoice Matches Contract Price (by Date)"] = np.nan
    df["HASP Matches Contract Price (by Date)"] = np.nan

    # If no contract index, return unchanged (lookup-key columns still present)
    if not contract_idx:
        df["Contract_Lookup_Part_raw"] = df["Contract_Lookup_Part_raw"].fillna("")
        df["Contract_Lookup_Part_norm"] = df["Contract_Lookup_Part_norm"].fillna("")
        return df

    merged = df

    # Merge by raw part text first (preferred), then by normalized part as
    # the fallback. NaN lookup keys are safe: the contract indexes contain
    # no blank/NaN keys, so they join nothing.
    for idx_key, lookup_col, part_col, suffix in (
        ("by_raw", "Contract_Lookup_Part_raw", "Part_raw_text", "__raw"),
        ("by_norm", "Contract_Lookup_Part_norm", "Part_norm", "__norm"),
    ):
        idx = contract_idx.get(idx_key)
        if idx is not None and not idx.empty:
            merged = merged.merge(
                idx.add_suffix(suffix),
                left_on=lookup_col,
                right_on=part_col + suffix,
                how="left",
            )

    # Coalesce values: prefer raw-derived, then normalized-derived
    def coalesce(col_base: str):
        raw = f"{col_base}__raw"
        norm = f"{col_base}__norm"
        if raw in merged.columns and norm in merged.columns:
            return merged[raw].where(merged[raw].notna(), merged[norm])
        elif raw in merged.columns:
            return merged[raw]
        elif norm in merged.columns:
            return merged[norm]
        else:
            return pd.Series([np.nan] * len(merged), index=merged.index)

    # IDs, price strings/lists, year-specific prices, and the non-numeric
    # contract price text per year (e.g. NOVATED, RFQ). Text-ish columns
    # (blank_fill) read '' rather than NaN when no contract matched.
    for out_col, base, blank_fill in (
        ("Contract IDs", "Contracts", True),
        ("Contract Prices", "Contract_Prices", True),
        ("Contract Line Count", "Contract_Line_Count", False),
        ("Contract_Price_List", "Contract_Price_List", False),
        ("Contract Price 2025", "Contract Price 2025", False),
        ("Contract Price 2024", "Contract Price 2024", False),
        ("Contract Price 2023", "Contract Price 2023", False),
        ("Contract Price 2025 Text", "Contract Price 2025 Text", True),
        ("Contract Price 2024 Text", "Contract Price 2024 Text", True),
        ("Contract Price 2023 Text", "Contract Price 2023 Text", True),
    ):
        values = coalesce(base)
        merged[out_col] = values.fillna("") if blank_fill else values

    # Legacy list-based matching
    merged["Invoice Matches Contract Price"] = merged.apply(
        lambda r: contract_price_matches(r.get("Unit Price"), r.get("Contract_Price_List")), axis=1
    )
    merged["HASP Matches Contract Price"] = merged.apply(
        lambda r: contract_price_matches(r.get("HASP Unit Price"), r.get("Contract_Price_List")), axis=1
    )

    # Date-based selection
    merged["Contract Price (by Invoice Date)"] = merged.apply(contract_price_for_invoice_date, axis=1)
    merged["Contract Price Status (by Invoice Date)"] = merged.apply(contract_price_status_for_invoice_date, axis=1)

    def match_by_date(unit_price, selected):
        if pd.isna(unit_price) or pd.isna(selected):
            return None
        return num_equal(unit_price, selected, PRICE_TOL)

    merged["Invoice Matches Contract Price (by Date)"] = merged.apply(
        lambda r: match_by_date(r.get("Unit Price"), r.get("Contract Price (by Invoice Date)")), axis=1
    )
    merged["HASP Matches Contract Price (by Date)"] = merged.apply(
        lambda r: match_by_date(r.get("HASP Unit Price"), r.get("Contract Price (by Invoice Date)")), axis=1
    )

    # Drop temp columns (the suffixed ones); keep the lookup-key columns as
    # an audit trail of which part the contract data came from.
    drop_cols = [c for c in merged.columns if c.endswith("__raw") or c.endswith("__norm")]
    if drop_cols:
        merged = merged.drop(columns=drop_cols)
    merged["Contract_Lookup_Part_raw"] = merged["Contract_Lookup_Part_raw"].fillna("")
    merged["Contract_Lookup_Part_norm"] = merged["Contract_Lookup_Part_norm"].fillna("")

    return merged

# =============================================================================
# CATEGORIZATION — the H-category decision tree (me2n + HASP + client tx)
# =============================================================================

def all_core_fields_line_up(row: pd.Series, match: MatchResult) -> bool:
    """True when qty, price (directly or via contract), and amount all agree
    between HASP and the input row — the precondition for the payment
    branches. On a PO-only match the material is named differently, so the
    unit price is not comparable part-level; genuine qty AND amount
    agreement on the whole PO stands in for the price check there."""
    if not match.found:
        return False
    qty_ok = is_trueish(match.qty_match)
    if match.match_type == MATCH_PO_ONLY:
        return qty_ok and is_trueish(match.amount_match)
    amt_ok = is_trueish(match.amount_match) or pd.isna(row.get("Total Invoice")) or pd.isna(match.hasp_invoice_amount)
    if is_trueish(match.price_match):
        price_ok = True
    else:
        invoice_contract = row.get("Invoice Matches Contract Price")
        hasp_contract = row.get("HASP Matches Contract Price")
        price_ok = bool(is_trueish(invoice_contract) and is_trueish(hasp_contract))
    return bool(match.match_type == MATCH_PO_PART and qty_ok and price_ok and amt_ok)


def normalize_like_hasp(contract_prices, hasp_price, tolerance: float = PRICE_TOL):
    """
    Return a single normalized price comparable to HASP unit price.

    Inputs:
      - contract_prices: a single number or an iterable/list/Series of numbers/strings.
      - hasp_price: HASP unit price used to infer SAP price-unit scaling.
      - tolerance: comparison tolerance (defaults to PRICE_TOL).

    Returns:
      - float (best normalized candidate) or None if nothing is parseable.
    """
    # Collect candidates
    if contract_prices is None:
        return None
    if not isinstance(contract_prices, (pd.Series, list, tuple)):
        contract_prices = [contract_prices]
    parsed = [float(fx) for fx in map(to_num, contract_prices) if not pd.isna(fx)]
    if not parsed:
        return None

    # Try to align with HASP unit price using common SAP scaling
    hp = to_num(hasp_price)
    candidate_scales = [1, 10, 100, 1000, 0.1, 0.01, 0.001]

    if not pd.isna(hp):
        hp = float(hp)
        # First: exact match within tolerance
        for s in candidate_scales:
            for p in parsed:
                if num_equal(p * s, hp, tolerance):
                    return round(p * s, 10)
        # Otherwise: choose the closest to HASP price
        best_val = min(
            (p * s for p in parsed for s in candidate_scales),
            key=lambda v: abs(v - hp)
        )
        return round(best_val, 10)

    # No HASP price: return the first parsed value
    return round(parsed[0], 10)


def hasp_underbilled_per_contract(qty, hasp_price, hasp_invoice_amount, contract_price) -> bool:
    """
    True when HASP looks genuinely underbilled vs the contract:
      - price short: the contract price, normalized to the HASP scale
        (normalize_like_hasp handles SAP price-unit 10/100/1000 artifacts),
        still exceeds the HASP unit price; and/or
      - amount short: the HASP invoiced amount falls below qty x contract.
    Returns False when the contract price is missing/non-numeric.
    """
    cp = to_num(contract_price)
    if pd.isna(cp):
        return False
    hp = to_num(hasp_price)
    price_short = num_gt(normalize_like_hasp(cp, hp), hp, PRICE_TOL)
    amount_short = num_gt(to_num(qty) * cp, hasp_invoice_amount, AMOUNT_TOL)
    return price_short or amount_short


def effective_price_short(qty, hasp_invoice_amount, contract_price) -> bool:
    """True when the HASP invoiced amount divided by qty falls below the
    contract price by more than PRICE_TOL (effective-price underbilling).
    Missing values or a non-positive qty -> False."""
    q = to_num(qty)
    if pd.isna(q) or q <= 0:
        return False
    return num_gt(contract_price, to_num(hasp_invoice_amount) / q, PRICE_TOL)


def sap_net_prices(row: pd.Series) -> list:
    """The row's normalized ME2N net prices; [] when me2n was not loaded."""
    prices = row.get("SAP Net Price List")
    return prices if isinstance(prices, list) else []


def hasp_payment_status(total, hasp_amount) -> str:
    """Classify the HASP amount behind a clearing number against what the
    invoice should have been paid:
      'return' — negative amount: goods/credit flowed back, not a payment
      'zero'   — missing or ~zero amount: nothing was actually paid
      'short'  — positive but does not cover the invoice total
      'paid'   — positive and covers (or matches) the invoice total
    """
    amt = to_num(hasp_amount)
    if num_lt(amt, 0, AMOUNT_TOL):
        return "return"
    if pd.isna(amt) or abs(amt) <= AMOUNT_TOL:
        return "zero"
    if num_gt(total, amt, AMOUNT_TOL):
        return "short"
    return "paid"


def paid_category_for_clearing(total, hasp_amount) -> Tuple[str, str]:
    """Category + reason suffix for a matched row whose HASP lines carry a
    clearing number. A clearing number alone is not proof of payment: H12
    (paid) requires a real positive HASP amount covering the invoice total;
    negative amounts are returns, zero/short payments need review."""
    status = hasp_payment_status(total, hasp_amount)
    if status == "paid":
        return CAT_H12_PAID_NOT_OFFSET, " HASP shows clearing/payment details, but client did not offset."
    if status == "return":
        return CAT_H11_OVERPAYMENT, (
            " HASP shows a negative amount — a return/credit, not a payment — despite the clearing number."
        )
    if status == "short":
        return CAT_H20_REVIEW_NEEDED, (
            f" HASP shows a clearing number but the paid amount ({format_currency(to_num(hasp_amount))}) "
            "does not cover the invoice total; not confirmed paid."
        )
    return CAT_H20_REVIEW_NEEDED, (
        " HASP shows a clearing number but no positive paid amount; not confirmed paid."
    )


def route_paid_or_pending(reason: str, total, match: MatchResult) -> Tuple[str, str]:
    """Route a row whose qty/price story is resolved to the payment branches:
    paid_category_for_clearing when HASP shows a clearing number, else H13."""
    if has_clearing_number(match.hasp_clearing_numbers):
        cat, suffix = paid_category_for_clearing(total, match.hasp_invoice_amount)
        return cat, reason + suffix
    return CAT_H13_PAYMENT_PENDING, reason + " No clearing number pulled from HASP."


def categorize_row(row: pd.Series, match: MatchResult) -> Tuple[str, str]:
    """Walk the categorization decision tree and return (category, reason).

    Branch order matters and mirrors the Mermaid flowchart:
      credit memo -> PO missing -> blanket PO -> qty mismatch ->
      SAP line branches (POD / Invoice Requested / Credit Note) ->
      pricing branches (ERS / Overpayment / Incorrect Price) ->
      payment branches (Paid Not Offset / Payment Pending) -> catch-all.

    Notable refinements:
      - Qty mismatch where HASP exceeds the invoice only via later receipt
        dates routes to paid/pending (aggregation artifact), not H05.
      - Qty mismatch where sibling client rows on the same PO/part jointly
        match the HASP qty and total (order split across invoices) routes
        to paid/pending, not H05.
      - ERS also fires when the HASP unit price agrees with the contract
        but the HASP invoiced amount divided by qty falls below it
        (effective-price underbilling).
      - ERS is suppressed (-> paid/pending) when the PO net price matches
        the contract AND HASP billing is consistent with the contract.
      - Text contract prices (NOVATED/RFQ): price disagreement -> H20 review;
        agreement -> proceed as if priced correctly.
      - Without a contract, price mismatches use HASP as the benchmark
        (invoice above HASP -> H04; HASP above invoice -> H11 additional).
      - A clearing number alone never proves payment: H12 also requires a
        positive HASP amount covering the invoice total. Negative HASP
        amounts are returns/credits (-> H11 review); zero/short paid
        amounts go to H20 review instead of PAID.
    """
    total = row["Total Invoice"]
    ar_bal = row["AR Balance"]
    has_clearing = has_clearing_number(match.hasp_clearing_numbers)

    # SAP (me2n) fields per-PO / per-line
    sap_blanket_true = bool(row.get("SAP Blanket PO True", False))
    sap_deletion_indicators = norm_text(row.get("SAP Deletion Indicators", ""))
    sap_po_found_left10 = bool(row.get("SAP PO Found (left10)", False))
    sap_line_match_found = bool(row.get("SAP ME2N Line Match Found (PO+Material, InvDate Filter)", False))
    sap_ord_qty_match = row.get("SAP Ordered Qty (PO+Material, InvDate Filter)")
    sap_tbd_qty_match = row.get("SAP TBD Qty (PO+Material, InvDate Filter)")
    sap_tbi_qty_match = row.get("SAP TBI Qty (PO+Material, InvDate Filter)")

    # ------------------------
    # H11 (Review) — credit memo / negative amounts.
    # A negative invoice total or AR balance means money is flowing the
    # wrong way; flag for overpayment review before any other rule runs.
    # ------------------------
    if num_lt(total, 0, 0) or num_lt(ar_bal, 0, 0):
        return CAT_H11_OVERPAYMENT, "Negative amount / balance or invoice naming suggests credit memo."

    # ------------------------
    # H06 — PO missing everywhere.
    # If the PO is absent from HASP, SAP me2n is the second chance: only
    # when it is missing there too is the PO itself the problem.
    # ------------------------
    if not match.po_found:
        if not sap_po_found_left10:
            return CAT_H06_PO_ISSUE, "PO not found in HASP and left-10 normalized PO not found in me2n."
        # Else continue with SAP-driven checks below

    # ------------------------
    # H18 — blanket/summary PO (me2n authoritative).
    # More than 2 me2n lines, all without a material, marks a summary PO
    # that belongs in summary accounts rather than line-level matching.
    # ------------------------
    if sap_blanket_true:
        return CAT_H18_SUMMARY_PO, "me2n shows multiple lines (>2) with no material; true blanket/summary PO."

    # ------------------------
    # H11 (Review) — negative HASP amount on the matched lines.
    # Money flowed back to the vendor: a return/credit, not a payment, so
    # the row must never be labeled PAID even when a clearing number exists.
    # ------------------------
    if match.found and num_lt(match.hasp_invoice_amount, 0, AMOUNT_TOL):
        return CAT_H11_OVERPAYMENT, (
            "HASP shows a negative amount for the matched lines — a return/credit, not a payment"
            + (" — despite the clearing number." if has_clearing else ".")
        )

    # ------------------------
    # H20 — fully returned / canceled shipment. Reversal lines (POSITIVE
    # quantity, NEGATIVE invoice amount) deduct from the running received
    # qty; partial returns simply net into the totals and flow through the
    # normal rules. But when the matched reference's netted qty is zero the
    # whole shipment came back — review, never a payment label.
    # ------------------------
    if match.found and str(match.hasp_reversal_refs or "").strip():
        return CAT_H20_REVIEW_NEEDED, (
            f"Shipment under reference {format_id_list(match.hasp_reversal_refs)} was fully "
            "returned/canceled: reversal lines (positive qty, negative invoice amount) net "
            "its received quantity to zero."
        )

    # ------------------------
    # H05 — quantity mismatch.
    # Checked BEFORE the POD branch on purpose: a partial delivery shows up
    # as HASP qty != invoice qty and must be flagged as an incorrect
    # quantity, not as a missing proof of delivery.
    # EXCEPTION: when HASP shows MORE than invoiced but no single receipt
    # date exceeds the invoice qty, the excess is a later shipment that got
    # aggregated into the same PO/part — treat the invoice as received and
    # route to the payment branches instead.
    # EXCEPTION: when sibling client rows on the same PO/part jointly account
    # for the HASP qty and total (order split across invoices), route to the
    # payment branches instead.
    # ------------------------
    if match.found and match.qty_match is False:
        # EXCEPTION (split order): the same order is sometimes split across
        # multiple client rows (same PO + part, different amounts) that tie to
        # one HASP order under one reference number. Each row alone fails the
        # qty comparison, but when the siblings' COMBINED qty and total match
        # the HASP group, the qty is split — not incorrect. PO+Part matches
        # only: PO-only would compare per-part TX sums to whole-PO totals.
        dup_rows = to_num(row.get("Duplicate PO Rows"))
        dup_qty = to_num(row.get("Duplicate PO Combined Qty"))
        dup_total = to_num(row.get("Duplicate PO Combined Total"))
        if (
            match.match_type == MATCH_PO_PART
            and num_gt(dup_rows, 1, 0)
            and num_equal(dup_qty, match.hasp_qty_total, QTY_TOL)
            and num_equal(dup_total, match.hasp_invoice_amount, AMOUNT_TOL)
        ):
            # Route on the COMBINED total so short-payment detection runs
            # against the whole order.
            return route_paid_or_pending(
                f"Invoice is one of {int(dup_rows)} client rows on this PO/part; their combined qty "
                f"({format_qty(dup_qty)}) and combined total ({format_currency(dup_total)}) match the "
                "HASP order — the order was split across multiple client invoices, qty is not incorrect.",
                dup_total, match,
            )
        # EXCEPTION (late receipts): HASP exceeding the invoice qty only via
        # later receipt dates means a subsequent shipment was aggregated into
        # the same PO/part — treat the invoice itself as received.
        if num_gt(match.hasp_qty_total, row.get("Qty"), QTY_TOL) and not num_gt(
            match.hasp_max_same_date_qty, row.get("Qty"), QTY_TOL
        ):
            return route_paid_or_pending(
                "HASP qty exceeds invoice qty only because receipts on later dates were "
                "aggregated into the PO; no single receipt date exceeds the invoice qty.",
                total, match,
            )
        # Underdelivery, same-date over-receipt, or missing data
        return CAT_H05_INCORRECT_QTY, "Qty does not line up between client data and HASP/SAP."

    # ------------------------
    # H07 / H16 / H22 — SAP delivery & invoicing state.
    # Only entered when the SAP ordered qty (PO+Material lines with
    # Document Date >= Invoice Date) equals the invoice qty, i.e. the
    # billing itself is consistent and only SAP follow-up is open.
    # H07/H16 are skipped when HASP already fully matches (qty, price,
    # amount): HASP proving receipt and consistent billing outranks open
    # me2n follow-up state — those rows route to the payment branches.
    # ------------------------
    hasp_ok = all_core_fields_line_up(row, match)
    if sap_line_match_found and num_equal(sap_ord_qty_match, row.get("Qty"), QTY_TOL):
        # H07 — delivery still open (TBD != 0): goods not fully received,
        # so proof of delivery is what is missing.
        if (
            not hasp_ok
            and (not pd.isna(sap_tbd_qty_match)) and (abs(float(sap_tbd_qty_match)) > QTY_TOL)
        ):
            return (
                CAT_H07_POD_REQUESTED,
                "ME2N (PO+Material; DocDate ≥ InvoiceDate) shows ordered qty equals client qty and open delivery (TBD) exists."
            )

        # H16 — goods receipt complete (TBD == 0) but SAP still expects an
        # invoice (TBI != 0): the vendor invoice has not landed in SAP yet.
        tbd_is_zero = pd.isna(sap_tbd_qty_match) or (abs(float(sap_tbd_qty_match)) <= QTY_TOL)
        tbi_not_zero = (not pd.isna(sap_tbi_qty_match)) and (abs(float(sap_tbi_qty_match)) > QTY_TOL)
        if not hasp_ok and tbd_is_zero and tbi_not_zero:
            return (
                CAT_H16_INVOICE_REQUESTED,
                "ME2N (PO+Material; DocDate ≥ InvoiceDate) shows ordered qty equals client qty, GR complete (TBD=0), and 'Still to be invoiced' exists."
            )

        # H22 — line trashed: deletion indicator 'L' marks the SAP line as
        # deleted/credited, so a credit note must be requested instead.
        # NOT when a non-deleted line exists for the material: a deleted
        # duplicate with a good replacement line is not a credit-note case
        # (the indicators are aggregated per PO, so 'L' alone can come from
        # the replaced duplicate).
        if "L" in sap_deletion_indicators and not is_trueish(row.get("SAP Non-Deleted Material Line Exists")):
            return CAT_H22_CREDIT_NOTE, (
                "SAP deletion indicator 'L' present and no non-deleted SAP line exists "
                "for the material; request credit note."
            )

    # ------------------------
    # Pricing branches (H21 / H11 additional / H04) and payment branches
    # (H12 / H13). Only reached when the HASP quantity agrees.
    # ------------------------
    if match.found and (match.qty_match is True):
        # Prefer date-aware contract flags when present; fall back to legacy flags
        invoice_contract_ok = (
            is_trueish(row.get("Invoice Matches Contract Price (by Date)")) or
            is_trueish(row.get("Invoice Matches Contract Price"))
        )
        hasp_contract_ok = (
            is_trueish(row.get("HASP Matches Contract Price (by Date)")) or
            is_trueish(row.get("HASP Matches Contract Price"))
        )

        on_contract = invoice_contract_ok or hasp_contract_ok or bool(row.get("Contract IDs", ""))
        hasp_price = row.get("HASP Unit Price")
        contract_by_date = row.get("Contract Price (by Invoice Date)")

        # PO net price vs contract: when the ME2N net price already matches
        # the contract AND HASP billing is consistent with the contract, a
        # low-looking HASP unit price is a scale/format artifact — those
        # rows are paid/pending, not ERS. Genuine underbilling (price or
        # amount short per contract) stays ERS.
        sap_net_matches_contract = contract_price_matches(to_num(contract_by_date), sap_net_prices(row)) is True
        ers_is_artifact = sap_net_matches_contract and not hasp_underbilled_per_contract(
            row.get("Qty"), hasp_price, row.get("HASP Invoice Amount"), contract_by_date
        )
        ers_artifact_reason = (
            "PO net price matches the contract price and HASP billing is consistent with the "
            "contract; the unit-price difference is a scale/format artifact, not an ERS underbilling."
        )

        # H21 — contract price > HASP unit price: HASP was billed below
        # contract (vendor underbilled), so an ERS adjustment is due.
        if on_contract and num_gt(contract_by_date, hasp_price, PRICE_TOL):
            if ers_is_artifact:
                return route_paid_or_pending(ers_artifact_reason, total, match)
            return (
                CAT_H21_ERS_ADJUSTMENT,
                f"Contract price ({contract_by_date:,.2f}) is higher than HASP unit price ({hasp_price:,.2f}); ERS adjustment needed."
            )
        # H11 (Additional) — HASP unit price > contract price: HASP was
        # billed above contract (vendor overbilled), review for overpayment.
        # Runs even when on_contract is False (num_gt is False on NaN, so
        # rows without both prices fall through).
        if num_gt(hasp_price, contract_by_date, PRICE_TOL):
            return (
                CAT_H11_OVERPAYMENT_ADDL,
                f"HASP unit price ({hasp_price:,.2f}) exceeds contract price ({contract_by_date:,.2f}); Review Overpayment."
            )

        # H21 — effective-price underbilling: the HASP unit-price field
        # agrees with the contract, but the HASP invoiced amount divided by
        # qty is below the contract price — the buyer is still set to
        # underpay, so an ERS adjustment is due.
        if on_contract and effective_price_short(row.get("Qty"), row.get("HASP Invoice Amount"), contract_by_date):
            return CAT_H21_ERS_ADJUSTMENT, (
                f"HASP invoiced amount ({format_currency(to_num(row.get('HASP Invoice Amount')))}) divided by qty "
                f"({format_qty(row.get('Qty'))}) is below the contract price ({format_currency(to_num(contract_by_date))}); "
                "ERS adjustment needed."
            )

        # --- Legacy mismatch check (only when price_match is False) ---
        if on_contract and (match.price_match is False):
            inv_price = row.get("Unit Price")
            hasp_distinct_parts = int(row.get("HASP Distinct Part Count", 0) or 0)

            # Normalize contract price to HASP scale (handles SAP Price Unit 10/100/1000).
            contract_by_date_norm = normalize_like_hasp(contract_by_date, hasp_price)

            # Use contract tied to matched part; if PO-only fallback and
            # multiple/unknown parts, skip comparison as contract is ambiguous.
            effective_contract_price = contract_by_date_norm
            if match.match_type == MATCH_PO_ONLY and hasp_distinct_parts != 1:
                effective_contract_price = np.nan

            # Invoice price below contract: when HASP is ALSO below the
            # contract the vendor underbilled -> ERS adjustment (this catches
            # contracts that only exceed HASP after SAP price-unit
            # normalization; raw contract > HASP returns H21 above). When
            # HASP sits at/above the contract, only the transaction price
            # disagrees with the contract -> incorrect price on the invoice.
            if num_gt(effective_contract_price, inv_price, PRICE_TOL):
                if ers_is_artifact:
                    return route_paid_or_pending(ers_artifact_reason, total, match)
                if num_gt(effective_contract_price, hasp_price, PRICE_TOL):
                    return (
                        CAT_H21_ERS_ADJUSTMENT,
                        "Invoice unit price is below the contract price; ERS adjustment needed (vendor underbilled vs contract)."
                    )
                return (
                    CAT_H04_INCORRECT_PRICE,
                    "Invoice unit price is below the contract price while HASP is at the contract; "
                    "pricing incorrect on the transaction side."
                )
            # H04 — invoice price above contract: vendor overbilled,
            # pricing is incorrect on the vendor side.
            if num_gt(inv_price, effective_contract_price, PRICE_TOL):
                return (
                    CAT_H04_INCORRECT_PRICE,
                    "Invoice unit price exceeds the contract price; pricing incorrect on vendor side."
                )

        # Contract price is text like NOVATED/RFQ (under negotiation): there
        # is no usable contract price, so a row is never rejected on
        # contract grounds. Pricing that agrees on both sides — directly or
        # after normalizing SAP price-unit scale, and a missing side never
        # counted as disagreement — proceeds normally; only a genuine
        # invoice-vs-HASP price disagreement goes to review.
        contract_status_text = norm_text(row.get("Contract Price Status (by Invoice Date)", ""))
        if contract_status_text and pd.isna(to_num(contract_by_date)):
            if match.price_match is False:
                inv_price_n = to_num(row.get("Unit Price"))
                hasp_price_n = to_num(hasp_price)
                both_present = not pd.isna(inv_price_n) and not pd.isna(hasp_price_n)
                scale_agrees = both_present and num_equal(
                    normalize_like_hasp(inv_price_n, hasp_price_n), hasp_price_n, PRICE_TOL
                )
                if both_present and not scale_agrees:
                    return CAT_H20_REVIEW_NEEDED, (
                        f"Latest contract price is '{contract_status_text}' (not a number); "
                        "invoice price does not agree with HASP — needs more review."
                    )
                if scale_agrees and (
                    num_equal(total, match.hasp_invoice_amount, AMOUNT_TOL)
                    or pd.isna(to_num(total)) or pd.isna(to_num(match.hasp_invoice_amount))
                ):
                    return route_paid_or_pending(
                        f"Contract price is '{contract_status_text}' (not a number); invoice and HASP "
                        "prices agree after price-unit normalization — treating the price as right.",
                        total, match,
                    )
                # One price missing (or the amount unresolved): not a
                # contract rejection — fall through so the catch-all (and
                # its ME2N fallback) decides whether review is necessary.
            # Prices agree: fall through and treat the price as right.

        # No contract reference: use HASP as the price benchmark.
        # Invoice above HASP -> vendor overbilled (H04); HASP above invoice
        # -> the buyer would overpay vs the invoice (H11 additional review).
        if (match.price_match is False) and not on_contract:
            if num_gt(row.get("Unit Price"), hasp_price, PRICE_TOL):
                return (
                    CAT_H04_INCORRECT_PRICE,
                    "Invoice unit price exceeds HASP unit price; no contract price on file to arbitrate."
                )
            if num_gt(hasp_price, row.get("Unit Price"), PRICE_TOL):
                return (
                    CAT_H11_OVERPAYMENT_ADDL,
                    "HASP unit price exceeds invoice unit price; no contract price on file — review for overpayment."
                )

        # H12 / H13 — payment branches. Qty, price (directly or via
        # contract), and amount all line up; the only question left is
        # whether HASP already shows a clearing number.
        if all_core_fields_line_up(row, match):
            if has_clearing:
                # H12 — paid per HASP, but client never offset the payment.
                # Only when HASP shows a real positive payment covering the
                # invoice total; a clearing number over a missing/zero/short
                # amount is not proof of payment.
                cat, suffix = paid_category_for_clearing(total, match.hasp_invoice_amount)
                if cat == CAT_H12_PAID_NOT_OFFSET:
                    return cat, (
                        "All information lines up and HASP shows clearing/payment details, but client did not offset."
                    )
                return cat, suffix.strip()
            else:
                # H13 — clean invoice simply awaiting payment.
                return CAT_H13_PAYMENT_PENDING, (
                    "Everything looks good with pricing, but no clearing number pulled from HASP."
                )

    # ------------------------
    # H20 — final catch-all: no rule above applied confidently, so the row
    # needs manual review (the comment summarizes invoice vs HASP values).
    # When a clearing number exists but the paid amount is zero/short, say
    # so explicitly — these rows must not be mistaken for paid.
    # ------------------------
    base_reason = f"Could not assign confidently with current rules. {match.details}"
    if match.found and has_clearing:
        cat, suffix = paid_category_for_clearing(total, match.hasp_invoice_amount)
        if cat != CAT_H12_PAID_NOT_OFFSET:
            return cat, base_reason + suffix
    # HASP alone could not decide — let SAP me2n state arbitrate before
    # sending the row to manual review: open delivery on the material means
    # a POD is what's missing; delivery complete but 'Still to be invoiced'
    # open means the invoice never landed in SAP.
    if sap_line_match_found:
        if (not pd.isna(sap_tbd_qty_match)) and (abs(float(sap_tbd_qty_match)) > QTY_TOL):
            return CAT_H07_POD_REQUESTED, base_reason + (
                " ME2N shows open delivery (TBD != 0) for the material — POD required."
            )
        if (not pd.isna(sap_tbi_qty_match)) and (abs(float(sap_tbi_qty_match)) > QTY_TOL):
            return CAT_H16_INVOICE_REQUESTED, base_reason + (
                " ME2N shows delivery complete but 'Still to be invoiced' open — invoice missing in SAP."
            )
    return CAT_H20_REVIEW_NEEDED, base_reason

# =============================================================================
# OUTPUT COMMENT BUILDERS
# =============================================================================
def comment_payment_amount(row: pd.Series):
    """Amount(s) to show in payment comments: the per-reference split string
    when the matched lines carry multiple reference numbers, else the single
    summed HASP invoice amount."""
    per_ref = row.get("HASP Payment Amounts", "")
    per_ref = "" if pd.isna(per_ref) else str(per_ref).strip()
    return per_ref if per_ref else row.get("HASP Invoice Amount")

def build_h12_paid_comment(row: pd.Series) -> str:
    """Comment for H12 (Paid, Not Offset) rows."""
    po = po_display(row)
    amount = comment_payment_amount(row)
    paid_date = row.get("HASP Paid Dates", "")
    paid_date_text = paid_date if str(paid_date).strip() else "UNKNOWN DATE"
    ref_text = format_id_list(row.get("HASP Reference Numbers", "")) or "UNKNOWN REFERENCE"
    clearing_text = format_id_list(row.get("HASP Clearing Numbers", "")) or "UNKNOWN CLEARING NUMBER"
    comment = (
        f"{TODAY_MMDD}: PAID. PO {po} paid {format_currency_list(amount)} "
        f"via reference {ref_text} on {paid_date_text} via Clearing Number {clearing_text}"
    )
    # Append actual payment details when the invoice matched a cleared FBL1N line
    fbl1n_dates = str(row.get("FBL1N Clearing Dates", "") or "").strip()
    if is_trueish(row.get("FBL1N Match Found")) and fbl1n_dates:
        fbl1n_amounts = str(row.get("FBL1N Amounts Paid", "") or "").strip()
        amount_text = f" of {fbl1n_amounts}" if fbl1n_amounts else ""
        comment += f"; FBL1N confirms payment{amount_text} cleared on {fbl1n_dates}"
    return comment

def build_h13_pending_comment(row: pd.Series) -> str:
    """
    Comment for H13 (Payment Pending) rows, based on the user's Excel formula.
    Assumption: since a separate planned payment date column was not mapped from HASP,
    the script uses Transaction Due Date as the best available 'will be paid on' date.
    Receipt date comes from HASP AQ. Reference number comes from HASP AE.
    Amount uses the HASP invoice amount, split per reference number when the
    matched lines carry multiple references.
    """
    po = po_display(row)
    amount = comment_payment_amount(row)
    planned_value = row.get("HASP Est. Paymt. Dates", row.get("Est. Paymt. Date"))
    planned_dt = pd.to_datetime(planned_value, errors="coerce")
    receipt_dt = pd.to_datetime(row.get("HASP Receipt Date"), errors="coerce")
    if pd.notna(planned_dt):
        planned_text = planned_dt.strftime("%m/%d/%y")
    else:
        # A shipment received/paid across several dates arrives as an
        # already-formatted ' & '-joined list (join_unique_dates), which a
        # single-date parse rejects — show the list, not UNKNOWN DATE.
        planned_str = "" if pd.isna(planned_value) else str(planned_value).strip()
        planned_text = planned_str if planned_str else "UNKNOWN DATE"
    receipt_text = receipt_dt.strftime("%m/%d/%y") if pd.notna(receipt_dt) else "UNKNOWN DATE"
    ref_text = format_id_list(row.get("HASP Reference Numbers", "")) or "UNKNOWN REFERENCE"
    return (
        f"{TODAY_MMDD}: PO {po} will be paid for {format_currency_list(amount)} on {planned_text} "
        f"via reference {ref_text} based on a receipt date of {receipt_text}"
    )


def build_output_comment(category: str, row: pd.Series, reason: str = "") -> str:
    """Build the Output Comment for a categorized row. Every category gets a
    dated comment carrying the key qty/price values behind the decision."""
    if category == CAT_H12_PAID_NOT_OFFSET:
        return build_h12_paid_comment(row)
    if category == CAT_H13_PAYMENT_PENDING:
        return build_h13_pending_comment(row)

    po = po_display(row)
    inv_qty = format_qty(row.get("Qty"))
    hasp_qty = format_qty(row.get("HASP Qty Total"))
    inv_price = currency_or_unknown(row.get("Unit Price"))
    hasp_price = currency_or_unknown(row.get("HASP Unit Price"))
    contract_price = currency_or_unknown(row.get("Contract Price (by Invoice Date)"))

    if category == CAT_H04_INCORRECT_PRICE:
        if contract_price == "UNKNOWN":
            return (
                f"{TODAY_MMDD}: INCORRECT PRICE. PO {po} invoiced at {inv_price} "
                f"vs HASP unit price {hasp_price}; no contract price on file."
            )
        return (
            f"{TODAY_MMDD}: INCORRECT PRICE. PO {po} invoiced at {inv_price} "
            f"vs contract price {contract_price} (HASP unit price {hasp_price})."
        )
    if category == CAT_H05_INCORRECT_QTY:
        sap_ordered = to_num(row.get("SAP Ordered Qty (PO+Material, InvDate Filter)"))
        sap_text = f"; SAP ordered {format_qty(sap_ordered)}" if not pd.isna(sap_ordered) else ""
        return (
            f"{TODAY_MMDD}: INCORRECT QTY. PO {po} invoiced qty {inv_qty} "
            f"vs HASP qty {hasp_qty}{sap_text}."
        )
    if category == CAT_H06_PO_ISSUE:
        return (
            f"{TODAY_MMDD}: PO ISSUE. PO {po} not found in HASP or SAP me2n; "
            f"verify the PO number with the requester."
        )
    if category == CAT_H07_POD_REQUESTED:
        ordered = format_qty(row.get("SAP Ordered Qty (PO+Material, InvDate Filter)"))
        tbd = format_qty(row.get("SAP TBD Qty (PO+Material, InvDate Filter)"))
        return (
            f"{TODAY_MMDD}: POD REQUESTED. PO {po} shows {ordered} ordered with {tbd} "
            f"still to be delivered in SAP; awaiting proof of delivery."
        )
    if category == CAT_H11_OVERPAYMENT:
        hasp_amt = to_num(row.get("HASP Invoice Amount"))
        client_negative = num_lt(row.get("Total Invoice"), 0, 0) or num_lt(row.get("AR Balance"), 0, 0)
        # Negative on the HASP side (client amounts fine): a vendor return.
        if not client_negative and num_lt(hasp_amt, 0, 0):
            return (
                f"{TODAY_MMDD}: RETURN. PO {po} HASP amount {format_currency(hasp_amt)} is negative — "
                f"a return/credit, not a payment; do not treat as paid."
            )
        total = currency_or_unknown(row.get("Total Invoice"))
        ar = currency_or_unknown(row.get("AR Balance"))
        return (
            f"{TODAY_MMDD}: OVERPAYMENT REVIEW. PO {po} shows negative amount "
            f"(invoice total {total}, AR balance {ar}); review for credit memo/overpayment."
        )
    if category == CAT_H11_OVERPAYMENT_ADDL:
        if contract_price == "UNKNOWN":
            return (
                f"{TODAY_MMDD}: OVERPAYMENT REVIEW. PO {po} HASP unit price {hasp_price} "
                f"exceeds invoice price {inv_price}; no contract price on file — review for overpayment."
            )
        return (
            f"{TODAY_MMDD}: OVERPAYMENT REVIEW. PO {po} HASP unit price {hasp_price} "
            f"exceeds contract price {contract_price}; review for overpayment."
        )
    if category == CAT_H16_INVOICE_REQUESTED:
        tbi = format_qty(row.get("SAP TBI Qty (PO+Material, InvDate Filter)"))
        return (
            f"{TODAY_MMDD}: INVOICE REQUESTED. PO {po} goods receipt complete with {tbi} "
            f"still to be invoiced in SAP; invoice requested from vendor."
        )
    if category == CAT_H18_SUMMARY_PO:
        line_count = format_qty(row.get("SAP Line Count"))
        return (
            f"{TODAY_MMDD}: SUMMARY PO. PO {po} shows {line_count} SAP lines with no material; "
            f"move to summary accounts."
        )
    if category == CAT_H21_ERS_ADJUSTMENT:
        # Two cases: if the ME2N net price already matches the contract price
        # the PO is priced correctly and the adjustment can proceed; if not,
        # the buyer must update the PO price first.
        net_prices = sap_net_prices(row)
        contract_value = to_num(row.get("Contract Price (by Invoice Date)"))
        net_matches_contract = contract_price_matches(contract_value, net_prices)
        net_text = " & ".join(format_currency(p) for p in net_prices) or "UNKNOWN"
        # Effective-price underbilling: the unit prices alone can look fine,
        # so call out when the HASP invoiced amount falls below qty x contract.
        amount_short_clause = ""
        if effective_price_short(row.get("Qty"), row.get("HASP Invoice Amount"), contract_value):
            amount_short_clause = (
                f"; HASP invoiced amount {format_currency(to_num(row.get('HASP Invoice Amount')))} is below qty x contract "
                f"({format_qty(row.get('Qty'))} x {format_currency(contract_value)})"
            )
        if net_matches_contract is True:
            return (
                f"{TODAY_MMDD}: ERS ADJUSTMENT READY. PO {po} ME2N net price {net_text} "
                f"matches contract price {contract_price}; ready for ERS adjustment "
                f"(HASP unit price {hasp_price}, invoice price {inv_price}){amount_short_clause}."
            )
        if net_matches_contract is False:
            return (
                f"{TODAY_MMDD}: ERS ADJUSTMENT - PRICE UPDATE NEEDED. PO {po} ME2N net price {net_text} "
                f"does not match contract price {contract_price}; buyer needs to update the PO price "
                f"before the ERS adjustment (HASP unit price {hasp_price}, invoice price {inv_price}){amount_short_clause}."
            )
        # No ME2N net price available to verify PO pricing
        return (
            f"{TODAY_MMDD}: ERS ADJUSTMENT. PO {po} contract price {contract_price} "
            f"vs HASP unit price {hasp_price} and invoice price {inv_price}; ERS adjustment needed; "
            f"ME2N net price unavailable to confirm PO pricing{amount_short_clause}."
        )
    if category == CAT_H22_CREDIT_NOTE:
        indicators = str(row.get("SAP Deletion Indicators", "") or "").strip() or "L"
        return (
            f"{TODAY_MMDD}: CREDIT NOTE REQUESTED. PO {po} SAP deletion indicator {indicators}; "
            f"request credit note for {inv_qty} @ {inv_price}."
        )
    # H20 and any future category: generic summary of what was compared
    detail = f" {reason}" if str(reason).strip() else ""
    return (
        f"{TODAY_MMDD}: ACTION REQUIRED. PO {po} invoiced {inv_qty} @ {inv_price} "
        f"vs HASP qty {hasp_qty} @ {hasp_price}.{detail}"
    )

# =============================================================================
# RUN SUMMARIES
# =============================================================================
def build_run_summary(result_df: pd.DataFrame, hasp: pd.DataFrame, contract_loaded: bool, me2n_loaded: bool, me2n_idx: Optional[pd.DataFrame],
                      fbl1n_loaded: bool = False, fbl1n_index: Optional[dict] = None) -> pd.DataFrame:
    tx_norm_changed = int(result_df["PO Normalization Changed"].fillna(False).sum())
    tx_recovered = int(result_df["PO Match Recovered By Normalization"].fillna(False).sum())
    hasp_norm_changed = int(hasp["PO Normalization Changed"].fillna(False).sum())

    summary_rows = [
        {"Metric": "Transaction rows processed", "Value": int(len(result_df))},
        {"Metric": "HASP rows processed", "Value": int(len(hasp))},
        {"Metric": "me2n file loaded", "Value": str(bool(me2n_loaded))},
        {"Metric": "Contract pricing file loaded", "Value": str(bool(contract_loaded))},
        {"Metric": "Transaction rows where PO normalization changed value", "Value": tx_norm_changed},
        {"Metric": "HASP rows where PO normalization changed value", "Value": hasp_norm_changed},
        {"Metric": "Transaction rows where PO match was recovered by normalization", "Value": tx_recovered},
    ]
    if me2n_loaded and me2n_idx is not None and not me2n_idx.empty:
        blankets = int(me2n_idx["sap_blank_material_all"].fillna(False).sum())
        summary_rows.append({"Metric": "me2n POs with all materials blank", "Value": blankets})
        summary_rows.append({"Metric": "me2n distinct POs", "Value": int(me2n_idx["PO_norm"].nunique())})

    if "Contract_Lookup_Part_norm" in result_df.columns:
        matched_mask = result_df["Match Type"].isin([MATCH_PO_PART, MATCH_PO_ONLY])
        lookup_key = result_df["Contract_Lookup_Part_norm"].fillna("").astype(str).str.strip()
        summary_rows.append({"Metric": "Contract lookup via HASP material",
                             "Value": int((matched_mask & lookup_key.ne("")).sum())})
        summary_rows.append({"Metric": "Contract lookup skipped (ambiguous/blank HASP material)",
                             "Value": int((matched_mask & lookup_key.eq("")).sum())})
        summary_rows.append({"Metric": "Contract lookup via transaction part (no HASP match)",
                             "Value": int((~matched_mask & lookup_key.ne("")).sum())})

    summary_rows.append({"Metric": "FBL1N data loaded", "Value": str(bool(fbl1n_loaded))})
    if fbl1n_loaded:
        summary_rows.append({"Metric": "FBL1N distinct references indexed", "Value": int(len(fbl1n_index or {}))})
        enriched = int((
            (result_df["Category"] == CAT_H12_PAID_NOT_OFFSET)
            & result_df["FBL1N Match Found"].fillna(False).astype(bool)
            & result_df["FBL1N Clearing Dates"].fillna("").astype(str).str.strip().ne("")
        ).sum())
        summary_rows.append({"Metric": "H12 rows enriched with FBL1N payment data", "Value": enriched})

    for category in SUMMARY_CATEGORIES:
        summary_rows.append({"Metric": f"Rows categorized as {category}", "Value": int((result_df["Category"] == category).sum())})
    return pd.DataFrame(summary_rows)

# =============================================================================
# SAP (ME2N) PER-ROW ENRICHMENT
# =============================================================================
def build_sap_fields(row: pd.Series,
                     sap_po_set: set,
                     me2n_by_po: Dict[str, Any],
                     me2n_rows_by_po: Dict[str, pd.DataFrame]) -> Dict[str, Any]:
    """Build the 'SAP ...' output columns for one transaction row.

    Uses the left-10 normalized PO for all me2n lookups. Line-level
    aggregates match on PO + Material with Document Date >= Invoice Date.
    """
    po_left10 = row.get("PO_norm10") or norm_po(row.get("PO Raw Text", ""))
    part_norm = row.get("Part_norm")
    invoice_dt = pd.to_datetime(row.get("Invoice Date"), errors="coerce")

    sap_row = me2n_by_po.get(po_left10, {})  # per-PO aggregates
    sap_po_found_left10 = po_left10 in sap_po_set

    # Per-line ME2N aggregation: match by PO+Material and Document Date >= Invoice Date
    match_df = pd.DataFrame()
    good_material_line = False
    if po_left10 and part_norm and po_left10 in me2n_rows_by_po:
        sub = me2n_rows_by_po[po_left10]
        mat_ok = sub["Material_part_norm"].astype(str).eq(str(part_norm))
        # A non-deleted line for the material counts regardless of document
        # date: a good replacement line means the deleted duplicate must not
        # drive a credit-note categorization.
        good_material_line = bool(
            (sub.loc[mat_ok, "Deletion Indicator_norm"].fillna("").astype(str).str.strip() == "").any()
        )
        if pd.notna(invoice_dt):
            date_ok = sub["Document Date"] >= invoice_dt
        else:
            date_ok = pd.Series([True] * len(sub), index=sub.index)
        match_df = sub[mat_ok & date_ok].copy()

    sap_line_match_found = not match_df.empty

    return {
        "SAP PO Found": sap_po_found_left10,
        "SAP Blanket PO True": bool(sap_row.get("sap_line_count", 0) > 2 and sap_row.get("sap_blank_material_all", False)),
        "SAP POH Populated": bool(sap_row.get("sap_poh_populated", False)),
        "SAP TBD Qty Total": sap_row.get("sap_tbd_qty_total"),
        "SAP TBI Qty Total": sap_row.get("sap_tbi_qty_total"),
        "SAP TBI Val Total": sap_row.get("sap_tbi_val_total"),
        "SAP Net Price List": sap_row.get("sap_net_price_list", []),
        "SAP Release Indicators": sap_row.get("sap_release_indicators", ""),
        "SAP Release Strategies": sap_row.get("sap_release_strategies", ""),
        "SAP Deletion Indicators": sap_row.get("sap_deletion_indicators", ""),
        "SAP Non-Deleted Material Line Exists": good_material_line,
        "SAP Line Count": sap_row.get("sap_line_count", np.nan),
        "SAP Distinct Material Count": sap_row.get("sap_distinct_material_count", np.nan),
        "SAP PO Found (left10)": sap_po_found_left10,
        "SAP ME2N Line Match Found (PO+Material, InvDate Filter)": sap_line_match_found,
        "SAP Ordered Qty (PO+Material, InvDate Filter)": match_df["Order Quantity"].sum() if sap_line_match_found else np.nan,
        "SAP TBD Qty (PO+Material, InvDate Filter)": match_df["Still to be delivered (qty)"].sum() if sap_line_match_found else np.nan,
        "SAP TBI Qty (PO+Material, InvDate Filter)": match_df["Still to be invoiced (qty)"].sum() if sap_line_match_found else np.nan,
        "SAP TBI Val (PO+Material, InvDate Filter)": match_df["Still to be invoiced (val.)"].sum() if sap_line_match_found else np.nan,
        "SAP ME2N Matched Lines Count": int(match_df.shape[0]) if sap_line_match_found else 0,
    }


def match_result_from_output_row(row: pd.Series) -> MatchResult:
    """Rehydrate a MatchResult from the flattened output columns so
    categorize_row can run after the contract-pricing merge."""
    return MatchResult(
        found=bool(row["Match Type"] in [MATCH_PO_PART, MATCH_PO_ONLY]),
        match_type=row["Match Type"],
        po_found=bool(row["PO Found In HASP"]),
        candidate_count=0,
        hasp_qty_total=row.get("HASP Qty Total"),
        hasp_unit_price=row.get("HASP Unit Price"),
        hasp_invoice_amount=row.get("HASP Invoice Amount"),
        hasp_receipt_date=row.get("HASP Receipt Date"),
        qty_match=row.get("Qty Match"),
        price_match=row.get("Price Match"),
        amount_match=row.get("Amount Match"),
        details=row.get("Match Details", ""),
        match_reason=row.get("Match Reason", ""),
        hasp_reference_numbers=row.get("HASP Reference Numbers", ""),
        hasp_payment_amounts=(
            "" if pd.isna(row.get("HASP Payment Amounts", ""))
            else str(row.get("HASP Payment Amounts", ""))
        ),
        hasp_reversal_refs=(
            "" if pd.isna(row.get("HASP Reversal References", ""))
            else str(row.get("HASP Reversal References", ""))
        ),
        hasp_paid_dates=row.get("HASP Paid Dates", ""),
        hasp_est_payment_dates=row.get("HASP Est. Paymt. Dates", ""),
        hasp_clearing_numbers=row.get("HASP Clearing Numbers", ""),
        hasp_line_count=int(row.get("HASP Line Count", 0) or 0),
        hasp_blank_part_all=bool(row.get("HASP All Parts Blank", False)),
        hasp_distinct_part_count=int(row.get("HASP Distinct Part Count", 0) or 0),
        hasp_part_norm=str(row.get("HASP Part Norm", "") or ""),
        hasp_part_raw_text=str(row.get("HASP Part Raw Text", "") or ""),
        hasp_max_same_date_qty=row.get("HASP Max Same-Date Qty"),
    )

# =============================================================================
# MAIN PROCESSING PIPELINE
# =============================================================================
def process_workbook(input_file: str,
                     tx_sheet: Optional[str],
                     hasp_sheet: str,
                     output_file: Optional[str],
                     contract_file: Optional[str],
                     contract_sheet: Optional[str],
                     me2n_file: Optional[str],
                     me2n_sheet: Optional[str],
                     fbl1n_file: Optional[str] = None,
                     fbl1n_sheet: Optional[str] = None) -> Path:

    # Imported here (not at module top) to avoid a circular import:
    # fbl1n_enrichment imports shared helpers from this module at its top level.
    from fbl1n_enrichment import load_fbl1n_sheet, prepare_fbl1n_index, build_fbl1n_fields

    # --- Load sources ---
    xl = pd.ExcelFile(input_file, engine="openpyxl")
    tx, tx_raw, resolved_tx_sheet = load_transaction_sheet(xl, tx_sheet)
    hasp = load_hasp_sheet(xl, hasp_sheet)

    # me2n can be a separate workbook, or a sheet named 'me2n' in the input
    if not me2n_file and "me2n" in xl.sheet_names:
        me2n_file, me2n_sheet = input_file, "me2n"
    me2n_df = load_me2n_sheet(me2n_file, me2n_sheet) if me2n_file else None
    me2n_loaded = me2n_df is not None and not me2n_df.empty

    # FBL1N (vendor line items) can be a separate workbook, or a sheet named
    # 'FBL1N' (any capitalization) in the input workbook
    if not fbl1n_file:
        embedded_fbl1n = next((s for s in xl.sheet_names if s.strip().upper() == "FBL1N"), None)
        if embedded_fbl1n:
            fbl1n_file, fbl1n_sheet = input_file, embedded_fbl1n
    fbl1n_df = load_fbl1n_sheet(fbl1n_file, fbl1n_sheet) if fbl1n_file else None
    fbl1n_loaded = fbl1n_df is not None and not fbl1n_df.empty
    fbl1n_index = prepare_fbl1n_index(fbl1n_df) if fbl1n_loaded else {}

    contract_df = load_contract_pricing(contract_file, contract_sheet)

    # --- Build indexes ---
    contract_idx = prepare_contract_indexes(contract_df)
    indexes = prepare_hasp_indexes(hasp, relevant_pos=set(tx["PO_norm"].dropna()))
    me2n_idx = prepare_me2n_indexes(me2n_df) if me2n_loaded else None

    has_me2n_idx = me2n_idx is not None and not me2n_idx.empty
    sap_po_set = set(me2n_idx["PO_norm"]) if has_me2n_idx else set()
    me2n_by_po = {r["PO_norm"]: r for _, r in me2n_idx.iterrows()} if has_me2n_idx else {}
    me2n_rows_by_po = dict(iter(me2n_df.groupby("PO_norm"))) if me2n_loaded else {}

    # --- Match each transaction to HASP and attach SAP fields ---
    results = []
    for _, row in tx.iterrows():
        match = match_transaction(row, indexes)

        row_inv_dt = pd.to_datetime(row.get("Invoice Date"), errors="coerce")
        row_receipt_dt = pd.to_datetime(match.hasp_receipt_date, errors="coerce") if match.found else pd.NaT

        output_row = row.to_dict()
        output_row.update({
            "Transaction Sheet": resolved_tx_sheet,
            "Match Type": match.match_type,
            "Match Reason": match.match_reason,
            "PO Found In HASP": match.po_found,
            "PO Match Recovered By Normalization": match.normalization_recovered_po_match,
            "Matched HASP Rows": match.matched_hasp_rows,
            "Matched HASP Raw POs": match.matched_hasp_raw_pos,
            "Matched HASP Normalized POs": match.matched_hasp_norm_pos,
            "HASP Reference Numbers": match.hasp_reference_numbers,
            "HASP Payment Amounts": match.hasp_payment_amounts,
            "HASP Reversal References": match.hasp_reversal_refs,
            "HASP Paid Dates": match.hasp_paid_dates,
            "HASP Est. Paymt. Dates": match.hasp_est_payment_dates,
            "HASP Clearing Numbers": match.hasp_clearing_numbers,
            "HASP Qty Total": match.hasp_qty_total,
            "HASP Unit Price": match.hasp_unit_price,
            "HASP Invoice Amount": match.hasp_invoice_amount,
            "HASP Receipt Date": match.hasp_receipt_date,
            "Qty Match": match.qty_match,
            "Price Match": match.price_match,
            "Amount Match": match.amount_match,
            "Match Details": match.details,
            "HASP Line Count": match.hasp_line_count,
            "HASP All Parts Blank": match.hasp_blank_part_all,
            "HASP Distinct Part Count": match.hasp_distinct_part_count,
            "HASP Part Norm": match.hasp_part_norm,
            "HASP Part Raw Text": match.hasp_part_raw_text,
            "HASP Max Same-Date Qty": match.hasp_max_same_date_qty,
            "Multiple References Same GR Date": match.hasp_multi_ref_same_gr_date,
            # True part difference only: a PO-only fallback with a part on
            # both sides means the input part is not among the PO's HASP
            # parts (PO+Part matches are equal by construction; a blank part
            # on either side is missing, not different).
            "Part Number Mismatch (HASP vs Client)": bool(
                match.match_type == MATCH_PO_ONLY
                and str(row.get("Part_norm") or "").strip()
                and match.hasp_distinct_part_count > 0
            ),
            # The matched goods receipt predates the invoice (delivered
            # before invoiced); informational, the categories still apply.
            "Delivered Before Invoiced": bool(
                pd.notna(row_receipt_dt) and pd.notna(row_inv_dt) and row_receipt_dt < row_inv_dt
            ),
        })
        output_row.update(build_sap_fields(row, sap_po_set, me2n_by_po, me2n_rows_by_po))
        output_row.update(build_fbl1n_fields(row.get("InvoiceKey_norm", ""), fbl1n_index))
        results.append(output_row)

    result_df = pd.DataFrame(results)
    result_df = enrich_with_contract_pricing(result_df, contract_idx)

    # --- Categorize and build output comments ---
    categories, reasons, comments = [], [], []
    for _, row in result_df.iterrows():
        category, reason = categorize_row(row, match_result_from_output_row(row))
        categories.append(category)
        reasons.append(reason)
        comments.append(build_output_comment(category, row, reason))
    result_df["Category"], result_df["Reason"], result_df["Output Comment"] = categories, reasons, comments

    # --- Summaries ---
    category_summary = (
        result_df.groupby(["Category", "Match Type"], dropna=False)
        .size()
        .reset_index(name="Count")
        .sort_values(["Category", "Count"], ascending=[True, False])
    )

    run_summary = build_run_summary(result_df, hasp, contract_df is not None, me2n_loaded, me2n_idx,
                                    fbl1n_loaded, fbl1n_index)

    # --- Write output workbook ---
    # This is the output I/O boundary: to persist results to a SQL database
    # instead, replace this ExcelWriter block with inserts of the same frames.
    if output_file is None:
        input_path = Path(input_file)
        output_file = str(input_path.with_name(f"{input_path.stem}_categorized.xlsx"))

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        result_df.to_excel(writer, index=False, sheet_name="Categorized")
        category_summary.to_excel(writer, index=False, sheet_name="Summary")
        run_summary.to_excel(writer, index=False, sheet_name="Run_Summary")
        tx.to_excel(writer, index=False, sheet_name="Transaction_Normalized")
        hasp.to_excel(writer, index=False, sheet_name="HASP_Normalized")
        if contract_df is not None:
            contract_df.to_excel(writer, index=False, sheet_name="Contract_Pricing_Normalized")
        if me2n_df is not None:
            me2n_df.to_excel(writer, index=False, sheet_name="me2n_Normalized")
        if fbl1n_df is not None:
            fbl1n_df.to_excel(writer, index=False, sheet_name="FBL1N_Normalized")

        # Bold the header row on every sheet (visual styling only)
        header_font = Font(bold=True)
        for sheet in writer.sheets.values():
            for cell in sheet[1]:
                cell.font = header_font

    return Path(output_file)

# =============================================================================
# CLI PARSER & ENTRY POINT
# =============================================================================

def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Categorize transaction lines using HASP and SAP me2n (plus optional contract pricing)."
    )
    parser.add_argument("input_file", help="Path to the source .xlsx workbook (Transactions + HASP)")
    parser.add_argument("--tx-sheet", default=None, help="Transaction sheet name. Defaults to first non-HASP sheet.")
    parser.add_argument("--hasp-sheet", default="HASP", help="HASP sheet name (default: HASP)")
    parser.add_argument("--out", default=None, help="Output .xlsx path (default: _categorized.xlsx)")
    parser.add_argument("--contract-file", default=None, help="Optional separate contract pricing workbook path")
    parser.add_argument("--contract-sheet", default=None, help="Optional contract pricing sheet name.")
    parser.add_argument("--me2n-file", default=None, help="Optional me2n SAP export workbook path")
    parser.add_argument("--me2n-sheet", default=None, help="Optional me2n sheet name")
    parser.add_argument("--fbl1n-file", default=None, help="Optional FBL1N SAP vendor line items export workbook path")
    parser.add_argument("--fbl1n-sheet", default=None, help="Optional FBL1N sheet name")
    return parser

def main() -> None:
    parser = build_parser()
    args = parser.parse_args()
    output_path = process_workbook(
        args.input_file,
        args.tx_sheet,
        args.hasp_sheet,
        args.out,
        args.contract_file,
        args.contract_sheet,
        args.me2n_file,
        args.me2n_sheet,
        args.fbl1n_file,
        args.fbl1n_sheet,
    )
    print(f"Done. Wrote: {output_path}")

if __name__ == "__main__":
    main()
