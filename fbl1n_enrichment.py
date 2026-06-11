#!/usr/bin/env python3
"""FBL1N (SAP vendor line items) enrichment for categorize_transactions.

Loads a standard FBL1N export and summarizes payment information per vendor
invoice reference. categorize_transactions.process_workbook uses this to
append actual payment details (clearing dates and amounts paid) to the
H12 'Paid, Not Offset' output comments.

Matching is by INVOICE NUMBER ONLY: the transaction 'Invoice No' is matched
against the FBL1N 'Reference' column, both normalized with
invoice_match_key (Excel '.0' float artifact stripped, then A-Z0-9 only),
so 'INV-001', 'inv 001', and a numeric 12345.0 all match cleanly.
"""
from __future__ import annotations
from typing import Optional, Dict, Any
import numpy as np
import pandas as pd

# categorize_transactions imports this module lazily (inside process_workbook),
# so this top-level import never sees a partially initialized module.
from categorize_transactions import (
    norm_text,
    to_num,
    parse_dates,
    strip_excel_float_suffix,
    invoice_match_key,
    join_unique_dates,
    join_unique_text,
    format_currency_list,
)

# =============================================================================
# CONSTANTS
# =============================================================================
# Columns always present in the output, so the Categorized sheet schema is
# stable whether or not an FBL1N report was supplied.
FBL1N_NO_MATCH_FIELDS: Dict[str, Any] = {
    "FBL1N Match Found": False,
    "FBL1N Clearing Dates": "",
    "FBL1N Amounts Paid": "",
    "FBL1N Clearing Documents": "",
    "FBL1N Line Count": 0,
}


# =============================================================================
# DATA ACCESS LAYER — FBL1N Excel loader (swap this for a SQL query later)
# =============================================================================
def load_fbl1n_sheet(fbl1n_file: Optional[str], fbl1n_sheet: Optional[str]) -> Optional[pd.DataFrame]:
    """
    Load a standard SAP FBL1N (vendor line items) export. Columns are picked
    by case-insensitive header name with partial-name fallback, since SAP
    export layouts vary (same approach as the me2n loader). Expected headers:
    Reference, Clearing Date, Amount in local currency, Document Number,
    Document Type, Document Date, Posting Date, Clearing Document.

    A SQL replacement must return a DataFrame with those columns plus:
      _fbl1n_row (source row number),
      Reference_key (invoice_match_key of Reference — the join key),
      Clearing Date / Document Date / Posting Date (datetime),
      Amount in local currency (float),
      Clearing Document_norm / Document Number_norm (text minus Excel '.0').
    """
    if not fbl1n_file:
        return None
    xl = pd.ExcelFile(fbl1n_file, engine="openpyxl")
    if fbl1n_sheet is None:
        fbl1n_sheet = xl.sheet_names[0]
    raw = pd.read_excel(xl, sheet_name=fbl1n_sheet, header=0, engine="openpyxl")

    def pick(colname: str) -> pd.Series:
        # exact (normalized) header match first, so e.g. 'Document Number'
        # never partial-hits 'Clearing Document'
        for c in raw.columns:
            if norm_text(c) == norm_text(colname):
                return raw[c]
        # fallback: try partials
        for c in raw.columns:
            if norm_text(colname) in norm_text(c):
                return raw[c]
        return pd.Series([np.nan] * len(raw))

    out = pd.DataFrame({
        "Reference": pick("Reference"),
        "Clearing Date": pick("Clearing Date"),
        "Amount in local currency": pick("Amount in local currency"),
        "Document Number": pick("Document Number"),
        "Document Type": pick("Document Type"),
        "Document Date": pick("Document Date"),
        "Posting Date": pick("Posting Date"),
        "Clearing Document": pick("Clearing Document"),
    })
    out["_fbl1n_row"] = raw.index + 2
    out["Reference_key"] = out["Reference"].map(invoice_match_key)
    out["Clearing Date"] = parse_dates(out["Clearing Date"])
    out["Document Date"] = parse_dates(out["Document Date"])
    out["Posting Date"] = parse_dates(out["Posting Date"])
    out["Amount in local currency"] = out["Amount in local currency"].map(to_num)
    out["Clearing Document_norm"] = out["Clearing Document"].map(lambda x: strip_excel_float_suffix(norm_text(x)))
    out["Document Number_norm"] = out["Document Number"].map(lambda x: strip_excel_float_suffix(norm_text(x)))
    return out


# =============================================================================
# LOOKUP INDEX (payment summary per invoice reference)
# =============================================================================
def prepare_fbl1n_index(fbl1n: Optional[pd.DataFrame]) -> Dict[str, Dict[str, Any]]:
    """
    Summarize FBL1N lines per normalized invoice reference.

    Only lines with a Clearing Date count as paid — they feed the clearing
    dates and amounts. Open items (no clearing date) still count toward the
    line count. Rows with a blank Reference (SAP totals rows) are skipped.

    Amounts are shown as absolute values: vendor invoices post as credits
    (negative) in FBL1N, but the comment reads 'payment of $X'. The raw
    signed values stay untouched on the FBL1N_Normalized output sheet.
    """
    if fbl1n is None or fbl1n.empty:
        return {}

    index: Dict[str, Dict[str, Any]] = {}
    for ref_key, sub in fbl1n.groupby("Reference_key", dropna=False):
        if not str(ref_key or "").strip():
            continue
        cleared = sub[sub["Clearing Date"].notna()]
        amounts = [abs(a) for a in cleared["Amount in local currency"].dropna()]
        index[str(ref_key)] = {
            "clearing_dates": join_unique_dates(cleared["Clearing Date"]),
            "amounts_paid": format_currency_list(amounts) if amounts else "",
            "clearing_documents": join_unique_text(cleared["Clearing Document_norm"]),
            "line_count": int(len(sub)),
        }
    return index


# =============================================================================
# PER-ROW OUTPUT FIELDS
# =============================================================================
def build_fbl1n_fields(invoice_key: str, fbl1n_index: Dict[str, Dict[str, Any]]) -> Dict[str, Any]:
    """
    Build the 'FBL1N ...' output columns for one transaction row, looked up
    by the row's normalized invoice key. Always returns the full column set
    (empty/False when there is no match or no FBL1N data at all).
    """
    entry = fbl1n_index.get(str(invoice_key)) if str(invoice_key or "").strip() else None
    if not entry:
        return dict(FBL1N_NO_MATCH_FIELDS)
    return {
        "FBL1N Match Found": True,
        "FBL1N Clearing Dates": entry["clearing_dates"],
        "FBL1N Amounts Paid": entry["amounts_paid"],
        "FBL1N Clearing Documents": entry["clearing_documents"],
        "FBL1N Line Count": entry["line_count"],
    }
