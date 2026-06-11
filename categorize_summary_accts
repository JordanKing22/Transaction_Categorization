#!/usr/bin/env python3
"""
Reconcile emailed invoices (folder of .xlsx files) vs SUMMARY ACCTS and HASP workbooks.

UPDATED per request:
- Emailed totals: sum Consolidated!T18 through T(last non-empty row based on column D), inclusive.
- Filter output to only include invoice keys present in an email list workbook/sheet.
- Write outputs to a sheet named 'recon' in the output workbook (and keep 'Exceptions' as a second sheet).

Original rules (adjusted where noted):
- Key for emailed invoices = first 10 characters of the file name (basename, without path).
- Emailed invoice line items: sheet "Consolidated", sum column T for rows 18..last_nonempty_in_D (inclusive).
- SUMMARY ACCTS:
  - Key = first 10 digits of column "SUMMARY INVOICE" (column T)
  - Amount = column "Total Invoice Amount (USD)" (column R)
  - Multiple lines per summary invoice: sum by key.
- HASP:
  - Key = first 10 digits of "Ref. Number" (column A)
  - Invoice Amount = column "Invoice Amount" (column L)
  - Purchase Order = column "PO Number" (column E)
  - Paid details available (Paid Amt., Paid Date, Clearing Number), included for visibility.

Decision notes:
- If emailed total == summary total == hasp total: "Payment Pending"
- If emailed total == hasp total but != summary total: "ACCT Action Required"
- If hasp total > emailed total: "Overpayment"
- If hasp total < emailed total: "Underpayment"

Outputs:
- Excel file with two sheets:
  1) "recon" — per-invoice amounts, deltas, notes, line counts, PO info, HASP paid details (FILTERED to email list if provided)
  2) "Exceptions" — subset where anything mismatches or data missing

Usage:
python reconcile_invoices.py \
    --emailed-folder "path" \
    --summary "SUMMARY ACCTS.xlsx" \
    --hasp "HASP.xlsx" \
    --out "recon_report.xlsx" \
    [--email-list "WorkbookWithList.xlsx" --email-sheet "recon" --email-column "A" --email-start-row 2]
"""

import argparse
import os
from pathlib import Path
from typing import Dict, List, Tuple, Optional, Any, Set
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string


# ---------------------------
# Helpers
# ---------------------------

def first_10_chars(s: Any) -> str:
    """Return first 10 characters of a value coerced to string; handles None gracefully."""
    if s is None:
        return ""
    s = str(s).strip()
    return s[:10]


def coerce_number(x: Any) -> float:
    """Coerce cell content to float. Handles numbers, currency strings ($, commas), and None."""
    if x is None:
        return 0.0
    if isinstance(x, (int, float)):
        return float(x)
    s = str(x).strip()
    if s == "":
        return 0.0
    # Strip common currency formatting
    s = s.replace(",", "").replace("$", "")
    # Handle negatives like (123.45)
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    try:
        return float(s)
    except ValueError:
        # If not parseable, return 0.0 but flagging could be added
        return 0.0


def find_last_nonempty_in_column(ws, col_letter: str, start_row: int) -> Optional[int]:
    """
    Scan upward in a single column to find the last row with a non-empty value at or below start_row.
    Returns 1-based row index or None if nothing found.
    """
    col_idx = column_index_from_string(col_letter)
    for r in range(ws.max_row, start_row - 1, -1):
        val = ws.cell(row=r, column=col_idx).value
        if val not in (None, "") and str(val).strip() != "":
            return r
    return None


def round2(x: float) -> float:
    """Round to 2 decimals for neat presentation."""
    return float(pd.Series([x]).round(2).iloc[0])


def amounts_match(a: float, b: float, tol: float = 0.01) -> bool:
    """Compare amounts within tolerance."""
    return abs((a or 0.0) - (b or 0.0)) <= tol


def find_last_nonempty_in_column(ws, col_letter: str, start_row: int) -> Optional[int]:
    """Scan upward in a single column to find the last row with a non-empty value at or below start_row."""
    col_idx = column_index_from_string(col_letter)
    for r in range(ws.max_row, start_row - 1, -1):
        v = ws.cell(row=r, column=col_idx).value
        if v is not None and str(v).strip() != "":
            return r
    return None


# ---------------------------
# Email list workbook
# ---------------------------

def read_email_list_keys(
    workbook_path: Path,
    sheet_name: str = "recon",
    column_letter: str = "A",
    start_row: int = 2
) -> Set[str]:
    """
    Read a vertical list of values from the given sheet/column and return a set of keys
    derived as first 10 characters of each non-empty cell.
    Intended for filtering the final report to only these keys.
    """
    wb = load_workbook(filename=str(workbook_path), data_only=True)
    if sheet_name not in wb.sheetnames:
        raise FileNotFoundError(f"Sheet '{sheet_name}' not found in {workbook_path}")
    ws = wb[sheet_name]
    col_idx = column_index_from_string(column_letter)
    keys: Set[str] = set()
    for r in range(start_row, ws.max_row + 1):
        val = ws.cell(row=r, column=col_idx).value
        if val is None:
            continue
        k = first_10_chars(val)
        if k:
            keys.add(k)
    return keys


# ---------------------------
# Emailed Invoices (folder of .xlsx)
# ---------------------------


def read_emailed_invoices(folder_path: Path) -> Dict[str, Dict[str, Any]]:
    """
    Read all .xlsx files in the folder and compute totals from the Consolidated sheet:
    - Identify the Consolidated sheet by name (case-insensitive). If exact not found, pick the right-most
      sheet whose name contains 'consolidated'. If still not found, skip the file.
    - On row 17, locate the header cell whose normalized text equals 'USD Total' (case-insensitive; ignore spaces).
    - Sum that column from row 18 down to the last non-empty row determined by column D (inclusive).
    - Line count = rows in that range with any content across A:AA.
    Return mapping: key -> { 'emailed_amount': float, 'emailed_line_count': int, 'file_name': str }
    """
    results: Dict[str, Dict[str, Any]] = {}
    min_col_idx = column_index_from_string('A')
    max_col_idx = column_index_from_string('AA')
    header_row = 17
    start_row = 18

    for filepath in folder_path.glob("*.xlsx"):
        fname = filepath.name
        key = first_10_chars(fname)

        try:
            wb = load_workbook(filename=str(filepath), data_only=True)

            # --- Find the 'Consolidated' sheet robustly ---
            ws = None
            # 1) exact match
            for sh in wb.worksheets:
                if sh.title.strip().lower() == "consolidated":
                    ws = sh
                    break
            # 2) name contains 'consolidated' (prefer right-most)
            if ws is None:
                candidates = [sh for sh in wb.worksheets if "consolidated" in sh.title.strip().lower()]
                if candidates:
                    ws = candidates[-1]
            if ws is None:
                # If not found, skip to avoid reading wrong tab
                results[key] = {
                    "emailed_amount": 0.0,
                    "emailed_line_count": 0,
                    "file_name": fname,
                    "error": "Consolidated sheet not found"
                }
                continue

            # --- Find the 'USD Total' header on row 17 and its column ---
            sum_col_idx = None
            for c in range(min_col_idx, max_col_idx + 1):
                val = ws.cell(row=header_row, column=c).value
                if val is None:
                    continue
                # Normalize: case-insensitive, ignore internal spaces
                norm = "".join(str(val).strip().split()).lower()  # e.g., "USD Total" -> "usdtotal"
                if norm == "usdtotal":
                    sum_col_idx = c
                    break

            # Fallback: if header not found, try common columns (U, T, R)
            if sum_col_idx is None:
                for letter in ("U", "T", "R"):
                    cidx = column_index_from_string(letter)
                    v = ws.cell(row=header_row, column=cidx).value
                    if v and "usd" in str(v).lower():
                        sum_col_idx = cidx
                        break
            if sum_col_idx is None:
                results[key] = {
                    "emailed_amount": 0.0,
                    "emailed_line_count": 0,
                    "file_name": fname,
                    "error": "USD Total header not found on row 17"
                }
                continue

            # --- Determine last row by non-empty values in column D ---
            last_row = find_last_nonempty_in_column(ws, col_letter='D', start_row=start_row)
            if last_row is None or last_row < start_row:
                results[key] = {
                    "emailed_amount": 0.0,
                    "emailed_line_count": 0,
                    "file_name": fname,
                    "error": f"No data rows from {start_row} down anchored by column D"
                }
                continue

            # --- Sum and count lines ---
            total = 0.0
            line_count = 0
            for r in range(start_row, last_row + 1):
                # Count a line if ANY content exists across A:AA
                row_has_content = any(
                    ws.cell(row=r, column=c).value not in (None, "")
                    for c in range(min_col_idx, max_col_idx + 1)
                )
                if row_has_content:
                    line_count += 1

                # Sum the detected 'USD Total' column
                val = ws.cell(row=r, column=sum_col_idx).value
                total += coerce_number(val)

            results[key] = {
                "emailed_amount": round2(total),
                "emailed_line_count": line_count,
                "file_name": fname,
            }

        except Exception as e:
            results[key] = {
                "emailed_amount": 0.0,
                "emailed_line_count": 0,
                "file_name": fname,
                "error": f"Failed to parse: {e}",
            }

    return results



# ---------------------------
# SUMMARY ACCTS
# ---------------------------

def read_summary_accts(summary_path: Path) -> Dict[str, Dict[str, Any]]:
    """
    Read SUMMARY ACCTS workbook. Expect columns:
      - 'SUMMARY INVOICE' (key source, first 10 digits)
      - 'Total Invoice Amount (USD)' (amount to sum)
    Returns: key -> { 'summary_amount': float, 'summary_line_count': int }
    """
    df = pd.read_excel(summary_path, dtype=str)  # read as strings first; coerce later
    # Normalize column names to handle minor variations
    cols = {c.strip(): c for c in df.columns}
    def get_col(*options):
        for opt in options:
            if opt in cols:
                return cols[opt]
        raise KeyError(f"Missing required column. Tried options: {options}")

    col_summary_invoice = get_col("SUMMARY INVOICE")
    col_total_amount = get_col("Total Invoice Amount (USD)")

    # Create numeric column for amount
    df["_total_amount_num"] = df[col_total_amount].apply(coerce_number)
    # Key is first 10 characters of SUMMARY INVOICE
    df["_key"] = df[col_summary_invoice].apply(first_10_chars)

    grp = df.groupby("_key", dropna=False).agg(
        summary_amount=("_total_amount_num", "sum"),
        summary_line_count=("_total_amount_num", "count"),
    ).reset_index()

    out: Dict[str, Dict[str, Any]] = {}
    for _, row in grp.iterrows():
        k = row["_key"]
        out[k] = {
            "summary_amount": round2(float(row["summary_amount"])),
            "summary_line_count": int(row["summary_line_count"]),
        }
    return out


# ---------------------------
# HASP
# ---------------------------

def read_hasp(hasp_path: Path) -> Dict[str, Dict[str, Any]]:
    """
    Read HASP workbook. Expect columns:
      - 'Ref. Number' (key source, first 10 digits)
      - 'Invoice Amount' (amount to sum)
      - 'PO Number' (optional aggregation)
      - 'Paid Amt.' (optional visibility)
      - 'Paid Date' (optional visibility)
      - 'Clearing Number' (optional visibility)
    Returns: key -> { 'hasp_amount': float, 'po_numbers': str, 'hasp_paid_amount': float, 'paid_date_any': str, 'clearing_numbers': str }
    """
    df = pd.read_excel(hasp_path, dtype=str)
    cols = {c.strip(): c for c in df.columns}
    def get_col(*options):
        for opt in options:
            if opt in cols:
                return cols[opt]
        raise KeyError(f"Missing required column. Tried options: {options}")

    col_ref = get_col("Ref. Number")
    col_inv_amt = get_col("Invoice Amount")
    col_po = cols.get("PO Number")
    col_paid_amt = cols.get("Paid Amt.")
    col_paid_date = cols.get("Paid Date")
    col_clearing = cols.get("Clearing Number")

    df["_key"] = df[col_ref].apply(first_10_chars)
    df["_inv_amt_num"] = df[col_inv_amt].apply(coerce_number)
    if col_paid_amt:
        df["_paid_amt_num"] = df[col_paid_amt].apply(coerce_number)
    else:
        df["_paid_amt_num"] = 0.0

    # Aggregate by key
    agg_dict = {
        "hasp_amount": ("_inv_amt_num", "sum"),
        "hasp_paid_amount": ("_paid_amt_num", "sum"),
    }
    grp = df.groupby("_key", dropna=False).agg(**agg_dict).reset_index()

    # Build auxiliary fields (POs, Paid Date, Clearing)
    def unique_join(series):
        return ", ".join(sorted({str(x).strip() for x in series if pd.notna(x) and str(x).strip() != ""}))

    extras = df.groupby("_key").agg(
        po_numbers=(col_po, unique_join) if col_po else ("_key", lambda s: ""),
        paid_date_any=(col_paid_date, unique_join) if col_paid_date else ("_key", lambda s: ""),
        clearing_numbers=(col_clearing, unique_join) if col_clearing else ("_key", lambda s: ""),
    ).reset_index()

    merged = pd.merge(grp, extras, on="_key", how="left")

    out: Dict[str, Dict[str, Any]] = {}
    for _, row in merged.iterrows():
        k = row["_key"]
        out[k] = {
            "hasp_amount": round2(float(row["hasp_amount"])),
            "hasp_paid_amount": round2(float(row["hasp_paid_amount"])),
            "po_numbers": row.get("po_numbers", ""),
            "paid_date_any": row.get("paid_date_any", ""),
            "clearing_numbers": row.get("clearing_numbers", ""),
        }
    return out


# ---------------------------
# Reconciliation logic
# ---------------------------

def determine_note(emailed_amt: float, summary_amt: Optional[float], hasp_amt: Optional[float]) -> str:
    """
    Apply decision rules with small tolerance.
    """
    s_ok = summary_amt is not None
    h_ok = hasp_amt is not None

    if s_ok and h_ok and amounts_match(emailed_amt, summary_amt) and amounts_match(emailed_amt, hasp_amt):
        return "Payment Pending"
    if h_ok and amounts_match(emailed_amt, hasp_amt) and (not s_ok or not amounts_match(emailed_amt, summary_amt)):
        return "ACCT Action Required"
    if h_ok and (hasp_amt - emailed_amt) > 0.04:
        return "Overpayment"
    if h_ok and (emailed_amt - hasp_amt) > 0.04:
        return "Underpayment"
    # If missing data or indeterminate, return blank/needs review
    return "Needs Review"


def build_report(
    emailed: Dict[str, Dict[str, Any]],
    summary: Dict[str, Dict[str, Any]],
    hasp: Dict[str, Dict[str, Any]],
    filter_keys: Optional[Set[str]] = None
) -> pd.DataFrame:
    """
    Merge sources by key and compute differences & notes.
    If filter_keys is provided, only those keys are included.
    """
    # Only use keys that exist in emailed invoices (instead of union of all sources)
    all_keys = set(emailed.keys())
    if filter_keys is not None and len(filter_keys) > 0:
        all_keys = all_keys & filter_keys
    all_keys = sorted(all_keys)

    rows = []
    for k in all_keys:
        e = emailed.get(k, {})
        s = summary.get(k, {})
        h = hasp.get(k, {})

        emailed_amt = e.get("emailed_amount", 0.0)
        summary_amt = s.get("summary_amount", None)
        hasp_amt = h.get("hasp_amount", None)

        note = determine_note(emailed_amt, summary_amt, hasp_amt)

        diff_emailed_vs_hasp = None
        diff_emailed_vs_summary = None
        if hasp_amt is not None:
            diff_emailed_vs_hasp = round2(emailed_amt - hasp_amt)
        if summary_amt is not None:
            diff_emailed_vs_summary = round2(emailed_amt - summary_amt)

        line_mismatch_flag = None
        if "emailed_line_count" in e and "summary_line_count" in s:
            line_mismatch_flag = (e.get("emailed_line_count", 0) != s.get("summary_line_count", 0))

        rows.append({
            "Invoice Key (first 10 chars)": k,
            "Emailed Amount": emailed_amt,
            "Emailed Line Count": e.get("emailed_line_count", None),
            "Emailed File": e.get("file_name", None),

            "SUMMARY ACCTS Amount": summary_amt,
            "SUMMARY ACCTS Line Count": s.get("summary_line_count", None),

            "HASP Invoice Amount": hasp_amt,
            "HASP Paid Amount": h.get("hasp_paid_amount", None),
            "HASP PO Numbers": h.get("po_numbers", None),
            "HASP Paid Date(s)": h.get("paid_date_any", None),
            "HASP Clearing Number(s)": h.get("clearing_numbers", None),

            "Δ Emailed - HASP": diff_emailed_vs_hasp,
            "Δ Emailed - SUMMARY": diff_emailed_vs_summary,
            "Lines Mismatch (Emailed vs Summary)": line_mismatch_flag,
            "Note": note,
        })

    df = pd.DataFrame(rows)
    df = df.sort_values(by=["Note", "Invoice Key (first 10 chars)"], ascending=[True, True])
    return df



def write_excel_report(df: pd.DataFrame, out_path: Path) -> None:
    """
    Write Excel with:
      - recon (filtered/all depending on provided list)
      - Exceptions (mismatches or missing)
    Replace sheets if file exists; otherwise create new file.
    """
    exceptions = df[
        (df["Note"] != "Payment Pending") |
        (df["Lines Mismatch (Emailed vs Summary)"] == True) |
        (df["SUMMARY ACCTS Amount"].isna()) |
        (df["HASP Invoice Amount"].isna())
    ].copy()

    if out_path.exists():
        # Append mode, OK to use if_sheet_exists
        with pd.ExcelWriter(out_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            df.to_excel(writer, sheet_name="recon", index=False)
            exceptions.to_excel(writer, sheet_name="Exceptions", index=False)
    else:
        # Write mode; do NOT pass if_sheet_exists
        with pd.ExcelWriter(out_path, engine="openpyxl", mode="w") as writer:
            df.to_excel(writer, sheet_name="recon", index=False)
            exceptions.to_excel(writer, sheet_name="Exceptions", index=False)



# ---------------------------
# Main
# ---------------------------

def main():
    parser = argparse.ArgumentParser(description="Reconcile emailed invoices vs SUMMARY ACCTS and HASP.")
    parser.add_argument("--emailed-folder", required=True, help="Folder containing emailed invoice .xlsx files")
    parser.add_argument("--summary", required=True, help="Path to SUMMARY ACCTS .xlsx")
    parser.add_argument("--hasp", required=True, help="Path to HASP .xlsx")
    parser.add_argument("--out", required=True, help="Output Excel report path")
    # New: Email list options
    parser.add_argument("--email-list", required=False, help="Workbook path containing the email list (keys)")
    parser.add_argument("--email-sheet", default="recon", help="Sheet name where the list resides (default: recon)")
    parser.add_argument("--email-column", default="A", help="Column letter for the list (default: A)")
    parser.add_argument("--email-start-row", type=int, default=2, help="Start row for the list (default: 2)")
    args = parser.parse_args()

    emailed_folder = Path(args.emailed_folder)
    summary_path = Path(args.summary)
    hasp_path = Path(args.hasp)
    out_path = Path(args.out)

    if not emailed_folder.exists() or not emailed_folder.is_dir():
        raise FileNotFoundError(f"Emailed folder not found or not a directory: {emailed_folder}")
    if not summary_path.exists():
        raise FileNotFoundError(f"SUMMARY ACCTS file not found: {summary_path}")
    if not hasp_path.exists():
        raise FileNotFoundError(f"HASP file not found: {hasp_path}")

    filter_keys: Optional[Set[str]] = None
    if args.email_list:
        email_list_path = Path(args.email_list)
        if not email_list_path.exists():
            raise FileNotFoundError(f"Email list workbook not found: {email_list_path}")
        print(f"Reading email list from {email_list_path} [{args.email_sheet}!{args.email_column}{args.email_start_row}:...]")
        filter_keys = read_email_list_keys(
            email_list_path,
            sheet_name=args.email_sheet,
            column_letter=args.email_column,
            start_row=args.email_start_row
        )
        print(f"Loaded {len(filter_keys)} keys from email list.")

    print("Reading emailed invoices...")
    emailed = read_emailed_invoices(emailed_folder)
    print(f"Found {len(emailed)} emailed invoice keys.")

    print("Reading SUMMARY ACCTS...")
    summary = read_summary_accts(summary_path)
    print(f"Found {len(summary)} summary keys.")

    print("Reading HASP...")
    hasp = read_hasp(hasp_path)
    print(f"Found {len(hasp)} HASP keys.")

    print("Building report...")
    df = build_report(emailed, summary, hasp, filter_keys=filter_keys)

    print("Writing Excel report (recon + Exceptions)...")
    write_excel_report(df, out_path)

    print(f"Done. Report written to: {out_path}")


if __name__ == "__main__":
    main()
