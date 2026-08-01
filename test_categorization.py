#!/usr/bin/env python3
"""Categorization tests for the pricing and quantity branches.

Covers:
  - H21 ERS Adjustment: contract price above HASP unit price, and the
    legacy path where the invoice price is below the contract price
  - H04 Incorrect Price: invoice price above the contract price
  - H11 Overpayment: negative amounts (Requires Review) and HASP price
    above the contract price (Requires Additional Review)
  - Tolerance boundary: price differences within PRICE_TOL must NOT
    trigger any pricing category
  - Partial deliveries: H05 Incorrect Quantity takes precedence over
    H07 POD Requested whenever the HASP quantity disagrees with the
    invoice quantity. H07 fires only when the invoice quantity equals
    the SAP ordered quantity (and HASP, when matched) while SAP still
    shows open delivery (Still to be delivered != 0).
  - H22 Credit Note fires on SAP deletion indicator 'L' (not 'X')
  - Every category produces a dated Output Comment carrying the key
    qty/price values behind the decision

Run with:
    python -m unittest test_categorization -v
or:
    python test_categorization.py
"""
from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

import pandas as pd

import categorize_transactions as ct

INVOICE_DATE = "2025-06-01"   # inside the 2025 contract-price window
DUE_DATE = "2025-07-01"
RECEIPT_DATE = "2025-06-05"   # on/after the invoice date so receipts qualify
ME2N_DOC_DATE = "2025-06-15"  # on/after the invoice date so SAP lines qualify


# -----------------------------
# Synthetic workbook builders (positional layouts per TX/HASP/CONTRACT maps)
# -----------------------------

def blank_frame(n_rows: int, n_cols: int) -> pd.DataFrame:
    frame = pd.DataFrame({i: pd.Series([None] * n_rows, dtype=object) for i in range(n_cols)})
    frame.columns = [f"col{i}" for i in range(n_cols)]
    return frame


def col(letter: str) -> int:
    return ct.col_letter_to_index(letter)


def build_tx(rows) -> pd.DataFrame:
    """rows: dicts with po, invoice_no, part, qty, price, total, ar (optional)."""
    tx = blank_frame(len(rows), 22)  # through column V for the PO validity rule
    for i, r in enumerate(rows):
        tx.iloc[i, col("H")] = r["po"]
        tx.iloc[i, col("J")] = r["invoice_no"]
        tx.iloc[i, col("K")] = INVOICE_DATE
        tx.iloc[i, col("L")] = DUE_DATE
        tx.iloc[i, col("M")] = r["part"]
        tx.iloc[i, col("N")] = r["qty"]
        tx.iloc[i, col("O")] = "EA"
        tx.iloc[i, col("Q")] = r["price"]
        tx.iloc[i, col("R")] = r["total"]
        tx.iloc[i, col("S")] = r.get("ar", r["total"])
    return tx


def build_hasp(rows) -> pd.DataFrame:
    """rows: dicts with po, part, qty, price, amount, clearing (optional),
    receipt (optional, defaults to RECEIPT_DATE), ref (optional reference
    number, defaults to a distinct 9000+i per line), est (optional est.
    payment date, defaults to 2025-07-15)."""
    hasp = blank_frame(len(rows), 27)  # through column AA
    for i, r in enumerate(rows):
        hasp.iloc[i, col("B")] = r.get("ref", 9000 + i)  # reference number
        hasp.iloc[i, col("F")] = r["po"]
        hasp.iloc[i, col("H")] = r["part"]
        hasp.iloc[i, col("I")] = r["qty"]
        hasp.iloc[i, col("J")] = "EA"
        hasp.iloc[i, col("L")] = r["price"]
        hasp.iloc[i, col("M")] = r["amount"]
        hasp.iloc[i, col("Q")] = r.get("est", "2025-07-15")  # est. payment date
        hasp.iloc[i, col("AA")] = r.get("receipt", RECEIPT_DATE)
        if r.get("clearing") is not None:
            hasp.iloc[i, col("R")] = "2025-06-20"       # paid date
            hasp.iloc[i, col("S")] = r["clearing"]
    return hasp


def build_contract(rows) -> pd.DataFrame:
    """rows: tuples of (part, contract_id, price_2025)."""
    contract = blank_frame(len(rows), 7)  # through column G
    for i, (part, contract_id, price_2025) in enumerate(rows):
        contract.iloc[i, col("B")] = part
        contract.iloc[i, col("D")] = contract_id
        contract.iloc[i, col("E")] = price_2025
    return contract


def build_me2n(rows) -> pd.DataFrame:
    """rows: dicts with po, material, ordered, tbd, tbi (optional), deletion (optional)."""
    return pd.DataFrame({
        "Purchasing Document": [r["po"] for r in rows],
        "PO history/release documentation": ["X" for _ in rows],
        "Document Date": [ME2N_DOC_DATE for _ in rows],
        "Item": [10 for _ in rows],
        "Material": [r["material"] for r in rows],
        "Short Text": ["" for _ in rows],
        "Order Quantity": [r["ordered"] for r in rows],
        "Still to be delivered (qty)": [r["tbd"] for r in rows],
        "Still to be invoiced (qty)": [r.get("tbi", 0) for r in rows],
        "Still to be invoiced (val.)": [0 for _ in rows],
        "Deletion Indicator": [r.get("deletion", "") for r in rows],
        "Item Category": ["" for _ in rows],
        "Release indicator": ["" for _ in rows],
        "Release Strategy": ["" for _ in rows],
        "Net price": [r.get("net_price", 0) for r in rows],
        "Currency": ["USD" for _ in rows],
        "Price Unit": [1 for _ in rows],
        "Delivery Date": [ME2N_DOC_DATE for _ in rows],
    })


# -----------------------------
# Scenarios (one transaction row each; invoice number is the row key)
# -----------------------------

TX_ROWS = [
    # Pricing branches (no me2n data for these POs)
    dict(po="A100000001", invoice_no="ERS1", part="ERS-1", qty=5, price=10.0, total=50.0),
    dict(po="A100000002", invoice_no="OVR1", part="OVR-1", qty=5, price=10.0, total=50.0),
    dict(po="A100000003", invoice_no="PRC1", part="PRC-1", qty=5, price=12.0, total=60.0),
    dict(po="A100000004", invoice_no="ERS2", part="ERS-2", qty=5, price=8.0, total=40.0),
    dict(po="A100000005", invoice_no="NEG1", part="NEG-1", qty=1, price=5.0, total=-5.0, ar=-5.0),
    dict(po="A100000006", invoice_no="TOL1", part="TOL-1", qty=5, price=10.0, total=50.0),
    # Quantity / delivery branches (these POs have me2n data with open TBD)
    dict(po="A100000007", invoice_no="POD1", part="POD-1", qty=10, price=5.0, total=50.0),
    dict(po="A100000008", invoice_no="POD2", part="POD-2", qty=10, price=5.0, total=50.0),
    dict(po="A200000009", invoice_no="POD3", part="POD-3", qty=10, price=5.0, total=50.0),
    dict(po="A100000010", invoice_no="POD4", part="POD-4", qty=4, price=5.0, total=20.0),
    # Credit note / other categories
    dict(po="A100000011", invoice_no="CRD1", part="CRD-1", qty=5, price=5.0, total=25.0),
    dict(po="A100000012", invoice_no="CRD2", part="CRD-2", qty=5, price=5.0, total=25.0),
    dict(po="A100000013", invoice_no="IRQ1", part="IRQ-1", qty=5, price=5.0, total=25.0),
    dict(po="A100000014", invoice_no="SUM1", part="SUM-1", qty=5, price=5.0, total=25.0),
    dict(po="A300000015", invoice_no="POI1", part="POI-1", qty=1, price=1.0, total=1.0),
    dict(po="A100000016", invoice_no="ACT1", part="ACT-1", qty=5, price=7.0, total=35.0),
    dict(po="A100000017", invoice_no="PAY1", part="PAY-1", qty=5, price=5.0, total=25.0),
    # ERS without any me2n data (net price unavailable)
    dict(po="A100000018", invoice_no="ERS3", part="ERS-3", qty=5, price=10.0, total=50.0),
    # ERS artifact: PO net price == contract, HASP amount consistent,
    # HASP unit price stored at per-100 scale -> not a real underbilling
    dict(po="A100000019", invoice_no="ERS4", part="ERS-4", qty=5, price=12.0, total=60.0),
    # Qty over-receipt scenarios
    dict(po="A100000020", invoice_no="QTY1", part="QTY-1", qty=10, price=5.0, total=50.0),
    dict(po="A100000021", invoice_no="QTY3", part="QTY-3", qty=10, price=5.0, total=50.0),
    dict(po="A100000022", invoice_no="QTY2", part="QTY-2", qty=10, price=5.0, total=50.0),
    # No-contract fallback / catch-all scenarios
    dict(po="A100000023", invoice_no="ACT2", part="ACT-2", qty=5, price=5.0, total=35.0),
    dict(po="A100000024", invoice_no="ACT3", part="ACT-3", qty=5, price=4.0, total=20.0),
    # Non-numeric contract price (NOVATED / RFQ)
    dict(po="A100000025", invoice_no="NOV1", part="NOV-1", qty=5, price=7.0, total=35.0),
    dict(po="A100000026", invoice_no="NOV2", part="NOV-2", qty=5, price=5.0, total=25.0),
    # Per-reference payment splits in H12/H13 comments
    dict(po="A100000027", invoice_no="REF1", part="REF-1", qty=10, price=5.0, total=50.0),
    dict(po="A100000028", invoice_no="REF2", part="REF-2", qty=10, price=5.0, total=50.0),
    dict(po="A100000029", invoice_no="REF3", part="REF-3", qty=10, price=5.0, total=50.0),
    dict(po="A100000030", invoice_no="REF4", part="REF-4", qty=10, price=5.0, total=50.0),
    dict(po="A100000031", invoice_no="REF5", part="REF-5", qty=9, price=5.0, total=45.0),
    # Clearing number must not mean PAID on its own
    dict(po="A100000032", invoice_no="PAY2", part="PAY-2", qty=5, price=5.0, total=25.0),
    dict(po="A100000033", invoice_no="RET1", part="RET-1", qty=5, price=5.0, total=25.0),
    dict(po="A100000034", invoice_no="RET2", part="RET-2", qty=5, price=5.0, total=25.0),
    dict(po="A100000035", invoice_no="QTY4", part="QTY-4", qty=10, price=5.0, total=50.0),
    # Orders split across duplicate client rows (same PO + part)
    dict(po="A100000036", invoice_no="DUP1", part="DUP-1", qty=4, price=5.0, total=20.0),
    dict(po="A100000036", invoice_no="DUP2", part="DUP-1", qty=6, price=5.0, total=30.0),
    dict(po="A100000037", invoice_no="DUP3", part="DUP-2", qty=4, price=5.0, total=20.0),
    dict(po="A100000037", invoice_no="DUP4", part="DUP-2", qty=6, price=5.0, total=30.0),
    dict(po="A100000038", invoice_no="DUP5", part="DUP-3", qty=4, price=5.0, total=20.0),
    dict(po="A100000038", invoice_no="DUP6", part="DUP-3", qty=6, price=5.0, total=30.0),
    dict(po="A100000039", invoice_no="DUP7", part="DUP-4", qty=4, price=5.0, total=20.0),
    dict(po="A100000039", invoice_no="DUP8", part="DUP-4", qty=6, price=5.0, total=35.0),
    # ERS via effective price: unit price matches contract, amount/qty short
    dict(po="A100000040", invoice_no="ERS5", part="ERS-5", qty=5, price=12.0, total=60.0),
    # MRF1/MRF2: multi-reference flag — same vs different GR dates
    dict(po="A100000041", invoice_no="MRF1", part="MRF-1", qty=10, price=5.0, total=50.0),
    dict(po="A100000042", invoice_no="MRF2", part="MRF-2", qty=10, price=5.0, total=50.0),
    # PM1/PM2: part-mismatch flag — different part vs blank input part
    dict(po="A100000043", invoice_no="PM1", part="PM-1", qty=5, price=5.0, total=25.0),
    dict(po="A100000044", invoice_no="PM2", part="", qty=5, price=5.0, total=25.0),
    # PM3: like PM1 but HASP shows a clearing number with a covering payment
    dict(po="A100000045", invoice_no="PM3", part="PM-3", qty=5, price=5.0, total=25.0),
    # REF6/REF7: a zero-qty HASP line under its own reference (fee/adjustment)
    # must not leak into pending/paid comments
    dict(po="A100000046", invoice_no="REF6", part="REF-6", qty=6, price=5.0, total=30.0),
    dict(po="A100000047", invoice_no="REF7", part="REF-7", qty=6, price=5.0, total=30.0),
    # CRD3: deleted duplicate me2n line plus a good replacement line for the
    # same material -> NOT a credit note
    dict(po="A100000048", invoice_no="CRD3", part="CRD-3", qty=10, price=5.0, total=50.0),
    # DBI1-DBI3: PO delivered before it was invoiced — matched only on exact
    # qty + matching part (DBI2 has no exact-qty line and must NOT match)
    dict(po="A100000049", invoice_no="DBI1", part="DBI-1", qty=5, price=5.0, total=25.0),
    dict(po="A100000050", invoice_no="DBI2", part="DBI-2", qty=9, price=5.0, total=45.0),
    dict(po="A100000051", invoice_no="DBI3", part="DBI-3", qty=5, price=5.0, total=25.0),
    # POD5/IRQ2: HASP fully matches, so open SAP follow-up state (TBD/TBI)
    # must NOT pull the row into H07/H16
    dict(po="A100000052", invoice_no="POD5", part="POD-5", qty=10, price=5.0, total=50.0),
    dict(po="A100000053", invoice_no="IRQ2", part="IRQ-2", qty=5, price=5.0, total=25.0),
    # ERS6: invoice AND HASP both below contract -> still an ERS adjustment
    dict(po="A100000054", invoice_no="ERS6", part="ERS-6", qty=5, price=8.0, total=40.0),
    # POR1-POR3: PO-only matches where the whole-PO qty spans several
    # shipments; a single GR/reference identifies the right one (POR3: none does)
    dict(po="A100000055", invoice_no="POR1", part="POR-1", qty=5, price=5.0, total=25.0),
    dict(po="A100000056", invoice_no="POR2", part="POR-2", qty=5, price=5.0, total=25.0),
    dict(po="A100000057", invoice_no="POR3", part="POR-3", qty=5, price=5.0, total=25.0),
    # MDT1: shipment received/paid across multiple dates -> all est. payment
    # dates shown in the pending comment (never UNKNOWN DATE)
    dict(po="A100000058", invoice_no="MDT1", part="MDT-1", qty=5, price=5.0, total=25.0),
    # RTE1-RTE3: HASP amount inconclusive -> ME2N state arbitrates before H20
    dict(po="A100000059", invoice_no="RTE1", part="RTE-1", qty=5, price=5.0, total=25.0),
    dict(po="A100000060", invoice_no="RTE2", part="RTE-2", qty=5, price=5.0, total=25.0),
    dict(po="A100000061", invoice_no="RTE3", part="RTE-3", qty=5, price=5.0, total=25.0),
    # REV1-REV5: reversals (positive qty, negative amount) net the received
    # qty; only a FULLY returned shipment goes to H20
    dict(po="A100000062", invoice_no="REV1", part="REV-1", qty=5, price=5.0, total=25.0),
    dict(po="A100000063", invoice_no="REV2", part="REV-2", qty=5, price=5.0, total=25.0),
    dict(po="A100000064", invoice_no="REV3", part="REV-3", qty=5, price=5.0, total=25.0),
    dict(po="A100000065", invoice_no="REV4", part="REV-4", qty=5, price=5.0, total=25.0),
    dict(po="A100000066", invoice_no="REV5", part="REV-5", qty=5, price=5.0, total=25.0),
    # NOV3-NOV5: NOVATED contract must not reject rows whose pricing agrees
    # on both sides (incl. SAP price-unit scale) or lacks a HASP price
    dict(po="A100000067", invoice_no="NOV3", part="NOV-3", qty=5, price=5.0, total=25.0),
    dict(po="A100000068", invoice_no="NOV4", part="NOV-4", qty=5, price=5.0, total=25.0),
    dict(po="A100000069", invoice_no="NOV5", part="NOV-5", qty=5, price=5.0, total=25.0),
    # FEE1-FEE4: transaction total embeds a fee (qty x price != total); fine
    # when the unit price agrees and the reference's lines cover the total
    dict(po="A100000070", invoice_no="FEE1", part="FEE-1", qty=5, price=5.0, total=27.5),
    dict(po="A100000071", invoice_no="FEE2", part="FEE-2", qty=5, price=5.0, total=27.5),
    dict(po="A100000072", invoice_no="FEE3", part="FEE-3", qty=5, price=5.0, total=28.0),
    dict(po="A100000073", invoice_no="FEE4", part="FEE-4", qty=5, price=6.0, total=27.5),
]

# Receipt date strictly before INVOICE_DATE for the delivered-before-invoiced rows
EARLY_RECEIPT_DATE = "2025-05-20"

HASP_ROWS = [
    dict(po="A100000001", part="ERS-1", qty=5, price=10.0, amount=50.0),
    dict(po="A100000002", part="OVR-1", qty=5, price=10.0, amount=50.0),
    dict(po="A100000003", part="PRC-1", qty=5, price=10.0, amount=50.0),
    dict(po="A100000004", part="ERS-2", qty=5, price=10.0, amount=50.0),
    dict(po="A100000006", part="TOL-1", qty=5, price=10.0, amount=50.0),
    dict(po="A100000007", part="POD-1", qty=4, price=5.0, amount=20.0),   # partial: 4 of 10 received
    dict(po="A100000008", part="POD-2", qty=10, price=5.0, amount=45.0),  # received but amount short -> SAP arbitrates
    dict(po="A100000010", part="POD-4", qty=4, price=5.0, amount=20.0),   # invoice covers the partial only
    dict(po="A100000011", part="CRD-1", qty=5, price=5.0, amount=25.0),
    dict(po="A100000012", part="CRD-2", qty=5, price=5.0, amount=25.0),
    dict(po="A100000013", part="IRQ-1", qty=5, price=5.0, amount=20.0),  # amount short -> SAP arbitrates
    dict(po="A100000016", part="ACT-1", qty=5, price=5.0, amount=25.0),   # price differs from invoice (7.0)
    dict(po="A100000017", part="PAY-1", qty=5, price=5.0, amount=25.0, clearing=5100000099.0),
    dict(po="A100000018", part="ERS-3", qty=5, price=10.0, amount=50.0),
    # ERS4: unit price at per-100 scale but amount = qty x contract (consistent)
    dict(po="A100000019", part="ERS-4", qty=5, price=0.12, amount=60.0),
    # QTY1: 6 + 6 received on DIFFERENT dates (later shipment aggregated)
    dict(po="A100000020", part="QTY-1", qty=6, price=5.0, amount=30.0, receipt="2025-06-05"),
    dict(po="A100000020", part="QTY-1", qty=6, price=5.0, amount=30.0, receipt="2025-06-20"),
    # QTY3: same as QTY1 but paid (clearing number present)
    dict(po="A100000021", part="QTY-3", qty=6, price=5.0, amount=30.0, receipt="2025-06-05", clearing=5100000777.0),
    dict(po="A100000021", part="QTY-3", qty=6, price=5.0, amount=30.0, receipt="2025-06-20"),
    # QTY2: 12 received on a SINGLE date (genuine over-delivery)
    dict(po="A100000022", part="QTY-2", qty=12, price=5.0, amount=60.0, receipt="2025-06-05"),
    dict(po="A100000023", part="ACT-2", qty=5, price=5.0, amount=25.0),  # amount differs from invoice (35.0)
    dict(po="A100000024", part="ACT-3", qty=5, price=5.0, amount=25.0),  # price above invoice (4.0)
    dict(po="A100000025", part="NOV-1", qty=5, price=5.0, amount=25.0),  # price differs from invoice (7.0)
    dict(po="A100000026", part="NOV-2", qty=5, price=5.0, amount=25.0),  # price agrees with invoice
    # REF1: two lines under DIFFERENT references -> pending comment splits amounts
    dict(po="A100000027", part="REF-1", qty=5, price=5.0, amount=25.0, ref=8801),
    dict(po="A100000027", part="REF-1", qty=5, price=5.0, amount=25.0, ref=8802),
    # REF2: same shape but paid (clearing numbers) -> PAID comment splits amounts
    dict(po="A100000028", part="REF-2", qty=5, price=5.0, amount=25.0, ref=8811, clearing=5100000300.0),
    dict(po="A100000028", part="REF-2", qty=5, price=5.0, amount=25.0, ref=8812, clearing=5100000300.0),
    # REF3: two lines under the SAME reference -> amounts stay aggregated
    dict(po="A100000029", part="REF-3", qty=5, price=5.0, amount=25.0, ref=7777),
    dict(po="A100000029", part="REF-3", qty=5, price=5.0, amount=25.0, ref=7777),
    # REF4: same reference spelled with/without the Excel '.0' float artifact
    dict(po="A100000030", part="REF-4", qty=5, price=5.0, amount=25.0, ref="5200111222.0"),
    dict(po="A100000030", part="REF-4", qty=5, price=5.0, amount=25.0, ref=5200111222),
    # REF5: three lines, three references (3+3+3 defeats the 2-line subset
    # search, so this exercises the aggregated-group path)
    dict(po="A100000031", part="REF-5", qty=3, price=5.0, amount=15.0, ref=8821),
    dict(po="A100000031", part="REF-5", qty=3, price=5.0, amount=15.0, ref=8822),
    dict(po="A100000031", part="REF-5", qty=3, price=5.0, amount=15.0, ref=8823),
    # PAY2: clearing number but NO paid amount -> must not be labeled PAID
    dict(po="A100000032", part="PAY-2", qty=5, price=5.0, amount=None, clearing=5100000401.0),
    # RET1/RET2: negative HASP amount = return, with and without clearing
    dict(po="A100000033", part="RET-1", qty=5, price=5.0, amount=-25.0, clearing=5100000402.0),
    dict(po="A100000034", part="RET-2", qty=5, price=5.0, amount=-25.0),
    # QTY4: later-shipment over-receipt with clearing, but the paid amount
    # (20+20=40) falls short of the invoice total (50) -> not PAID
    dict(po="A100000035", part="QTY-4", qty=6, price=5.0, amount=20.0, receipt="2025-06-05", clearing=5100000403.0),
    dict(po="A100000035", part="QTY-4", qty=6, price=5.0, amount=20.0, receipt="2025-06-20"),
    # DUP-1/DUP-2: ONE HASP order covering two client rows (4+6=10, $20+$30=$50)
    dict(po="A100000036", part="DUP-1", qty=10, price=5.0, amount=50.0),
    dict(po="A100000037", part="DUP-2", qty=10, price=5.0, amount=50.0, clearing=5100000404.0),
    # DUP-3: combined client qty (10) does not match HASP (12) -> stays H05
    dict(po="A100000038", part="DUP-3", qty=12, price=5.0, amount=60.0),
    # DUP-4: combined client total ($55) does not match HASP ($50) -> stays H05
    dict(po="A100000039", part="DUP-4", qty=10, price=5.0, amount=50.0),
    # ERS-5: unit price equals contract (12.00) but amount/qty = 10.00
    dict(po="A100000040", part="ERS-5", qty=5, price=12.0, amount=50.0),
    # MRF1: one delivery (4+6) billed under TWO references on the SAME GR date
    dict(po="A100000041", part="MRF-1", qty=4, price=5.0, amount=20.0, ref=8901, receipt="2025-06-05"),
    dict(po="A100000041", part="MRF-1", qty=6, price=5.0, amount=30.0, ref=8902, receipt="2025-06-05"),
    # MRF2: two references but on DIFFERENT GR dates -> not flagged
    dict(po="A100000042", part="MRF-2", qty=4, price=5.0, amount=20.0, ref=8911, receipt="2025-06-05"),
    dict(po="A100000042", part="MRF-2", qty=6, price=5.0, amount=30.0, ref=8912, receipt="2025-06-20"),
    # PM1: HASP carries a genuinely different part on the same PO
    dict(po="A100000043", part="PM-1X", qty=5, price=5.0, amount=25.0),
    # PM2: PO-only match where the input part is blank (missing, not different)
    dict(po="A100000044", part="PM-2X", qty=5, price=5.0, amount=25.0),
    # PM3: different part but qty/amount tie out AND the payment cleared
    dict(po="A100000045", part="PM-3X", qty=5, price=5.0, amount=25.0, clearing=5100000405.0),
    # REF6: three 2-qty lines under one reference (defeats single/pair subset
    # search -> aggregate path) plus a ZERO-qty line under reference 8842;
    # 8842 is not part of the qty invoiced and must stay out of the comment
    dict(po="A100000046", part="REF-6", qty=2, price=5.0, amount=10.0, ref=8841),
    dict(po="A100000046", part="REF-6", qty=2, price=5.0, amount=10.0, ref=8841),
    dict(po="A100000046", part="REF-6", qty=2, price=5.0, amount=10.0, ref=8841),
    dict(po="A100000046", part="REF-6", qty=0, price=0.0, amount=0.0, ref=8842),
    # REF7: same shape but paid (clearing) -> PAID comment must also skip 8852
    dict(po="A100000047", part="REF-7", qty=2, price=5.0, amount=10.0, ref=8851, clearing=5100000406.0),
    dict(po="A100000047", part="REF-7", qty=2, price=5.0, amount=10.0, ref=8851, clearing=5100000406.0),
    dict(po="A100000047", part="REF-7", qty=2, price=5.0, amount=10.0, ref=8851, clearing=5100000406.0),
    dict(po="A100000047", part="REF-7", qty=0, price=0.0, amount=0.0, ref=8852, clearing=5100000406.0),
    # CRD3: clean HASP order for the duplicate-part credit-note exception
    dict(po="A100000048", part="CRD-3", qty=10, price=5.0, amount=50.0),
    # DBI1: exact-qty line received BEFORE the invoice date + an unrelated
    # later line -> the early line is the delivery, pending payment
    dict(po="A100000049", part="DBI-1", qty=5, price=5.0, amount=25.0, ref=8861, receipt="2025-05-20"),
    dict(po="A100000049", part="DBI-1", qty=3, price=5.0, amount=15.0, ref=8862),
    # DBI2 (control): early line qty 4 does not equal the invoiced 9 ->
    # no delivered-before-invoiced match, stays an incorrect quantity
    dict(po="A100000050", part="DBI-2", qty=4, price=5.0, amount=20.0, ref=8871, receipt="2025-05-20"),
    dict(po="A100000050", part="DBI-2", qty=3, price=5.0, amount=15.0, ref=8872),
    # DBI3: like DBI1 but cleared -> PAID
    dict(po="A100000051", part="DBI-3", qty=5, price=5.0, amount=25.0, ref=8881, receipt="2025-05-20", clearing=5100000407.0),
    dict(po="A100000051", part="DBI-3", qty=3, price=5.0, amount=15.0, ref=8882, clearing=5100000407.0),
    # POD5/IRQ2: HASP fully matched orders (qty, price, amount all agree)
    dict(po="A100000052", part="POD-5", qty=10, price=5.0, amount=50.0),
    dict(po="A100000053", part="IRQ-2", qty=5, price=5.0, amount=25.0),
    # ERS6: HASP billed at 9.00, below the 10.00 contract
    dict(po="A100000054", part="ERS-6", qty=5, price=9.0, amount=45.0),
    # POR1: different part; ref 9501's lines sum to the invoice qty, 9502 is
    # a later, larger shipment on the same PO
    dict(po="A100000055", part="POR-1X", qty=5, price=5.0, amount=25.0, ref=9501),
    dict(po="A100000055", part="POR-1X", qty=8, price=5.0, amount=40.0, ref=9502, receipt="2025-07-20"),
    # POR2: same shape, cleared with a covering payment
    dict(po="A100000056", part="POR-2X", qty=5, price=5.0, amount=25.0, ref=9511, clearing=5100000408.0),
    dict(po="A100000056", part="POR-2X", qty=8, price=5.0, amount=40.0, ref=9512, receipt="2025-07-20", clearing=5100000408.0),
    # POR3 (control): no reference's lines sum to the invoiced 5
    dict(po="A100000057", part="POR-3X", qty=3, price=5.0, amount=15.0, ref=9521),
    dict(po="A100000057", part="POR-3X", qty=8, price=5.0, amount=40.0, ref=9522, receipt="2025-07-20"),
    # MDT1: two-line delivery with different est. payment dates
    dict(po="A100000058", part="MDT-1", qty=2, price=5.0, amount=10.0, est="2025-07-15"),
    dict(po="A100000058", part="MDT-1", qty=3, price=5.0, amount=15.0, est="2025-07-20"),
    # RTE1-RTE3: qty agrees but the HASP amount does not tie out
    dict(po="A100000059", part="RTE-1", qty=5, price=5.0, amount=30.0),
    dict(po="A100000060", part="RTE-2", qty=5, price=5.0, amount=30.0),
    dict(po="A100000061", part="RTE-3", qty=5, price=5.0, amount=30.0),
    # REV1: shipment + full reversal under the SAME reference
    dict(po="A100000062", part="REV-1", qty=5, price=5.0, amount=25.0, ref=9701),
    dict(po="A100000062", part="REV-1", qty=5, price=5.0, amount=-25.0, ref=9701),
    # REV2: matched shipment fine; ANOTHER reference fully returned
    dict(po="A100000063", part="REV-2", qty=5, price=5.0, amount=25.0, ref=9711),
    dict(po="A100000063", part="REV-2", qty=3, price=5.0, amount=15.0, ref=9712),
    dict(po="A100000063", part="REV-2", qty=3, price=5.0, amount=-15.0, ref=9712),
    # REV3: ship + reversal + re-ship under one reference (nets to 5)
    dict(po="A100000064", part="REV-3", qty=5, price=5.0, amount=25.0, ref=9721),
    dict(po="A100000064", part="REV-3", qty=5, price=5.0, amount=-25.0, ref=9721),
    dict(po="A100000064", part="REV-3", qty=5, price=5.0, amount=25.0, ref=9721),
    # REV4: PO-only (part differs) + full reversal
    dict(po="A100000065", part="REV-4X", qty=5, price=5.0, amount=25.0, ref=9731),
    dict(po="A100000065", part="REV-4X", qty=5, price=5.0, amount=-25.0, ref=9731),
    # REV5: PO-only ship + reversal + re-ship (nets to the invoice qty)
    dict(po="A100000066", part="REV-5X", qty=5, price=5.0, amount=25.0, ref=9741),
    dict(po="A100000066", part="REV-5X", qty=5, price=5.0, amount=-25.0, ref=9741),
    dict(po="A100000066", part="REV-5X", qty=5, price=5.0, amount=25.0, ref=9741),
    # NOV3/NOV5: HASP unit price stored per-100 (0.05 vs invoice 5.00)
    dict(po="A100000067", part="NOV-3", qty=5, price=0.05, amount=25.0),
    # NOV4: HASP unit price missing entirely
    dict(po="A100000068", part="NOV-4", qty=5, price=None, amount=25.0),
    dict(po="A100000069", part="NOV-5", qty=5, price=0.05, amount=25.0, clearing=5100000409.0),
    # FEE1: shipment line + blank-part fee line under the SAME reference;
    # together they cover the invoiced 27.50
    dict(po="A100000070", part="FEE-1", qty=5, price=5.0, amount=25.0, ref=9801),
    dict(po="A100000070", part="", qty=0, price=0.0, amount=2.5, ref=9801),
    # FEE2: same shape, cleared
    dict(po="A100000071", part="FEE-2", qty=5, price=5.0, amount=25.0, ref=9811, clearing=5100000410.0),
    dict(po="A100000071", part="", qty=0, price=0.0, amount=2.5, ref=9811, clearing=5100000410.0),
    # FEE3 (control): reference lines sum to 27.50, invoice asks 28.00
    dict(po="A100000072", part="FEE-3", qty=5, price=5.0, amount=25.0, ref=9821),
    dict(po="A100000072", part="", qty=0, price=0.0, amount=2.5, ref=9821),
    # FEE4 (control): unit price disagrees (6.00 vs 5.00)
    dict(po="A100000073", part="FEE-4", qty=5, price=5.0, amount=25.0, ref=9831),
    dict(po="A100000073", part="", qty=0, price=0.0, amount=2.5, ref=9831),
    # A100000005 (NEG1), A200000009 (POD3), A100000014 (SUM1), and
    # A300000015 (POI1) intentionally absent from HASP
]

CONTRACT_ROWS = [
    ("ERS-1", "CT-ERS1", 12.0),    # contract above HASP price -> H21
    ("OVR-1", "CT-OVR1", 8.0),     # HASP price above contract -> H11 additional
    ("PRC-1", "CT-PRC1", 10.0),    # invoice above contract -> H04
    ("ERS-2", "CT-ERS2", 10.0),    # invoice below contract, HASP at contract -> H04
    ("ERS-6", "CT-ERS6", 10.0),    # invoice AND HASP below contract -> still H21
    ("TOL-1", "CT-TOL1", 10.005),  # within PRICE_TOL of HASP/invoice -> no pricing category
    ("ERS-3", "CT-ERS3", 12.0),    # like ERS-1 but with no me2n net price to verify
    ("ERS-4", "CT-ERS4", 12.0),    # net == contract AND HASP billing consistent -> not ERS
    ("NOV-1", "CT-NOV1", "NOVATED"),  # text contract price + price disagreement -> review
    ("NOV-2", "CT-NOV2", "RFQ"),      # text contract price + prices agree -> proceed normally
    ("NOV-3", "CT-NOV3", "NOVATED"),  # prices agree after price-unit scale normalization
    ("NOV-4", "CT-NOV4", "NOVATED"),  # HASP price missing -> not a disagreement, defer
    ("NOV-5", "CT-NOV5", "NOVATED"),  # like NOV-3 but cleared -> PAID
    ("ERS-5", "CT-ERS5", 12.0),    # unit price ok but HASP amount/qty below contract -> H21
]

ME2N_ROWS = [
    # ERS POs: GR/invoicing complete (TBD=0, TBI=0) so only the net price
    # matters; ERS-1's net price matches its contract (12.0), ERS-2's doesn't
    dict(po="A100000001", material="ERS-1", ordered=5, tbd=0, tbi=0, net_price=12.0),
    dict(po="A100000004", material="ERS-2", ordered=5, tbd=0, tbi=0, net_price=9.0),
    dict(po="A100000054", material="ERS-6", ordered=5, tbd=0, tbi=0, net_price=9.0),
    # RTE1-RTE3: ordered != invoice qty keeps the early SAP block out; only
    # the H20 fallback may consult these (open TBD / open TBI / neither)
    dict(po="A100000059", material="RTE-1", ordered=10, tbd=6),
    dict(po="A100000060", material="RTE-2", ordered=10, tbd=0, tbi=4),
    dict(po="A100000061", material="RTE-3", ordered=10, tbd=0, tbi=0),
    # NOV4: open delivery lets ME2N decide once the NOVATED price can't
    dict(po="A100000068", material="NOV-4", ordered=10, tbd=6),
    dict(po="A100000007", material="POD-1", ordered=10, tbd=6),
    dict(po="A100000008", material="POD-2", ordered=10, tbd=6),
    dict(po="A200000009", material="POD-3", ordered=10, tbd=6),
    dict(po="A100000010", material="POD-4", ordered=10, tbd=6),
    # Credit note: GR + invoicing complete, line deleted with indicator 'L'
    dict(po="A100000011", material="CRD-1", ordered=5, tbd=0, tbi=0, deletion="L"),
    # 'X' is NOT the credit-note indicator and must not trigger H22
    dict(po="A100000012", material="CRD-2", ordered=5, tbd=0, tbi=0, deletion="X"),
    # Duplicate part: old line deleted ('L') + good replacement line for the
    # SAME material -> the good line wins, no credit note (ordered sums to
    # the invoice qty so the SAP follow-up block is entered)
    dict(po="A100000048", material="CRD-3", ordered=5, tbd=0, tbi=0, deletion="L"),
    dict(po="A100000048", material="CRD-3", ordered=5, tbd=0, tbi=0),
    # POD5/IRQ2: open SAP follow-up state on HASP-clean rows (must not win)
    dict(po="A100000052", material="POD-5", ordered=10, tbd=6),
    dict(po="A100000053", material="IRQ-2", ordered=5, tbd=0, tbi=4),
    # Invoice requested: GR complete, still to be invoiced
    dict(po="A100000013", material="IRQ-1", ordered=5, tbd=0, tbi=4),
    # Summary/blanket PO: >2 lines, all without material
    dict(po="A100000014", material="", ordered=0, tbd=0),
    dict(po="A100000014", material="", ordered=0, tbd=0),
    dict(po="A100000014", material="", ordered=0, tbd=0),
    # ERS4: PO net price already matches the contract price (12.0)
    dict(po="A100000019", material="ERS-4", ordered=5, tbd=0, tbi=0, net_price=12.0),
]


class CategorizationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        cls.addClassCleanup(cls.tmp.cleanup)
        tmp_path = Path(cls.tmp.name)
        input_path = tmp_path / "input.xlsx"
        contract_path = tmp_path / "contract.xlsx"
        out_path = tmp_path / "out.xlsx"

        with pd.ExcelWriter(input_path, engine="openpyxl") as writer:
            build_tx(TX_ROWS).to_excel(writer, index=False, sheet_name="Transactions")
            build_hasp(HASP_ROWS).to_excel(writer, index=False, sheet_name="HASP")
            build_me2n(ME2N_ROWS).to_excel(writer, index=False, sheet_name="me2n")
        with pd.ExcelWriter(contract_path, engine="openpyxl") as writer:
            build_contract(CONTRACT_ROWS).to_excel(writer, index=False, sheet_name="Pricing")

        ct.process_workbook(
            str(input_path), None, "HASP", str(out_path),
            str(contract_path), None, None, None,
        )
        cls.results = pd.read_excel(out_path, sheet_name="Categorized")

    def row(self, invoice_no: str) -> pd.Series:
        matches = self.results[self.results["Invoice No"] == invoice_no]
        self.assertEqual(len(matches), 1, f"expected exactly one row for {invoice_no}")
        return matches.iloc[0]

    # ----- Pricing branches -----

    def test_ers_when_contract_price_above_hasp_price(self):
        """Contract 12.00 vs HASP 10.00 (invoice agrees with HASP) -> ERS."""
        r = self.row("ERS1")
        self.assertEqual(r["Category"], ct.CAT_H21_ERS_ADJUSTMENT)
        self.assertIn("higher than HASP unit price", r["Reason"])

    def test_incorrect_price_when_invoice_below_contract(self):
        """Invoice 8.00 below contract 10.00 while HASP sits AT the contract
        (10.00): the transaction price is what disagrees -> H04, not ERS."""
        r = self.row("ERS2")
        self.assertEqual(r["Category"], ct.CAT_H04_INCORRECT_PRICE)
        self.assertIn("below the contract price", r["Reason"])

    def test_still_ers_when_hasp_also_below_contract(self):
        """Invoice 8.00 and HASP 9.00 both below contract 10.00 -> HASP is
        underbilled too, so this stays an ERS adjustment."""
        r = self.row("ERS6")
        self.assertEqual(r["Category"], ct.CAT_H21_ERS_ADJUSTMENT)

    def test_ers_ready_when_me2n_net_price_matches_contract(self):
        """ME2N net price 12.00 equals contract 12.00 -> PO already priced
        correctly, comment says ready for ERS adjustment."""
        r = self.row("ERS1")
        self.assertEqual(r["Category"], ct.CAT_H21_ERS_ADJUSTMENT)
        self.assertIn("ERS ADJUSTMENT READY", r["Output Comment"])
        self.assertIn("matches contract price $12.00", r["Output Comment"])

    def test_ers_buyer_update_when_me2n_net_price_differs(self):
        """ME2N net price 9.00 differs from contract 10.00 -> buyer must
        update the PO price before the ERS adjustment."""
        r = self.row("ERS6")
        self.assertIn("PRICE UPDATE NEEDED", r["Output Comment"])
        self.assertIn("buyer needs to update the PO price", r["Output Comment"])
        self.assertIn("$9.00", r["Output Comment"])

    def test_ers_fallback_when_no_me2n_net_price(self):
        """No me2n data for the PO -> generic ERS comment noting the net
        price could not be verified."""
        r = self.row("ERS3")
        self.assertEqual(r["Category"], ct.CAT_H21_ERS_ADJUSTMENT)
        self.assertIn("ME2N net price unavailable", r["Output Comment"])

    def test_overpayment_when_hasp_price_above_contract(self):
        """HASP 10.00 above contract 8.00 -> Overpayment Requires Additional Review."""
        r = self.row("OVR1")
        self.assertEqual(r["Category"], ct.CAT_H11_OVERPAYMENT_ADDL)
        self.assertIn("exceeds contract price", r["Reason"])

    def test_incorrect_price_when_invoice_above_contract(self):
        """Invoice 12.00 above contract 10.00 (HASP agrees with contract) -> H04."""
        r = self.row("PRC1")
        self.assertEqual(r["Category"], ct.CAT_H04_INCORRECT_PRICE)

    def test_overpayment_review_for_negative_amounts(self):
        """Negative invoice total / AR balance -> Overpayment Requires Review."""
        r = self.row("NEG1")
        self.assertEqual(r["Category"], ct.CAT_H11_OVERPAYMENT)

    def test_no_pricing_category_within_tolerance(self):
        """Contract 10.005 vs HASP/invoice 10.00 is within PRICE_TOL: no ERS,
        no overpayment, no incorrect price — falls through to Payment Pending."""
        r = self.row("TOL1")
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)

    # ----- Partial deliveries: H05 vs H07 precedence -----

    def test_partial_delivery_is_incorrect_qty_not_pod(self):
        """Invoice qty 10 but HASP received only 4 while SAP shows TBD=6:
        the HASP qty mismatch must win -> H05, never H07."""
        r = self.row("POD1")
        self.assertEqual(r["Category"], ct.CAT_H05_INCORRECT_QTY)
        self.assertNotEqual(r["Category"], ct.CAT_H07_POD_REQUESTED)

    def test_pod_requested_when_qty_agrees_and_delivery_open(self):
        """Invoice qty 10 = HASP qty 10 = SAP ordered 10 with TBD=6, but the
        HASP amount is short -> HASP is not fully okay, so SAP arbitrates: H07."""
        r = self.row("POD2")
        self.assertEqual(r["Category"], ct.CAT_H07_POD_REQUESTED)

    def test_no_pod_when_hasp_fully_matches(self):
        """SAP still shows open delivery (TBD=6) but HASP fully matches
        (qty, price, amount): me2n must not be consulted -> Payment Pending,
        not H07."""
        r = self.row("POD5")
        self.assertNotEqual(r["Category"], ct.CAT_H07_POD_REQUESTED)
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)

    def test_pod_requested_when_po_missing_from_hasp(self):
        """PO absent from HASP but in SAP with ordered = invoice qty and
        TBD=6 -> H07 (no HASP qty to disagree with)."""
        r = self.row("POD3")
        self.assertEqual(r["Match Type"], ct.MATCH_NO_PO)
        self.assertEqual(r["Category"], ct.CAT_H07_POD_REQUESTED)

    def test_partial_invoice_fully_received_is_not_pod(self):
        """Invoice covers only the delivered partial (qty 4 = HASP 4) while
        SAP ordered 10 with TBD=6: neither H07 nor H05 — ordered != invoice
        qty keeps the POD branch out, and HASP agrees on qty."""
        r = self.row("POD4")
        self.assertNotIn(r["Category"], (ct.CAT_H07_POD_REQUESTED, ct.CAT_H05_INCORRECT_QTY))
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)

    # ----- Credit note indicator and remaining categories -----

    def test_credit_note_on_deletion_indicator_l(self):
        """SAP deletion indicator 'L' (GR and invoicing complete) -> H22."""
        r = self.row("CRD1")
        self.assertEqual(r["Category"], ct.CAT_H22_CREDIT_NOTE)
        self.assertIn("deletion indicator L", r["Output Comment"])

    def test_x_indicator_is_not_credit_note(self):
        """'X' is not the credit-note deletion indicator; the row falls
        through to the payment branch instead."""
        r = self.row("CRD2")
        self.assertNotEqual(r["Category"], ct.CAT_H22_CREDIT_NOTE)
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)

    def test_no_credit_note_when_good_material_line_exists(self):
        """A deleted duplicate line ('L') with a non-deleted replacement line
        for the same material is not a credit-note case: the row routes to
        the payment branch instead."""
        r = self.row("CRD3")
        self.assertNotEqual(r["Category"], ct.CAT_H22_CREDIT_NOTE)
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)
        self.assertTrue(bool(r["SAP Non-Deleted Material Line Exists"]))

    def test_credit_note_row_has_no_good_material_line(self):
        """CRD1's only me2n line is the deleted one, so the good-line flag is
        False and H22 still fires (guarded by the existing CRD1 test)."""
        self.assertFalse(bool(self.row("CRD1")["SAP Non-Deleted Material Line Exists"]))

    def test_invoice_requested_when_gr_complete_and_tbi_open(self):
        """GR complete (TBD=0) with 4 still to be invoiced and a short HASP
        amount (HASP not fully okay) -> H16."""
        r = self.row("IRQ1")
        self.assertEqual(r["Category"], ct.CAT_H16_INVOICE_REQUESTED)
        self.assertIn("4 still to be invoiced", r["Output Comment"])

    def test_no_invoice_requested_when_hasp_fully_matches(self):
        """SAP still expects an invoice (TBI=4) but HASP fully matches
        (qty, price, amount): me2n must not be consulted -> Payment Pending,
        not H16."""
        r = self.row("IRQ2")
        self.assertNotEqual(r["Category"], ct.CAT_H16_INVOICE_REQUESTED)
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)

    def test_summary_po_with_blank_materials(self):
        """me2n shows 3 lines with no material -> H18 summary/blanket PO."""
        r = self.row("SUM1")
        self.assertEqual(r["Category"], ct.CAT_H18_SUMMARY_PO)
        self.assertIn("3 SAP lines with no material", r["Output Comment"])

    def test_po_issue_when_missing_everywhere(self):
        """PO absent from both HASP and me2n -> H06 with a PO-issue comment."""
        r = self.row("POI1")
        self.assertEqual(r["Category"], ct.CAT_H06_PO_ISSUE)
        self.assertIn("not found in HASP or SAP me2n", r["Output Comment"])

    # ----- Multi-date over-receipt vs genuine quantity problems -----

    def test_later_shipment_aggregation_is_payment_pending(self):
        """Invoice 10; HASP shows 6 + 6 on DIFFERENT receipt dates (12 total).
        No single date exceeds the invoice qty -> the excess is a later
        shipment aggregated into the PO -> H13, not H05."""
        r = self.row("QTY1")
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)

    def test_later_shipment_aggregation_with_clearing_is_paid(self):
        """Same as QTY1 but HASP carries a clearing number -> H12."""
        r = self.row("QTY3")
        self.assertEqual(r["Category"], ct.CAT_H12_PAID_NOT_OFFSET)

    def test_same_date_over_receipt_is_incorrect_qty(self):
        """Invoice 10; HASP shows 12 received on a SINGLE date -> genuine
        over-delivery -> H05 stays."""
        r = self.row("QTY2")
        self.assertEqual(r["Category"], ct.CAT_H05_INCORRECT_QTY)

    # ----- ERS artifact suppression -----

    def test_no_ers_when_po_and_hasp_billing_match_contract(self):
        """Net price == contract (12.00) and HASP invoiced amount == qty x
        contract; the low-looking HASP unit price (0.12, per-100 scale) is a
        format artifact, not a real underbilling -> H13, not H21."""
        r = self.row("ERS4")
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)

    # ----- No-contract price fallback (HASP as benchmark) -----

    def test_invoice_above_hasp_without_contract_is_incorrect_price(self):
        """Invoice 7.00 above HASP 5.00 with no contract on file -> H04."""
        r = self.row("ACT1")
        self.assertEqual(r["Category"], ct.CAT_H04_INCORRECT_PRICE)
        self.assertIn("$7.00", r["Output Comment"])               # invoice price
        self.assertIn("HASP unit price $5.00", r["Output Comment"])

    def test_hasp_above_invoice_without_contract_is_overpayment_review(self):
        """HASP 5.00 above invoice 4.00 with no contract -> H11 additional."""
        r = self.row("ACT3")
        self.assertEqual(r["Category"], ct.CAT_H11_OVERPAYMENT_ADDL)
        self.assertIn("$4.00", r["Output Comment"])               # invoice price

    def test_catch_all_still_used_for_amount_mismatch(self):
        """Qty and price match but amounts disagree, no contract -> the H20
        catch-all is preserved for genuinely unresolved rows."""
        r = self.row("ACT2")
        self.assertEqual(r["Category"], ct.CAT_H20_REVIEW_NEEDED)

    # ----- Non-numeric contract price (NOVATED / RFQ) -----

    def test_text_contract_price_with_price_disagreement_needs_review(self):
        """Contract price reads 'NOVATED' and invoice price disagrees with
        HASP -> needs more review (H20) quoting the text."""
        r = self.row("NOV1")
        self.assertEqual(r["Category"], ct.CAT_H20_REVIEW_NEEDED)
        self.assertIn("NOVATED", r["Reason"])
        self.assertIn("needs more review", r["Reason"])
        self.assertIn("NOVATED", r["Output Comment"])

    def test_novated_scale_agreement_is_not_rejected(self):
        """NOVATED contract with invoice 5.00 vs HASP 0.05 (per-100 price
        unit): pricing agrees on both sides after scale normalization, so
        the contract must not reject the row -> Payment Pending."""
        r = self.row("NOV3")
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)
        self.assertIn("agree after price-unit normalization", r["Reason"])

    def test_novated_scale_agreement_with_clearing_is_paid(self):
        """Same shape with a covering clearing number -> PAID."""
        r = self.row("NOV5")
        self.assertEqual(r["Category"], ct.CAT_H12_PAID_NOT_OFFSET)

    def test_novated_missing_hasp_price_defers_to_me2n(self):
        """NOVATED with no HASP unit price at all: a missing side is not a
        price disagreement, so no contract rejection — the row falls
        through and ME2N (open delivery) decides -> H07."""
        r = self.row("NOV4")
        self.assertEqual(r["Category"], ct.CAT_H07_POD_REQUESTED)
        self.assertNotIn("NOVATED", r["Reason"])

    def test_text_contract_price_with_agreeing_prices_proceeds_normally(self):
        """Contract price reads 'RFQ' but invoice and HASP prices agree ->
        proceed normally assuming the price is right -> H13."""
        r = self.row("NOV2")
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)

    def test_paid_not_offset_comment(self):
        """Clearing number present and everything lines up -> H12 with the
        PAID comment, clearing number rendered without '.0'."""
        r = self.row("PAY1")
        self.assertEqual(r["Category"], ct.CAT_H12_PAID_NOT_OFFSET)
        self.assertIn("PAID. PO A100000017", r["Output Comment"])
        self.assertIn("5100000099", r["Output Comment"])
        self.assertNotIn("5100000099.0", r["Output Comment"])

    # ----- Per-reference payment splits in H12/H13 comments -----

    def test_pending_comment_splits_amounts_per_reference(self):
        """Two HASP lines under different references -> the pending comment
        shows one amount per reference, aligned with the reference list."""
        r = self.row("REF1")
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)
        comment = r["Output Comment"]
        self.assertIn("$25.00 & $25.00", comment)
        self.assertIn("via reference 8801 & 8802", comment)

    def test_paid_comment_splits_amounts_per_reference(self):
        """Same shape with clearing numbers -> the PAID comment splits too."""
        r = self.row("REF2")
        self.assertEqual(r["Category"], ct.CAT_H12_PAID_NOT_OFFSET)
        comment = r["Output Comment"]
        self.assertIn("PAID.", comment)
        self.assertIn("$25.00 & $25.00", comment)
        self.assertIn("via reference 8811 & 8812", comment)

    def test_same_reference_keeps_aggregated_amount(self):
        """Two lines under ONE reference -> single summed amount, and the
        reference appears exactly once."""
        r = self.row("REF3")
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)
        comment = r["Output Comment"]
        self.assertIn("$50.00", comment)
        self.assertNotIn("$25.00 & $25.00", comment)
        self.assertEqual(comment.count("7777"), 1)

    def test_float_artifact_reference_not_duplicated(self):
        """'5200111222.0' and 5200111222 are the same reference -> shown
        once, amounts aggregated."""
        r = self.row("REF4")
        comment = r["Output Comment"]
        self.assertEqual(comment.count("5200111222"), 1)
        self.assertNotIn("5200111222.0", comment)
        self.assertIn("$50.00", comment)

    def test_aggregate_path_splits_three_references(self):
        """Three lines / three references matched via the aggregated (PO,
        Part) group -> three amounts split in reference order."""
        r = self.row("REF5")
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)
        comment = r["Output Comment"]
        self.assertIn("$15.00 & $15.00 & $15.00", comment)
        self.assertIn("via reference 8821 & 8822 & 8823", comment)

    # ----- Clearing number alone must not mean PAID -----

    def test_clearing_without_paid_amount_is_not_paid(self):
        """Clearing number present but the HASP amount is blank: nothing was
        actually paid -> review, never H12 (previously rendered 'paid $0.00')."""
        r = self.row("PAY2")
        self.assertNotEqual(r["Category"], ct.CAT_H12_PAID_NOT_OFFSET)
        self.assertEqual(r["Category"], ct.CAT_H20_REVIEW_NEEDED)
        self.assertIn("not confirmed paid", r["Reason"])
        self.assertNotIn("PAID.", r["Output Comment"])

    def test_negative_hasp_amount_with_clearing_is_a_return(self):
        """Negative HASP amount means a return/credit -> H11 review, not
        PAID, even though a clearing number is present."""
        r = self.row("RET1")
        self.assertEqual(r["Category"], ct.CAT_H11_OVERPAYMENT)
        self.assertIn("return/credit", r["Reason"])
        self.assertIn("RETURN", r["Output Comment"])
        self.assertIn("$-25.00", r["Output Comment"])
        self.assertNotIn("PAID.", r["Output Comment"])

    def test_negative_hasp_amount_without_clearing_is_a_return(self):
        """Negative HASP amount flags the return even with no clearing number."""
        r = self.row("RET2")
        self.assertEqual(r["Category"], ct.CAT_H11_OVERPAYMENT)
        self.assertIn("return/credit", r["Reason"])
        self.assertIn("RETURN", r["Output Comment"])

    def test_paid_amount_short_of_invoice_total_is_not_paid(self):
        """Later-shipment over-receipt with a clearing number, but HASP paid
        only $40.00 of the $50.00 invoice -> review, not H12."""
        r = self.row("QTY4")
        self.assertNotEqual(r["Category"], ct.CAT_H12_PAID_NOT_OFFSET)
        self.assertEqual(r["Category"], ct.CAT_H20_REVIEW_NEEDED)
        self.assertIn("does not cover the invoice total", r["Reason"])

    # ----- Orders split across duplicate client rows -----

    def test_split_order_rows_are_payment_pending(self):
        """Two client rows (qty 4 + 6) tie to ONE HASP order (10/$50 under one
        reference): combined qty and total match -> H13 for both, not H05."""
        for inv in ("DUP1", "DUP2"):
            r = self.row(inv)
            self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING, inv)
            self.assertIn("one of 2 client rows", r["Reason"])
            self.assertIn("split across multiple client invoices", r["Reason"])

    def test_split_order_rows_with_clearing_are_paid(self):
        """Same split shape with a clearing number on the HASP order -> H12."""
        for inv in ("DUP3", "DUP4"):
            r = self.row(inv)
            self.assertEqual(r["Category"], ct.CAT_H12_PAID_NOT_OFFSET, inv)
            self.assertIn("PAID.", r["Output Comment"])

    def test_split_order_requires_combined_qty_match(self):
        """Combined client qty 10 vs HASP 12 -> still a genuine qty problem."""
        for inv in ("DUP5", "DUP6"):
            self.assertEqual(self.row(inv)["Category"], ct.CAT_H05_INCORRECT_QTY, inv)

    def test_split_order_requires_combined_amount_match(self):
        """Combined client total $55 vs HASP $50 -> stays H05; a qty-sum
        coincidence alone must not flip the category."""
        for inv in ("DUP7", "DUP8"):
            self.assertEqual(self.row(inv)["Category"], ct.CAT_H05_INCORRECT_QTY, inv)

    # ----- ERS via effective price (amount divided by qty) -----

    def test_ers_when_effective_price_below_contract(self):
        """HASP unit price equals contract (12.00) but HASP amount/qty =
        50/5 = 10.00 falls below contract -> H21 ERS adjustment."""
        r = self.row("ERS5")
        self.assertEqual(r["Category"], ct.CAT_H21_ERS_ADJUSTMENT)
        self.assertIn("divided by qty", r["Reason"])
        self.assertIn("below the contract price", r["Reason"])
        self.assertIn("below qty x contract", r["Output Comment"])
        self.assertIn("$50.00", r["Output Comment"])

    # ----- Flag columns: multi-reference GR dates, HASP/input part mismatch -----

    def test_multi_ref_same_gr_date_flagged(self):
        """Two reference numbers billed against the same receipt date within
        one delivery match (line-subset path) -> flag set."""
        r = self.row("MRF1")
        self.assertTrue(bool(r["Multiple References Same GR Date"]))

    def test_multi_ref_different_gr_dates_not_flagged(self):
        """Two references on different receipt dates -> no flag."""
        r = self.row("MRF2")
        self.assertFalse(bool(r["Multiple References Same GR Date"]))

    def test_single_ref_same_gr_date_not_flagged(self):
        """Repeated lines under ONE reference on the same date -> no flag."""
        r = self.row("REF3")
        self.assertFalse(bool(r["Multiple References Same GR Date"]))

    def test_multi_ref_same_gr_date_flagged_on_aggregate_match(self):
        """Three references, three lines, one receipt date (aggregated-group
        path) -> flag set."""
        r = self.row("REF5")
        self.assertTrue(bool(r["Multiple References Same GR Date"]))

    def test_part_mismatch_flagged_on_po_only_match(self):
        """Input part PM-1 vs HASP part PM-1X on the same PO -> flag set."""
        r = self.row("PM1")
        self.assertEqual(r["Match Type"], ct.MATCH_PO_ONLY)
        self.assertTrue(bool(r["Part Number Mismatch (HASP vs Client)"]))

    def test_part_mismatch_not_flagged_when_input_part_blank(self):
        """Blank input part is missing, not different -> no flag."""
        r = self.row("PM2")
        self.assertEqual(r["Match Type"], ct.MATCH_PO_ONLY)
        self.assertFalse(bool(r["Part Number Mismatch (HASP vs Client)"]))

    def test_no_flags_on_clean_po_part_match(self):
        """A normal PO+Part match raises no flag."""
        r = self.row("PAY1")
        self.assertFalse(bool(r["Multiple References Same GR Date"]))
        self.assertFalse(bool(r["Part Number Mismatch (HASP vs Client)"]))
        self.assertFalse(bool(r["Delivered Before Invoiced"]))

    # ----- Delivered before invoiced (exact qty + matching part only) -----

    def test_delivered_before_invoiced_exact_qty_is_pending(self):
        """A line with the exact invoice qty received BEFORE the invoice date
        is the delivery: the row routes to Payment Pending, the flag is set,
        and the comment is scoped to that line's reference only."""
        r = self.row("DBI1")
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)
        self.assertTrue(bool(r["Delivered Before Invoiced"]))
        self.assertIn("delivered before invoiced", str(r["Match Reason"]))
        comment = r["Output Comment"]
        self.assertIn("8861", comment)
        self.assertNotIn("8862", comment)
        self.assertIn("$25.00", comment)

    def test_no_early_match_without_exact_qty(self):
        """Without an exact-qty line, early receipts stay excluded: the row
        keeps its incorrect-quantity categorization."""
        r = self.row("DBI2")
        self.assertEqual(r["Category"], ct.CAT_H05_INCORRECT_QTY)
        self.assertFalse(bool(r["Delivered Before Invoiced"]))

    def test_delivered_before_invoiced_with_clearing_is_paid(self):
        r = self.row("DBI3")
        self.assertEqual(r["Category"], ct.CAT_H12_PAID_NOT_OFFSET)
        self.assertTrue(bool(r["Delivered Before Invoiced"]))

    # ----- PO-only matches with qty + amount agreement route to payment -----

    def test_po_only_with_matching_qty_and_amount_is_pending(self):
        """PO matched and qty/total tie out, material named differently, no
        clearing number -> Payment Pending, not Review Needed."""
        r = self.row("PM1")
        self.assertEqual(r["Match Type"], ct.MATCH_PO_ONLY)
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)

    def test_po_only_with_matching_qty_and_amount_and_clearing_is_paid(self):
        """Same, but HASP shows a clearing number with a covering payment ->
        Paid, Not Offset."""
        r = self.row("PM3")
        self.assertEqual(r["Match Type"], ct.MATCH_PO_ONLY)
        self.assertEqual(r["Category"], ct.CAT_H12_PAID_NOT_OFFSET)

    # ----- References not part of the invoiced qty stay out of comments -----

    def test_pending_comment_excludes_zero_qty_reference(self):
        """A zero-qty line under its own reference (fee/adjustment) is not
        part of the shipment: the pending comment quotes only the
        qty-carrying reference and its amount."""
        r = self.row("REF6")
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)
        comment = r["Output Comment"]
        self.assertIn("8841", comment)
        self.assertNotIn("8842", comment)
        self.assertIn("$30.00", comment)

    def test_paid_comment_excludes_zero_qty_reference(self):
        """Same shape but cleared: the PAID comment also skips the
        zero-qty reference."""
        r = self.row("REF7")
        self.assertEqual(r["Category"], ct.CAT_H12_PAID_NOT_OFFSET)
        comment = r["Output Comment"]
        self.assertIn("8851", comment)
        self.assertNotIn("8852", comment)
        self.assertIn("$30.00", comment)

    # ----- PO-only shipments identified by a single GR/reference -----

    def test_po_only_single_reference_shipment_is_pending(self):
        """Whole-PO qty (13) disagrees with the invoice (5), but reference
        9501's lines sum to exactly 5: the shipment is identified by its
        GR/reference -> Payment Pending, scoped to that reference, with the
        est. payment date shown (carried from the selected lines)."""
        r = self.row("POR1")
        self.assertEqual(r["Match Type"], ct.MATCH_PO_ONLY)
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)
        self.assertTrue(bool(r["Part Number Mismatch (HASP vs Client)"]))
        comment = r["Output Comment"]
        self.assertIn("9501", comment)
        self.assertNotIn("9502", comment)
        self.assertIn("07/15/25", comment)
        self.assertNotIn("UNKNOWN DATE", comment)

    def test_po_only_single_reference_shipment_paid(self):
        """Same shape with a clearing number covering the invoice -> PAID,
        still scoped to the matching reference."""
        r = self.row("POR2")
        self.assertEqual(r["Match Type"], ct.MATCH_PO_ONLY)
        self.assertEqual(r["Category"], ct.CAT_H12_PAID_NOT_OFFSET)
        comment = r["Output Comment"]
        self.assertIn("9511", comment)
        self.assertNotIn("9512", comment)

    def test_po_only_without_reference_qty_match_stays_incorrect_qty(self):
        """No reference's lines sum to the invoiced qty -> the qty problem is
        genuine, H05 stays."""
        r = self.row("POR3")
        self.assertEqual(r["Category"], ct.CAT_H05_INCORRECT_QTY)

    # ----- Multi-date shipments show all dates, never UNKNOWN DATE -----

    def test_pending_comment_shows_all_est_payment_dates(self):
        """A shipment received across two dates carries two est. payment
        dates; the pending comment lists both instead of UNKNOWN DATE."""
        r = self.row("MDT1")
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)
        self.assertIn("07/15/25 & 07/20/25", r["Output Comment"])
        self.assertNotIn("UNKNOWN DATE", r["Output Comment"])

    # ----- H20 fallback: ME2N state arbitrates before manual review -----

    def test_h20_fallback_open_delivery_routes_to_pod(self):
        """Qty agrees but the HASP amount is inconclusive; ME2N shows open
        delivery for the material -> POD Requested, not H20."""
        r = self.row("RTE1")
        self.assertEqual(r["Category"], ct.CAT_H07_POD_REQUESTED)
        self.assertIn("POD required", r["Reason"])

    def test_h20_fallback_open_tbi_routes_to_invoice_requested(self):
        """Same inconclusive HASP but delivery complete with 'Still to be
        invoiced' open -> Invoice Requested, not H20."""
        r = self.row("RTE2")
        self.assertEqual(r["Category"], ct.CAT_H16_INVOICE_REQUESTED)
        self.assertIn("invoice missing in SAP", r["Reason"])

    def test_h20_fallback_without_sap_signal_stays_h20(self):
        """No open TBD/TBI on the material -> the row still needs manual
        review."""
        r = self.row("RTE3")
        self.assertEqual(r["Category"], ct.CAT_H20_REVIEW_NEEDED)

    # ----- Transaction totals with embedded fees (qty x price != total) -----

    def test_tx_fee_covered_by_same_reference_is_pending(self):
        """Invoice total 27.50 embeds a fee (qty 5 x 5.00 = 25.00), the unit
        price agrees, and the reference's lines (shipment + blank-part fee
        line) sum to exactly 27.50 -> Payment Pending with the reference's
        real total quoted."""
        r = self.row("FEE1")
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)
        self.assertIn("cover the total exactly", str(r["Match Reason"]))
        comment = r["Output Comment"]
        self.assertIn("$27.50", comment)
        self.assertIn("9801", comment)

    def test_tx_fee_covered_by_same_reference_is_paid(self):
        """Same shape with a covering clearing number -> PAID for the full
        27.50, not a false 'short payment' review."""
        r = self.row("FEE2")
        self.assertEqual(r["Category"], ct.CAT_H12_PAID_NOT_OFFSET)
        self.assertIn("$27.50", r["Output Comment"])

    def test_tx_fee_not_covered_stays_review(self):
        """Reference lines sum to 27.50 but the invoice asks 28.00 -> no
        expansion, the amount genuinely does not tie out -> review."""
        r = self.row("FEE3")
        self.assertEqual(r["Category"], ct.CAT_H20_REVIEW_NEEDED)

    def test_tx_fee_with_price_disagreement_is_incorrect_price(self):
        """The fee acceptance requires the unit price to line up: invoice
        6.00 vs HASP 5.00 -> the pricing rules decide (H04), no expansion."""
        r = self.row("FEE4")
        self.assertEqual(r["Category"], ct.CAT_H04_INCORRECT_PRICE)

    # ----- Reversals: net returned qty; fully returned shipments -> H20 -----

    def test_fully_returned_shipment_is_h20(self):
        """Ship 5 + reversal 5 (positive qty, negative amount) under one
        reference nets the received qty to zero -> H20 with the reversal
        explained, never paid/pending."""
        r = self.row("REV1")
        self.assertEqual(r["Category"], ct.CAT_H20_REVIEW_NEEDED)
        self.assertIn("fully returned/canceled", r["Reason"])
        self.assertIn("9701", r["Output Comment"])
        self.assertNotIn("PAID", r["Output Comment"])

    def test_reversal_on_other_reference_does_not_poison_match(self):
        """A different reference's fully-returned shipment must not affect
        the matched one -> Payment Pending on the clean reference."""
        r = self.row("REV2")
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)
        comment = r["Output Comment"]
        self.assertIn("9711", comment)
        self.assertNotIn("9712", comment)

    def test_reversal_netted_by_reshipment_is_ok(self):
        """Ship + reversal + re-ship under one reference: the reversal qty
        deducts and the netted qty lines up with the invoice -> the shipment
        is OK, Payment Pending."""
        r = self.row("REV3")
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)

    def test_po_only_fully_returned_shipment_is_h20(self):
        """PO-only match whose only reference was fully returned -> H20."""
        r = self.row("REV4")
        self.assertEqual(r["Match Type"], ct.MATCH_PO_ONLY)
        self.assertEqual(r["Category"], ct.CAT_H20_REVIEW_NEEDED)
        self.assertIn("fully returned/canceled", r["Reason"])

    def test_po_only_reversal_netted_by_reshipment_is_ok(self):
        """PO-only ship + reversal + re-ship nets to the invoice qty -> the
        netted whole-PO totals line up, Payment Pending."""
        r = self.row("REV5")
        self.assertEqual(r["Match Type"], ct.MATCH_PO_ONLY)
        self.assertEqual(r["Category"], ct.CAT_H13_PAYMENT_PENDING)

    # ----- Output comments are populated and dynamic for every category -----

    def test_every_row_has_an_output_comment(self):
        blanks = self.results[self.results["Output Comment"].fillna("").astype(str).str.strip() == ""]
        self.assertTrue(blanks.empty,
                        f"rows without comments: {list(blanks['Invoice No'])}")

    def test_comments_carry_key_quantities_and_prices(self):
        self.assertIn("invoiced qty 10 vs HASP qty 4", self.row("POD1")["Output Comment"])
        self.assertIn("10 ordered with 6 still to be delivered", self.row("POD2")["Output Comment"])
        self.assertIn("$12.00", self.row("ERS1")["Output Comment"])    # contract price
        self.assertIn("$10.00", self.row("ERS1")["Output Comment"])    # HASP price
        self.assertIn("$12.00", self.row("PRC1")["Output Comment"])    # invoice price (H04)
        self.assertIn("$8.00", self.row("OVR1")["Output Comment"])     # contract price (H11)
        self.assertIn("$-5.00", self.row("NEG1")["Output Comment"])    # negative total


class PaymentsByReferenceTests(unittest.TestCase):
    """Unit tests for the per-reference amount aggregation helper."""

    def test_all_blank_references(self):
        self.assertEqual(ct.payments_by_reference([None, ""], [10, 20]), ("", ""))

    def test_single_reference_falls_back_to_total(self):
        refs, amounts = ct.payments_by_reference(["9001", "9001.0"], [10, 20])
        self.assertEqual(refs, "9001")
        self.assertEqual(amounts, "")

    def test_blank_mixed_with_multiple_references_falls_back(self):
        refs, amounts = ct.payments_by_reference(["9001", None, "9002"], [10, 5, 20])
        self.assertEqual(refs, "9001 & 9002")
        self.assertEqual(amounts, "")

    def test_distinct_references_split_amounts_in_order(self):
        refs, amounts = ct.payments_by_reference(["9002", "9001", "9002.0"], [10, 20, 5])
        self.assertEqual(refs, "9002 & 9001")
        self.assertEqual(amounts, "15.0 & 20.0")

    def test_nan_amount_counts_as_zero_in_its_bucket(self):
        refs, amounts = ct.payments_by_reference(["A", "B"], [float("nan"), 20])
        self.assertEqual(refs, "A & B")
        self.assertEqual(amounts, "0.0 & 20.0")

    def test_zero_qty_reference_excluded_when_qtys_given(self):
        """A reference contributing no quantity is not part of the invoiced
        shipment; the surviving reference keeps its aligned amount even when
        it is the only one left."""
        self.assertEqual(
            ct.payments_by_reference(["A", "B"], [30.0, 7.0], [6, 0]),
            ("A", "30.0"),
        )

    def test_all_zero_qty_references_are_kept(self):
        """When no reference carries quantity there is nothing to prefer:
        all references are kept, as without the filter."""
        self.assertEqual(
            ct.payments_by_reference(["A", "B"], [10.0, 7.0], [0, 0]),
            ("A & B", "10.0 & 7.0"),
        )

    def test_zero_qty_blank_reference_no_longer_blocks_split(self):
        """A blank-reference line without quantity is ignored, so the
        qty-carrying references still split their amounts."""
        self.assertEqual(
            ct.payments_by_reference(["A", None, "B"], [10.0, 3.0, 20.0], [2, 0, 4]),
            ("A & B", "10.0 & 20.0"),
        )


class HaspPaymentStatusTests(unittest.TestCase):
    """Unit tests for classifying the HASP amount behind a clearing number."""

    def test_negative_amount_is_a_return(self):
        self.assertEqual(ct.hasp_payment_status(25.0, -25.0), "return")

    def test_missing_or_zero_amount_is_zero(self):
        self.assertEqual(ct.hasp_payment_status(25.0, None), "zero")
        self.assertEqual(ct.hasp_payment_status(25.0, 0.0), "zero")

    def test_positive_but_short_of_total(self):
        self.assertEqual(ct.hasp_payment_status(50.0, 40.0), "short")

    def test_matching_or_covering_amount_is_paid(self):
        self.assertEqual(ct.hasp_payment_status(50.0, 50.0), "paid")
        self.assertEqual(ct.hasp_payment_status(50.0, 60.0), "paid")

    def test_unknown_total_with_positive_amount_is_paid(self):
        self.assertEqual(ct.hasp_payment_status(None, 25.0), "paid")


class PerformanceTests(unittest.TestCase):
    """Guards on the matching fast path: HASP indexes must only be built for
    transaction-referenced POs (structural, flake-free) and a full run at
    moderate scale must stay well under the pre-optimization runtime."""

    N_MATCHED = 500       # tx rows, each with 1 matching HASP line
    N_NOISE_POS = 1000    # HASP POs never referenced by any transaction
    TIME_BUDGET_SECONDS = 15.0  # pre-optimization this scale took 20s+

    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        cls.addClassCleanup(cls.tmp.cleanup)
        tmp_path = Path(cls.tmp.name)
        cls.input_path = tmp_path / "input.xlsx"
        cls.out_path = tmp_path / "out.xlsx"

        tx_rows, hasp_rows = [], []
        for i in range(cls.N_MATCHED):
            po = f"A5{i:08d}"
            qty, price = 5, 10.0
            tx_rows.append(dict(po=po, invoice_no=f"PERF{i}", part=f"PERF-{i}",
                                qty=qty, price=price, total=qty * price))
            # Even rows paid in full (clearing), odd rows awaiting payment;
            # every 10th HASP part renamed -> PO-only fallback path.
            part = f"PERF-{i}X" if i % 10 == 0 else f"PERF-{i}"
            hasp_rows.append(dict(po=po, part=part, qty=qty, price=price,
                                  amount=qty * price,
                                  clearing=5200000000 + i if i % 2 == 0 else None))
        # One tx PO that exists nowhere in HASP
        tx_rows.append(dict(po="A800000000", invoice_no="PERFNOPO", part="NP-1",
                            qty=1, price=1.0, total=1.0))
        # HASP noise: POs never referenced by the transaction sheet
        cls.noise_pos = {f"A9{i:08d}" for i in range(cls.N_NOISE_POS)}
        for i, po in enumerate(sorted(cls.noise_pos)):
            hasp_rows.append(dict(po=po, part=f"NOISE-{i}", qty=1, price=1.0, amount=1.0))
            hasp_rows.append(dict(po=po, part=f"NOISE-{i}B", qty=2, price=1.0, amount=2.0))

        cls.tx_pos = {r["po"] for r in tx_rows}
        with pd.ExcelWriter(cls.input_path, engine="openpyxl") as writer:
            build_tx(tx_rows).to_excel(writer, index=False, sheet_name="Transactions")
            build_hasp(hasp_rows).to_excel(writer, index=False, sheet_name="HASP")

        import time
        start = time.monotonic()
        ct.process_workbook(str(cls.input_path), None, "HASP", str(cls.out_path),
                            None, None, None, None)
        cls.elapsed = time.monotonic() - start
        cls.results = pd.read_excel(cls.out_path, sheet_name="Categorized")

    def row(self, invoice_no: str) -> pd.Series:
        sel = self.results[self.results["Invoice No"].astype(str) == invoice_no]
        self.assertEqual(len(sel), 1, f"expected one row for {invoice_no}")
        return sel.iloc[0]

    def test_indexes_built_only_for_referenced_pos(self):
        """Aggregates and the line map must scale with the transaction sheet,
        not the HASP sheet: noise POs stay out of the lookup structures but
        remain visible to the PO existence check."""
        hasp = ct.load_hasp_sheet(str(self.input_path), "HASP")
        indexes = ct.prepare_hasp_indexes(hasp, relevant_pos=self.tx_pos)

        po_only_keys = set(indexes["grp_po_only"].keys())
        self.assertTrue(po_only_keys <= self.tx_pos,
                        "PO-only aggregates include non-transaction POs")
        line_map_pos = {po for po, _ in indexes["hasp_lines_by_po_part"].keys()}
        self.assertTrue(line_map_pos <= self.tx_pos,
                        "line map includes non-transaction POs")
        self.assertTrue(self.noise_pos <= indexes["po_set_norm"],
                        "PO existence set must still cover the full HASP sheet")

    def test_full_run_within_time_budget(self):
        """Coarse wall-clock cap: catches an O(tx x HASP) regression without
        being sensitive to normal machine variance."""
        self.assertLess(
            self.elapsed, self.TIME_BUDGET_SECONDS,
            f"process_workbook took {self.elapsed:.1f}s for "
            f"{self.N_MATCHED + 1} tx rows; the matching fast path has likely regressed"
        )

    def test_fast_path_categories_are_correct(self):
        """The optimized lookups must produce the same decisions: paid with a
        covering clearing, pending without, NO_PO for an unknown PO, and the
        PO-only fallback (renamed part) still routes to payment."""
        self.assertEqual(self.row("PERF2")["Category"], ct.CAT_H12_PAID_NOT_OFFSET)
        self.assertEqual(self.row("PERF3")["Category"], ct.CAT_H13_PAYMENT_PENDING)
        self.assertEqual(self.row("PERFNOPO")["Match Type"], ct.MATCH_NO_PO)
        renamed = self.row("PERF10")  # i % 10 == 0 and even -> PO-only, paid
        self.assertEqual(renamed["Match Type"], ct.MATCH_PO_ONLY)
        self.assertEqual(renamed["Category"], ct.CAT_H12_PAID_NOT_OFFSET)


if __name__ == "__main__":
    unittest.main(verbosity=2)
