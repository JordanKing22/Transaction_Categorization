#!/usr/bin/env python3
"""Table-driven scenario regression suite: 100+ scenarios, each declaring its
inputs (transaction / HASP / me2n / contract) and the expected output
(category, match type, flags, comment and reason fragments) side by side.

Every scenario becomes one generated test method (test_NNN_<ID>), so a failure
names the exact scenario. The whole suite runs process_workbook once on a
single synthetic workbook built from the table.

Run with:
    python -m unittest test_scenarios -v
"""
from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

import pandas as pd

import categorize_transactions as ct
from test_categorization import (
    build_tx, build_hasp, build_me2n, build_contract,
    INVOICE_DATE, RECEIPT_DATE,
)

EARLY_RECEIPT = "2025-05-10"   # strictly before INVOICE_DATE (2025-06-01)
LATER_RECEIPT = "2025-07-20"   # well after RECEIPT_DATE (2025-06-05)
CLR = 5300000000               # clearing-number seed

FLAG_MRF = "Multiple References Same GR Date"
FLAG_PART = "Part Number Mismatch (HASP vs BDSI)"
FLAG_DBI = "Delivered Before Invoiced"


def S(id, tx, hasp=None, me2n=None, contract=None, extra_tx=None, **expect):
    """One scenario: inputs plus expected outputs (category=..., match_type=...,
    flags={...}, comment_contains=[...], comment_excludes=[...],
    reason_contains=[...])."""
    return dict(id=id, tx=tx, hasp=hasp or [], me2n=me2n or [],
                contract=contract, extra_tx=extra_tx or [], expect=expect)


SCENARIOS = []

# ---------------------------------------------------------------------------
# H12 Paid / H13 Pending — exact matches across magnitudes
# ---------------------------------------------------------------------------
MAGNITUDES = [
    ("Q1_P5", 1, 5.0), ("Q2_P75", 2, 7.5), ("Q5_P10", 5, 10.0),
    ("Q10_P25", 10, 2.5), ("Q25_P4", 25, 4.0), ("Q100_P1", 100, 1.0),
    ("QHALF_P8", 0.5, 8.0), ("QFRAC_P4", 2.5, 4.0),
    ("Q7_PBIG", 7, 123.45), ("Q1000_PQTR", 1000, 0.25),
]
for tag, q, p in MAGNITUDES:
    amt = round(q * p, 2)
    SCENARIOS.append(S(
        f"PAID_{tag}",
        tx=dict(qty=q, price=p, total=amt),
        hasp=[dict(qty=q, price=p, amount=amt, clearing=CLR + len(SCENARIOS))],
        category=ct.CAT_H12_PAID_NOT_OFFSET, match_type=ct.MATCH_PO_PART,
        comment_contains=["PAID."],
    ))
for tag, q, p in MAGNITUDES:
    amt = round(q * p, 2)
    SCENARIOS.append(S(
        f"PEND_{tag}",
        tx=dict(qty=q, price=p, total=amt),
        hasp=[dict(qty=q, price=p, amount=amt)],
        category=ct.CAT_H13_PAYMENT_PENDING, match_type=ct.MATCH_PO_PART,
        comment_contains=["will be paid"],
    ))

# ---------------------------------------------------------------------------
# Paid / Pending — special shapes
# ---------------------------------------------------------------------------
SCENARIOS += [
    # PO-only fallback: material named differently, whole PO ties out
    S("PEND_PO_ONLY_PART_DIFF",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(part="OTHER-NAME", qty=5, price=5.0, amount=25.0)],
      category=ct.CAT_H13_PAYMENT_PENDING, match_type=ct.MATCH_PO_ONLY,
      flags={FLAG_PART: True}),
    S("PAID_PO_ONLY_PART_DIFF",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(part="OTHER-NAME", qty=5, price=5.0, amount=25.0, clearing=CLR + 901)],
      category=ct.CAT_H12_PAID_NOT_OFFSET, match_type=ct.MATCH_PO_ONLY,
      flags={FLAG_PART: True}),
    # PO-only with a BLANK input part: missing, not different -> no flag
    S("PEND_PO_ONLY_BLANK_PART",
      tx=dict(part="", qty=5, price=5.0, total=25.0),
      hasp=[dict(part="NAMED-PART", qty=5, price=5.0, amount=25.0)],
      category=ct.CAT_H13_PAYMENT_PENDING, match_type=ct.MATCH_PO_ONLY,
      flags={FLAG_PART: False}),
    # PO-only where the whole-PO qty spans several shipments: the reference
    # whose lines sum to the invoice qty identifies the shipment
    S("PEND_PO_ONLY_SINGLE_REF",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(part="OTHER-NAME", qty=5, price=5.0, amount=25.0, ref=9601),
            dict(part="OTHER-NAME", qty=8, price=5.0, amount=40.0, ref=9602, receipt=LATER_RECEIPT)],
      category=ct.CAT_H13_PAYMENT_PENDING, match_type=ct.MATCH_PO_ONLY,
      flags={FLAG_PART: True},
      comment_contains=["9601"], comment_excludes=["9602", "UNKNOWN DATE"]),
    S("PAID_PO_ONLY_SINGLE_REF",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(part="OTHER-NAME", qty=5, price=5.0, amount=25.0, ref=9611, clearing=CLR + 913),
            dict(part="OTHER-NAME", qty=8, price=5.0, amount=40.0, ref=9612, receipt=LATER_RECEIPT, clearing=CLR + 913)],
      category=ct.CAT_H12_PAID_NOT_OFFSET, match_type=ct.MATCH_PO_ONLY,
      comment_contains=["9611"], comment_excludes=["9612"]),
    # Shipment received across two dates: BOTH est. payment dates appear
    S("PEND_MULTI_EST_DATES",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=2, price=5.0, amount=10.0, est="2025-07-15"),
            dict(qty=3, price=5.0, amount=15.0, est="2025-07-20")],
      category=ct.CAT_H13_PAYMENT_PENDING,
      comment_contains=["07/15/25 & 07/20/25"], comment_excludes=["UNKNOWN DATE"]),
    # Reversal netted by a re-shipment: deducted qty lines up -> shipment OK
    S("PEND_REVERSAL_RESHIPPED",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0, ref=9651),
            dict(qty=5, price=5.0, amount=-25.0, ref=9651),
            dict(qty=5, price=5.0, amount=25.0, ref=9651)],
      category=ct.CAT_H13_PAYMENT_PENDING),
    # A different reference's fully-returned shipment must not poison the match
    S("PEND_REVERSAL_OTHER_REF",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0, ref=9661),
            dict(qty=3, price=5.0, amount=15.0, ref=9662),
            dict(qty=3, price=5.0, amount=-15.0, ref=9662)],
      category=ct.CAT_H13_PAYMENT_PENDING,
      comment_contains=["9661"], comment_excludes=["9662"]),
    # Text contract price (RFQ) with agreeing prices proceeds normally
    S("PEND_RFQ_PRICES_AGREE",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0)],
      contract="RFQ",
      category=ct.CAT_H13_PAYMENT_PENDING),
    # Transaction total embeds a fee (qty x price != total): fine when the
    # unit price agrees and the reference's lines cover the total exactly
    S("PEND_TX_FEE_SAME_REF",
      tx=dict(qty=5, price=5.0, total=27.5),
      hasp=[dict(qty=5, price=5.0, amount=25.0, ref=9691),
            dict(part="", qty=0, price=0.0, amount=2.5, ref=9691)],
      category=ct.CAT_H13_PAYMENT_PENDING,
      comment_contains=["$27.50", "9691"]),
    S("PAID_TX_FEE_SAME_REF",
      tx=dict(qty=5, price=5.0, total=27.5),
      hasp=[dict(qty=5, price=5.0, amount=25.0, ref=9692, clearing=CLR + 915),
            dict(part="", qty=0, price=0.0, amount=2.5, ref=9692, clearing=CLR + 915)],
      category=ct.CAT_H12_PAID_NOT_OFFSET,
      comment_contains=["$27.50"]),
    # NOVATED contract: prices agree after SAP price-unit normalization
    # (invoice 5.00 vs HASP 0.05 per-100) -> no contract rejection
    S("PEND_NOVATED_SCALE_AGREE",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=0.05, amount=25.0)],
      contract="NOVATED",
      category=ct.CAT_H13_PAYMENT_PENDING,
      reason_contains=["agree after price-unit normalization"]),
    S("PAID_NOVATED_SCALE_AGREE",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=0.05, amount=25.0, clearing=CLR + 914)],
      contract="NOVATED",
      category=ct.CAT_H12_PAID_NOT_OFFSET),
    # ERS artifact: PO net price matches contract, HASP billing consistent,
    # HASP unit price stored per-100 -> pending, not ERS
    S("PEND_ERS_SCALE_ARTIFACT",
      tx=dict(qty=5, price=12.0, total=60.0),
      hasp=[dict(qty=5, price=0.12, amount=60.0)],
      me2n=[dict(ordered=5, tbd=0, net_price=12.0)],
      contract=12.0,
      category=ct.CAT_H13_PAYMENT_PENDING),
    # Tolerance boundaries: price within PRICE_TOL / amount within AMOUNT_TOL
    S("PEND_PRICE_WITHIN_TOL",
      tx=dict(qty=5, price=10.005, total=50.03),
      hasp=[dict(qty=5, price=10.0, amount=50.0)],
      category=ct.CAT_H13_PAYMENT_PENDING),
    S("PEND_AMOUNT_WITHIN_TOL",
      tx=dict(qty=5, price=10.0, total=50.04),
      hasp=[dict(qty=5, price=10.0, amount=50.0)],
      category=ct.CAT_H13_PAYMENT_PENDING),
    # Missing HASP amount sums to 0 on the matched line -> the amount cannot
    # be confirmed, so the row needs review rather than a payment label
    S("H20_HASP_AMOUNT_MISSING_NO_CLEARING",
      tx=dict(qty=5, price=10.0, total=50.0),
      hasp=[dict(qty=5, price=10.0, amount=None)],
      category=ct.CAT_H20_HONEYWELL_ACTION),
    # Aggregated multi-reference order (3+3+3 defeats the pair search)
    S("PAID_MULTI_REF_AGG",
      tx=dict(qty=9, price=5.0, total=45.0),
      hasp=[dict(qty=3, price=5.0, amount=15.0, ref=9101, clearing=CLR + 902),
            dict(qty=3, price=5.0, amount=15.0, ref=9102, clearing=CLR + 902),
            dict(qty=3, price=5.0, amount=15.0, ref=9103, clearing=CLR + 902)],
      category=ct.CAT_H12_PAID_NOT_OFFSET,
      comment_contains=["9101", "9102", "9103", "$15.00"]),
    S("PEND_MULTI_REF_AGG",
      tx=dict(qty=9, price=5.0, total=45.0),
      hasp=[dict(qty=3, price=5.0, amount=15.0, ref=9111),
            dict(qty=3, price=5.0, amount=15.0, ref=9112),
            dict(qty=3, price=5.0, amount=15.0, ref=9113)],
      category=ct.CAT_H13_PAYMENT_PENDING,
      comment_contains=["9111", "9112", "9113"]),
    # Later-shipment aggregation: excess only on later receipt dates
    S("PEND_LATE_SHIPMENT_EXCESS",
      tx=dict(qty=10, price=5.0, total=50.0),
      hasp=[dict(qty=7, price=5.0, amount=35.0, ref=9121),
            dict(qty=7, price=5.0, amount=35.0, ref=9122, receipt=LATER_RECEIPT)],
      category=ct.CAT_H13_PAYMENT_PENDING),
    S("PAID_LATE_SHIPMENT_EXCESS",
      tx=dict(qty=10, price=5.0, total=50.0),
      hasp=[dict(qty=7, price=5.0, amount=35.0, ref=9123, clearing=CLR + 903),
            dict(qty=7, price=5.0, amount=35.0, ref=9124, receipt=LATER_RECEIPT, clearing=CLR + 903)],
      category=ct.CAT_H12_PAID_NOT_OFFSET),
    # Order split across two BDSI rows whose combined qty/total match HASP
    S("PEND_SPLIT_BDSI_ORDER",
      tx=dict(qty=4, price=5.0, total=20.0),
      extra_tx=[dict(qty=6, price=5.0, total=30.0)],
      hasp=[dict(qty=10, price=5.0, amount=50.0)],
      category=ct.CAT_H13_PAYMENT_PENDING,
      reason_contains=["one of 2 BDSI rows"]),
    S("PAID_SPLIT_BDSI_ORDER",
      tx=dict(qty=4, price=5.0, total=20.0),
      extra_tx=[dict(qty=6, price=5.0, total=30.0)],
      hasp=[dict(qty=10, price=5.0, amount=50.0, clearing=CLR + 904)],
      category=ct.CAT_H12_PAID_NOT_OFFSET),
]

# ---------------------------------------------------------------------------
# H05 Incorrect Quantity
# ---------------------------------------------------------------------------
for tag, inv_q, hasp_q in [("10V4", 10, 4), ("5V1", 5, 1), ("100V60", 100, 60), ("20V5", 20, 5)]:
    SCENARIOS.append(S(
        f"QTY_UNDER_{tag}",
        tx=dict(qty=inv_q, price=5.0, total=inv_q * 5.0),
        hasp=[dict(qty=hasp_q, price=5.0, amount=hasp_q * 5.0)],
        category=ct.CAT_H05_INCORRECT_QTY,
        comment_contains=["INCORRECT QTY"],
    ))
SCENARIOS += [
    # Same-date over-receipt is a genuine over-delivery
    S("QTY_OVER_SAME_DATE",
      tx=dict(qty=10, price=5.0, total=50.0),
      hasp=[dict(qty=12, price=5.0, amount=60.0)],
      category=ct.CAT_H05_INCORRECT_QTY),
    S("QTY_OVER_SAME_DATE_SMALL",
      tx=dict(qty=6, price=5.0, total=30.0),
      hasp=[dict(qty=9, price=5.0, amount=45.0)],
      category=ct.CAT_H05_INCORRECT_QTY),
    # Group total short of the invoice across two references
    S("QTY_GROUP_SHORT",
      tx=dict(qty=9, price=5.0, total=45.0),
      hasp=[dict(qty=3, price=5.0, amount=15.0, ref=9201),
            dict(qty=3, price=5.0, amount=15.0, ref=9202)],
      category=ct.CAT_H05_INCORRECT_QTY),
    # Split BDSI rows whose combined qty does NOT match HASP -> still H05
    S("QTY_SPLIT_COMBINED_MISMATCH",
      tx=dict(qty=4, price=5.0, total=20.0),
      extra_tx=[dict(qty=6, price=5.0, total=30.0)],
      hasp=[dict(qty=12, price=5.0, amount=60.0)],
      category=ct.CAT_H05_INCORRECT_QTY),
    # Nothing received at all (zero-qty HASP line)
    S("QTY_NOTHING_RECEIVED",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=0, price=5.0, amount=0.0)],
      category=ct.CAT_H05_INCORRECT_QTY),
    # PO-only where NO single reference's lines sum to the invoice qty
    S("QTY_PO_ONLY_NO_REF_MATCH",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(part="OTHER-NAME", qty=3, price=5.0, amount=15.0, ref=9621),
            dict(part="OTHER-NAME", qty=8, price=5.0, amount=40.0, ref=9622, receipt=LATER_RECEIPT)],
      category=ct.CAT_H05_INCORRECT_QTY, match_type=ct.MATCH_PO_ONLY),
    # Early receipt exists but without the exact invoice qty -> stays H05
    S("QTY_EARLY_NO_EXACT",
      tx=dict(qty=9, price=5.0, total=45.0),
      hasp=[dict(qty=4, price=5.0, amount=20.0, receipt=EARLY_RECEIPT),
            dict(qty=3, price=5.0, amount=15.0)],
      category=ct.CAT_H05_INCORRECT_QTY,
      flags={FLAG_DBI: False}),
]

# ---------------------------------------------------------------------------
# H04 Incorrect Price
# ---------------------------------------------------------------------------
for tag, inv_p in [("PLUS02", 10.02), ("11", 11.0), ("12", 12.0), ("15", 15.0), ("20", 20.0), ("10HALF", 10.5)]:
    SCENARIOS.append(S(
        f"PRC_ABOVE_CONTRACT_{tag}",
        tx=dict(qty=5, price=inv_p, total=round(5 * inv_p, 2)),
        hasp=[dict(qty=5, price=10.0, amount=50.0)],
        contract=10.0,
        category=ct.CAT_H04_INCORRECT_PRICE,
    ))
SCENARIOS += [
    # Invoice below the contract while HASP sits AT the contract: the
    # transaction price is what disagrees -> incorrect price, not ERS
    S("PRC_BELOW_CONTRACT",
      tx=dict(qty=5, price=8.0, total=40.0),
      hasp=[dict(qty=5, price=10.0, amount=50.0)],
      contract=10.0,
      category=ct.CAT_H04_INCORRECT_PRICE,
      reason_contains=["below the contract price"]),
    S("PRC_ABOVE_HASP_NO_CONTRACT",
      tx=dict(qty=5, price=7.0, total=35.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0)],
      category=ct.CAT_H04_INCORRECT_PRICE),
    S("PRC_ABOVE_HASP_SMALL_DELTA",
      tx=dict(qty=5, price=5.02, total=25.1),
      hasp=[dict(qty=5, price=5.0, amount=25.0)],
      category=ct.CAT_H04_INCORRECT_PRICE),
]

# ---------------------------------------------------------------------------
# H21 ERS Adjustment
# ---------------------------------------------------------------------------
SCENARIOS += [
    # Contract above HASP unit price, no me2n to confirm PO pricing
    S("ERS_CONTRACT_ABOVE_HASP",
      tx=dict(qty=5, price=10.0, total=50.0),
      hasp=[dict(qty=5, price=10.0, amount=50.0)],
      contract=12.0,
      category=ct.CAT_H21_ERS_ADJUSTMENT,
      comment_contains=["ME2N net price unavailable"]),
    # Same but me2n net price disagrees with the contract -> PO price update
    S("ERS_PO_PRICE_UPDATE_NEEDED",
      tx=dict(qty=5, price=10.0, total=50.0),
      hasp=[dict(qty=5, price=10.0, amount=50.0)],
      me2n=[dict(ordered=5, tbd=0, net_price=11.0)],
      contract=12.0,
      category=ct.CAT_H21_ERS_ADJUSTMENT,
      comment_contains=["PRICE UPDATE NEEDED"]),
    # Invoice and HASP BOTH below the contract -> HASP underbilled, ERS stays
    S("ERS_HASP_BELOW_CONTRACT_TOO",
      tx=dict(qty=5, price=8.0, total=40.0),
      hasp=[dict(qty=5, price=9.0, amount=45.0)],
      contract=10.0,
      category=ct.CAT_H21_ERS_ADJUSTMENT),
    # Effective price short: unit prices agree, amount/qty below contract
    S("ERS_EFFECTIVE_PRICE_SHORT",
      tx=dict(qty=5, price=12.0, total=60.0),
      hasp=[dict(qty=5, price=12.0, amount=30.0)],
      contract=12.0,
      category=ct.CAT_H21_ERS_ADJUSTMENT),
    # Contract exceeds HASP by just over PRICE_TOL -> still an ERS adjustment
    S("ERS_CONTRACT_ABOVE_TINY_DELTA",
      tx=dict(qty=5, price=10.0, total=50.0),
      hasp=[dict(qty=5, price=10.0, amount=50.0)],
      contract=10.02,
      category=ct.CAT_H21_ERS_ADJUSTMENT),
    S("ERS_CONTRACT_ABOVE_HASP_BIG",
      tx=dict(qty=10, price=4.0, total=40.0),
      hasp=[dict(qty=10, price=4.0, amount=40.0)],
      contract=9.0,
      category=ct.CAT_H21_ERS_ADJUSTMENT),
]

# ---------------------------------------------------------------------------
# H11 Overpayment (Review / Additional Review)
# ---------------------------------------------------------------------------
SCENARIOS += [
    S("NEG_TOTAL",
      tx=dict(qty=1, price=5.0, total=-5.0, ar=-5.0),
      hasp=[dict(qty=1, price=5.0, amount=5.0)],
      category=ct.CAT_H11_OVERPAYMENT),
    S("NEG_AR_ONLY",
      tx=dict(qty=1, price=5.0, total=5.0, ar=-1.0),
      hasp=[dict(qty=1, price=5.0, amount=5.0)],
      category=ct.CAT_H11_OVERPAYMENT),
    S("NEG_BIG_TOTAL",
      tx=dict(qty=10, price=20.0, total=-200.0, ar=-200.0),
      category=ct.CAT_H11_OVERPAYMENT),
    # Negative HASP amount = return/credit, never PAID
    S("RETURN_WITH_CLEARING",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=-25.0, clearing=CLR + 905)],
      category=ct.CAT_H11_OVERPAYMENT,
      reason_contains=["return/credit"], comment_excludes=["PAID."]),
    S("RETURN_NO_CLEARING",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=-25.0)],
      category=ct.CAT_H11_OVERPAYMENT,
      reason_contains=["return/credit"]),
    # HASP price above the contract (vendor overbilled HASP-side)
    S("OVR_HASP_ABOVE_CONTRACT",
      tx=dict(qty=5, price=12.0, total=60.0),
      hasp=[dict(qty=5, price=12.0, amount=60.0)],
      contract=10.0,
      category=ct.CAT_H11_OVERPAYMENT_ADDL),
    # HASP price above invoice with no contract on file
    S("OVR_HASP_ABOVE_INVOICE",
      tx=dict(qty=5, price=4.0, total=20.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0)],
      category=ct.CAT_H11_OVERPAYMENT_ADDL),
]

# ---------------------------------------------------------------------------
# H06 PO Issue (missing everywhere)
# ---------------------------------------------------------------------------
SCENARIOS += [
    S("NOPO_PLAIN",
      tx=dict(qty=1, price=1.0, total=1.0),
      category=ct.CAT_H06_PO_ISSUE, match_type=ct.MATCH_NO_PO),
    S("NOPO_BLANK_PO",
      tx=dict(po_override="", qty=1, price=1.0, total=1.0),
      category=ct.CAT_H06_PO_ISSUE, match_type=ct.MATCH_NO_PO),
    S("NOPO_FLOAT_ARTIFACT",
      tx=dict(po_suffix=".0", qty=1, price=1.0, total=1.0),
      category=ct.CAT_H06_PO_ISSUE, match_type=ct.MATCH_NO_PO),
]

# ---------------------------------------------------------------------------
# H07 POD Requested
# ---------------------------------------------------------------------------
SCENARIOS += [
    # HASP amount short (not fully okay) + SAP open delivery -> H07
    S("POD_HASP_SHORT_TBD_OPEN",
      tx=dict(qty=10, price=5.0, total=50.0),
      hasp=[dict(qty=10, price=5.0, amount=45.0)],
      me2n=[dict(ordered=10, tbd=6)],
      category=ct.CAT_H07_POD_REQUESTED,
      comment_contains=["still to be delivered"]),
    # PO missing from HASP entirely, SAP shows ordered = invoice + TBD open
    S("POD_NO_HASP_TBD_OPEN",
      tx=dict(qty=10, price=5.0, total=50.0),
      me2n=[dict(ordered=10, tbd=6)],
      category=ct.CAT_H07_POD_REQUESTED, match_type=ct.MATCH_NO_PO),
    # HASP fully okay -> me2n must NOT be consulted
    S("POD_SKIPPED_HASP_OK",
      tx=dict(qty=10, price=5.0, total=50.0),
      hasp=[dict(qty=10, price=5.0, amount=50.0)],
      me2n=[dict(ordered=10, tbd=6)],
      category=ct.CAT_H13_PAYMENT_PENDING),
    # H20 fallback: HASP amount inconclusive, ME2N open delivery -> POD
    S("POD_H20_FALLBACK_TBD_OPEN",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=30.0)],
      me2n=[dict(ordered=10, tbd=6)],
      category=ct.CAT_H07_POD_REQUESTED,
      reason_contains=["POD required"]),
    # NOVATED contract + missing HASP price: not a price disagreement, so
    # no contract rejection - ME2N's open delivery decides instead
    S("POD_NOVATED_MISSING_HASP_PRICE",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=None, amount=25.0)],
      me2n=[dict(ordered=10, tbd=6)],
      contract="NOVATED",
      category=ct.CAT_H07_POD_REQUESTED),
    # SAP ordered != invoice qty keeps the POD branch out (partial billed)
    S("POD_SKIPPED_ORDERED_DIFFERS",
      tx=dict(qty=4, price=5.0, total=20.0),
      hasp=[dict(qty=4, price=5.0, amount=20.0)],
      me2n=[dict(ordered=10, tbd=6)],
      category=ct.CAT_H13_PAYMENT_PENDING),
]

# ---------------------------------------------------------------------------
# H16 Invoice Requested
# ---------------------------------------------------------------------------
SCENARIOS += [
    S("IRQ_HASP_SHORT_TBI_OPEN",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=20.0)],
      me2n=[dict(ordered=5, tbd=0, tbi=4)],
      category=ct.CAT_H16_INVOICE_REQUESTED,
      comment_contains=["still to be invoiced"]),
    S("IRQ_NO_HASP_TBI_OPEN",
      tx=dict(qty=5, price=5.0, total=25.0),
      me2n=[dict(ordered=5, tbd=0, tbi=4)],
      category=ct.CAT_H16_INVOICE_REQUESTED, match_type=ct.MATCH_NO_PO),
    # H20 fallback: HASP amount inconclusive, delivery complete + TBI open
    S("IRQ_H20_FALLBACK_TBI_OPEN",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=30.0)],
      me2n=[dict(ordered=10, tbd=0, tbi=4)],
      category=ct.CAT_H16_INVOICE_REQUESTED,
      reason_contains=["invoice missing in SAP"]),
    S("IRQ_SKIPPED_HASP_OK",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0)],
      me2n=[dict(ordered=5, tbd=0, tbi=4)],
      category=ct.CAT_H13_PAYMENT_PENDING),
]

# ---------------------------------------------------------------------------
# H22 Credit Note
# ---------------------------------------------------------------------------
SCENARIOS += [
    # Sole me2n line deleted with 'L' -> credit note
    S("CRD_SOLE_LINE_DELETED",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0)],
      me2n=[dict(ordered=5, tbd=0, tbi=0, deletion="L")],
      category=ct.CAT_H22_CREDIT_NOTE,
      comment_contains=["CREDIT NOTE REQUESTED"]),
    # 'X' is not the credit-note indicator
    S("CRD_X_NOT_CREDIT",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0)],
      me2n=[dict(ordered=5, tbd=0, tbi=0, deletion="X")],
      category=ct.CAT_H13_PAYMENT_PENDING),
    # Deleted duplicate + good replacement line for the same material
    S("CRD_DUPLICATE_GOOD_LINE",
      tx=dict(qty=10, price=5.0, total=50.0),
      hasp=[dict(qty=10, price=5.0, amount=50.0)],
      me2n=[dict(ordered=5, tbd=0, tbi=0, deletion="L"),
            dict(ordered=5, tbd=0, tbi=0)],
      category=ct.CAT_H13_PAYMENT_PENDING),
]

# ---------------------------------------------------------------------------
# H18 Summary / blanket PO
# ---------------------------------------------------------------------------
SCENARIOS += [
    S("SUM_BLANKET_NO_HASP",
      tx=dict(qty=5, price=5.0, total=25.0),
      me2n=[dict(material="", ordered=0, tbd=0),
            dict(material="", ordered=0, tbd=0),
            dict(material="", ordered=0, tbd=0)],
      category=ct.CAT_H18_SUMMARY_PO),
    S("SUM_BLANKET_WITH_HASP",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0)],
      me2n=[dict(material="", ordered=0, tbd=0),
            dict(material="", ordered=0, tbd=0),
            dict(material="", ordered=0, tbd=0)],
      category=ct.CAT_H18_SUMMARY_PO),
]

# ---------------------------------------------------------------------------
# H20 Honeywell Action (manual review)
# ---------------------------------------------------------------------------
SCENARIOS += [
    # Clearing number over a blank paid amount: never PAID
    S("H20_CLEARING_ZERO_AMOUNT",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=None, clearing=CLR + 906)],
      category=ct.CAT_H20_HONEYWELL_ACTION,
      reason_contains=["not confirmed paid"], comment_excludes=["PAID."]),
    # Clearing number but the paid amount is short of the invoice total
    S("H20_CLEARING_SHORT_PAYMENT",
      tx=dict(qty=10, price=5.0, total=50.0),
      hasp=[dict(qty=10, price=5.0, amount=40.0, clearing=CLR + 907)],
      category=ct.CAT_H20_HONEYWELL_ACTION,
      reason_contains=["does not cover the invoice total"]),
    # HASP amount EXCEEDS the invoice total -> review, not blind PAID
    S("H20_AMOUNT_OVER_WITH_CLEARING",
      tx=dict(qty=10, price=5.0, total=50.0),
      hasp=[dict(qty=10, price=5.0, amount=60.0, clearing=CLR + 908)],
      category=ct.CAT_H20_HONEYWELL_ACTION),
    S("H20_AMOUNT_MISMATCH_NO_CLEARING",
      tx=dict(qty=10, price=5.0, total=50.0),
      hasp=[dict(qty=10, price=5.0, amount=60.0)],
      category=ct.CAT_H20_HONEYWELL_ACTION),
    # Fully returned shipment: reversal nets the reference's qty to zero
    S("H20_REVERSAL_FULLY_RETURNED",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0, ref=9671),
            dict(qty=5, price=5.0, amount=-25.0, ref=9671)],
      category=ct.CAT_H20_HONEYWELL_ACTION,
      reason_contains=["fully returned/canceled"], comment_contains=["9671"]),
    S("H20_REVERSAL_PO_ONLY",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(part="OTHER-NAME", qty=5, price=5.0, amount=25.0, ref=9681),
            dict(part="OTHER-NAME", qty=5, price=5.0, amount=-25.0, ref=9681)],
      category=ct.CAT_H20_HONEYWELL_ACTION, match_type=ct.MATCH_PO_ONLY,
      reason_contains=["fully returned/canceled"]),
    # Embedded fee NOT covered by the reference's lines -> review stays
    S("H20_TX_FEE_NOT_COVERED",
      tx=dict(qty=5, price=5.0, total=28.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0, ref=9693),
            dict(part="", qty=0, price=0.0, amount=2.5, ref=9693)],
      category=ct.CAT_H20_HONEYWELL_ACTION),
    # Inconclusive HASP amount with NO open SAP quantities -> review stays
    S("H20_NO_SAP_SIGNAL",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=30.0)],
      me2n=[dict(ordered=10, tbd=0, tbi=0)],
      category=ct.CAT_H20_HONEYWELL_ACTION),
    # NOVATED contract price with disagreeing invoice/HASP prices
    S("H20_NOVATED_PRICE_DISAGREES",
      tx=dict(qty=5, price=7.0, total=35.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0)],
      contract="NOVATED",
      category=ct.CAT_H20_HONEYWELL_ACTION,
      reason_contains=["NOVATED"]),
    # PO-only fallback where the whole-PO amount does not tie out
    S("H20_PO_ONLY_AMOUNT_MISMATCH",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(part="OTHER-NAME", qty=5, price=6.0, amount=30.0)],
      category=ct.CAT_H20_HONEYWELL_ACTION, match_type=ct.MATCH_PO_ONLY),
]

# ---------------------------------------------------------------------------
# Flags: multiple references on one GR date / delivered before invoiced
# ---------------------------------------------------------------------------
SCENARIOS += [
    S("MRF_SAME_DATE_TWO_REFS",
      tx=dict(qty=10, price=5.0, total=50.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0, ref=9301),
            dict(qty=5, price=5.0, amount=25.0, ref=9302)],
      category=ct.CAT_H13_PAYMENT_PENDING,
      flags={FLAG_MRF: True}, comment_contains=["9301", "9302"]),
    S("MRF_DIFFERENT_DATES",
      tx=dict(qty=10, price=5.0, total=50.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0, ref=9303),
            dict(qty=5, price=5.0, amount=25.0, ref=9304, receipt="2025-06-10")],
      category=ct.CAT_H13_PAYMENT_PENDING,
      flags={FLAG_MRF: False}),
    # Delivered before invoiced: exact-qty early line among later lines
    S("DBI_PENDING",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0, ref=9311, receipt=EARLY_RECEIPT),
            dict(qty=3, price=5.0, amount=15.0, ref=9312)],
      category=ct.CAT_H13_PAYMENT_PENDING,
      flags={FLAG_DBI: True},
      comment_contains=["9311"], comment_excludes=["9312"]),
    S("DBI_PAID",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0, ref=9313, receipt=EARLY_RECEIPT, clearing=CLR + 909),
            dict(qty=3, price=5.0, amount=15.0, ref=9314, clearing=CLR + 909)],
      category=ct.CAT_H12_PAID_NOT_OFFSET,
      flags={FLAG_DBI: True}),
    # Sole early line, whole group matched via the early-receipt retry
    S("DBI_SOLE_EARLY_LINE",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0, ref=9315, receipt=EARLY_RECEIPT)],
      category=ct.CAT_H13_PAYMENT_PENDING,
      flags={FLAG_DBI: True}),
]

# ---------------------------------------------------------------------------
# Line-subset selection: only a subset of the PO's lines is the match
# ---------------------------------------------------------------------------
SCENARIOS += [
    S("SUB_SINGLE_OF_THREE_PEND",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0, ref=9401),
            dict(qty=3, price=5.0, amount=15.0, ref=9402),
            dict(qty=2, price=5.0, amount=10.0, ref=9403)],
      category=ct.CAT_H13_PAYMENT_PENDING,
      comment_contains=["9401", "$25.00"], comment_excludes=["9402", "9403"]),
    S("SUB_SINGLE_OF_THREE_PAID",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0, ref=9411, clearing=CLR + 910),
            dict(qty=3, price=5.0, amount=15.0, ref=9412, clearing=CLR + 910),
            dict(qty=2, price=5.0, amount=10.0, ref=9413, clearing=CLR + 910)],
      category=ct.CAT_H12_PAID_NOT_OFFSET,
      comment_contains=["9411"], comment_excludes=["9412", "9413"]),
    S("SUB_PAIR_OF_THREE_PEND",
      tx=dict(qty=10, price=5.0, total=50.0),
      hasp=[dict(qty=4, price=5.0, amount=20.0, ref=9421),
            dict(qty=6, price=5.0, amount=30.0, ref=9422),
            dict(qty=9, price=5.0, amount=45.0, ref=9423)],
      category=ct.CAT_H13_PAYMENT_PENDING,
      comment_contains=["9421", "9422", "$20.00", "$30.00"],
      comment_excludes=["9423"]),
    S("SUB_PAIR_OF_THREE_PAID",
      tx=dict(qty=10, price=5.0, total=50.0),
      hasp=[dict(qty=4, price=5.0, amount=20.0, ref=9431, clearing=CLR + 911),
            dict(qty=6, price=5.0, amount=30.0, ref=9432, clearing=CLR + 911),
            dict(qty=9, price=5.0, amount=45.0, ref=9433, clearing=CLR + 911)],
      category=ct.CAT_H12_PAID_NOT_OFFSET,
      comment_contains=["9431", "9432"], comment_excludes=["9433"]),
    # Early exact line among later non-matching lines (subset + DBI)
    S("SUB_EARLY_AMONG_LATER",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0, ref=9441, receipt=EARLY_RECEIPT),
            dict(qty=7, price=5.0, amount=35.0, ref=9442)],
      category=ct.CAT_H13_PAYMENT_PENDING,
      flags={FLAG_DBI: True},
      comment_contains=["9441"], comment_excludes=["9442"]),
    # Two same-qty lines: receipt-date proximity picks the closer one
    S("SUB_PROXIMITY_PICKS_CLOSER",
      tx=dict(qty=5, price=5.0, total=25.0),
      hasp=[dict(qty=5, price=5.0, amount=25.0, ref=9451),
            dict(qty=5, price=5.0, amount=25.0, ref=9452, receipt=LATER_RECEIPT)],
      category=ct.CAT_H13_PAYMENT_PENDING,
      comment_contains=["9451"], comment_excludes=["9452"]),
    # Zero-qty fee line in the group stays out of the comment
    S("SUB_ZERO_QTY_FEE_LINE",
      tx=dict(qty=6, price=5.0, total=30.0),
      hasp=[dict(qty=2, price=5.0, amount=10.0, ref=9461),
            dict(qty=2, price=5.0, amount=10.0, ref=9461),
            dict(qty=2, price=5.0, amount=10.0, ref=9461),
            dict(qty=0, price=0.0, amount=0.0, ref=9462)],
      category=ct.CAT_H13_PAYMENT_PENDING,
      comment_contains=["9461", "$30.00"], comment_excludes=["9462"]),
    S("SUB_SINGLE_OF_FOUR_PAID",
      tx=dict(qty=7, price=5.0, total=35.0),
      hasp=[dict(qty=7, price=5.0, amount=35.0, ref=9471, clearing=CLR + 912),
            dict(qty=1, price=5.0, amount=5.0, ref=9472, clearing=CLR + 912),
            dict(qty=2, price=5.0, amount=10.0, ref=9473, clearing=CLR + 912),
            dict(qty=5, price=5.0, amount=25.0, ref=9474, clearing=CLR + 912)],
      category=ct.CAT_H12_PAID_NOT_OFFSET,
      comment_contains=["9471"], comment_excludes=["9472", "9473", "9474"]),
    # Pair under ONE reference: amount falls back to the matched subset total
    S("SUB_PAIR_SAME_REF",
      tx=dict(qty=10, price=5.0, total=50.0),
      hasp=[dict(qty=4, price=5.0, amount=20.0, ref=9481),
            dict(qty=6, price=5.0, amount=30.0, ref=9481),
            dict(qty=9, price=5.0, amount=45.0, ref=9482)],
      category=ct.CAT_H13_PAYMENT_PENDING,
      comment_contains=["9481", "$50.00"], comment_excludes=["9482"]),
    S("SUB_SMALL_QTY_AMONG_BIG",
      tx=dict(qty=1, price=5.0, total=5.0),
      hasp=[dict(qty=1, price=5.0, amount=5.0, ref=9491),
            dict(qty=10, price=5.0, amount=50.0, ref=9492)],
      category=ct.CAT_H13_PAYMENT_PENDING,
      comment_contains=["9491", "$5.00"], comment_excludes=["9492"]),
]


# ---------------------------------------------------------------------------
# Workbook compilation and test generation
# ---------------------------------------------------------------------------
def compile_rows():
    tx_rows, hasp_rows, me2n_rows, contract_rows = [], [], [], []
    for i, sc in enumerate(SCENARIOS):
        po = f"A4{i:08d}"
        if "po_override" in sc["tx"]:
            po = sc["tx"]["po_override"]
        elif "po_suffix" in sc["tx"]:
            po = po + sc["tx"]["po_suffix"]
        part = sc["tx"].get("part", f"P{i:03d}")

        t = {k: v for k, v in sc["tx"].items() if k not in ("po_override", "po_suffix")}
        t.update(po=po, part=part, invoice_no=sc["id"])
        t.setdefault("ar", t["total"])
        tx_rows.append(t)
        for j, e in enumerate(sc["extra_tx"]):
            e2 = dict(e)
            e2.setdefault("part", part)
            e2.update(po=po, invoice_no=f"{sc['id']}_X{j}")
            tx_rows.append(e2)
        for h in sc["hasp"]:
            h2 = dict(h)
            h2.setdefault("part", part)
            h2["po"] = po
            hasp_rows.append(h2)
        for m in sc["me2n"]:
            m2 = dict(m)
            m2.setdefault("material", part)
            m2["po"] = po
            me2n_rows.append(m2)
        if sc["contract"] is not None:
            contract_rows.append((part, f"CT-{i}", sc["contract"]))
    return tx_rows, hasp_rows, me2n_rows, contract_rows


class ScenarioTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        cls.addClassCleanup(cls.tmp.cleanup)
        tmp_path = Path(cls.tmp.name)
        input_path = tmp_path / "input.xlsx"
        contract_path = tmp_path / "contract.xlsx"
        out_path = tmp_path / "out.xlsx"

        tx_rows, hasp_rows, me2n_rows, contract_rows = compile_rows()
        with pd.ExcelWriter(input_path, engine="openpyxl") as writer:
            build_tx(tx_rows).to_excel(writer, index=False, sheet_name="Transactions")
            build_hasp(hasp_rows).to_excel(writer, index=False, sheet_name="HASP")
            build_me2n(me2n_rows).to_excel(writer, index=False, sheet_name="me2n")
        with pd.ExcelWriter(contract_path, engine="openpyxl") as writer:
            build_contract(contract_rows).to_excel(writer, index=False, sheet_name="Pricing")

        ct.process_workbook(
            str(input_path), None, "HASP", str(out_path),
            str(contract_path), None, None, None,
        )
        results = pd.read_excel(out_path, sheet_name="Categorized")
        cls.by_invoice = {str(r["Invoice No"]): r for _, r in results.iterrows()}

    def test_000_suite_has_100_or_more_unique_scenarios(self):
        ids = [sc["id"] for sc in SCENARIOS]
        self.assertGreaterEqual(len(ids), 100)
        self.assertEqual(len(ids), len(set(ids)), "duplicate scenario ids")


def _make_test(sc):
    def test(self):
        r = self.by_invoice.get(sc["id"])
        self.assertIsNotNone(r, f"scenario {sc['id']} missing from output")
        exp = sc["expect"]
        if "category" in exp:
            self.assertEqual(r["Category"], exp["category"])
        if "match_type" in exp:
            self.assertEqual(r["Match Type"], exp["match_type"])
        for col, want in exp.get("flags", {}).items():
            self.assertEqual(bool(r[col]), want, f"flag {col!r}")
        comment = str(r["Output Comment"])
        for frag in exp.get("comment_contains", []):
            self.assertIn(str(frag), comment)
        for frag in exp.get("comment_excludes", []):
            self.assertNotIn(str(frag), comment)
        reason = str(r["Reason"])
        for frag in exp.get("reason_contains", []):
            self.assertIn(str(frag), reason)
    test.__doc__ = f"{sc['id']} -> {sc['expect'].get('category', '(no category assertion)')}"
    return test


for _idx, _sc in enumerate(SCENARIOS, 1):
    setattr(ScenarioTests, f"test_{_idx:03d}_{_sc['id']}", _make_test(_sc))


if __name__ == "__main__":
    unittest.main(verbosity=2)
