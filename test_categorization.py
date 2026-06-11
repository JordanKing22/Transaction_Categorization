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
    receipt (optional, defaults to RECEIPT_DATE)."""
    hasp = blank_frame(len(rows), 27)  # through column AA
    for i, r in enumerate(rows):
        hasp.iloc[i, col("B")] = 9000 + i               # reference number
        hasp.iloc[i, col("F")] = r["po"]
        hasp.iloc[i, col("H")] = r["part"]
        hasp.iloc[i, col("I")] = r["qty"]
        hasp.iloc[i, col("J")] = "EA"
        hasp.iloc[i, col("L")] = r["price"]
        hasp.iloc[i, col("M")] = r["amount"]
        hasp.iloc[i, col("Q")] = "2025-07-15"           # est. payment date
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
]

HASP_ROWS = [
    dict(po="A100000001", part="ERS-1", qty=5, price=10.0, amount=50.0),
    dict(po="A100000002", part="OVR-1", qty=5, price=10.0, amount=50.0),
    dict(po="A100000003", part="PRC-1", qty=5, price=10.0, amount=50.0),
    dict(po="A100000004", part="ERS-2", qty=5, price=10.0, amount=50.0),
    dict(po="A100000006", part="TOL-1", qty=5, price=10.0, amount=50.0),
    dict(po="A100000007", part="POD-1", qty=4, price=5.0, amount=20.0),   # partial: 4 of 10 received
    dict(po="A100000008", part="POD-2", qty=10, price=5.0, amount=50.0),  # fully received
    dict(po="A100000010", part="POD-4", qty=4, price=5.0, amount=20.0),   # invoice covers the partial only
    dict(po="A100000011", part="CRD-1", qty=5, price=5.0, amount=25.0),
    dict(po="A100000012", part="CRD-2", qty=5, price=5.0, amount=25.0),
    dict(po="A100000013", part="IRQ-1", qty=5, price=5.0, amount=25.0),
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
    # A100000005 (NEG1), A200000009 (POD3), A100000014 (SUM1), and
    # A300000015 (POI1) intentionally absent from HASP
]

CONTRACT_ROWS = [
    ("ERS-1", "CT-ERS1", 12.0),    # contract above HASP price -> H21
    ("OVR-1", "CT-OVR1", 8.0),     # HASP price above contract -> H11 additional
    ("PRC-1", "CT-PRC1", 10.0),    # invoice above contract -> H04
    ("ERS-2", "CT-ERS2", 10.0),    # invoice below contract -> H21 (legacy)
    ("TOL-1", "CT-TOL1", 10.005),  # within PRICE_TOL of HASP/invoice -> no pricing category
    ("ERS-3", "CT-ERS3", 12.0),    # like ERS-1 but with no me2n net price to verify
    ("ERS-4", "CT-ERS4", 12.0),    # net == contract AND HASP billing consistent -> not ERS
    ("NOV-1", "CT-NOV1", "NOVATED"),  # text contract price + price disagreement -> review
    ("NOV-2", "CT-NOV2", "RFQ"),      # text contract price + prices agree -> proceed normally
]

ME2N_ROWS = [
    # ERS POs: GR/invoicing complete (TBD=0, TBI=0) so only the net price
    # matters; ERS-1's net price matches its contract (12.0), ERS-2's doesn't
    dict(po="A100000001", material="ERS-1", ordered=5, tbd=0, tbi=0, net_price=12.0),
    dict(po="A100000004", material="ERS-2", ordered=5, tbd=0, tbi=0, net_price=9.0),
    dict(po="A100000007", material="POD-1", ordered=10, tbd=6),
    dict(po="A100000008", material="POD-2", ordered=10, tbd=6),
    dict(po="A200000009", material="POD-3", ordered=10, tbd=6),
    dict(po="A100000010", material="POD-4", ordered=10, tbd=6),
    # Credit note: GR + invoicing complete, line deleted with indicator 'L'
    dict(po="A100000011", material="CRD-1", ordered=5, tbd=0, tbi=0, deletion="L"),
    # 'X' is NOT the credit-note indicator and must not trigger H22
    dict(po="A100000012", material="CRD-2", ordered=5, tbd=0, tbi=0, deletion="X"),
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

    def test_ers_when_invoice_price_below_contract(self):
        """Invoice 8.00 below contract 10.00 (HASP 10.00) -> ERS via legacy path."""
        r = self.row("ERS2")
        self.assertEqual(r["Category"], ct.CAT_H21_ERS_ADJUSTMENT)
        self.assertIn("below the contract price", r["Reason"])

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
        r = self.row("ERS2")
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
        """Invoice qty 10 = HASP qty 10 = SAP ordered 10 with TBD=6 -> H07."""
        r = self.row("POD2")
        self.assertEqual(r["Category"], ct.CAT_H07_POD_REQUESTED)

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

    def test_invoice_requested_when_gr_complete_and_tbi_open(self):
        """GR complete (TBD=0) with 4 still to be invoiced -> H16."""
        r = self.row("IRQ1")
        self.assertEqual(r["Category"], ct.CAT_H16_INVOICE_REQUESTED)
        self.assertIn("4 still to be invoiced", r["Output Comment"])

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
        self.assertEqual(r["Category"], ct.CAT_H20_HONEYWELL_ACTION)

    # ----- Non-numeric contract price (NOVATED / RFQ) -----

    def test_text_contract_price_with_price_disagreement_needs_review(self):
        """Contract price reads 'NOVATED' and invoice price disagrees with
        HASP -> needs more review (H20) quoting the text."""
        r = self.row("NOV1")
        self.assertEqual(r["Category"], ct.CAT_H20_HONEYWELL_ACTION)
        self.assertIn("NOVATED", r["Reason"])
        self.assertIn("needs more review", r["Reason"])
        self.assertIn("NOVATED", r["Output Comment"])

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


if __name__ == "__main__":
    unittest.main(verbosity=2)
