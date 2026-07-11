# Test Scenario Reference

This document describes every scenario in `test_scenarios.py` — the
table-driven regression suite (101 scenarios, one generated test each) — and
the output each one must produce. It is generated from the `SCENARIOS` table
in that file; if the two ever disagree, the code is the source of truth.

## How the suite works

Each scenario defines one transaction row plus the supporting data it needs
(HASP lines, SAP me2n lines, a contract price), and declares the expected
output alongside: the assigned **category**, optionally the **match type**,
**flag columns**, and fragments that the **Output Comment** / **Reason** must
contain or omit. All scenarios share one synthetic workbook; a single
`process_workbook` run categorizes everything, and each table entry becomes a
named unittest (`test_NNN_<SCENARIO_ID>`).

Unless stated otherwise in the tables:

- every scenario has a unique PO, and HASP/me2n lines use the same part
  number as the transaction (`part X` notes an intentionally different
  material; *blank part* means the input part is empty);
- the invoice date is 2025-06-01 and HASP receipts default to 2025-06-05
  (on/after the invoice); `rcpt 2025-05-10` marks a receipt *before* the
  invoice date (delivered before invoiced);
- *cleared* means the HASP line carries a clearing number and paid date;
- amounts are `qty x price` unless the scenario is specifically about an
  amount mismatch.

Run with:

    python -m unittest test_scenarios -v

## Reading the expected outputs

- **Category** is the H-code the row must land in (e.g. `H13 - Payment
  Pending`).
- **match** is the HASP match type: `PO+PART_AGG` (PO and part matched),
  `PO_ONLY_FALLBACK` (PO matched, material named differently),
  `NO_PO_MATCH` (PO absent from HASP).
- Flag columns: `Multiple References Same GR Date`, `Part Number Mismatch
  (HASP vs BDSI)`, `Delivered Before Invoiced`.
- *comment has / omits* pins the references and amounts quoted in the Output
  Comment — in subset matches, only the matched lines' references may appear.

## Paid (H12) and Payment Pending (H13) — magnitude sweep

| Scenario | Transaction | HASP lines | me2n lines | Contract | Expected output |
|---|---|---|---|---|---|
| `PAID_Q1_P5` | qty 1 @ 5.0 = 5.0 | qty 1 @ 5.0 amt 5.0, cleared | — | — | **H12 – Paid, Not Offset**; match `PO+PART_AGG`; comment has `PAID.` |
| `PAID_Q2_P75` | qty 2 @ 7.5 = 15.0 | qty 2 @ 7.5 amt 15.0, cleared | — | — | **H12 – Paid, Not Offset**; match `PO+PART_AGG`; comment has `PAID.` |
| `PAID_Q5_P10` | qty 5 @ 10.0 = 50.0 | qty 5 @ 10.0 amt 50.0, cleared | — | — | **H12 – Paid, Not Offset**; match `PO+PART_AGG`; comment has `PAID.` |
| `PAID_Q10_P25` | qty 10 @ 2.5 = 25.0 | qty 10 @ 2.5 amt 25.0, cleared | — | — | **H12 – Paid, Not Offset**; match `PO+PART_AGG`; comment has `PAID.` |
| `PAID_Q25_P4` | qty 25 @ 4.0 = 100.0 | qty 25 @ 4.0 amt 100.0, cleared | — | — | **H12 – Paid, Not Offset**; match `PO+PART_AGG`; comment has `PAID.` |
| `PAID_Q100_P1` | qty 100 @ 1.0 = 100.0 | qty 100 @ 1.0 amt 100.0, cleared | — | — | **H12 – Paid, Not Offset**; match `PO+PART_AGG`; comment has `PAID.` |
| `PAID_QHALF_P8` | qty 0.5 @ 8.0 = 4.0 | qty 0.5 @ 8.0 amt 4.0, cleared | — | — | **H12 – Paid, Not Offset**; match `PO+PART_AGG`; comment has `PAID.` |
| `PAID_QFRAC_P4` | qty 2.5 @ 4.0 = 10.0 | qty 2.5 @ 4.0 amt 10.0, cleared | — | — | **H12 – Paid, Not Offset**; match `PO+PART_AGG`; comment has `PAID.` |
| `PAID_Q7_PBIG` | qty 7 @ 123.45 = 864.15 | qty 7 @ 123.45 amt 864.15, cleared | — | — | **H12 – Paid, Not Offset**; match `PO+PART_AGG`; comment has `PAID.` |
| `PAID_Q1000_PQTR` | qty 1000 @ 0.25 = 250.0 | qty 1000 @ 0.25 amt 250.0, cleared | — | — | **H12 – Paid, Not Offset**; match `PO+PART_AGG`; comment has `PAID.` |
| `PEND_Q1_P5` | qty 1 @ 5.0 = 5.0 | qty 1 @ 5.0 amt 5.0 | — | — | **H13 - Payment Pending**; match `PO+PART_AGG`; comment has `will be paid` |
| `PEND_Q2_P75` | qty 2 @ 7.5 = 15.0 | qty 2 @ 7.5 amt 15.0 | — | — | **H13 - Payment Pending**; match `PO+PART_AGG`; comment has `will be paid` |
| `PEND_Q5_P10` | qty 5 @ 10.0 = 50.0 | qty 5 @ 10.0 amt 50.0 | — | — | **H13 - Payment Pending**; match `PO+PART_AGG`; comment has `will be paid` |
| `PEND_Q10_P25` | qty 10 @ 2.5 = 25.0 | qty 10 @ 2.5 amt 25.0 | — | — | **H13 - Payment Pending**; match `PO+PART_AGG`; comment has `will be paid` |
| `PEND_Q25_P4` | qty 25 @ 4.0 = 100.0 | qty 25 @ 4.0 amt 100.0 | — | — | **H13 - Payment Pending**; match `PO+PART_AGG`; comment has `will be paid` |
| `PEND_Q100_P1` | qty 100 @ 1.0 = 100.0 | qty 100 @ 1.0 amt 100.0 | — | — | **H13 - Payment Pending**; match `PO+PART_AGG`; comment has `will be paid` |
| `PEND_QHALF_P8` | qty 0.5 @ 8.0 = 4.0 | qty 0.5 @ 8.0 amt 4.0 | — | — | **H13 - Payment Pending**; match `PO+PART_AGG`; comment has `will be paid` |
| `PEND_QFRAC_P4` | qty 2.5 @ 4.0 = 10.0 | qty 2.5 @ 4.0 amt 10.0 | — | — | **H13 - Payment Pending**; match `PO+PART_AGG`; comment has `will be paid` |
| `PEND_Q7_PBIG` | qty 7 @ 123.45 = 864.15 | qty 7 @ 123.45 amt 864.15 | — | — | **H13 - Payment Pending**; match `PO+PART_AGG`; comment has `will be paid` |
| `PEND_Q1000_PQTR` | qty 1000 @ 0.25 = 250.0 | qty 1000 @ 0.25 amt 250.0 | — | — | **H13 - Payment Pending**; match `PO+PART_AGG`; comment has `will be paid` |

## Paid / Pending — special shapes

| Scenario | Transaction | HASP lines | me2n lines | Contract | Expected output |
|---|---|---|---|---|---|
| `PEND_PO_ONLY_PART_DIFF` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0, part OTHER-NAME | — | — | **H13 - Payment Pending**; match `PO_ONLY_FALLBACK`; Part Number Mismatch (HASP vs BDSI) = True |
| `PAID_PO_ONLY_PART_DIFF` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0, part OTHER-NAME, cleared | — | — | **H12 – Paid, Not Offset**; match `PO_ONLY_FALLBACK`; Part Number Mismatch (HASP vs BDSI) = True |
| `PEND_PO_ONLY_BLANK_PART` | qty 5 @ 5.0 = 25.0; blank part | qty 5 @ 5.0 amt 25.0, part NAMED-PART | — | — | **H13 - Payment Pending**; match `PO_ONLY_FALLBACK`; Part Number Mismatch (HASP vs BDSI) = False |
| `PEND_PO_ONLY_SINGLE_REF` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0, part OTHER-NAME, ref 9601<br>qty 8 @ 5.0 amt 40.0, part OTHER-NAME, ref 9602, rcpt 2025-07-20 | — | — | **H13 - Payment Pending**; match `PO_ONLY_FALLBACK`; Part Number Mismatch (HASP vs BDSI) = True; comment has `9601`; comment omits `9602`, `UNKNOWN DATE` |
| `PAID_PO_ONLY_SINGLE_REF` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0, part OTHER-NAME, ref 9611, cleared<br>qty 8 @ 5.0 amt 40.0, part OTHER-NAME, ref 9612, rcpt 2025-07-20, cleared | — | — | **H12 – Paid, Not Offset**; match `PO_ONLY_FALLBACK`; comment has `9611`; comment omits `9612` |
| `PEND_MULTI_EST_DATES` | qty 5 @ 5.0 = 25.0 | qty 2 @ 5.0 amt 10.0, est 2025-07-15<br>qty 3 @ 5.0 amt 15.0, est 2025-07-20 | — | — | **H13 - Payment Pending**; comment has `07/15/25 & 07/20/25`; comment omits `UNKNOWN DATE` |
| `PEND_REVERSAL_RESHIPPED` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0, ref 9651<br>qty 5 @ 5.0 amt -25.0, ref 9651<br>qty 5 @ 5.0 amt 25.0, ref 9651 | — | — | **H13 - Payment Pending** |
| `PEND_REVERSAL_OTHER_REF` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0, ref 9661<br>qty 3 @ 5.0 amt 15.0, ref 9662<br>qty 3 @ 5.0 amt -15.0, ref 9662 | — | — | **H13 - Payment Pending**; comment has `9661`; comment omits `9662` |
| `PEND_RFQ_PRICES_AGREE` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0 | — | RFQ | **H13 - Payment Pending** |
| `PEND_TX_FEE_SAME_REF` | qty 5 @ 5.0 = 27.5 | qty 5 @ 5.0 amt 25.0, ref 9691<br>qty 0 @ 0.0 amt 2.5, blank part, ref 9691 | — | — | **H13 - Payment Pending**; comment has `$27.50`, `9691` |
| `PAID_TX_FEE_SAME_REF` | qty 5 @ 5.0 = 27.5 | qty 5 @ 5.0 amt 25.0, ref 9692, cleared<br>qty 0 @ 0.0 amt 2.5, blank part, ref 9692, cleared | — | — | **H12 – Paid, Not Offset**; comment has `$27.50` |
| `PEND_NOVATED_SCALE_AGREE` | qty 5 @ 5.0 = 25.0 | qty 5 @ 0.05 amt 25.0 | — | NOVATED | **H13 - Payment Pending**; reason has `agree after price-unit normalization` |
| `PAID_NOVATED_SCALE_AGREE` | qty 5 @ 5.0 = 25.0 | qty 5 @ 0.05 amt 25.0, cleared | — | NOVATED | **H12 – Paid, Not Offset** |
| `PEND_ERS_SCALE_ARTIFACT` | qty 5 @ 12.0 = 60.0 | qty 5 @ 0.12 amt 60.0 | ordered 5, TBD 0, net 12.0 | 12.0 | **H13 - Payment Pending** |
| `PEND_PRICE_WITHIN_TOL` | qty 5 @ 10.005 = 50.03 | qty 5 @ 10.0 amt 50.0 | — | — | **H13 - Payment Pending** |
| `PEND_AMOUNT_WITHIN_TOL` | qty 5 @ 10.0 = 50.04 | qty 5 @ 10.0 amt 50.0 | — | — | **H13 - Payment Pending** |
| `PAID_MULTI_REF_AGG` | qty 9 @ 5.0 = 45.0 | qty 3 @ 5.0 amt 15.0, ref 9101, cleared<br>qty 3 @ 5.0 amt 15.0, ref 9102, cleared<br>qty 3 @ 5.0 amt 15.0, ref 9103, cleared | — | — | **H12 – Paid, Not Offset**; comment has `9101`, `9102`, `9103`, `$15.00` |
| `PEND_MULTI_REF_AGG` | qty 9 @ 5.0 = 45.0 | qty 3 @ 5.0 amt 15.0, ref 9111<br>qty 3 @ 5.0 amt 15.0, ref 9112<br>qty 3 @ 5.0 amt 15.0, ref 9113 | — | — | **H13 - Payment Pending**; comment has `9111`, `9112`, `9113` |
| `PEND_LATE_SHIPMENT_EXCESS` | qty 10 @ 5.0 = 50.0 | qty 7 @ 5.0 amt 35.0, ref 9121<br>qty 7 @ 5.0 amt 35.0, ref 9122, rcpt 2025-07-20 | — | — | **H13 - Payment Pending** |
| `PAID_LATE_SHIPMENT_EXCESS` | qty 10 @ 5.0 = 50.0 | qty 7 @ 5.0 amt 35.0, ref 9123, cleared<br>qty 7 @ 5.0 amt 35.0, ref 9124, rcpt 2025-07-20, cleared | — | — | **H12 – Paid, Not Offset** |
| `PEND_SPLIT_BDSI_ORDER` | qty 4 @ 5.0 = 20.0 (+1 sibling BDSI row) | qty 10 @ 5.0 amt 50.0 | — | — | **H13 - Payment Pending**; reason has `one of 2 BDSI rows` |
| `PAID_SPLIT_BDSI_ORDER` | qty 4 @ 5.0 = 20.0 (+1 sibling BDSI row) | qty 10 @ 5.0 amt 50.0, cleared | — | — | **H12 – Paid, Not Offset** |

## H05 — Incorrect Quantity

| Scenario | Transaction | HASP lines | me2n lines | Contract | Expected output |
|---|---|---|---|---|---|
| `QTY_UNDER_10V4` | qty 10 @ 5.0 = 50.0 | qty 4 @ 5.0 amt 20.0 | — | — | **H05 - Incorrect Quantity**; comment has `INCORRECT QTY` |
| `QTY_UNDER_5V1` | qty 5 @ 5.0 = 25.0 | qty 1 @ 5.0 amt 5.0 | — | — | **H05 - Incorrect Quantity**; comment has `INCORRECT QTY` |
| `QTY_UNDER_100V60` | qty 100 @ 5.0 = 500.0 | qty 60 @ 5.0 amt 300.0 | — | — | **H05 - Incorrect Quantity**; comment has `INCORRECT QTY` |
| `QTY_UNDER_20V5` | qty 20 @ 5.0 = 100.0 | qty 5 @ 5.0 amt 25.0 | — | — | **H05 - Incorrect Quantity**; comment has `INCORRECT QTY` |
| `QTY_OVER_SAME_DATE` | qty 10 @ 5.0 = 50.0 | qty 12 @ 5.0 amt 60.0 | — | — | **H05 - Incorrect Quantity** |
| `QTY_OVER_SAME_DATE_SMALL` | qty 6 @ 5.0 = 30.0 | qty 9 @ 5.0 amt 45.0 | — | — | **H05 - Incorrect Quantity** |
| `QTY_GROUP_SHORT` | qty 9 @ 5.0 = 45.0 | qty 3 @ 5.0 amt 15.0, ref 9201<br>qty 3 @ 5.0 amt 15.0, ref 9202 | — | — | **H05 - Incorrect Quantity** |
| `QTY_SPLIT_COMBINED_MISMATCH` | qty 4 @ 5.0 = 20.0 (+1 sibling BDSI row) | qty 12 @ 5.0 amt 60.0 | — | — | **H05 - Incorrect Quantity** |
| `QTY_NOTHING_RECEIVED` | qty 5 @ 5.0 = 25.0 | qty 0 @ 5.0 amt 0.0 | — | — | **H05 - Incorrect Quantity** |
| `QTY_PO_ONLY_NO_REF_MATCH` | qty 5 @ 5.0 = 25.0 | qty 3 @ 5.0 amt 15.0, part OTHER-NAME, ref 9621<br>qty 8 @ 5.0 amt 40.0, part OTHER-NAME, ref 9622, rcpt 2025-07-20 | — | — | **H05 - Incorrect Quantity**; match `PO_ONLY_FALLBACK` |
| `QTY_EARLY_NO_EXACT` | qty 9 @ 5.0 = 45.0 | qty 4 @ 5.0 amt 20.0, rcpt 2025-05-10<br>qty 3 @ 5.0 amt 15.0 | — | — | **H05 - Incorrect Quantity**; Delivered Before Invoiced = False |

## H04 — Incorrect Price

| Scenario | Transaction | HASP lines | me2n lines | Contract | Expected output |
|---|---|---|---|---|---|
| `PRC_ABOVE_CONTRACT_PLUS02` | qty 5 @ 10.02 = 50.1 | qty 5 @ 10.0 amt 50.0 | — | 10.0 | **H04 - Incorrect Price** |
| `PRC_ABOVE_CONTRACT_11` | qty 5 @ 11.0 = 55.0 | qty 5 @ 10.0 amt 50.0 | — | 10.0 | **H04 - Incorrect Price** |
| `PRC_ABOVE_CONTRACT_12` | qty 5 @ 12.0 = 60.0 | qty 5 @ 10.0 amt 50.0 | — | 10.0 | **H04 - Incorrect Price** |
| `PRC_ABOVE_CONTRACT_15` | qty 5 @ 15.0 = 75.0 | qty 5 @ 10.0 amt 50.0 | — | 10.0 | **H04 - Incorrect Price** |
| `PRC_ABOVE_CONTRACT_20` | qty 5 @ 20.0 = 100.0 | qty 5 @ 10.0 amt 50.0 | — | 10.0 | **H04 - Incorrect Price** |
| `PRC_ABOVE_CONTRACT_10HALF` | qty 5 @ 10.5 = 52.5 | qty 5 @ 10.0 amt 50.0 | — | 10.0 | **H04 - Incorrect Price** |
| `PRC_BELOW_CONTRACT` | qty 5 @ 8.0 = 40.0 | qty 5 @ 10.0 amt 50.0 | — | 10.0 | **H04 - Incorrect Price**; reason has `below the contract price` |
| `PRC_ABOVE_HASP_NO_CONTRACT` | qty 5 @ 7.0 = 35.0 | qty 5 @ 5.0 amt 25.0 | — | — | **H04 - Incorrect Price** |
| `PRC_ABOVE_HASP_SMALL_DELTA` | qty 5 @ 5.02 = 25.1 | qty 5 @ 5.0 amt 25.0 | — | — | **H04 - Incorrect Price** |

## H21 — ERS Adjustment

| Scenario | Transaction | HASP lines | me2n lines | Contract | Expected output |
|---|---|---|---|---|---|
| `ERS_CONTRACT_ABOVE_HASP` | qty 5 @ 10.0 = 50.0 | qty 5 @ 10.0 amt 50.0 | — | 12.0 | **H21 - ERS Adjustment**; comment has `ME2N net price unavailable` |
| `ERS_PO_PRICE_UPDATE_NEEDED` | qty 5 @ 10.0 = 50.0 | qty 5 @ 10.0 amt 50.0 | ordered 5, TBD 0, net 11.0 | 12.0 | **H21 - ERS Adjustment**; comment has `PRICE UPDATE NEEDED` |
| `ERS_HASP_BELOW_CONTRACT_TOO` | qty 5 @ 8.0 = 40.0 | qty 5 @ 9.0 amt 45.0 | — | 10.0 | **H21 - ERS Adjustment** |
| `ERS_EFFECTIVE_PRICE_SHORT` | qty 5 @ 12.0 = 60.0 | qty 5 @ 12.0 amt 30.0 | — | 12.0 | **H21 - ERS Adjustment** |
| `ERS_CONTRACT_ABOVE_TINY_DELTA` | qty 5 @ 10.0 = 50.0 | qty 5 @ 10.0 amt 50.0 | — | 10.02 | **H21 - ERS Adjustment** |
| `ERS_CONTRACT_ABOVE_HASP_BIG` | qty 10 @ 4.0 = 40.0 | qty 10 @ 4.0 amt 40.0 | — | 9.0 | **H21 - ERS Adjustment** |

## H11 — Overpayment / Returns / Negative amounts

| Scenario | Transaction | HASP lines | me2n lines | Contract | Expected output |
|---|---|---|---|---|---|
| `NEG_TOTAL` | qty 1 @ 5.0 = -5.0 | qty 1 @ 5.0 amt 5.0 | — | — | **H11 – Overpayment Requires Review** |
| `NEG_AR_ONLY` | qty 1 @ 5.0 = 5.0; AR -1.0 | qty 1 @ 5.0 amt 5.0 | — | — | **H11 – Overpayment Requires Review** |
| `NEG_BIG_TOTAL` | qty 10 @ 20.0 = -200.0 | — | — | — | **H11 – Overpayment Requires Review** |
| `RETURN_WITH_CLEARING` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt -25.0, cleared | — | — | **H11 – Overpayment Requires Review**; comment omits `PAID.`; reason has `return/credit` |
| `RETURN_NO_CLEARING` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt -25.0 | — | — | **H11 – Overpayment Requires Review**; reason has `return/credit` |
| `OVR_HASP_ABOVE_CONTRACT` | qty 5 @ 12.0 = 60.0 | qty 5 @ 12.0 amt 60.0 | — | 10.0 | **H11 – Overpayment Requires Additional Review** |
| `OVR_HASP_ABOVE_INVOICE` | qty 5 @ 4.0 = 20.0 | qty 5 @ 5.0 amt 25.0 | — | — | **H11 – Overpayment Requires Additional Review** |

## H06 — PO Issue

| Scenario | Transaction | HASP lines | me2n lines | Contract | Expected output |
|---|---|---|---|---|---|
| `NOPO_PLAIN` | qty 1 @ 1.0 = 1.0 | — | — | — | **H06 - PO Issue**; match `NO_PO_MATCH` |
| `NOPO_BLANK_PO` | qty 1 @ 1.0 = 1.0; blank PO | — | — | — | **H06 - PO Issue**; match `NO_PO_MATCH` |
| `NOPO_FLOAT_ARTIFACT` | qty 1 @ 1.0 = 1.0; PO has '.0' artifact | — | — | — | **H06 - PO Issue**; match `NO_PO_MATCH` |

## H07 — POD Requested

| Scenario | Transaction | HASP lines | me2n lines | Contract | Expected output |
|---|---|---|---|---|---|
| `POD_HASP_SHORT_TBD_OPEN` | qty 10 @ 5.0 = 50.0 | qty 10 @ 5.0 amt 45.0 | ordered 10, TBD 6 | — | **H07 - POD Requested**; comment has `still to be delivered` |
| `POD_NO_HASP_TBD_OPEN` | qty 10 @ 5.0 = 50.0 | — | ordered 10, TBD 6 | — | **H07 - POD Requested**; match `NO_PO_MATCH` |
| `POD_SKIPPED_HASP_OK` | qty 10 @ 5.0 = 50.0 | qty 10 @ 5.0 amt 50.0 | ordered 10, TBD 6 | — | **H13 - Payment Pending** |
| `POD_H20_FALLBACK_TBD_OPEN` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 30.0 | ordered 10, TBD 6 | — | **H07 - POD Requested**; reason has `POD required` |
| `POD_NOVATED_MISSING_HASP_PRICE` | qty 5 @ 5.0 = 25.0 | qty 5 @ None amt 25.0 | ordered 10, TBD 6 | NOVATED | **H07 - POD Requested** |
| `POD_SKIPPED_ORDERED_DIFFERS` | qty 4 @ 5.0 = 20.0 | qty 4 @ 5.0 amt 20.0 | ordered 10, TBD 6 | — | **H13 - Payment Pending** |

## H16 — Invoice Requested

| Scenario | Transaction | HASP lines | me2n lines | Contract | Expected output |
|---|---|---|---|---|---|
| `IRQ_HASP_SHORT_TBI_OPEN` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 20.0 | ordered 5, TBD 0, TBI 4 | — | **H16 - Invoice Requested**; comment has `still to be invoiced` |
| `IRQ_NO_HASP_TBI_OPEN` | qty 5 @ 5.0 = 25.0 | — | ordered 5, TBD 0, TBI 4 | — | **H16 - Invoice Requested**; match `NO_PO_MATCH` |
| `IRQ_H20_FALLBACK_TBI_OPEN` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 30.0 | ordered 10, TBD 0, TBI 4 | — | **H16 - Invoice Requested**; reason has `invoice missing in SAP` |
| `IRQ_SKIPPED_HASP_OK` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0 | ordered 5, TBD 0, TBI 4 | — | **H13 - Payment Pending** |

## H22 — Credit Note

| Scenario | Transaction | HASP lines | me2n lines | Contract | Expected output |
|---|---|---|---|---|---|
| `CRD_SOLE_LINE_DELETED` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0 | ordered 5, TBD 0, del 'L' | — | **H22 - Credit Note Requested**; comment has `CREDIT NOTE REQUESTED` |
| `CRD_X_NOT_CREDIT` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0 | ordered 5, TBD 0, del 'X' | — | **H13 - Payment Pending** |
| `CRD_DUPLICATE_GOOD_LINE` | qty 10 @ 5.0 = 50.0 | qty 10 @ 5.0 amt 50.0 | ordered 5, TBD 0, del 'L'<br>ordered 5, TBD 0 | — | **H13 - Payment Pending** |

## H18 — Summary / Blanket PO

| Scenario | Transaction | HASP lines | me2n lines | Contract | Expected output |
|---|---|---|---|---|---|
| `SUM_BLANKET_NO_HASP` | qty 5 @ 5.0 = 25.0 | — | ordered 0, TBD 0, blank material<br>ordered 0, TBD 0, blank material<br>ordered 0, TBD 0, blank material | — | **H18 - Summary PO Needs to Move to Summary Accts** |
| `SUM_BLANKET_WITH_HASP` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0 | ordered 0, TBD 0, blank material<br>ordered 0, TBD 0, blank material<br>ordered 0, TBD 0, blank material | — | **H18 - Summary PO Needs to Move to Summary Accts** |

## H20 — Honeywell Action (manual review)

| Scenario | Transaction | HASP lines | me2n lines | Contract | Expected output |
|---|---|---|---|---|---|
| `H20_HASP_AMOUNT_MISSING_NO_CLEARING` | qty 5 @ 10.0 = 50.0 | qty 5 @ 10.0 amt None | — | — | **H20 - Honeywell Action Required** |
| `H20_CLEARING_ZERO_AMOUNT` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt None, cleared | — | — | **H20 - Honeywell Action Required**; comment omits `PAID.`; reason has `not confirmed paid` |
| `H20_CLEARING_SHORT_PAYMENT` | qty 10 @ 5.0 = 50.0 | qty 10 @ 5.0 amt 40.0, cleared | — | — | **H20 - Honeywell Action Required**; reason has `does not cover the invoice total` |
| `H20_AMOUNT_OVER_WITH_CLEARING` | qty 10 @ 5.0 = 50.0 | qty 10 @ 5.0 amt 60.0, cleared | — | — | **H20 - Honeywell Action Required** |
| `H20_AMOUNT_MISMATCH_NO_CLEARING` | qty 10 @ 5.0 = 50.0 | qty 10 @ 5.0 amt 60.0 | — | — | **H20 - Honeywell Action Required** |
| `H20_REVERSAL_FULLY_RETURNED` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0, ref 9671<br>qty 5 @ 5.0 amt -25.0, ref 9671 | — | — | **H20 - Honeywell Action Required**; comment has `9671`; reason has `fully returned/canceled` |
| `H20_REVERSAL_PO_ONLY` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0, part OTHER-NAME, ref 9681<br>qty 5 @ 5.0 amt -25.0, part OTHER-NAME, ref 9681 | — | — | **H20 - Honeywell Action Required**; match `PO_ONLY_FALLBACK`; reason has `fully returned/canceled` |
| `H20_TX_FEE_NOT_COVERED` | qty 5 @ 5.0 = 28.0 | qty 5 @ 5.0 amt 25.0, ref 9693<br>qty 0 @ 0.0 amt 2.5, blank part, ref 9693 | — | — | **H20 - Honeywell Action Required** |
| `H20_NO_SAP_SIGNAL` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 30.0 | ordered 10, TBD 0 | — | **H20 - Honeywell Action Required** |
| `H20_NOVATED_PRICE_DISAGREES` | qty 5 @ 7.0 = 35.0 | qty 5 @ 5.0 amt 25.0 | — | NOVATED | **H20 - Honeywell Action Required**; reason has `NOVATED` |
| `H20_PO_ONLY_AMOUNT_MISMATCH` | qty 5 @ 5.0 = 25.0 | qty 5 @ 6.0 amt 30.0, part OTHER-NAME | — | — | **H20 - Honeywell Action Required**; match `PO_ONLY_FALLBACK` |

## Flag columns — multi-reference GR dates / delivered before invoiced

| Scenario | Transaction | HASP lines | me2n lines | Contract | Expected output |
|---|---|---|---|---|---|
| `MRF_SAME_DATE_TWO_REFS` | qty 10 @ 5.0 = 50.0 | qty 5 @ 5.0 amt 25.0, ref 9301<br>qty 5 @ 5.0 amt 25.0, ref 9302 | — | — | **H13 - Payment Pending**; Multiple References Same GR Date = True; comment has `9301`, `9302` |
| `MRF_DIFFERENT_DATES` | qty 10 @ 5.0 = 50.0 | qty 5 @ 5.0 amt 25.0, ref 9303<br>qty 5 @ 5.0 amt 25.0, ref 9304, rcpt 2025-06-10 | — | — | **H13 - Payment Pending**; Multiple References Same GR Date = False |
| `DBI_PENDING` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0, ref 9311, rcpt 2025-05-10<br>qty 3 @ 5.0 amt 15.0, ref 9312 | — | — | **H13 - Payment Pending**; Delivered Before Invoiced = True; comment has `9311`; comment omits `9312` |
| `DBI_PAID` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0, ref 9313, rcpt 2025-05-10, cleared<br>qty 3 @ 5.0 amt 15.0, ref 9314, cleared | — | — | **H12 – Paid, Not Offset**; Delivered Before Invoiced = True |
| `DBI_SOLE_EARLY_LINE` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0, ref 9315, rcpt 2025-05-10 | — | — | **H13 - Payment Pending**; Delivered Before Invoiced = True |

## Line-subset selection — only part of the PO's lines is the match

| Scenario | Transaction | HASP lines | me2n lines | Contract | Expected output |
|---|---|---|---|---|---|
| `SUB_SINGLE_OF_THREE_PEND` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0, ref 9401<br>qty 3 @ 5.0 amt 15.0, ref 9402<br>qty 2 @ 5.0 amt 10.0, ref 9403 | — | — | **H13 - Payment Pending**; comment has `9401`, `$25.00`; comment omits `9402`, `9403` |
| `SUB_SINGLE_OF_THREE_PAID` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0, ref 9411, cleared<br>qty 3 @ 5.0 amt 15.0, ref 9412, cleared<br>qty 2 @ 5.0 amt 10.0, ref 9413, cleared | — | — | **H12 – Paid, Not Offset**; comment has `9411`; comment omits `9412`, `9413` |
| `SUB_PAIR_OF_THREE_PEND` | qty 10 @ 5.0 = 50.0 | qty 4 @ 5.0 amt 20.0, ref 9421<br>qty 6 @ 5.0 amt 30.0, ref 9422<br>qty 9 @ 5.0 amt 45.0, ref 9423 | — | — | **H13 - Payment Pending**; comment has `9421`, `9422`, `$20.00`, `$30.00`; comment omits `9423` |
| `SUB_PAIR_OF_THREE_PAID` | qty 10 @ 5.0 = 50.0 | qty 4 @ 5.0 amt 20.0, ref 9431, cleared<br>qty 6 @ 5.0 amt 30.0, ref 9432, cleared<br>qty 9 @ 5.0 amt 45.0, ref 9433, cleared | — | — | **H12 – Paid, Not Offset**; comment has `9431`, `9432`; comment omits `9433` |
| `SUB_EARLY_AMONG_LATER` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0, ref 9441, rcpt 2025-05-10<br>qty 7 @ 5.0 amt 35.0, ref 9442 | — | — | **H13 - Payment Pending**; Delivered Before Invoiced = True; comment has `9441`; comment omits `9442` |
| `SUB_PROXIMITY_PICKS_CLOSER` | qty 5 @ 5.0 = 25.0 | qty 5 @ 5.0 amt 25.0, ref 9451<br>qty 5 @ 5.0 amt 25.0, ref 9452, rcpt 2025-07-20 | — | — | **H13 - Payment Pending**; comment has `9451`; comment omits `9452` |
| `SUB_ZERO_QTY_FEE_LINE` | qty 6 @ 5.0 = 30.0 | qty 2 @ 5.0 amt 10.0, ref 9461<br>qty 2 @ 5.0 amt 10.0, ref 9461<br>qty 2 @ 5.0 amt 10.0, ref 9461<br>qty 0 @ 0.0 amt 0.0, ref 9462 | — | — | **H13 - Payment Pending**; comment has `9461`, `$30.00`; comment omits `9462` |
| `SUB_SINGLE_OF_FOUR_PAID` | qty 7 @ 5.0 = 35.0 | qty 7 @ 5.0 amt 35.0, ref 9471, cleared<br>qty 1 @ 5.0 amt 5.0, ref 9472, cleared<br>qty 2 @ 5.0 amt 10.0, ref 9473, cleared<br>qty 5 @ 5.0 amt 25.0, ref 9474, cleared | — | — | **H12 – Paid, Not Offset**; comment has `9471`; comment omits `9472`, `9473`, `9474` |
| `SUB_PAIR_SAME_REF` | qty 10 @ 5.0 = 50.0 | qty 4 @ 5.0 amt 20.0, ref 9481<br>qty 6 @ 5.0 amt 30.0, ref 9481<br>qty 9 @ 5.0 amt 45.0, ref 9482 | — | — | **H13 - Payment Pending**; comment has `9481`, `$50.00`; comment omits `9482` |
| `SUB_SMALL_QTY_AMONG_BIG` | qty 1 @ 5.0 = 5.0 | qty 1 @ 5.0 amt 5.0, ref 9491<br>qty 10 @ 5.0 amt 50.0, ref 9492 | — | — | **H13 - Payment Pending**; comment has `9491`, `$5.00`; comment omits `9492` |
