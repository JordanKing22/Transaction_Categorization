#!/usr/bin/env python3
"""Generate synthetic transaction / HASP / me2n data for categorize_transactions.py.

Writes one workbook with three sheets (Transactions, HASP, me2n), each with a
configurable row count (default 2,000), laid out in the exact positional /
header schemas the loaders expect (TX_COLUMNS, HASP_COLUMNS, ME2N_COLUMNS).

Rows are built from scenario families rather than independent random values, so
the data exercises the real decision tree: paid and pending matches, quantity
and price disagreements, open deliveries, credit notes, blanket POs, reversals,
split orders, embedded fees, and PO/part formatting noise.

    python generate_synthetic_data.py --rows 2000 --out synthetic_data.xlsx
    python categorize_transactions.py synthetic_data.xlsx
"""
from __future__ import annotations

import argparse
import random
from collections import Counter
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

# =============================================================================
# SHEET LAYOUTS — position matters: the loaders pick columns by letter
# (TX_COLUMNS / HASP_COLUMNS) or by header name (ME2N_COLUMNS).
# =============================================================================
TX_HEADERS = [
    "Company Code", "Customer", "Vendor Name", "Vendor Number", "Document Type",
    "Document Number", "Reference", "PO Number", "PO Line", "Invoice Number",
    "Invoice Date", "Due Date", "Part Number", "Quantity", "UOM", "Currency",
    "Unit Price", "Total Invoice", "AR Balance", "Days Outstanding", "Status",
    "Notes",
]  # A..V

HASP_HEADERS = [
    "Company Code", "Reference Number", "Document Type", "Fiscal Year",
    "Vendor Number", "PO Number", "PO Item", "Material", "Quantity", "UOM",
    "Currency", "Unit Price", "Invoice Amount", "Tax Amount", "Invoice Number",
    "Invoice Date", "Est. Paymt. Date", "Paid Date", "Clearing Number",
    "Payment Method", "Payment Terms", "Plant", "Storage Location",
    "Movement Type", "GR Document", "GR Item", "Receipt Date",
]  # A..AA

ME2N_HEADERS = [
    "Purchasing Document", "PO history/release documentation", "Document Date",
    "Item", "Material", "Short Text", "Order Quantity",
    "Still to be delivered (qty)", "Still to be invoiced (qty)",
    "Still to be invoiced (val.)", "Deletion Indicator", "Item Category",
    "Release indicator", "Release Strategy", "Net price", "Currency",
    "Price Unit", "Delivery Date",
]

TX_COL = {name: i for i, name in enumerate(TX_HEADERS)}
HASP_COL = {name: i for i, name in enumerate(HASP_HEADERS)}

VENDORS = [
    ("Northwind Components", 500123), ("Arcadia Metals", 500987),
    ("Bellhaven Industrial", 501244), ("Cortez Fasteners", 502010),
    ("Drayton Electric", 502771), ("Elmridge Polymers", 503355),
]
PLANTS = ["1000", "1200", "2400", "3100"]
UOMS = ["EA", "EA", "EA", "BOX", "KG", "M"]

FIRST_INVOICE_DATE = date(2025, 5, 1)
LAST_INVOICE_DATE = date(2026, 2, 28)


# =============================================================================
# GENERATION CONTEXT — sequence counters and shared random draws
# =============================================================================
class Ctx:
    def __init__(self, rng: random.Random):
        self.rng = rng
        self._po = 100000000
        self._invoice = 900000
        self._ref = 5100000
        self._clearing = 5300000000
        self._gr = 5000000000
        self.parts = [self._make_part(i) for i in range(400)]

    def _make_part(self, i: int) -> str:
        prefix = self.rng.choice(["AB", "CX", "HK", "LM", "PT", "RV", "ZQ"])
        return f"{prefix}-{1000 + i * 7}"

    def next_po(self) -> str:
        self._po += self.rng.randint(1, 4)
        # ~15% of POs are all-digit (still valid under the 10-char rule) and
        # therefore prone to Excel's trailing '.0' float artifact downstream.
        if self.rng.random() < 0.15:
            return f"1{self._po:09d}"[:10]
        return f"A{self._po:09d}"

    def next_invoice(self) -> str:
        self._invoice += self.rng.randint(1, 3)
        return f"INV{self._invoice}"

    def next_ref(self) -> int:
        self._ref += self.rng.randint(1, 5)
        return self._ref

    def next_clearing(self) -> int:
        self._clearing += self.rng.randint(1, 9)
        return self._clearing

    def next_gr(self) -> int:
        self._gr += self.rng.randint(1, 7)
        return self._gr

    def part(self) -> str:
        return self.rng.choice(self.parts)

    def invoice_date(self) -> date:
        span = (LAST_INVOICE_DATE - FIRST_INVOICE_DATE).days
        return FIRST_INVOICE_DATE + timedelta(days=self.rng.randrange(span))

    def qty(self) -> float:
        if self.rng.random() < 0.08:
            return self.rng.choice([0.5, 1.5, 2.5, 7.5])
        return float(self.rng.choice([1, 2, 3, 4, 5, 6, 8, 10, 12, 20, 24, 25,
                                      50, 100, 144, 250, 500, 1000]))

    def price(self) -> float:
        if self.rng.random() < 0.2:
            return round(self.rng.uniform(0.1, 3.0), 2)
        return round(self.rng.uniform(3.0, 480.0), 2)


def money(value: float) -> float:
    return round(value + 0.0, 2)


class Scenario:
    def __init__(self, family: str):
        self.family = family
        self.tx: list[dict] = []
        self.hasp: list[dict] = []
        self.me2n: list[dict] = []


# =============================================================================
# ROW BUILDERS — one transaction / HASP / me2n row as a field dict
# =============================================================================
def tx_row(ctx: Ctx, po: str, part: str, qty: float, price: float,
           total: float, inv_date: date, *, ar=None, invoice_no=None) -> dict:
    vendor, vendor_no = ctx.rng.choice(VENDORS)
    return dict(
        po=po,
        invoice_no=invoice_no or ctx.next_invoice(),
        invoice_date=inv_date,
        due_date=inv_date + timedelta(days=ctx.rng.choice([30, 45, 60])),
        part=part,
        qty=qty,
        uom=ctx.rng.choice(UOMS),
        price=price,
        total=money(total),
        ar=money(total if ar is None else ar),
        vendor=vendor,
        vendor_no=vendor_no,
    )


def hasp_row(ctx: Ctx, tx: dict, *, part=None, qty=None, price=None,
             amount=None, ref=None, clearing=None, receipt_offset=None,
             invoice_no=None) -> dict:
    inv_date = tx["invoice_date"]
    offset = ctx.rng.randint(0, 12) if receipt_offset is None else receipt_offset
    receipt = inv_date + timedelta(days=offset)
    return dict(
        ref=ref if ref is not None else ctx.next_ref(),
        po=tx["po"],
        part=tx["part"] if part is None else part,
        qty=tx["qty"] if qty is None else qty,
        uom=tx["uom"],
        price=tx["price"] if price is None else price,
        amount=money(tx["total"] if amount is None else amount),
        invoice_no=invoice_no or tx["invoice_no"],
        invoice_date=inv_date,
        est=inv_date + timedelta(days=ctx.rng.choice([45, 50, 60])),
        paid=inv_date + timedelta(days=ctx.rng.choice([48, 55, 65])) if clearing else None,
        clearing=clearing,
        receipt=receipt,
        gr=ctx.next_gr(),
        vendor_no=tx["vendor_no"],
    )


def me2n_row(ctx: Ctx, tx: dict, *, item=10, material=None, ordered=None,
             tbd=0.0, tbi=0.0, deletion="", net_price=None) -> dict:
    material = tx["part"] if material is None else material
    ordered = tx["qty"] if ordered is None else ordered
    net_price = tx["price"] if net_price is None else net_price
    # The engine only considers me2n lines dated on/after the invoice date.
    doc_date = tx["invoice_date"] + timedelta(days=ctx.rng.randint(0, 21))
    return dict(
        po=tx["po"],
        item=item,
        material=material,
        short_text=f"{material} assembly" if material else "Framework services",
        ordered=ordered,
        tbd=tbd,
        tbi=tbi,
        tbi_val=money(tbi * net_price),
        deletion=deletion,
        net_price=net_price,
        doc_date=doc_date,
        delivery_date=doc_date + timedelta(days=ctx.rng.randint(10, 45)),
    )


# =============================================================================
# SCENARIO FAMILIES — each returns the tx/HASP/me2n rows for one situation
# =============================================================================
def fam_paid(ctx: Ctx) -> Scenario:
    """Everything ties out and HASP carries a clearing number -> H12."""
    s = Scenario("paid")
    qty, price = ctx.qty(), ctx.price()
    tx = tx_row(ctx, ctx.next_po(), ctx.part(), qty, price, qty * price, ctx.invoice_date())
    s.tx.append(tx)
    # A tenth of receipts land before the invoice was raised.
    early = -ctx.rng.randint(3, 20) if ctx.rng.random() < 0.1 else None
    s.hasp.append(hasp_row(ctx, tx, clearing=ctx.next_clearing(), receipt_offset=early))
    if ctx.rng.random() < 0.5:
        s.me2n.append(me2n_row(ctx, tx))
    return s


def fam_pending(ctx: Ctx) -> Scenario:
    """Everything ties out, no clearing number yet -> H13."""
    s = Scenario("pending")
    qty, price = ctx.qty(), ctx.price()
    tx = tx_row(ctx, ctx.next_po(), ctx.part(), qty, price, qty * price, ctx.invoice_date())
    s.tx.append(tx)
    s.hasp.append(hasp_row(ctx, tx))
    if ctx.rng.random() < 0.5:
        s.me2n.append(me2n_row(ctx, tx))
    return s


def fam_paid_multi_ref(ctx: Ctx) -> Scenario:
    """One invoice covering two goods receipts, both cleared together."""
    s = Scenario("paid_multi_ref")
    price = ctx.price()
    part = ctx.part()
    q1 = float(ctx.rng.choice([2, 5, 10, 25]))
    q2 = float(ctx.rng.choice([3, 6, 15, 40]))
    tx = tx_row(ctx, ctx.next_po(), part, q1 + q2, price, (q1 + q2) * price, ctx.invoice_date())
    s.tx.append(tx)
    clearing = ctx.next_clearing()
    # Sometimes both references are booked against a single goods-receipt date.
    second_offset = 2 if ctx.rng.random() < 0.4 else 6
    s.hasp.append(hasp_row(ctx, tx, qty=q1, amount=q1 * price, clearing=clearing, receipt_offset=2))
    s.hasp.append(hasp_row(ctx, tx, qty=q2, amount=q2 * price, clearing=clearing,
                           receipt_offset=second_offset))
    return s


def fam_late_receipt(ctx: Ctx) -> Scenario:
    """A later shipment aggregated onto the same PO/part — excess sits on a
    different receipt date, so it is not a genuine quantity dispute."""
    s = Scenario("late_receipt")
    qty, price = float(ctx.rng.choice([4, 6, 10, 20])), ctx.price()
    tx = tx_row(ctx, ctx.next_po(), ctx.part(), qty, price, qty * price, ctx.invoice_date())
    s.tx.append(tx)
    s.hasp.append(hasp_row(ctx, tx, amount=qty * price, receipt_offset=3))
    s.hasp.append(hasp_row(ctx, tx, amount=qty * price, receipt_offset=25))
    return s


def fam_split_order(ctx: Ctx) -> Scenario:
    """One HASP order billed to the client as two rows."""
    s = Scenario("split_order")
    price = ctx.price()
    part, po = ctx.part(), ctx.next_po()
    q1 = float(ctx.rng.choice([2, 5, 10]))
    q2 = float(ctx.rng.choice([3, 8, 15]))
    inv_date = ctx.invoice_date()
    tx1 = tx_row(ctx, po, part, q1, price, q1 * price, inv_date)
    tx2 = tx_row(ctx, po, part, q2, price, q2 * price, inv_date)
    s.tx += [tx1, tx2]
    s.hasp.append(hasp_row(ctx, tx1, qty=q1 + q2, amount=(q1 + q2) * price,
                           clearing=ctx.next_clearing()))
    return s


def fam_fee_embedded(ctx: Ctx) -> Scenario:
    """Freight folded into the invoice total, billed under the same GR."""
    s = Scenario("fee_embedded")
    qty, price = ctx.qty(), ctx.price()
    fee = money(ctx.rng.uniform(15, 250))
    tx = tx_row(ctx, ctx.next_po(), ctx.part(), qty, price, qty * price + fee, ctx.invoice_date())
    s.tx.append(tx)
    ref = ctx.next_ref()
    s.hasp.append(hasp_row(ctx, tx, amount=qty * price, ref=ref))
    s.hasp.append(hasp_row(ctx, tx, part="", qty=0, price=0, amount=fee, ref=ref))
    return s


def fam_qty_short(ctx: Ctx) -> Scenario:
    """Invoiced more than HASP ever received on one date -> H05."""
    s = Scenario("qty_short")
    qty = float(ctx.rng.choice([10, 12, 20, 24, 50, 100]))
    price = ctx.price()
    received = qty - ctx.rng.choice([1, 2, 4, 5])
    tx = tx_row(ctx, ctx.next_po(), ctx.part(), qty, price, qty * price, ctx.invoice_date())
    s.tx.append(tx)
    s.hasp.append(hasp_row(ctx, tx, qty=received, amount=received * price, receipt_offset=4))
    return s


def fam_qty_over(ctx: Ctx) -> Scenario:
    """More received than invoiced, all on one receipt date -> H05."""
    s = Scenario("qty_over")
    qty, price = float(ctx.rng.choice([5, 10, 25, 50])), ctx.price()
    received = qty * 2
    tx = tx_row(ctx, ctx.next_po(), ctx.part(), qty, price, qty * price, ctx.invoice_date())
    s.tx.append(tx)
    s.hasp.append(hasp_row(ctx, tx, qty=received, amount=received * price, receipt_offset=3))
    return s


def fam_price_high(ctx: Ctx) -> Scenario:
    """Vendor billed above the HASP unit price -> H04."""
    s = Scenario("price_high")
    qty, hasp_price = ctx.qty(), ctx.price()
    billed = money(hasp_price * ctx.rng.uniform(1.08, 1.45))
    tx = tx_row(ctx, ctx.next_po(), ctx.part(), qty, billed, qty * billed, ctx.invoice_date())
    s.tx.append(tx)
    s.hasp.append(hasp_row(ctx, tx, price=hasp_price, amount=qty * hasp_price))
    return s


def fam_price_low(ctx: Ctx) -> Scenario:
    """HASP unit price above the invoiced price -> H11 additional review."""
    s = Scenario("price_low")
    qty, hasp_price = ctx.qty(), ctx.price()
    billed = money(hasp_price * ctx.rng.uniform(0.6, 0.92))
    tx = tx_row(ctx, ctx.next_po(), ctx.part(), qty, billed, qty * billed, ctx.invoice_date())
    s.tx.append(tx)
    s.hasp.append(hasp_row(ctx, tx, price=hasp_price, amount=qty * hasp_price))
    return s


def fam_pod_requested(ctx: Ctx) -> Scenario:
    """SAP ordered exactly what was invoiced but delivery is still open."""
    s = Scenario("pod_requested")
    qty, price = ctx.qty(), ctx.price()
    tx = tx_row(ctx, ctx.next_po(), ctx.part(), qty, price, qty * price, ctx.invoice_date())
    s.tx.append(tx)
    s.me2n.append(me2n_row(ctx, tx, tbd=qty, tbi=qty))
    return s


def fam_invoice_requested(ctx: Ctx) -> Scenario:
    """Goods receipt complete, SAP still expects an invoice; HASP is short."""
    s = Scenario("invoice_requested")
    qty, price = ctx.qty(), ctx.price()
    tx = tx_row(ctx, ctx.next_po(), ctx.part(), qty, price, qty * price, ctx.invoice_date())
    s.tx.append(tx)
    s.hasp.append(hasp_row(ctx, tx, amount=qty * price * 0.7))
    s.me2n.append(me2n_row(ctx, tx, tbd=0, tbi=qty))
    return s


def fam_credit_note(ctx: Ctx) -> Scenario:
    """The SAP line was deleted after billing -> H22."""
    s = Scenario("credit_note")
    qty, price = ctx.qty(), ctx.price()
    tx = tx_row(ctx, ctx.next_po(), ctx.part(), qty, price, qty * price, ctx.invoice_date())
    s.tx.append(tx)
    s.me2n.append(me2n_row(ctx, tx, tbd=0, tbi=0, deletion="L"))
    return s


def fam_summary_po(ctx: Ctx) -> Scenario:
    """Blanket PO: several me2n lines, none carrying a material -> H18."""
    s = Scenario("summary_po")
    qty, price = ctx.qty(), ctx.price()
    tx = tx_row(ctx, ctx.next_po(), ctx.part(), qty, price, qty * price, ctx.invoice_date())
    s.tx.append(tx)
    for item in (10, 20, 30):
        s.me2n.append(me2n_row(ctx, tx, item=item, material="", tbd=0,
                               tbi=ctx.rng.choice([0, qty])))
    return s


def fam_po_issue(ctx: Ctx) -> Scenario:
    """PO on neither system — often because it was never a real PO."""
    s = Scenario("po_issue")
    qty, price = ctx.qty(), ctx.price()
    po = ctx.rng.choice([ctx.next_po(), "TBD", "PENDING", "NO PO", "A10000"])
    tx = tx_row(ctx, po, ctx.part(), qty, price, qty * price, ctx.invoice_date())
    s.tx.append(tx)
    return s


def fam_credit_memo(ctx: Ctx) -> Scenario:
    """Negative invoice total and AR balance -> H11 overpayment review."""
    s = Scenario("credit_memo")
    qty, price = ctx.qty(), ctx.price()
    total = -money(qty * price)
    tx = tx_row(ctx, ctx.next_po(), ctx.part(), qty, price, total, ctx.invoice_date(), ar=total)
    s.tx.append(tx)
    s.hasp.append(hasp_row(ctx, tx, amount=total))
    return s


def fam_fully_returned(ctx: Ctx) -> Scenario:
    """Shipment received then reversed under the same reference -> H20."""
    s = Scenario("fully_returned")
    qty, price = ctx.qty(), ctx.price()
    tx = tx_row(ctx, ctx.next_po(), ctx.part(), qty, price, qty * price, ctx.invoice_date())
    s.tx.append(tx)
    ref = ctx.next_ref()
    s.hasp.append(hasp_row(ctx, tx, amount=qty * price, ref=ref, receipt_offset=2))
    s.hasp.append(hasp_row(ctx, tx, amount=-qty * price, ref=ref, receipt_offset=9))
    return s


def fam_reversal_reshipped(ctx: Ctx) -> Scenario:
    """Received, reversed, re-shipped — the netted quantity still ties out."""
    s = Scenario("reversal_reshipped")
    qty, price = ctx.qty(), ctx.price()
    tx = tx_row(ctx, ctx.next_po(), ctx.part(), qty, price, qty * price, ctx.invoice_date())
    s.tx.append(tx)
    ref = ctx.next_ref()
    s.hasp.append(hasp_row(ctx, tx, amount=qty * price, ref=ref, receipt_offset=1))
    s.hasp.append(hasp_row(ctx, tx, amount=-qty * price, ref=ref, receipt_offset=5))
    s.hasp.append(hasp_row(ctx, tx, amount=qty * price, ref=ref, receipt_offset=11))
    return s


def fam_amount_mismatch(ctx: Ctx) -> Scenario:
    """Quantities and prices agree but the billed amount does not -> review."""
    s = Scenario("amount_mismatch")
    qty, price = ctx.qty(), ctx.price()
    tx = tx_row(ctx, ctx.next_po(), ctx.part(), qty, price, qty * price, ctx.invoice_date())
    s.tx.append(tx)
    s.hasp.append(hasp_row(ctx, tx, amount=qty * price + ctx.rng.uniform(20, 400)))
    return s


def fam_short_paid(ctx: Ctx) -> Scenario:
    """A clearing number over an amount that does not cover the invoice."""
    s = Scenario("short_paid")
    qty, price = ctx.qty(), ctx.price()
    tx = tx_row(ctx, ctx.next_po(), ctx.part(), qty, price, qty * price, ctx.invoice_date())
    s.tx.append(tx)
    s.hasp.append(hasp_row(ctx, tx, amount=0, clearing=ctx.next_clearing()))
    return s


def fam_part_mismatch(ctx: Ctx) -> Scenario:
    """HASP names the material differently — matched on the PO alone."""
    s = Scenario("part_mismatch")
    qty, price = ctx.qty(), ctx.price()
    tx = tx_row(ctx, ctx.next_po(), ctx.part(), qty, price, qty * price, ctx.invoice_date())
    s.tx.append(tx)
    s.hasp.append(hasp_row(ctx, tx, part=f"MAT{ctx.rng.randrange(10000, 99999)}",
                           clearing=ctx.next_clearing() if ctx.rng.random() < 0.5 else None))
    return s


# (weight, builder). Weights are relative frequencies, not counts.
FAMILIES = [
    (22, fam_paid),
    (16, fam_pending),
    (5, fam_paid_multi_ref),
    (3, fam_late_receipt),
    (3, fam_split_order),
    (3, fam_fee_embedded),
    (6, fam_qty_short),
    (2, fam_qty_over),
    (5, fam_price_high),
    (3, fam_price_low),
    (7, fam_pod_requested),
    (5, fam_invoice_requested),
    (3, fam_credit_note),
    (3, fam_summary_po),
    (5, fam_po_issue),
    (3, fam_credit_memo),
    (2, fam_fully_returned),
    (2, fam_reversal_reshipped),
    (3, fam_amount_mismatch),
    (2, fam_short_paid),
    (3, fam_part_mismatch),
]

# Fillers used once the weighted pass is close to a target: each consumes a
# known, minimal number of rows per sheet so the counts can be landed exactly.
FILL_ALL = fam_paid          # 1 tx, 1 HASP, <=1 me2n
FILL_TX_ME2N = fam_pod_requested   # 1 tx, 0 HASP, 1 me2n
FILL_TX_ONLY = fam_po_issue        # 1 tx only


def generate_scenarios(ctx: Ctx, targets: dict) -> tuple[list, Counter]:
    """Draw weighted scenarios until a sheet would overflow, then land the
    transaction count exactly with single-purpose fillers."""
    weights = [w for w, _ in FAMILIES]
    builders = [b for _, b in FAMILIES]
    used = Counter({"tx": 0, "hasp": 0, "me2n": 0})
    scenarios: list[Scenario] = []
    family_counts: Counter = Counter()

    def fits(s: Scenario) -> bool:
        return (used["tx"] + len(s.tx) <= targets["tx"]
                and used["hasp"] + len(s.hasp) <= targets["hasp"]
                and used["me2n"] + len(s.me2n) <= targets["me2n"])

    def take(s: Scenario) -> None:
        scenarios.append(s)
        family_counts[s.family] += 1
        used["tx"] += len(s.tx)
        used["hasp"] += len(s.hasp)
        used["me2n"] += len(s.me2n)

    misses = 0
    while used["tx"] < targets["tx"] and misses < 200:
        s = ctx.rng.choices(builders, weights=weights, k=1)[0](ctx)
        if fits(s):
            take(s)
            misses = 0
        else:
            misses += 1

    # Land the transaction count exactly with the narrowest filler that fits.
    while used["tx"] < targets["tx"]:
        for builder in (FILL_ALL, FILL_TX_ME2N, FILL_TX_ONLY):
            s = builder(ctx)
            if fits(s):
                take(s)
                break
        else:
            raise RuntimeError("No filler scenario fits the remaining budget")

    return scenarios, family_counts


def pad_hasp(ctx: Ctx, rows: list, target: int) -> None:
    """HASP holds receipts for POs the client has not billed yet — fill the
    remaining rows with such lines so the sheet is realistically wider."""
    while len(rows) < target:
        qty, price = ctx.qty(), ctx.price()
        stub = tx_row(ctx, ctx.next_po(), ctx.part(), qty, price, qty * price,
                      ctx.invoice_date())
        clearing = ctx.next_clearing() if ctx.rng.random() < 0.6 else None
        rows.append(hasp_row(ctx, stub, clearing=clearing))


def pad_me2n(ctx: Ctx, rows: list, target: int) -> None:
    """me2n is a full purchasing extract: most POs never reach the AR sheet."""
    while len(rows) < target:
        qty, price = ctx.qty(), ctx.price()
        stub = tx_row(ctx, ctx.next_po(), ctx.part(), qty, price, qty * price,
                      ctx.invoice_date())
        open_delivery = ctx.rng.random() < 0.35
        rows.append(me2n_row(ctx, stub,
                             tbd=qty if open_delivery else 0,
                             tbi=qty if ctx.rng.random() < 0.45 else 0))


# =============================================================================
# SHEET ASSEMBLY — field dicts into the positional / named layouts
# =============================================================================
def po_cell(ctx: Ctx, po: str) -> str:
    """All-digit POs sometimes arrive with Excel's trailing '.0' artifact."""
    if po.isdigit() and ctx.rng.random() < 0.25:
        return f"{po}.0"
    return po


def part_cell(ctx: Ctx, part: str) -> str:
    """The same material is spelled with or without its separator."""
    if part and ctx.rng.random() < 0.1:
        return part.replace("-", " ")
    return part


def build_tx_frame(ctx: Ctx, rows: list) -> pd.DataFrame:
    frame = pd.DataFrame([[None] * len(TX_HEADERS) for _ in rows], columns=TX_HEADERS)
    for i, r in enumerate(rows):
        inv_date = r["invoice_date"]
        frame.iat[i, TX_COL["Company Code"]] = "1000"
        frame.iat[i, TX_COL["Customer"]] = f"C{100000 + i % 40}"
        frame.iat[i, TX_COL["Vendor Name"]] = r["vendor"]
        frame.iat[i, TX_COL["Vendor Number"]] = r["vendor_no"]
        frame.iat[i, TX_COL["Document Type"]] = "RE"
        frame.iat[i, TX_COL["Document Number"]] = 1900000000 + i
        frame.iat[i, TX_COL["Reference"]] = r["invoice_no"]
        frame.iat[i, TX_COL["PO Number"]] = po_cell(ctx, r["po"])
        frame.iat[i, TX_COL["PO Line"]] = 10
        frame.iat[i, TX_COL["Invoice Number"]] = r["invoice_no"]
        frame.iat[i, TX_COL["Invoice Date"]] = pd.Timestamp(inv_date)
        frame.iat[i, TX_COL["Due Date"]] = pd.Timestamp(r["due_date"])
        frame.iat[i, TX_COL["Part Number"]] = part_cell(ctx, r["part"])
        frame.iat[i, TX_COL["Quantity"]] = r["qty"]
        frame.iat[i, TX_COL["UOM"]] = r["uom"]
        frame.iat[i, TX_COL["Currency"]] = "USD"
        frame.iat[i, TX_COL["Unit Price"]] = r["price"]
        frame.iat[i, TX_COL["Total Invoice"]] = r["total"]
        # Accounting-style negatives appear as text in real AR extracts.
        ar = r["ar"]
        frame.iat[i, TX_COL["AR Balance"]] = (
            f"({abs(ar):,.2f})" if ar < 0 and ctx.rng.random() < 0.5 else ar
        )
        frame.iat[i, TX_COL["Days Outstanding"]] = (LAST_INVOICE_DATE - inv_date).days
        frame.iat[i, TX_COL["Status"]] = "Open"
        frame.iat[i, TX_COL["Notes"]] = ""
    return frame


def build_hasp_frame(ctx: Ctx, rows: list) -> pd.DataFrame:
    frame = pd.DataFrame([[None] * len(HASP_HEADERS) for _ in rows], columns=HASP_HEADERS)
    for i, r in enumerate(rows):
        frame.iat[i, HASP_COL["Company Code"]] = "1000"
        frame.iat[i, HASP_COL["Reference Number"]] = r["ref"]
        frame.iat[i, HASP_COL["Document Type"]] = "RE"
        frame.iat[i, HASP_COL["Fiscal Year"]] = r["invoice_date"].year
        frame.iat[i, HASP_COL["Vendor Number"]] = r["vendor_no"]
        frame.iat[i, HASP_COL["PO Number"]] = po_cell(ctx, r["po"])
        frame.iat[i, HASP_COL["PO Item"]] = 10
        frame.iat[i, HASP_COL["Material"]] = part_cell(ctx, r["part"])
        frame.iat[i, HASP_COL["Quantity"]] = r["qty"]
        frame.iat[i, HASP_COL["UOM"]] = r["uom"]
        frame.iat[i, HASP_COL["Currency"]] = "USD"
        frame.iat[i, HASP_COL["Unit Price"]] = r["price"]
        frame.iat[i, HASP_COL["Invoice Amount"]] = r["amount"]
        frame.iat[i, HASP_COL["Tax Amount"]] = 0
        frame.iat[i, HASP_COL["Invoice Number"]] = r["invoice_no"]
        frame.iat[i, HASP_COL["Invoice Date"]] = pd.Timestamp(r["invoice_date"])
        frame.iat[i, HASP_COL["Est. Paymt. Date"]] = pd.Timestamp(r["est"])
        frame.iat[i, HASP_COL["Payment Method"]] = "T"
        frame.iat[i, HASP_COL["Payment Terms"]] = "N045"
        frame.iat[i, HASP_COL["Plant"]] = ctx.rng.choice(PLANTS)
        frame.iat[i, HASP_COL["Storage Location"]] = "0001"
        frame.iat[i, HASP_COL["Movement Type"]] = "101" if r["qty"] >= 0 else "102"
        frame.iat[i, HASP_COL["GR Document"]] = r["gr"]
        frame.iat[i, HASP_COL["GR Item"]] = 1
        frame.iat[i, HASP_COL["Receipt Date"]] = pd.Timestamp(r["receipt"])
        if r["clearing"] is not None:
            frame.iat[i, HASP_COL["Paid Date"]] = pd.Timestamp(r["paid"])
            frame.iat[i, HASP_COL["Clearing Number"]] = r["clearing"]
    return frame


def build_me2n_frame(ctx: Ctx, rows: list) -> pd.DataFrame:
    return pd.DataFrame({
        "Purchasing Document": [po_cell(ctx, r["po"]) for r in rows],
        "PO history/release documentation": ["X" if r["tbd"] == 0 else "" for r in rows],
        "Document Date": [pd.Timestamp(r["doc_date"]) for r in rows],
        "Item": [r["item"] for r in rows],
        "Material": [part_cell(ctx, r["material"]) for r in rows],
        "Short Text": [r["short_text"] for r in rows],
        "Order Quantity": [r["ordered"] for r in rows],
        "Still to be delivered (qty)": [r["tbd"] for r in rows],
        "Still to be invoiced (qty)": [r["tbi"] for r in rows],
        "Still to be invoiced (val.)": [r["tbi_val"] for r in rows],
        "Deletion Indicator": [r["deletion"] for r in rows],
        "Item Category": ["" for _ in rows],
        "Release indicator": ["" for _ in rows],
        "Release Strategy": ["" for _ in rows],
        "Net price": [r["net_price"] for r in rows],
        "Currency": ["USD" for _ in rows],
        "Price Unit": [1 for _ in rows],
        "Delivery Date": [pd.Timestamp(r["delivery_date"]) for r in rows],
    })


def generate(rows: int, seed: int) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, Counter]:
    ctx = Ctx(random.Random(seed))
    targets = {"tx": rows, "hasp": rows, "me2n": rows}
    scenarios, family_counts = generate_scenarios(ctx, targets)

    tx_rows = [r for s in scenarios for r in s.tx]
    hasp_rows = [r for s in scenarios for r in s.hasp]
    me2n_rows = [r for s in scenarios for r in s.me2n]

    pad_hasp(ctx, hasp_rows, rows)
    pad_me2n(ctx, me2n_rows, rows)

    # Shuffle so related lines are not adjacent, as in a real export.
    ctx.rng.shuffle(hasp_rows)
    ctx.rng.shuffle(me2n_rows)

    return (build_tx_frame(ctx, tx_rows), build_hasp_frame(ctx, hasp_rows),
            build_me2n_frame(ctx, me2n_rows), family_counts)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--rows", type=int, default=2000,
                        help="rows per sheet (default: 2000)")
    parser.add_argument("--seed", type=int, default=42,
                        help="random seed (default: 42)")
    parser.add_argument("--out", default="synthetic_data.xlsx",
                        help="output workbook (default: synthetic_data.xlsx)")
    args = parser.parse_args()

    tx, hasp, me2n, family_counts = generate(args.rows, args.seed)

    out = Path(args.out)
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        tx.to_excel(writer, index=False, sheet_name="Transactions")
        hasp.to_excel(writer, index=False, sheet_name="HASP")
        me2n.to_excel(writer, index=False, sheet_name="me2n")

    print(f"Wrote {out}")
    print(f"  Transactions {len(tx):>5} rows")
    print(f"  HASP         {len(hasp):>5} rows")
    print(f"  me2n         {len(me2n):>5} rows")
    print("\nScenario families:")
    for family, count in family_counts.most_common():
        print(f"  {family:<20} {count:>5}")


if __name__ == "__main__":
    main()
