# Transaction Categorization — Technical Design

This document describes the design of the transaction categorization engine
(`categorize_transactions.py`), the reasoning behind its architecture, and the
alternative solutions that were considered for each major design dimension.
Companion documents: `README.md` (usage), `TEST_SCENARIOS.md` (the executable
specification — 119 input/output scenarios).

---

## 1. Problem statement

The client's accounts-receivable data contains open transaction lines
(invoices billed against purchase orders) that must be reconciled against
three other systems to decide **what should happen next** for each line:

- **HASP** — the payment/receipt history: what was received (goods-receipt
  dates, quantities), what was billed (unit prices, invoice amounts per
  reference number), and what was paid (clearing numbers, paid dates).
- **SAP me2n** — the purchasing view: ordered quantities, open delivery
  ("Still to be delivered"), open invoicing ("Still to be invoiced"),
  deletion indicators, PO net prices.
- **Contract pricing** — the negotiated price per part per year window
  (sometimes a text placeholder such as `NOVATED` or `RFQ` while under
  negotiation).
- **FBL1N** (optional) — vendor line items used to confirm actual cleared
  payments on paid rows.

For every transaction line the engine must produce:

1. a **category** (H-code) naming the next action — paid but not offset,
   payment pending, incorrect price, incorrect quantity, proof-of-delivery
   requested, invoice requested, ERS adjustment, credit note, PO issue,
   summary PO, overpayment review, or manual review;
2. a **reason** — the machine-readable explanation of which rule fired;
3. an **output comment** — a dated, human-readable sentence quoting the
   amounts, references, and dates behind the decision, suitable for pasting
   into a collections/AR workflow.

### Why this is hard

The inputs are real-world Excel exports with systematic artifacts:

| Artifact | Example | Where handled |
|---|---|---|
| PO formatting noise | `A100000001.0` vs `A100000001` | `norm_po`, `strip_excel_float_suffix` |
| Part formatting variants | `AB-123` vs `AB 123` | `norm_part` |
| SAP price-unit scales | HASP stores $12.00 as `0.12` (per-100) | `normalize_like_hasp` |
| Reversals | positive qty, **negative** amount = returned shipment | signed-qty netting (§4.4) |
| Multi-shipment POs | one PO accumulates months of receipts | reference-scoped matching (§4.3) |
| Split orders | one HASP order billed as several client rows | sibling-row exception (§5) |
| Embedded fees | invoice total ≠ qty × unit price | same-reference expansion (§4.5) |
| Accounting negatives | `(1,234.56)`, comma separators | `to_num` |

Two constraints shaped every decision:

- **Auditability.** Every category must be explainable to a human reviewer
  from the row itself: which rule fired, on which numbers. A wrong "PAID" is
  far more expensive than a false "review needed".
- **Operational simplicity.** The tool runs from a command line on a laptop
  against Excel files, with no server, database, or credentials.

---

## 2. Data sources and normalization

Column layouts are declared in per-source maps at the top of the module
(`TX_COLUMNS`, `HASP_COLUMNS`, `ME2N_COLUMNS`, …): output name → Excel column
letter (or header name for me2n/FBL1N, whose layouts vary). Remapping a
changed export layout is a one-line edit; a future SQL loader can ignore the
maps entirely (see §7).

Loaders (`load_transaction_sheet`, `load_hasp_sheet`, `load_me2n_sheet`,
`load_contract_pricing`, `load_fbl1n_sheet`) attach normalized lookup columns
next to the raw ones — normalized PO (`PO_norm`), normalized part
(`Part_norm`), numeric coercions, parsed dates — so every downstream
comparison is deterministic and raw values remain available for output.

Key tolerances (module constants):

| Constant | Value | Used for |
|---|---|---|
| `PRICE_TOL` | 0.01 | unit-price equality |
| `AMOUNT_TOL` | 0.05 | invoice/amount equality |
| `QTY_TOL` | 1e-9 | quantity equality (effectively exact) |
| `DATE_MATCH_TOL_DAYS` | 21 | "receipt on/shortly after invoice" window |

---

## 3. Architecture

A linear pipeline, one `process_workbook` call end to end:

```mermaid
flowchart LR
    A[Load + normalize\n5 Excel sources] --> B[Build indexes\nprepare_hasp_indexes\nprepare_me2n_indexes\nprepare_contract_indexes]
    B --> C[Match each tx row\nmatch_transaction]
    C --> D[Contract enrichment\nenrich_with_contract_pricing]
    D --> E[Categorize\ncategorize_row]
    E --> F[Comments\nbuild_output_comment]
    F --> G[Write workbook\nCategorized + Summary +\nnormalized passthrough sheets]
```

- **Indexes** are built once. `prepare_hasp_indexes` produces PO existence
  sets (full sheet), O(1) keyed aggregate rows per `(PO, Part)` and per PO,
  and per-key line maps with pre-parsed receipt dates and signed quantities.
  Aggregates and line maps cover only POs referenced by the transaction
  sheet — the only keys ever looked up.
- **Matching** (§4) resolves each transaction row to a `MatchResult`: the
  HASP lines that represent it, with qty/price/amount agreement flags and
  the payment fields (references, amounts, dates, clearing numbers).
- **Categorization** (§5) is a pure function of the flattened row +
  rehydrated match (`match_result_from_output_row`), so it can run after
  contract enrichment and is trivially testable.
- **Output** is a multi-sheet workbook: the `Categorized` sheet (all input
  columns + match fields + flags + category/reason/comment), a category
  summary, a run summary, and normalized passthrough sheets for audit.

---

## 4. Matching engine

Matching is **PO-centric**: the PO number is the only key trusted enough to
anchor a match; everything else (part, qty, reference, dates) refines it.

### 4.1 Candidate selection

`select_hasp_candidates`: try the `(PO, Part)` aggregate first
(`MATCH_PO_PART`), fall back to the whole-PO aggregate (`MATCH_PO_ONLY`)
when the part key finds nothing — the material is often spelled differently
between systems. Group keys are unique, so lookup is a dict hit, O(1).

### 4.2 The attempt ladder (PO+Part)

Within a `(PO, Part)` line group, `find_line_subset_match` tries, in order:

1. **Single line, exact quantity**, receipts on/after the invoice date;
   ties broken by receipt-date proximity (`pick_line_closest_to_invoice`).
2. **Two-line combination** whose quantities sum to the invoice quantity
   (bounded by `MAX_LINES_FOR_PAIR_SEARCH`).
3. **Delivered-before-invoiced**: a single exact-quantity line received
   *before* the invoice date — strictest evidence only, latest receipt wins.

A successful subset then passes through
`expand_subset_with_same_reference_lines` (§4.5) and becomes a
`MatchResult` via `build_line_subset_result`, scoped to exactly those lines
(references, amounts, paid/est dates, flags).

If no subset matches, the whole-group **aggregate** is compared (netted
quantity total, amount total).

### 4.3 PO-only matching: shipments identified by reference

The whole-PO aggregate spans every shipment on the PO — often far beyond
the 21-day receipt window — so its quantity total rarely equals one
invoice. `find_po_only_reference_match` therefore groups the PO's lines by
normalized reference number and selects the reference whose lines sum to
the exact invoice quantity ("a shipment is identified by its
GR/reference"). Receipt-date proximity breaks ties. Only when no reference
qualifies does the whole-PO aggregate comparison stand.

### 4.4 Reversal netting

A line with **positive quantity and negative invoice amount** is a reversal
(returned/canceled shipment). Its quantity is stored **negative** in the
signed quantity used by every comparison (`_qty_signed` in aggregates,
`_qty_f` in line maps), so:

- reversal lines are never selected as deliveries;
- ship → reversal → re-ship sequences net to the re-shipped quantity;
- a reference with ≥1 reversal whose netted quantity is ~zero is **fully
  returned** (`fully_returned_references`) — surfaced in the
  `HASP Reversal References` column and routed to `H20 - Review Needed`
  before any payment rule can label it paid.

### 4.5 Embedded fees (same-reference expansion)

The transaction's invoiced total sometimes exceeds qty × unit price
(freight/fees folded into the total). When the unit price agrees with the
matched line and the whole-PO lines sharing the matched reference sum to
exactly the invoiced total (without disturbing the netted quantity), those
lines are pulled into the match — amounts, payment coverage, and comments
then reflect what was actually paid under the reference.

### 4.6 Flags

Three informational columns ride along for reviewers: `Multiple References
Same GR Date`, `Part Number Mismatch (HASP vs Client)`, and `Delivered
Before Invoiced`.

---

## 5. Categorization decision tree

`categorize_row` walks an ordered rule list; **order encodes priority** and
is load-bearing:

1. **Negative invoice total / AR balance** → H11 Overpayment (credit memo).
2. **PO missing from HASP** → me2n is the second chance; missing there too
   → H06 PO Issue.
3. **Blanket/summary PO** (>2 me2n lines, all blank material) → H18.
4. **Negative HASP amount on the matched lines** → H11 (return — a clearing
   number does not rescue it).
5. **Fully returned shipment** (reversal netting, §4.4) → H20 Review Needed.
6. **Quantity mismatch** → H05, with two exceptions that route to payment:
   sibling client rows whose combined qty+total match the HASP order (split
   order), and excess only on later receipt dates (aggregation artifact).
7. **SAP follow-up** (only when SAP ordered qty equals the invoice qty, and
   only when HASP does **not** already fully match — HASP proving receipt
   and consistent billing outranks stale me2n state): open delivery → H07
   POD Requested; delivery complete + open invoicing → H16 Invoice
   Requested; deletion indicator `L` with **no** non-deleted line for the
   material → H22 Credit Note.
8. **Pricing** (contract first, HASP as fallback benchmark): contract above
   HASP → H21 ERS Adjustment (suppressed when the PO net price matches the
   contract and HASP billing is consistent — a scale artifact); HASP above
   contract → H11 review; invoice below contract with HASP *at* contract →
   H04 Incorrect Price (transaction-side mismatch), but still H21 when HASP
   is also below contract; invoice above contract (or above HASP with no
   contract) → H04; text contract prices (`NOVATED`/`RFQ`) never reject a
   row whose prices agree directly or after price-unit normalization.
9. **Payment**: everything lines up (`all_core_fields_line_up`) → H12
   Paid, Not Offset when a clearing number covers the total, else H13
   Payment Pending. A clearing number over a zero/short/missing amount is
   **not** proof of payment (→ review with an explicit reason).
10. **Catch-all**: before settling on H20 Review Needed, me2n arbitrates —
    open delivery → H07, open invoicing → H16; otherwise H20.

Principles worth naming:

- **HASP-okay outranks me2n.** If HASP proves receipt and consistent
  billing, open SAP follow-up state must not steal the row.
- **A clearing number is not payment.** Payment requires a positive HASP
  amount covering the invoice total.
- **Prefer a specific category over review.** H20 is the floor, reached
  only after every arbiter (HASP, contract, me2n) has passed.

---

## 6. Solution space explored

### 6.1 Matching: deterministic ladder vs alternatives

**Chosen: deterministic rule ladder** (aggregate + subset attempts, §4).

| Option | How it would work | Why not (now) |
|---|---|---|
| **Global optimal assignment** (bipartite matching / ILP over invoice-rows × HASP-lines with cost = qty/amount/date distance) | Solve once per PO (or globally) so each HASP line is consumed by at most one invoice; optimal under a cost model | The current ladder is greedy per row: two invoices *can* both claim the same HASP line. In practice PO+qty+reference constraints make collisions rare, and the ladder's picks are explainable ("single line with exact qty, closest receipt"). A solver's picks are only explainable as "lowest total cost", which fails the auditability bar; it also adds a dependency (e.g. `scipy`/OR-tools) and nondeterminism risk on cost ties. **Would change our mind:** measurable double-consumption on real data — the fix would be a per-PO assignment pass reusing the same candidate generators. |
| **Fuzzy scoring** (weighted similarity across qty/price/date/part; accept above a threshold) | One scoring function instead of a ladder | Thresholds hide cliffs: a 0.79-vs-0.80 boundary is impossible to explain to a reviewer, and every weight change silently re-categorizes history. The ladder's binary tests with explicit tolerances give the same flexibility with reviewable semantics. |
| **ML-ranked candidates** (learn from adjudicated matches) | Train on reviewer-corrected outputs | No labeled corpus exists; cold-start would be worse than rules; drift is unauditable. Revisit only if a feedback loop (reviewers correcting categories in the output workbook) is ever built. |

### 6.2 Categorization: code-ordered tree vs alternatives

**Chosen: ordered decision tree in code**, one function, explicit priority.

| Option | Why not (now) |
|---|---|
| **Externalized rules engine** (YAML/DSL evaluated at runtime) | The rules are not flat predicates — they share intermediate state (`hasp_ok`, netted quantities, contract normalization) and exceptions reference each other. A DSL rich enough to express them is a worse programming language; a DSL too poor forces logic back into code anyway. The real requirement — non-programmers can see the rules — is met more cheaply by `TEST_SCENARIOS.md`, which *is* the rule table with worked examples. |
| **Weighted scoring / classifier** | Same auditability failure as fuzzy matching; categories here are definitions, not judgments. |
| **Per-category independent classifiers** | Priority between categories is the essence of the problem (H05 before H07; returns before paid); independent rules would need a second conflict-resolution layer that reinvents the ordered tree. |

### 6.3 Data platform: script + Excel vs alternatives

**Chosen: single Python script, pandas, Excel in/out.**

| Option | Trade-off |
|---|---|
| **Current: pandas over Excel** | Zero infrastructure, runs where the data lives, versionable outputs. Performance was the risk: the original implementation was O(tx × HASP) in matching and rebuilt indexes for the whole sheet; after keyed dict lookups, relevance filtering, and one-time date/qty parsing, a 1,500 × 6,640-row workbook runs in ~17s (was 30.5s; ~11s of the remainder is Excel I/O itself). Scales comfortably to tens of thousands of rows. |
| **SQL database** (load exports into tables, match/categorize in SQL or Python-over-SQL) | Right answer once volumes grow or multiple consumers need the results. Deliberately prepared for: loaders and the writer are the only I/O boundaries (each carries a comment naming the swap point), and matching/categorization take DataFrames/Series, not files. What SQL does *not* buy today: the subset-ladder and reversal-netting logic would still live in Python (or become far less readable as SQL). |
| **Hosted service + UI** (upload workbook, browse results, adjudicate) | The natural end-state if reviewers want to *correct* categories and feed corrections back. Out of scope while the consumer is a spreadsheet-centric workflow; the pipeline's pure-function core would port unchanged. |
| **Polars / DuckDB** for speed | Unnecessary post-optimization — compute is ~6s; I/O dominates. Would complicate the dependency story for no user-visible gain. |

### 6.4 Testing: scenario table vs alternatives

**Chosen: table-driven scenario matrix + behavior pins.** 119 scenarios in
`test_scenarios.py` declare inputs and expected outputs side by side and
generate one named test each; `test_categorization.py` (98 tests) pins each
rule with narrow fixtures; a `PerformanceTests` class guards the O(n×m)
regression structurally plus a generous wall-clock cap. `TEST_SCENARIOS.md`
is generated from the scenario table, so the human-readable spec cannot
drift from the executable one.

| Option | Why not (alone) |
|---|---|
| **Golden workbooks** (checked-in input + expected output files) | Opaque diffs: a rule change flips 40 cells and the review is "trust me". Kept only as a technique for refactors (byte-identical before/after comparison was used for the performance work). |
| **Property-based testing** (e.g. Hypothesis: generated workbooks + invariants like "no negative-amount row is ever PAID") | Attractive complement for invariants; not a replacement — most bugs here are *specific shapes* (a reversal under the same reference; a fee line under a blank part), which properties don't generate without shape-aware strategies that end up re-encoding the scenario table. |

---

## 7. Performance

Measured on synthetic data (1,500 transactions, 6,640 HASP lines):

| Stage | Before | After | Change |
|---|---|---|---|
| `prepare_hasp_indexes` | 19.8s | <2s | aggregates/line maps built only for transaction-referenced POs; one vectorized date/qty parse |
| `match_transaction` total | 11.4s | ~2s | O(1) keyed candidate lookup (was a full boolean scan per row); no per-call re-parsing |
| Whole run (wall) | 30.5s | 17.1s | remainder ≈ 11s Excel read/write — the I/O floor |

The index build now scales with the transaction sheet, not the HASP sheet,
so real workbooks (HASP ≫ transactions) gain more than the benchmark shows.

---

## 8. Known limitations and future work

1. **Greedy matching, no cross-invoice exclusivity.** Two transaction rows
   can match the same HASP line (outside the explicitly handled split-order
   case). A per-PO assignment pass is the designed remedy (§6.1).
2. **Aggregate-path fee expansion gap.** Same-reference fee inclusion
   (§4.5) runs on the subset path; an aggregate match whose fee line sits
   under another part still fails the amount check (falls to review, never
   mislabeled).
3. **Scale heuristics.** `normalize_like_hasp` tries ×{1000…0.001} and can
   in principle declare 50 ≈ 5 "in agreement" where the data is genuinely
   wrong; it is applied only where a price-unit artifact is plausible
   (contract vs HASP, NOVATED agreement checks).
4. **Single currency assumed.** Amounts are compared without currency
   conversion; the me2n currency column is carried but unused.
5. **Tolerances are code constants.** If business users need to tune them,
   promote to a small config file — deliberately deferred until asked.
6. **SQL migration.** Loaders/writer are the isolation points; the match
   and categorization cores are file-agnostic already.
7. **Reviewer feedback loop.** Categories corrected by humans are not
   captured anywhere today; capturing them would unlock measured precision
   per rule and, eventually, learned assistance (§6.1/6.2).

---

## 9. Appendix

### Category catalog

| Code | Label | Fires when (summary) |
|---|---|---|
| H04 | Incorrect Price | invoice price above contract/HASP; or below contract while HASP is at contract |
| H05 | Incorrect Quantity | netted HASP qty disagrees with invoice qty (after split-order / late-receipt / reference-match exceptions) |
| H06 | PO Issue | PO absent from both HASP and me2n |
| H07 | POD Requested | SAP shows open delivery and HASP does not already prove receipt |
| H11 | Overpayment (Review / Additional Review) | negative totals/AR; HASP returns; HASP price above contract or invoice |
| H12 | Paid, Not Offset | everything lines up and a clearing number covers the total |
| H13 | Payment Pending | everything lines up, no clearing number |
| H16 | Invoice Requested | GR complete, SAP still expects an invoice, HASP inconclusive |
| H18 | Summary PO | blanket PO (>2 blank-material me2n lines) |
| H20 | Review Needed | fully returned shipments; zero/short-paid clearings; genuine NOVATED disagreements; anything no arbiter resolves |
| H21 | ERS Adjustment | HASP billed below contract (price or effective amount), not a scale artifact |
| H22 | Credit Note Requested | SAP line deleted (`L`) with no non-deleted line for the material |

### Key modules and entry points

- `categorize_transactions.py` — everything described above;
  `process_workbook()` is the single entry point (CLI in `main()`).
- `categorize_summary_accts.py` — companion tool for summary-account POs
  (H18 rows move to that workflow).
- `fbl1n_enrichment.py` — standalone FBL1N helpers.
- `test_categorization.py` / `test_scenarios.py` — 218 tests; see
  `TEST_SCENARIOS.md` for the generated specification.
