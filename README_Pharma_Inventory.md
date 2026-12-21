# Pharma Inventory System - Handover (19-12-2026 build)

Built from `master stock sheet 1.xlsx` (original untouched). First release covers **10 products**; the rest are added afterwards (section 8).

## 1. Files delivered

| File | What it is |
|---|---|
| `Pharma_Inventory_TEST.xlsx` | Working workbook with clearly labelled **illustrative** data. AUDIVOX acceptance test already entered (SUB STORE 500, OLD). Use it to practise. |
| `Pharma_Inventory_PRODUCTION.xlsx` | Clean go-live workbook: same 4 sheets, **no invented stock, no invented batches, no minimums**. |
| `PharmaInventory_Macros.bas` | VBA source for **Create Next Day / Create Next Month / owner unlock**. Not embedded - see limitation L1. |
| `Pharma_Inventory_DevKit.zip` | Developer-side only: workbook generator, macro-logic simulator, acceptance-test script, raw test results. Staff never use it. |

The four sheets are exactly as agreed: **19-12-2026**, **December Warehouse**, **Transfer Log**, **Stock Warning**. No Product Master, Batch Register or Settings sheets.

## 2. Status - what is done and what is not

| Area | Status |
|---|---|
| 10-product daily sheet in the original layout (A-F, 9 MR groups, 6 editable stockist columns, PHYSICAL / DIFF / REMARK) | **Implemented and tested** |
| SUB STORE -> automatic warehouse deduction by confirmed OLD/NEW batch, warehouse day column, loose-stock addition | **Implemented and tested** |
| Rejections: no batch, expired, missing batch details, invalid case qty, not enough stock, NEW while OLD usable (owner override), negative stock | **Implemented and tested** |
| Batch-specific case quantities, receipts (multiple deliveries), third-batch / wrong-batch receipt refusal | **Implemented and tested** |
| Transfer Log (live today + permanent values), direct stockist dispatch block | **Implemented and tested** (permanent copy is done by the macro) |
| Stock Warning sheet (usable stock, low / out / near-expiry / expired / negative / physical-difference notes) | **Implemented and tested** |
| Sheet protection (blue = input, everything else locked) | **Implemented**; enforced by Excel - structure verified, behaviour not testable here |
| Create Next Day, Create Next Month, previous-day / previous-month locking, backup before roll | **Logic implemented and tested through a Python mirror; VBA written but NOT yet run in Excel** (no Excel available) |
| Embedded macro-enabled `.xlsm` | **Pending** - cannot be generated here; 5-minute import described in section 4 |
| Remaining 76 products | **Pending** - generator already builds all 86 with 0 errors (section 8) |
| Real opening stock, batch numbers, MFG/expiry, minimums | **Pending - owner/accountant must enter and physically verify** |

**Do not treat this as production-ready until the Excel dry run in section 9 has passed.** The stock calculations themselves are tested (102 of 102 automated checks pass).

## 3. Staff instructions (one page)

1. Open today's dated sheet (e.g. **19-12-2026**). Type only in **blue** cells. Grey cells are formulas and are locked.
2. **Warehouse -> front office:** physically check the printed batch on the master case, type the boxes in **SUB STORE** (e.g. 500) and pick **OLD** or **NEW** in the next column.
   - **TRANSFER CHECK** must turn green **OK**. That one entry deducts the warehouse batch, adds to loose stock and writes the Transfer Log. Never enter it anywhere else.
   - Red **REJECTED** = nothing moved. Read the message (e.g. USE OLD FIRST, BATCH EXPIRED, NOT ENOUGH IN WAREHOUSE) and fix it.
   - **NEW-OWNER OK** is only for when the owner has approved using NEW while OLD is still available.
3. MR returns / issues / samples and stockist dispatches: type in the MR / stockist columns as before. Stockist names in row 4 can be overtyped daily; nothing else changes.
4. End of day: type PHYSICAL counts (blank = not counted; 0 = counted zero). Clear every red DIFF, then press **Create Next Day**.
5. New stock arrives (warehouse sheet): fill the batch row (batch no., MFG, expiry, boxes per case) then add **one line** under *Receive new stock* (date, product, OLD/NEW, batch no. again, cases). Anything marked CHECK is **not** counted until fixed.
6. Selling full cases directly to a stockist: blue block on the right of the **Transfer Log**.
7. If something is locked or red and you do not know why: stop and ask the owner. Never copy or rename sheets by hand.

## 4. Owner instructions

**Install the macros (once):** open the production file -> Save As `.xlsm` -> Alt+F11 -> File > Import File -> `PharmaInventory_Macros.bas` -> on **Stock Warning** insert three Form-Control buttons assigned to `CreateNextDay`, `CreateNextMonth`, `OwnerUnlock`.

**Go-live checklist**
1. Physically count the **warehouse** (per batch) and the **loose** stock on the go-live morning. Do not reuse October balances.
2. Warehouse sheet: for each product fill the OLD (and NEW if present) row: batch no., MFG, expiry (last day of the month), boxes per case **from the printed case** (the original sheets' figures are in the cell comments for comparison only), location, opening boxes.
3. Daily sheet: type OPENING for each product (only the first daily sheet has typed openings; later ones carry forward automatically).
4. Stock Warning: type the minimum (full cases) per product - roughly 60 days of sales because manufacturing takes ~2 months. Set the near-expiry days (default 180).
5. Change the protection password (`owner2026`, also in the .bas file) - in Excel: Review > Unprotect Sheet, Protect Sheet, on all four sheets, and change `PWD` in the macro.

**Month end:** on the last day, complete the day and press **Create Next Day** (or Create Next Month). It backs up, saves the day's transfers permanently, builds the new month (closing -> opening, batch details kept, receipts cleared; if OLD is empty the NEW batch moves into the OLD row), and locks the old month.

**Corrections to a locked day:** owner uses `OwnerUnlock`, corrects, `OwnerRelock`. A wrong transfer already in the permanent log is corrected by adding a **reversal line** (negative boxes, same batch, note) - never by deleting the original line.

**Backups:** every Create Next Day / Month saves a dated copy into a `Backup` folder next to the workbook. To restore, open the most recent backup before the problem and carry on.

## 5. How it works (formulas in plain words)

- **Closing (daily)** = Opening + confirmed SUB STORE + all MR returns - all MR issues - all MR samples - all stockist columns. Stockist *names* are never used, only their columns, so renaming is harmless.
- **Confirmed SUB STORE** = the typed quantity only when TRANSFER CHECK says OK; otherwise 0, so a rejected transfer cannot reach loose stock.
- **Transfer check** tests, in order: numeric -> not negative -> warehouse sheet belongs to this month -> OLD/NEW chosen -> batch exists -> batch no. present -> expiry present -> case qty valid -> not expired (expiry < sheet date) -> whole boxes -> quantity <= batch availability -> not NEW while usable OLD exists (unless NEW-OWNER OK).
- **Batch availability** = warehouse opening + adjustments + receipts dated up to that day - permanent-log transfers before that day (same batch, this month) - direct dispatches up to that day. It reads only values/inputs, never today's own transfer, so there is no circular logic.
- **Warehouse day column** = SUMIFS of Transfer Log boxes for that product, **batch number** and date, plus direct dispatches. Keyed by batch number, so relabelling NEW as OLD never changes history.
- **Warehouse closing** = Opening + received + adjustment - to loose - direct to stockist. **Full cases** = `QUOTIENT(closing, case qty)`, **remaining boxes** = `MOD(closing, case qty)`.
- **Received** = sum of receipt lines whose CHECK is OK (batch no. re-typed must equal the row's batch no.; expiry valid; date inside the month).
- **Transfer Log (live)** lists today's confirmed lines from the daily sheet; **(permanent)** holds the same lines as values once the day is closed. If the day is already saved, the live block hides itself - so nothing can count twice.
- **Stock Warning**: usable warehouse boxes exclude expired batches (and batches with no expiry). Status priority: NEGATIVE > EXPIRED > OUT OF STOCK > SET MINIMUM > LOW (full cases < minimum) > NEAR EXPIRY > SUFFICIENT.
- **Missing daily sheet**: the warehouse day header shows red MISSING when a date between go-live and the active day has no sheet.

## 6. Acceptance test results

Every scenario builds a fresh test workbook, changes the inputs, recalculates in LibreOffice and reads the result back. Total automated checks: **102**, passed **102**.

| # | Scenario | Expected | Result | How verified |
|---|---|---|---|---|
| 1 | Warehouse 500, loose 0; transfer one case of 50 | Warehouse 450, loose 50 | PASS (2 checks) | Formulas (LibreOffice recalculation) |
| 2 | Issue 20 boxes to MR | Loose 30 | PASS (1 checks) | Formulas |
| 3 | MR returns 5 | Loose 35 | PASS (1 checks) | Formulas |
| 4 | 2 sample boxes | Loose 33 | PASS (3 checks) | Formulas |
| 5 | Receive 10 new cases while 2 old remain | Both batches visible separately | PASS (6 checks) | Formulas |
| 6 | Transfer from OLD batch | OLD decreases, NEW unchanged | PASS (3 checks) | Formulas |
| 7 | NEW transfer while usable OLD remains | Rejected (owner override possible) | PASS (4 checks) | Formulas |
| 8 | Transfer more than available | Rejected | PASS (1 checks) | Formulas |
| 9 | Dispatch expired stock | Rejected | PASS (3 checks) | Formulas |
| 10 | Rename GARIB NAWAJ -> BEHMAN ZARA next day | Yesterday unchanged | PASS (3 checks) | Formulas + macro logic (Python mirror) |
| 11 | Copy daily sheet | Closing carried forward, inputs cleared | PASS (8 checks) | Macro logic (Python mirror) |
| 12 | Create new daily sheet twice | No duplicate sheet / transfer | PASS (1 checks) | Macro logic (Python mirror) |
| 13 | Edit locked previous day | Prevented | PASS (1 checks) | Structure only: sheet protected, 0 unlocked cells, 0 formulas. Excel enforcement not testable here |
| 14 | Create next month sheet | Closing carried into opening | PASS (10 checks) | Macro logic (Python mirror), incl. Dec->Jan year change |
| 15 | Receive stock after month rollover | Previous month unchanged | PASS (2 checks) | Macro logic (Python mirror) |
| 16 | Direct stockist issue of 2 cases | Warehouse down, loose unchanged | PASS (6 checks) | Formulas |
| 17 | Physical count differs | Difference highlighted | PASS (4 checks) | Formulas (colour is conditional formatting - values verified, colours not) |
| 18 | Stock below minimum | Low-stock warning | PASS (6 checks) | Formulas |
| 19 | Different case qty for OLD / NEW | Batch-specific conversion | PASS (3 checks) | Formulas |
| 20 | Promote NEW to OLD after OLD exhausted | History unchanged | PASS (6 checks) | Macro logic (Python mirror) |
| 21 | Recalculate repeatedly | No duplicate deductions / logs | PASS (3 checks) | Formulas + macro logic |
| 22 | Restore backup | Balances and history recovered | PASS (1 checks) | Backup-file mechanism only (VBA SaveCopyAs not run) |

**AUDIVOX first test** (OLD 1,000 / NEW 5,000 / case 500 / loose 20; SUB STORE 500, OLD): OLD 500, NEW 5,000, loose 520, combined 6,020 before and after, warehouse day-19 column shows 500, Transfer Log has exactly one 500-box line. All pass.

Additional edge-case checks:

| ID | Scenario | Result |
|---|---|---|
| A0.1 | AUDIVOX SUB STORE=500, batch OLD: OLD warehouse 1,000 -> 500 | PASS |
| A0.2 | NEW warehouse unchanged | PASS |
| A0.3 | Loose stock 20 -> 520 | PASS |
| A0.4 | Combined inventory before = after = 6,020 | PASS |
| A0.5 | Warehouse 19th-day column (OLD row) shows 500 | PASS |
| A0.6 | Warehouse 19th-day column (NEW row) shows 0 | PASS |
| A0.7 | Transfer Log has exactly one AUDIVOX transfer of 500 boxes (OLD, AUD-T01, 1 case) | PASS |
| A0.8 | Warehouse CHECK cell (day columns = outflows) = 0 | PASS |
| A0.9 | No formula errors in workbook | PASS |
| E1.1 | Missing batch number -> rejected | PASS |
| E1.2 | Invalid / missing case qty -> rejected | PASS |
| E1.3 | Missing expiry -> rejected | PASS |
| E1.4 | None of the three moved any stock | PASS |
| E2.1 | Third / wrong batch number (AUD-T09 into NEW row holding AUD-T02) -> refused for owner review, NOT counted | PASS |
| E2.2 | Correct batch into OLD row accepted (+500) | PASS |
| E2.3 | Line with no quantity / date outside month flagged | PASS |
| E3.1 | MR issue larger than loose stock -> negative closing flagged on the sheet and on Stock Warning | PASS |
| E3.2 | Create Next Day is blocked while stock is negative | PASS |
| E4 | Daily sheet for 20-12 missing (renamed) -> warehouse flags MISSING on day 20 only | PASS |
| E6 | Part case (250 of a 500 case): accepted, flagged, 0.5 case in log | PASS |
| E7 | Availability uses earlier days from the permanent log: day 2 transfer 300 refused (only 200 left) | PASS |
| E9 | Same batch no. on OLD and NEW rows is flagged | PASS |
| E5-2027-02 | Warehouse sheet for February 2027 has 28 day columns | PASS |
| E5-2028-02 | Warehouse sheet for February 2028 has 29 day columns | PASS |
| E5-2026-04 | Warehouse sheet for April 2026 has 30 day columns | PASS |
| E5-2027-01 | Warehouse sheet for January 2027 has 31 day columns | PASS |

Raw results: `results.json` in the DevKit.

## 7. Limitations and decisions to confirm

- **L1 - No embedded macros.** The build environment cannot create a real VBA project, so the delivered `.xlsx` files have no buttons. Create Next Day / Month exist as source only. Until they are installed and dry-run, the day-to-day entry, warehouse, log and warnings work, but rolling to the next day is manual and unprotected.
- **L2 - VBA is untested in Excel.** Its logic mirrors the Python simulator step for step, but syntax/behaviour in Excel (e.g. sheet copy, protection) must be proven with section 9.
- **L3 - One batch per product per day through SUB STORE.** The daily sheet has one row per product. If one product needs two different batches on the same day, enter the second batch on the next day's sheet (or the owner adjusts).
- **L4 - Same-day SUB STORE + direct dispatch.** Each checks availability against earlier days; their same-day interaction is caught by the warehouse negative-stock flag, not rejected up front.
- **L5 - Layout change.** Two columns were added right after SUB STORE (BATCH and TRANSFER CHECK), so MR groups start two columns to the right of the original; PHYSICAL / DIFF / REMARK follow the stockist columns. ONE CASE is now a formula (case size of the chosen batch). Hidden helpers sit in AT:BH.
- **L6 - "Expired" means expiry date earlier than the sheet date;** enter expiry as the last day of the printed month.
- **L7 - Protection** uses a shared password, which stops mistakes and casual edits, not a determined user. Excel enforces it; I could only verify the settings.
- **L8 - Permanent log capacity** is 3,000 lines per file (about a year at current volumes). The macro warns when full.
- **L9 - Locale.** The MISSING-sheet check builds `dd-mm-yyyy` with `TEXT()`, which assumes an English-style Excel; everything else is locale-independent. VBA needs desktop Excel (not Excel Online).
- **L10 - Receipts are not edited retrospectively.** A wrong receipt line is fixed by the owner on the current month only (previous months are locked).

## 8. Adding the remaining products

Option A (recommended, 1 minute, no manual work): run the generator with the original workbook -
`python build_inventory.py prod Pharma_Inventory_PRODUCTION_86.xlsx --all "master stock sheet.xlsx"` (built and recalculated here with 0 formula errors for all 86 products).
Option B (manual, by hand): on **all four sheets** insert rows inside the existing ranges (not after the last row) and copy the formulas of an existing row down: Daily (product row), Warehouse (an OLD+NEW pair), Stock Warning (product row), Transfer Log live block (one row per product). Option A avoids the risk of missing one.

## 9. Excel dry-run checklist (do on a COPY before go-live)

1. Open the TEST file, Save As `.xlsm`, import the `.bas`, add the buttons.
2. Day 1: enter SUB STORE 500 / OLD for AUDIVOX -> check OLD 500, loose 520, Transfer Log one line.
3. Press **Create Next Day**: new sheet **20-12-2026** appears, opening = yesterday's closing, inputs cleared, 19-12-2026 locked (try typing - it must refuse). Backup file appears in `Backup`.
4. Press the button again: message "already exists", nothing duplicated.
5. Rename a stockist heading on the new day: yesterday unchanged.
6. Set up a copy where the active date is 31-12 and press Create Next Day: **January Warehouse** and **01-01-2027** appear, December locked.
7. Confirm Transfer Log permanent lines are values with the right batch numbers.
Report anything that fails and it can be fixed from the logged simulator steps.
