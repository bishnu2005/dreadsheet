# Stress workbooks

Real `.xlsx` files built by `npm run stress-workbooks` (`tools/generate-stress-workbooks.ts`).
Each one targets traps found in the audits of 2026-12-04 (`../dreadsheet-audits/repo-audits/`).
`tests/unit/stress-workbooks.test.ts` loads every file through the worker `Session` and asserts
the behavior listed here. Regenerate instead of editing by hand; the bytes are deterministic.

Cached values come from DreadSheet's Excel-parity engine, so the Trust Ledger can verify them.
There are two exceptions. Cells marked stale hold an out-of-date cache on purpose, as Excel
leaves it after a manual-calculation save. Formulas DreadSheet does not evaluate (INDIRECT,
OFFSET, LET, add-ins, DDE) hold the value Excel would show, worked out by the generator.
The generator also recomputes key numbers in plain TypeScript (runway, PMT, IRR roots, tax, totals).
It refuses to write a file when the engine and that arithmetic disagree.

| File | Sheets | Non-empty cells | Formulas |
| --- | --- | --- | --- |
| `01-clean-and-false-positive-traps.xlsx` | 3 | 6,697 | 644 |
| `02-structural-nightmare.xlsx` | 4 | 1,061 | 354 |
| `03-modern-excel-and-parity.xlsx` | 4 | 80 | 19 |
| `04-financial-cliffs-and-guards.xlsx` | 6 | 1,358 | 416 |
| `05-sibling-rows-and-export-honesty.xlsx` | 2 | 30,025 | 12,004 |
| `06-mega-scale-350k.xlsx` | 7 | 350,087 | 20,011 |
| `07-zero-formula-and-all-unsupported.xlsx` | 2 | 1,216 | 4 |
| `07b-zero-formula.xlsx` | 1 | 4,008 | 0 |
| `08-hostile-and-security-suite/` | 13 files | see below | |

## 01 Clean model and false-positive traps

**Sheets:** `Customers` (600 rows), `Plan` (12 months), `Dashboard` (KPIs).

**Traps:**
- These headers name counts and periods, not IDs: "Number of Customers", "Month Number",
  "Week Number", "No. of Dependents", "# of Units".
- "Customer ID" and "Order ID" hold sequential 4- and 5-digit numbers.
- A merged title spans `A1:K1` above the table.
- `Plan` divides by 12 in `$B$1/12` and `INT((A5-1)/12)`; these divisions cannot fail.
- Every real division is guarded: `IF(I4=0,0,(I4-J4)/I4)`, `IF(B4=0,0,B1/B4)`.

**Expected:**
- Structural Scan: 0 loops, 0 merged-cell traps, 0 ID columns missing zeros.
- Trust Ledger: all 644 formulas Matches Excel.
- 5 suggested rules: `Customers!K4`, `K5`, `Dashboard!B3`, `B5`, `B6`. None is on a `/12` formula.
- Audit: every rule holds, so the verdict is "No break found". This is a true negative, not an empty run.

**UI flows:** Scan shows "No structural issues"; audit with no break; the verdict text.

## 02 Structural nightmare

**Sheets:** `Inventory` (two blocks of 57 rows), `Loop`, `Ops`, `Finance`.

**Traps:**
- Circular chains:
  - `Loop!B2:B121`: 120 cells, each reading the next, the last reading the first.
  - A 3-cell loop across sheets: `Ops!B2 -> Finance!B2 -> Ops!B3`.
  - An IF-guarded 2-cell loop: `Ops!B6 = IF(B5>0,B7,0)`.
  - Every loop cell caches what Excel shows (0, and 10 for `Ops!B7`).
- Merged cells inside data rows:
  - `C10:C11` in block 1.
  - `B90:C90` in block 2, below the blank spacer rows 61 and 62 and the section title row 63.
- Title merges that are not traps: `A1:H1` above the header, and `A63:H63` for the section title.
- `SKU` holds text "00418" next to the number 419 every fourth row.

**Expected:**
- Structural Scan: 3 loops.
  - The 120-cell loop shows as a one-line summary with an expandable cell list, never the full chain text.
  - The IF loop is marked "May be intentional (uses IF)".
- 2 merged-cell traps (`C10:C11`, `B90:C90`); the title merges are not reported.
- 1 ID column missing zeros (`Inventory!A`, 29 cells), with blocks after the spacer rows included.
- Loop cells are labeled Differs from Excel with the circular-reference reason.
- No suggested rules. No formula outside the loops can raise an error.

**UI flows:** clicking a loop marks every cell in the grid; the "Intentional" tick; jumping to merged ranges.

## 03 Modern Excel and parity

**Sheets:** `Lookup`, `Unsupported`, `Stale`, `Percents`.

**Traps:**
- These functions are evaluated: `_xlfn.XLOOKUP`, `_xlfn.IFS`, `VLOOKUP(...,FALSE)`, and `SUMIF`.
- `INDIRECT("B1")` and `OFFSET(B1,0,0)`, and the cells that read them (`B3`, `B5`).
- `_xlfn.LET`, the add-in call `_xludf.RISKSCORE`, and `FORECASTX`, which neither Excel's
  function list nor the engine has, while Excel saved a value.
- `SUMM(B1,B6)`, a typo that Excel also shows as `#NAME?`.
- Stale caches: `Stale!B3` caches 30,000 for `B1-B2` = 40,000, and `B4` caches 30% for 40%.
- Percent formats `0.0%`, `0%`, `0.0%;(0.0%)` with negative values and 0.

**Expected:**
- Trust Ledger: 10 Matches Excel, 7 Can't check, 2 Differs.
  - Can't check: `B2`, `B3`, `B4`, `B5`, `B7`, `B8`, `B10`. Their reasons name INDIRECT, OFFSET,
    LET, RISKSCORE, or FORECASTX, and the root cell for dependents.
  - Differs: `Stale!B3` and `B4`.
- No dependent of INDIRECT or OFFSET is Matches Excel.
- The grid shows 12.5%, -3.4%, 50%, -25%, 9.1%, (5.0%), 0.0%.
- Rules: `Lookup!F2`, `F3`, `F8`, `Stale!B4`.
  - `F8` (`F2/F5`) and `Stale!B4` break and their fixes verify.
  - The download is named `.patched.xlsx` because `Stale!B4` differs from Excel (parity warning).

**UI flows:** hatched cells and their reasons; the formula bar showing Excel's and DreadSheet's
value; the parity warning on export.

## 04 Financial cliffs and guards

**Sheets:** `Runway`, `Loan`, `Returns`, `Tax`, `Discount`, `Monthly`.

**Traps:**
- `Cash/MonthlyBurn` with defined names.
- `PMT(B2/12,B3,-B1)` over 360 months, and DSCR `B6/B7`, where B7 reads the payment.
- `IRR(B2:B61)` over 60 monthly flows, root 2.4% per month.
  - Newton's method from 10% does not converge on this series in HyperFormula; DreadSheet's IRR does.
- `IRR(G2:G362)` over 361 flows.
- `NPV(E3,B3:B61)+B2`.
- Progressive tax that charges the whole income at the band it reaches. Take-home drops when
  gross income crosses 50,000.
- Bulk discount from 100 units: the order total drops at 100.
- `Monthly`: 200 rows of `B/12` and `B/4`. These must not use up rule slots.

**Expected:**
- Trust Ledger: all 416 formulas Matches Excel, including both IRRs.
- 8 rules:
  - "No errors" on `Runway!B5`, `Loan!B4`, `Loan!B8`, `Returns!E1`, `Returns!I1`, `Returns!E4`.
  - "Never decreases" on `Tax!B7` (in gross income) and `Discount!B6` (in units).
  - No rule on `Monthly`.
- Audit: 7 rules break (all but NPV).
  - Fixes verify for Runway, PMT, and both IRRs.
  - DSCR (`Loan!B8`) has two causes. The PMT guard removes the payment's `#NUM!`; with it written
    in, the DSCR still breaks when the payment is 0, so a follow-up fix `IF(B7=0,0,B6/B7)` is
    proposed and verified with the PMT fix in place. 5 of the 7 broken rules end up fixed.
  - The tax and discount cliffs show both points of the drop the audit found, shrunk to the smallest
    example (for tax: gross income 15 -> 16, with the band thresholds the audit also varied).
    They have no automatic fix: a cliff is a business decision.
- Download: `.partially-patched.xlsx` (5 of 7). Its re-audit breaks only the two cliff rules.

**UI flows:** "never drops" failures with two points; "No automatic fix" reasons; Verify all with
the follow-up fix; partial export naming.

## 05 Sibling rows and export honesty

**Sheets:** `Ledger` (6 regional blocks of 500 rows, each with a title row and a blank spacer
row), `Summary`.

**Traps:** `Ledger!J = I/G` (margin) in 3,000 rows split into 6 blocks. A fix for row 5 alone
would leave 2,999 copies unguarded.

**Expected:**
- 4 rules (`Ledger!J5`, `J6`, `Summary!B3`, `B4`).
- The audit breaks `J5`, `J6`, and `B4`.
- One fix, `IF(G5=0,0,I5/G5)`, is written into all 3,000 copies, in `Ledger!J5:J3014`, 6 blocks.
  It verifies the first, last, and seeded sample rows and checks all 3,000 for unchanged values.
- Download: `.verified.xlsx`, "Patched 3,000 of 3,000 matching formula cells". The re-audit of
  the downloaded file finds no break. In the written file, row 2,000 and row 2,950 return 0 when
  their revenue is 0.

**UI flows:** Verify all; family coverage text; re-audit of the downloaded file in a new tab.

## 06 Mega scale (350,087 cells)

**Sheets:**
- `FX_Rates`.
- `APAC`, `EMEA`, `AMER`, `LATAM`: 5,000 accounts x 12 months each, with
  `SUM(B:M)/FX_Rates!$B$k` in column N.
- `Raw_Data`: 70,000 values, zero formulas.
- `Consolidation`: cross-sheet totals, shares, `AVERAGE` over all 20,000 N cells.

**Traps:** an FX rate of 0 breaks 5,000 rows at once; the consolidation reads 260,000 cells.

**Expected:**
- Loads under the 500,000-cell limit; every one of the 20,011 formulas Matches Excel.
- 12 rules: "no errors" on `N2` and `N3` of each region, `Consolidation!C2`, `C3`, `B9`, and
  "equals the sum of `B2:B5`" on `Consolidation!B6`. All 12 break in the audit.
- Each region's division gets one family fix covering its 5,000 rows. Each verifies in seconds: it is
  proven on its own row and sampled copies, scoped to what they read.
- The consolidation rules are tested again together once the four regional fixes are in, on the
  session's own engine, and hold. A test there recalculates about 20,000 formulas, so these rules run
  a plan sized to that cost (at least 200 tests), and the result says how many ran.
- Download: `.verified.xlsx`, 12 of 12 rules, "Patched 20,000 of 20,000 matching formula cells".
  Its re-audit in a new session holds for all 12 rules, none stopped at a time limit.
- The grid scrolls the 70,000-cell `Raw_Data` sheet smoothly, because only visible cells are drawn.

**UI flows:** progress during load, audit, and verify with Cancel; tab switching with a 350k-cell
tab open; closing the tab frees its worker.

## 07 Zero formulas and all-unsupported

- `07-zero-formula-and-all-unsupported.xlsx`:
  - `Raw` holds 200 rows of values.
  - Every formula on `Linked` uses INDIRECT or OFFSET, or reads a cell that does.
  - Expected: Trust Ledger shows 4 Can't check and no suggested rules, so the audit says there
    is nothing to test.
  - A rule added on `Linked!B4` is not run. The reason names `Linked!B2` and INDIRECT.
  - Never "No break found".
- `07b-zero-formula.xlsx`:
  - One sheet of 500 x 8 values, no formulas.
  - Expected: the status line says "Nothing to test: 07b-zero-formula.xlsx has no formulas.", and
    Start audit is disabled with the reason "No formulas in this workbook to test".

## 08 Hostile and security suite

| File | What it is | Expected |
| --- | --- | --- |
| `encrypted-password.xlsx` | OLE2 container with `EncryptionInfo`/`EncryptedPackage` | "This workbook is password-protected (encrypted)…" |
| `legacy-xls-renamed.xlsx` | OLE2 with a `Workbook` stream (Excel 97-2003) | "This is an older Excel 97-2003 (.xls) workbook with an .xlsx name…" |
| `xlsb-renamed.xlsx` | zip with `xl/workbook.bin` | "This is an Excel Binary Workbook (.xlsb) with an .xlsx name…" |
| `csv-renamed.xlsx` | CSV text | "This file is plain text (it looks like a CSV or a text export) renamed to .xlsx…" |
| `empty-file.xlsx` | 0 bytes | "This file is empty (0 bytes)…" |
| `empty-zip.xlsx` | zip with no entries | "This file is a zip archive, not a valid Excel .xlsx workbook." |
| `docx-renamed.xlsx` | Word package | "This file is a Word document, not an Excel workbook." |
| `pptx-renamed.xlsx` | PowerPoint package | "This file is a PowerPoint presentation, not an Excel workbook." |
| `truncated.xlsx` | first half of a real workbook | "…Its zip package is damaged or incomplete." |
| `macro-enabled.xlsm` | workbook with `xl/vbaProject.bin` | refused by name before reading: "save a copy as .xlsx" |
| `vba-inside.xlsx` | the same package named `.xlsx` | opens with the banner "This workbook contains macros (VBA). DreadSheet never runs them…" |
| `xss-payloads.xlsx` | sheet `<svg onload=alert(1)>`, cells with `<script>`, `<img onerror>`, `javascript:`, a 5,000-character string | opens; every payload is shown as text and nothing runs |
| `dde-cmd.xlsx` | `cmd\|'/C calc'!A0` and `WEBSERVICE(...)` | DDE cell Can't check with an external-link warning; nothing is executed or fetched |

No hostile file shows library text (jszip, "central directory", `TypeError`) or crashes the tab.
