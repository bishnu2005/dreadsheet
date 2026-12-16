# DreadSheet demo script (Kiroween 2026, Frankenstein track)

**Workbook:** [`demo-excelsheet.xlsx`](demo-excelsheet.xlsx)

**Length:** about 2:50. Judges are not required to watch past 3:00.

**Track:** *Frankenstein: "Stitch together a chimera of technologies into one app. Bring together seemingly incompatible elements to build something unexpectedly powerful."*

## The story in one line

Three libraries that were never meant to talk to each other are stitched into one browser app, and Kiro is the lab that held the stitches together:

- **ExcelJS** reads the file.
- **HyperFormula** is a spreadsheet engine.
- **fast-check** is a property-based testing framework built for code, not spreadsheets.

## Frankenstein anatomy (show this on screen as a lower-third or a slide)

| Body part | Technology | What it does in the demo | Where you see it |
|---|---|---|---|
| Skeleton | **ExcelJS** | Opens the real `.xlsx`, and writes the patched one back | Drop the file; "Download verified .xlsx" |
| Brain | **HyperFormula** | Recalculates all 5,009 formulas in the browser and compares each with the value Excel saved | Toolbar: `VERIFIED 5,007 · DIVERGENT 2` |
| Nervous system | **fast-check** | Throws 30,012 test inputs at the rules, then shrinks a failure to the smallest example | "What breaks it" tab |
| Stitches | **Web Worker + one frozen contract** (`src/core/contracts.ts`) | Lets three incompatible data models speak one language, off the main thread | The grid never freezes; files never leave the browser |
| The lab | **Kiro**: specs, steering, hooks | Kept the pure core pure, protected the property tests, and verified every task | `.kiro/` folder at the end |

## What is inside `demo-excelsheet.xlsx`

Every value below was checked on the current build: in the engine, and live in headless Chrome against the static export.

| Sheet | What is planted | What DreadSheet shows |
|---|---|---|
| `Runway` | Cash 1,800,000; revenue 140,000; OpEx 290,000; burn `=OpEx-Revenue`; runway `=Cash/MonthlyBurn` (12.0 months) | Breaks with `#DIV/0!` when revenue catches up with OpEx. Fix: `IF(MonthlyBurn<=0,0,Cash/MonthlyBurn)` |
| `Loan` | `=PMT(AnnualRate/12,TermMonths,-Principal)`, payment 4,891.54 | Breaks with `#NUM!` when the term is 0. Fix: `IF(TermMonths<=0,0,PMT(…))` |
| `Cashflows` | `=IRR(B2:B7)` = 15.1%; NPV | IRR breaks with `#NUM!` when the cash flows never change sign. Fix: a sign-change guard. NPV holds. |
| `Customers` | Customer IDs mixing `"00418"` (text) with `419` (number); a merged Plan cell `C4:C5` inside the table; a title merge outside it | Structural Scan: 1 lost-zeros column, 1 merged cell in a table. The title merge is correctly ignored. |
| `Bonus` | Bonus depends on profit after bonus: an IF-guarded circular reference | Structural Scan: 1 loop, "May be intentional (uses IF)". The two loop cells are labelled Divergent, honestly. |
| `Transactions` | 5,000 sales rows | Scale moment: the file opens in about 0.4 s, and you can scroll to row 5,000 smoothly |

Verified numbers:

- **On open:** 25,081 cells, 5,009 formulas, 6 suggested rules.
- **Audit:** 3 of 6 suggested rules break (4 problems with the custom rule) in about 0.3 s.
- **Fixes and export:** Verify all fixes everything in under 0.5 s, and the export is `demo-excelsheet.verified.xlsx`.
- **Re-audit of the export:** "No break found in 6 rules".
- **Network:** no request carries workbook data; in the verified run a drag-and-drop added no request after the page loaded. **Console:** 0 errors.

## Before you record

1. Deploy the latest `main` to `dreadsheet.vercel.app`. The fixed-cell, "what-if", "Your value" and "Verify all" screens come from the latest commits.
2. Put `demo-excelsheet.xlsx` on the desktop. Delete any old `demo-excelsheet.verified.xlsx` from Downloads.
3. Open the app in Chrome at 1440 × 900 or wider. Open DevTools → **Network**, tick **Preserve log**, and dock it at the bottom.
4. **Do not use "LOAD SAMPLE .XLSX" in this video.** Samples are fetched from the site, so the Network tab would show a request. Drag-and-drop shows a true zero.
5. Open Kiro IDE on the repo with `.kiro/` expanded, and a terminal with the test output ready: `npm test` gives 545 passing; `npm run test:hooks` gives 34 hook cases passing.

## Script

| Time | Screen action (kya click karna hai) | Voiceover (kya bolna hai) |
|---|---|---|
| 0:00 – 0:20 | Landing page, Network tab neeche khula aur khaali. Frankenstein anatomy wali lower-third 3 sec ke liye. | "Finance teams run million-dollar decisions on Excel models that have zero automated tests, and the files are too confidential to upload anywhere. So we built DreadSheet, a Frankenstein: we stitched together three libraries that were never meant to meet. ExcelJS reads the file, HyperFormula is the brain that recalculates it, and fast-check, a testing framework built for code, becomes the nervous system that attacks it. All of it runs inside your browser." |
| 0:20 – 0:40 | Desktop se `demo-excelsheet.xlsx` grid pe drag-and-drop karo. Status bar dikhao ("Opened demo-excelsheet.xlsx · 5,009 formulas…"). Cursor toolbar pe `VERIFIED 5,007 · DIVERGENT 2` pe le jao. Network tab pe point karo: 0. | "I drop in a real workbook: a runway model, a loan, cash flows and five thousand sales rows. Watch the Network tab: nothing leaves the browser. In under half a second ExcelJS has parsed it, and HyperFormula has recalculated all five thousand formulas and checked each one against the value Excel saved. Five thousand and seven match. Two are flagged Divergent, and we'll see why in a second." |
| 0:40 – 1:00 | `01 STRUCTURAL SCAN` already open hai. `Customers!C4:C5` item pe click karo (grid Customers sheet pe jump karega, merged cell red). Phir loop item aur "Customer ID" item pe cursor rakho. | "Before any testing, the Structural Scan reads the workbook's shape. It found a merged cell hiding inside the customer table, which breaks sorting and lookups. It found customer IDs where Excel stripped the leading zeros, so 00418 and 419 would never match in a VLOOKUP. And it found a circular bonus calculation. That loop is why two cells are Divergent: Excel only shows its last iteration, and DreadSheet refuses to pretend otherwise." |
| 1:00 – 1:20 | `02 LOGIC RULES` kholo. Suggested rules dikhao. New rule mein: Output = **RunwayMonths B5**, condition = **not drop below**, value **0** → **ADD RULE**. | "Next, Logic Rules. DreadSheet wrote these rules itself, in plain English, from the formulas: runway, payment and IRR must never show an error. I can add my own business rule too: runway must never drop below zero. These sentences compile into properties that fast-check can attack." |
| 1:20 – 1:45 | Header mein **START AUDIT** dabao. Status: "4 problems found · 3 fixes ready to verify". `03 WHAT BREAKS IT` kholo → **RunwayMonths B5** chip dabao. Grid mein "WHAT-IF" cells aur red `#DIV/0!` dikhao, panel mein *Test value vs Your value* table aur "How the break travels". | "Start audit. fast-check fires thirty thousand test inputs inside a Web Worker, and in about three hundred milliseconds it breaks three formulas. Here is the smallest example: when revenue equals OpEx, burn becomes zero and runway divides by zero. The grid marks these as what-if test values, with my real numbers right next to them, so nobody confuses a test with the file." |
| 1:45 – 2:15 | `04 PATCH & EXPORT` kholo. **Project IRR E2** pe click karo, fixed formula dikhao. **VERIFY ALL (3)** dabao → "FIXED 4 OF 4 PROBLEMS · ALL VERIFIED". **RunwayMonths B5** pe click karo: grid mein green "FIXED 0.0", aur do proofs padho. **DOWNLOAD VERIFIED .XLSX** dabao. | "Now the fix. No lazy IFERROR blanket: for IRR it writes a targeted sign-change guard, and the runway guard covers both of my rules at once. Verify all runs two proofs per fix: the break can no longer happen across ten thousand new tests, and my current numbers stay exactly the same. Then ExcelJS writes the patched workbook, and DreadSheet re-opens its own download and re-audits it before handing it over." |
| 2:15 – 2:30 | Downloads se `demo-excelsheet.verified.xlsx` ko wapas grid pe drop karo → **START AUDIT** → status "No break found in 6 rules." Network tab: still 0. (Time ho to `Transactions` tab pe row 5,000 tak scroll.) | "And the proof: I drop the fixed file back in and audit it. No break found, and the Network tab still shows nothing leaving the browser." |
| 2:30 – 2:50 | Kiro IDE: `.kiro/specs/01-engine-core` (requirements → design → tasks), `.kiro/steering/`, `.kiro/hooks/`. Terminal: 545 tests + 34 hook checks passing. | "Kiro is the lab that made this monster possible. The spec took the engine from requirements to design to tasks. Steering kept each engine's quirks in context only when Kiro touched that code. And hooks guarded the stitches: one keeps the core pure, so the same engine runs in the worker, in tests and on the command line; another forbids weakening a property test, so fix the code, not the property; and every spec task ends with a typecheck and the full test suite. 545 tests and 34 hook checks, all green. DreadSheet: software-grade testing for Excel, stitched together with Kiro." |

## What to say about Kiro (for the write-up and Q&A)

- **Spec-driven development.** `.kiro/specs/01-engine-core/` holds `requirements.md`, `design.md` and `tasks.md`. The frozen contract in `src/core/contracts.ts` came out of the design and is the one language all three libraries speak.
- **Steering, always on.** `product.md`, `tech.md` and `structure.md` hold the product thesis, the build rules (webpack only, static export, GPL-compatible dependencies), and the core boundary.
- **Steering, loaded on file match.** `spreadsheet-engines.md` loads only for `src/core/workbook*`, `xlsx*` and `patch*` (ExcelJS and HyperFormula pitfalls). `fast-check-pbt.md` loads only for `fuzz*`, `ears*` and tests (pinned fast-check v4 APIs: shrink traces, replay paths, time budgets). `design-system.md` loads only for UI files. Each library's knowledge appears exactly when Kiro stitches that part.
- **Hooks:**
  - `core-boundary` blocks React, Next.js, DOM or `fs` inside `src/core/` and rescans after shell commands.
  - `protect-properties` blocks edits to `tests/properties/` unless a human unlocks them.
  - `post-task-verify` runs typecheck plus the test suite after every spec task.
  - `guard-shell` blocks destructive commands.
  - `pre-compact-state` feeds `.kiro/notes/state.md` back in before context compaction.
- **Property-based testing.** 12 fast-check property suites guard the engine itself. The same library is also the product's fuzzing engine, which is the Frankenstein twist.

## Corrections to the earlier draft

| Draft said | Replace with | Why |
|---|---|---|
| "a division by zero in PMT" | "a `#NUM!` in PMT when the term is zero" | PMT fails with `#NUM!`, not a division by zero |
| "Load sample… zero requests" | Drag-and-drop the demo file | The sample button fetches a file, so the Network tab shows one request |
| "After profiling and eliminating quadratic HyperFormula overhead…" | Drop it, or say "opens in under half a second" | Measured here: 0.38 s for this file. The quadratic-overhead claim was not verified. |
| "430 unit, 12 property, 34 hook (over 470)" | "545 tests, including 12 property suites, plus 34 hook checks" | Current `main`: 545 Vitest tests including the 12 property tests, and 34 hook cases |
| "roughly 100 rows in the DOM" | Keep, or say "only the visible rows are drawn" | About 75–120 rows are mounted, depending on the window |

## If something goes wrong while recording

- **Status still says "Auditing":** wait. A cold browser can take a second the first time.
- **Verified file not in Downloads:** Chrome may ask where to save. Use **Upload new .xlsx** to pick it.
- **Re-audit of the fixed file:** your custom "never below 0" rule is not carried over, because rules belong to the session. The 6 suggested rules are re-run, and all pass. Say "the six rules" in the voiceover, as written above.
