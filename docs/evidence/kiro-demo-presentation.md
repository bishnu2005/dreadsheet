# DreadSheet: Kiroween Frankenstein demo

## The one-line pitch

**DreadSheet stitches a browser `.xlsx` reader/writer, an Excel-compatible calculation engine, and property-based testing into a private, local test-and-patch loop for real spreadsheets. Kiro supplied the specifications, boundaries, and guardrails that made the stitched system dependable.**

The Frankenstein category is about combining technologies that were not designed as one product. The demo must name the stitched parts every time it shows a user-facing result:

| Part | What it contributes in the demo |
| --- | --- |
| **ExcelJS** | Reads the original `.xlsx`, retains Excel’s saved results for comparison, and writes the verified patch back into a real `.xlsx`. |
| **HyperFormula** | Recalculates formulas in the browser so DreadSheet has a local oracle to compare with Excel’s saved values. |
| **fast-check** | Treats workbook inputs as a test domain, finds failures, and shrinks each one to a smallest reproducible case. |
| **Web Worker** | Runs those engine and fuzzing operations off the UI thread; workbook data stays in the browser. |
| **Kiro** | Drove the build through specs, steering, and hooks. The core is protected from UI and Node dependencies, and property tests cannot be weakened by an agent shortcut. |

This description of the Frankenstein category is based on the Kiroween category statement: [Kiroween: Frankenstein](https://kiroween-2025.devpost.com/). Content was rephrased for compliance with licensing restrictions.

---

## Demo asset

**File:** `fixtures/kiro-demo-excelsheet.xlsx`  
**Size:** 5,027 non-empty cells across `Loan`, `Cashflows`, and `Archive`  
**How to open it:** drop the file on the start page or use Browse files. (Until Phase 1A a production build also served it from `public/fixtures/` for the sample menu; that menu is gone, and the start page's Try Demo button opens `demo/saas-operating-model.xlsx` instead.)

This workbook is deliberately large enough to show sheet switching and virtualized scrolling, while keeping the audit model small and deterministic. The 5,001-cell `Archive` sheet contains only literal values, so it proves grid scale without turning thousands of unrelated cells into fuzz inputs.

### Workbook layout

| Sheet / cell | Meaning | Formula | Why it is in the demo |
| --- | --- | --- | --- |
| `Loan!B1:B3` | Principal, annual rate, term months | inputs | fast-check varies these local inputs. |
| `Loan!B4` | Payment | `PMT(AnnualRate/12,TermMonths,-Principal)` | A term of zero produces `#NUM!`. DreadSheet proposes a precise term guard. |
| `Loan!B5` | Total interest | `Payment*TermMonths-Principal` | Shows dependent formulas survive the patch. |
| `Cashflows!B2:B7` | Project cash flows | inputs | fast-check varies the cash-flow series. |
| `Cashflows!E2` | IRR | `IRR(B2:B7)` | A series with no positive/negative sign change produces `#NUM!`. DreadSheet proposes a sign-change guard. |
| `Archive!A1:A5001` | 5,001 literal archive values | — | A tall sheet for sheet-tab switching and virtualized scroll demonstration; these cells never feed a formula, so they do not become fuzz inputs. |

### Expected live outcome

With the default demo seed `4242` and 10,000 generated scenarios per rule, DreadSheet finds two breaks:

1. **Payment:** `TermMonths = 0` causes `#NUM!`.
2. **IRR:** a generated cash-flow series with no sign change causes `#NUM!`.

The expected targeted formulas are:

```text
IF(TermMonths<=0,0,PMT(AnnualRate/12,TermMonths,-Principal))
IF(AND(MIN(B2:B7)<0,MAX(B2:B7)>0),IFERROR(IRR(B2:B7),0),0)
```

The IRR formula is not a blanket `IFERROR` wrapper. It first checks the business precondition for IRR, then contains only the IRR call’s numerical non-convergence case.

---

## Recording setup

1. Build and deploy the current static export before recording. Do not use the development server in the recording.
2. Keep a local copy of `kiro-demo-excelsheet.xlsx` on the desktop.
3. Open the deployed DreadSheet page in a fresh browser tab. Open DevTools **Network**.
4. Wait until page resources and the Web Worker load, then click **Clear** in Network. Keep DevTools docked at the bottom.
5. Drag the local workbook into DreadSheet. Do **not** load this particular file from the sample menu if the shot must show zero new Network entries: the sample menu deliberately fetches `/fixtures/...` from the same static origin. A local drag-and-drop adds no Network request.
6. Use the default seed **4242**. Do not change it during the demo.
7. Record at a comfortable zoom where the workbook grid, inspector, and Network panel are readable.

**Accurate claim for the Network shot:** “After clearing the panel, opening this local workbook creates zero new Network requests. The workbook is not uploaded.” This is stronger and more precise than claiming that the initial page itself loaded with zero resources.

---

## Timed live script: 2 minutes 40 seconds

### 0:00–0:18 — Problem and Frankenstein thesis

**Screen action**

- Start on the DreadSheet landing screen.
- Network is visible below and has been cleared.
- Point to the local-only language, then to the empty Network panel.

**Say**

> Financial models run loan schedules, project valuations, and cash forecasts, but Excel has no built-in property tests. Teams also cannot send confidential workbooks to a cloud AI service. DreadSheet is our Frankenstein: ExcelJS reads and writes the real `.xlsx`, HyperFormula recalculates it locally, and fast-check turns spreadsheet inputs into thousands of tests. Kiro helped us stitch those parts into one browser-only audit loop.

### 0:18–0:38 — Load the local workbook and show the Trust Ledger

**Screen action**

- Drag `kiro-demo-excelsheet.xlsx` from the desktop into the page.
- Keep Network visible until the workbook opens. Point out that it still has no new entries.
- In the top bar, hover the **Verified** count.
- Click the `Archive` sheet, scroll near the bottom, switch to `Loan`, then back to `Archive` to show the scroll position is retained.
- Select `Loan!B4`, then select `Cashflows!E2`.

**Say**

> I am dropping in a normal Excel file from this machine. No file upload occurs; the cleared Network panel remains empty. This file has 5,027 non-empty cells across three sheets. The Archive tab shows why the grid is windowed: I can move through thousands of rows without placing thousands of cells in the DOM, and each sheet keeps its own scroll position. ExcelJS gives us the workbook and Excel’s saved formula values. HyperFormula independently recomputes each formula in the worker. The Trust Ledger marks a formula Verified only when those two values agree. Here, all three formula cells agree with their saved Excel results before we start testing them.

### 0:38–0:55 — Show the two formulas that will be tested

**Screen action**

- In `Loan`, select `B4` and leave the formula bar visible.
- Switch to `Cashflows`, select `E2` and leave the formula bar visible.
- Open **Logic Rules**.

**Say**

> These are not invented demo buttons. The payment formula calls PMT, and the project formula calls IRR. DreadSheet detects error-prone formula shapes and proposes plain-language safety rules: payment must not show an error, and IRR must not show an error. These are the bridge from Excel formulas to property-based testing.

### 0:55–1:23 — Run the fuzz audit and show minimal triggers

**Screen action**

- Click **Start audit**.
- Open **What breaks it** if it is not already selected.
- Let the shrink replay settle on the first failure.
- Click the payment failure and use its cell jump to highlight `Loan!B4` and its precedent chain.
- Click the IRR failure and jump to `Cashflows!E2`.

**Say**

> Now fast-check runs 10,000 seeded input scenarios for each rule inside the Web Worker. It does not simply make random edits. When it finds a failure, it shrinks the assignment toward the smallest useful counterexample. The first break is exact: a term of zero makes PMT return `#NUM!`. The second is a financial precondition: IRR needs cash flows with both signs. When that sign change disappears, IRR returns `#NUM!`. The red path shows the inputs and formula dependency that produced each break.

### 1:23–1:55 — Explain why this is a Frankenstein workflow, not a generic spreadsheet checker

**Screen action**

- Return to the first failure and pause on the generated values and shrink replay controls.
- Point to the worker/local status in the status bar.

**Say**

> This result needs all of the stitched parts. ExcelJS preserves the real workbook format. HyperFormula makes the local recomputation and dependency graph possible. fast-check searches and minimizes the input space. The Web Worker prevents those tests from freezing the grid. Individually, these tools were never a spreadsheet QA product. Together, they give an analyst a reproducible software-style failing test for an Excel model, without moving the model off the device.

### 1:55–2:20 — Verify both targeted patches

**Screen action**

- Open **Patch & Export**.
- Show the original IRR formula and the proposed guarded formula.
- Briefly show the PMT guard.
- Click **Verify all**. Wait for both receipts to complete.

**Say**

> DreadSheet does not hide every error with a blanket `IFERROR`. For PMT, it guards the zero-term boundary. For IRR, it checks for the required sign change and only contains the numerical IRR call. Verify all is a proof step, not a cosmetic check. It replays the minimized failures, runs fresh seeded cases, and checks that values which already passed remain unchanged. Only a passing verification receipt unlocks export.

### 2:20–2:34 — Export and prove the patch with a fresh audit

**Screen action**

- Click **Download verified .xlsx**.
- Save the resulting `kiro-demo-excelsheet.verified.xlsx` locally.
- Drag that downloaded file back into the app.
- Click **Start audit** and show both rules passing.

**Say**

> The exported file is a real `.xlsx` with cached results and a recalculate-on-open instruction for Excel. I reload the downloaded workbook as a new file and run the same seeded audit again. The two previously failing rules now pass. The patch is verified by re-audit, not asserted by a button label.

### 2:34–2:40 — Kiro evidence and close

**Screen action**

- Switch to the repository view or Kiro IDE.
- Show `.kiro/specs/`, `.kiro/steering/`, `.kiro/hooks/`, then the terminal test output from the validation run.

**Say**

> Kiro was part of the engineering, not a logo on the project. Specs defined the behavior, steering kept the calculation core pure and browser-safe, and hooks protected the property tests from shortcuts. DreadSheet brings that same discipline to the spreadsheet itself: load locally, find a minimal break, verify a targeted fix, and export a workbook an analyst can open tomorrow.

---

## Presenter guardrails

- Say **“Excel’s saved values”**, not “Excel live calculation.” The browser compares saved Excel cache values with a local HyperFormula recomputation.
- Say **“zero new Network requests after the panel is cleared”**, not “the browser made zero requests to load the app.”
- Say **“10,000 seeded scenarios per enabled rule”**, not “10,000 scenarios for the entire workbook.”
- Say **“verified for the audited rules and inputs”**, not “proven correct for every possible Excel behavior.”
- Do not use the unbuilt `85,000-cell` global-budget scene or claim a measured load time. That workbook is not in this repository and has not been validated for this demo.
- Do not add custom bounds during the primary run. The two inferred error rules produce the known PMT and IRR patches.

## Repeatable validation commands

```sh
npm run fixtures
npm run stub
npm run typecheck
npm test
npm run lint
npm run build
```
