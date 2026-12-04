# Known limitations

What DreadSheet v1 does not get right, or does not try to. Deliberate scope cuts
are listed in `v2_deferred.md`; this file covers behavior a user might hit.

## Excel parity

- **HyperFormula is not Excel.** The Trust Ledger exists because results can
  differ. A `Verified` label means "matched Excel's cached value for the values
  in this file", not "correct for every input".
- **Unsupported functions.** `INDIRECT`, `OFFSET`, `GETPIVOTDATA`, cube
  functions, and `WEBSERVICE` are labeled `Unsupported` and never evaluated.
  HyperFormula 3.5 has no `INDIRECT` at all. Cells that depend on an
  unsupported cell inherit uncertainty and cannot be fuzzed.
- **Floating point.** HyperFormula smart rounding returns `0.3` for `0.1+0.2`,
  while Excel caches `0.30000000000000004`. Numbers compare with a relative
  tolerance of `1e-9`, so tiny drift is `Verified`, not `Divergent`.
- **No cached value means no oracle.** Files saved by tools that skip cached
  results (some generators, some exports) produce `No oracle` labels.
- **Booleans.** Bare `TRUE`/`FALSE` work through named expressions; a workbook
  that defines its own `TRUE` or `FALSE` name conflicts with them.
- **1900 leap-year bug.** Reproduced on purpose (`DATE(1900,2,29)` = 60).
  Workbooks using the 1904 date system get a warning and wrong dates.
- **Wildcards and whole-cell matching** follow Excel defaults (`*`, `?`, `~`).
  Workbooks saved with "match whole cell" off may diverge in lookups.

## Workbook reading

- Shared formulas are expanded from the master cell. Array (CSE) formulas are
  read but spill geometry may differ from Excel 365.
- Rich text, hyperlinks, and comments are read as plain text and not audited.
- Conditional formatting, data validation, charts, and images are ignored and
  not preserved on patch export beyond what ExcelJS round-trips.
- Cells that ExcelJS fails to read are recorded with `readError` and skipped.

## Patch guards

- `IRR(<range>)` gets a sign-change guard plus `IFERROR` on the IRR call
  alone: Newton-Raphson can fail to converge even when the cash flows change
  sign, and no formula predicts that. A non-converging IRR then shows the
  fallback (0) instead of `#NUM!`. Errors inside the cash-flow range still
  show, since `MIN`/`MAX` return them first.

## Patch export

- One file holds every verified patch. Before handing it over, the worker
  loads the written bytes again and fuzzes every audited rule with the audit's
  seed and runs. `<name>.verified.xlsx` means every broken rule passes there;
  `<name>.partially-patched.xlsx` means at least one still breaks or has no
  verified patch. Rules added after the audit are not part of that check.
- ExcelJS rewrites the whole package. Styles, defined names, and formulas
  survive; some Excel-specific parts (slicers, custom XML, some chart
  formatting) may be dropped.
- Exported files set `fullCalcOnLoad`, so Excel recalculates on open and may
  show a "save changes?" prompt on close.

## Fuzzing

- Inputs are bounded by the domains the analyst sets. A rule that passes means
  no counterexample was found inside those bounds in the run budget.
- Runs are interrupted at the time limit; an interrupted run that found
  nothing is reported as interrupted, not as passed.
- The rules on one cell fuzz at most 24 inputs together. A formula over a large
  data range (`SUM(D2:D701)`) reaches hundreds of inputs; the 24 kept are the
  ones a rule names, then the nearest, then cells a formula names directly.
  A break that needs many rows to change at once (a column total reaching 0)
  can be missed.
- Each run recalculates every range the changed inputs sit in. A rule over a
  4,000-row total on a 40,000-cell workbook needs about 2.5 s for 10,000 runs
  and can hit the time limit (shown as "Timed out").

## Environment

- Webpack build only. Turbopack is not supported.
- Tested on current desktop Chromium, Firefox, and Safari. Mobile is not a
  target.
