# Known limitations

What DreadSheet v1 does not get right, or does not try to. Deliberate scope cuts
are listed in `v2_deferred.md`; this file covers behavior a user might hit.

## Excel parity

- **HyperFormula is not Excel.** The Trust Ledger exists because results can
  differ. A `Verified` label means "matched Excel's cached value for the values
  in this file", not "correct for every input".
- **Unsupported cells.** These are labeled `Unsupported`, load Excel's cached
  value, and are never evaluated:
  - `INDIRECT`, `OFFSET`, `GETPIVOTDATA`, `CUBEVALUE`, `WEBSERVICE`, 3D
    references, structured table references, and external workbook links.
  - Excel functions HyperFormula 3.5 does not have, such as `LET`, `LAMBDA`,
    `XMATCH`, `TEXTBEFORE`, `CONCAT`, and `FORECAST.LINEAR`. The reason names
    the function.
  - Add-in and macro functions (`_xludf.` and `_xll.` in the file).
  - Defined names Excel knew but the file does not define in a form
    DreadSheet can read (the engine returns `#NAME?` where Excel saved a
    normal value).
- **Cells fed by an Unsupported cell are Unsupported too.** `=B2+1` where `B2`
  uses `INDIRECT` is never shown as `Verified`; the reason and the skipped
  rule name `B2`. Such cells cannot be stress-tested, because a test cannot
  change a value that comes from Excel's cache.
- **Modern function prefixes.** Excel stores newer functions with prefixes
  (`_xlfn.XLOOKUP`, `_xlfn._xlws.SORT`). DreadSheet removes them before
  evaluating, so `XLOOKUP`, `IFS`, `TEXTJOIN`, `MAXIFS`, `FILTER`, and the like
  are checked. The workbook keeps the prefixes, so an exported patch still
  opens correctly in Excel.
- **Unknown names stay Divergent.** A call to a function neither Excel nor
  HyperFormula lists (for example an add-in saved without a prefix) is
  compared as is: `#NAME?` against Excel's value gives `Divergent`, with the
  unrecognized name in the reason. Property 3 of the test suite pins this.
- **Long IRR series.** HyperFormula's `IRR` runs Newton's method from a 10%
  guess for at most 50 steps. On long monthly series (60 to 360 cash flows)
  it can fail to converge and return `#NUM!` where Excel found a rate. The
  cell is then `Divergent`, rules on it carry a parity warning, and a "no
  errors" rule on it fails at the file's own values. Not fixed in v1; check
  such IRRs in Excel.
- **Floating point.** HyperFormula smart rounding returns `0.3` for `0.1+0.2`,
  while Excel caches `0.30000000000000004`. Numbers compare with a relative
  tolerance of `1e-9`, so tiny drift is `Verified`, not `Divergent`.
- **No cached value means no oracle.** Files saved by tools that skip cached
  results (some generators, some exports) produce `No oracle` labels.
- **Booleans.** Bare `TRUE`/`FALSE` work through named expressions; a workbook
  that defines its own `TRUE` or `FALSE` name conflicts with them.
- **1900 leap-year bug.** Reproduced on purpose (`DATE(1900,2,29)` = 60).
  Workbooks using the 1904 date system get a visible warning and wrong dates.
- **Wildcards and whole-cell matching** follow Excel defaults (`*`, `?`, `~`).
  Workbooks saved with "match whole cell" off may diverge in lookups.

## Workbook reading

- Only `.xlsx` is read. `.xlsm` files are refused by name with "Save a copy as
  .xlsx"; a macro project found inside an `.xlsx` shows a banner and is never
  run. Password-protected files and `.xls` (both OLE2 files) are refused with
  a plain message, as are zip files without `xl/workbook.xml` (`.docx`,
  `.xlsb`, an empty zip).
- Shared formulas are expanded from the master cell. Array (CSE) formulas are
  read but spill geometry may differ from Excel 365.
- Rich text, hyperlinks, and comments are read as plain text and not audited.
- Conditional formatting, data validation, charts, and images are ignored and
  not preserved on patch export beyond what ExcelJS round-trips.
- Cells that ExcelJS fails to read are recorded with `readError` and skipped.

## Structural scan

- **Lost leading zeros needs evidence.** An ID column is flagged only when it
  shows that zeros were stripped: zero-padded text next to shorter IDs
  (`"00418"` and `419`), numbers shown through a zero-padding format
  (`000000`), or a fixed-width code (ZIP, SKU, UPC) holding numbers shorter
  than its widest value. Count and period headers ("Number of Customers",
  "No. of Dependents", "# of Units", "Month Number") are never ID columns. A
  column whose every ID lost its zeros in the same way, with no padded text
  or format left, is not flagged.
- A data table ends at its first blank row, so findings below blank spacer
  rows are missed.

## Suggested rules

- At most 12 suggested rules per workbook. They go first to one cell of each
  distinct formula (same sheet, same relative formula), "no errors" formulas
  before SUM checks, taking sheets in turn; only then to more rows of the same
  formula. Divisions by a non-zero constant (`/12`, `/100`) get no rule. Add
  rules for other cells in Logic Rules.

## Fuzzing

- **Input ranges are not editable.** Each input is varied from 0 to about
  twice its loaded value (at least 10, or 0.25 for fractions and percents;
  negative inputs get the mirrored range). A rule that passes means no breaking
  example was found inside those ranges in 10,000 tests, so a cliff further
  out (a discount at 100 units for an input of 7) can be missed.
- **Every number a formula reads is an input**, including thresholds and
  rates, so a breaking example can change a constant you consider fixed.
- The rules on one cell vary at most 24 inputs together. A formula over a
  large data range (`SUM(D2:D701)`) reaches hundreds of inputs; the 24 kept
  are the ones a rule names, then the nearest, then cells a formula names
  directly. A break that needs many rows to change at once (a column total
  reaching 0) can be missed.
- **2.5 s per rule.** A rule stops at 2.5 s. On large models (tens of
  thousands of formulas) several rules can stop early; they show "Timed out"
  and count as "couldn't check", never as a pass. Verifying a fix has the
  same limit, so a fix on such a model can fail to verify.
- **Stop is coarse.** Stop takes effect between rules: the rule that is
  running finishes first (up to 2.5 s).

## Patch guards

- `IRR(<range>)` gets a sign-change guard plus `IFERROR` on the IRR call
  alone: Newton-Raphson can fail to converge even when the cash flows change
  sign, and no formula predicts that. A non-converging IRR then shows the
  fallback (0) instead of `#NUM!`. Errors inside the cash-flow range still
  show, since `MIN`/`MAX` return them first.
- An error raised in a cell a formula reads gets no fix on the formula
  itself; fix (and add a rule for) the cell that raises it.

## Patch export

- One file holds every verified patch. Before handing it over, the worker
  loads the written bytes again and fuzzes every audited rule with the audit's
  seed and runs. The file is named:
  - `<name>.verified.xlsx` only when every broken rule has a verified patch of
    its own and passes there, every identical sibling formula of a patched cell
    is patched too, and no broken or patched cell is `Divergent`;
  - `<name>.patched.xlsx` when only a parity warning stands in the way;
  - `<name>.partially-patched.xlsx` otherwise.
- **Identical sibling formulas are counted, not patched.** A fix on `J2` of a
  `=I/G` column leaves `J3:J26` unguarded; the report says "Patched 1 of 25
  matching formula cells" and the file is not named verified. Add a rule per
  row to fix them.
- A rule that passes on the exported file only because another cell was
  patched is listed, but not counted as patched.
- Rules added after the audit are not part of the export check; changing the
  rules or the test ID marks the results out of date and blocks the download
  until the audit runs again.
- ExcelJS rewrites the whole package. Styles, defined names, and formulas
  survive; some Excel-specific parts (slicers, custom XML, some chart
  formatting) may be dropped.
- Exported files set `fullCalcOnLoad`, so Excel recalculates on open and may
  show a "save changes?" prompt on close.

## Environment

- Webpack build only. Turbopack is not supported.
- Checked in desktop Chrome only. Firefox and Safari have not been tested.
  Mobile is not a target.
