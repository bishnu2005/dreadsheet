# Known limitations

What DreadSheet v1 does not get right, or does not try to. Deliberate scope cuts
are listed in `v2_deferred.md`; this file covers behavior a user might hit.
How the app is built is in `docs/ARCHITECTURE.md`.

## Size and speed

- **Limits.** Up to 50 MB per file, 50 sheets, and 500,000 non-empty cells
  (`MAX_FILE_BYTES`, `MAX_SHEETS`, `MAX_CELLS` in `src/core/contracts.ts`).
  Larger files are refused before parsing, with the number that was over.
- **Unpacked size.** Before a workbook is unpacked its zip directory is read,
  and the packed data is then counted as it inflates. A file is refused when
  its parts expand past 256 MB in all or 128 MB for one part, when a file of
  more than 16 MB unpacked packs over 250 times tighter, or when it holds over
  20,000 entries (`src/core/zip-limits.ts`). Real workbooks are far inside
  these limits (the 350,087-cell stress workbook unpacks to about 12.8 MB);
  a zip bomb is refused in milliseconds with a message that says so.
- **Large models are slow, not wrong.** On the 350,087-cell stress workbook
  (`tests/stress-workbooks/06-mega-scale-350k.xlsx`) a load takes about 3 s,
  an audit of 12 rules about 7 s, Verify all about 22 s, and the download
  about 9 s, in Node on an Apple-silicon laptop. A browser tab is in the same
  range; the end-to-end report has its numbers.
- **Try Demo.** The demo (19,449 cells, 3,297 formulas, 124 KB) is on screen
  about 0.8 to 0.9 s after the press when the pointer or keyboard focus
  reaches the button at least 150 ms first, because the demo chunk and a
  worker start on hover or focus. A press with no lead time (a script, a
  very quick tap) takes about 1.0 to 1.1 s; most of it is the worker reading
  the workbook (about 0.75 s). Measured in headless Chrome 158 on a Windows
  desktop; slower machines take longer.
- **Memory.** Each open workbook tab has its own worker. In Chrome, a
  350,000-cell workbook peaks at about 440 to 640 MB of worker heap across
  load, audit, Verify all, and Keep checking; the peak depends on when
  Chrome collects garbage, and it holds about 125 MB after that. Comparing
  it with a second file of the same size peaked at 478 MB. Several such tabs
  at once can exceed what the browser allows a page; close tabs you are done
  with (closing a tab ends its worker and frees its memory).
- **Batch mode.** Up to 20 files in one run, two at a time. Each file is audited with its suggested
  rules, the default test ID, and the usual time limits. A check the clock stops is named in the table,
  the CSV, and the report; Keep checking needs the file opened in a tab. A batch writes reports and a summary, not
  fixed workbooks. While it runs, two large workbooks are open at once, so a machine short of memory may
  fail a file; the others go on.

## Audit Sign-Off Report and licence keys

- **The report is a record, not a certificate.** It states what DreadSheet tested and found, with the
  file's SHA-256 so a reader can match it to the workbook. The sign-off block is filled in on screen or by
  hand; DreadSheet adds no digital signature, and a PDF can be edited.
- **Text in other scripts** (Hindi, Arabic, Chinese, emoji) is placed as a picture, so it prints
  correctly but cannot be searched or copied from the PDF.
- **First use needs the site.** The part that writes the PDF loads when the first report is made. After
  that it works with the connection off.
- **Licence keys cannot be revoked.** They are checked offline. A yearly key ends on its date by the
  computer's clock.

## Excel parity

- **HyperFormula is not Excel.** The Trust Ledger exists because results can
  differ. A `Verified` label means "matched Excel's cached value for the values
  in this file", not "correct for every input".
- **Unsupported cells.** These are labeled `Unsupported`, load Excel's cached
  value, and are never evaluated:
  - `INDIRECT`, `OFFSET`, `GETPIVOTDATA`, `CUBEVALUE`, `WEBSERVICE`, DDE links
    (`cmd|'...'!A0`, which also get an external-link warning), 3D references,
    structured table references, and external workbook links.
  - Excel functions HyperFormula 3.5 does not have, such as `LET`, `LAMBDA`,
    `XMATCH`, `TEXTBEFORE`, `CONCAT`, and `FORECAST.LINEAR`. The reason names
    the function.
  - Add-in and macro functions (`_xludf.` and `_xll.` in the file), and calls
    to a function name neither list knows when Excel saved a normal value for
    them (Excel knew the function, so it probably came from an add-in).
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
- **Unknown names without a saved value stay Divergent.** A call to a function
  neither Excel nor HyperFormula lists, where Excel itself saved `#NAME?` or
  nothing usable, is compared as is, with the unrecognized name in the reason.
  Property 3 of the test suite pins this.
- **IRR.** DreadSheet replaces HyperFormula's `IRR`, whose Newton's method from
  a 10% guess fails to converge on long monthly series (60 to 360 flows), with
  its own (`src/core/hf-functions.ts`): Newton's method from the guess, then
  the sign change of NPV nearest the guess when Newton fails. A series with
  several sign changes can have several rates; DreadSheet and Excel may then
  pick different ones, and the cell shows `Divergent`.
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
  run. Password-protected files and `.xls` (both OLE2 files), `.xlsb`, Word
  and PowerPoint files, text renamed to `.xlsx`, empty files, and damaged zips
  are refused with a plain message that says what the file is.
- A file that cannot be read gets a message for its cause: too large to
  unpack in this tab, damaged packed data, or a damaged part named in words
  (for example "the part that holds sheet 2's cells … closes <row> while <c>
  is still open"). Only a fault in DreadSheet itself says so, with a one-line
  `DS-LOAD-…` diagnostic to copy into a report.
- Shared formulas are expanded from the master cell. Array (CSE) formulas are
  read but spill geometry may differ from Excel 365.
- Rich text, hyperlinks, and comments are read as plain text and not audited.
  Text that looks like HTML or script is shown as text and never run.
- Conditional formatting, data validation, charts, and images are ignored by
  the audit. What a download cannot keep is listed at load (see Patch export).
- Cells that ExcelJS fails to read are recorded with `readError` and skipped.

## Editing

- Typing in the grid recalculates every dependent at once, Excel style
  (`=` starts a formula; numbers may carry thousands separators, a currency
  sign, or `%`; a leading apostrophe keeps text). One change writes at most
  20,000 cells (a large paste).
- There is no insert or delete of rows and columns, no moving ranges, and no
  formatting. Edits change values and formulas only.
- A formula an edit recalculated has no Excel value any more, so its Trust
  Ledger label becomes `No oracle` until Excel saves the file again.
- An edit makes the last audit, its fixes, and their verified badges stale;
  the download stays blocked until the audit runs again. "Download edited
  copy" writes the edits without any fix.

## Structural scan

- **Lost leading zeros needs evidence.** An ID column is flagged only when it
  shows that zeros were stripped: zero-padded text next to shorter IDs
  (`"00418"` and `419`), numbers shown through a zero-padding format
  (`000000`), or a fixed-width code (ZIP, SKU, UPC) holding numbers shorter
  than its widest value. Count and period headers ("Number of Customers",
  "No. of Dependents", "# of Units", "Month Number") are never ID columns. A
  column whose every ID lost its zeros in the same way, with no padded text
  or format left, is not flagged.
- A data table continues across up to 3 blank rows and one section title row
  when the rows below have the same layout. A longer gap, or rows of another
  layout, start a new table, so a finding there is reported against that table.

## Links to other workbooks

- The list is read from the file as it was opened; edits made in DreadSheet
  do not change it. DreadSheet never opens or checks the other workbook.
- It covers formulas, defined names (hidden ones too), chart series, titles,
  and whole linked charts, data validation, conditional formatting,
  sparklines, shape text, form controls, tables, and pivot caches. It does
  not cover addresses built as text (`INDIRECT("[Rates.xlsx]...")`),
  `HYPERLINK` targets, or Power Query sources.

## Comparing two workbooks

- Sheets, their tab order, rows, columns, values, formulas, and defined names
  are compared. Formats, charts, column widths, notes, other objects, and
  whether a sheet is hidden are not.
- A sheet that was renamed and also rewritten so that less than about 40%
  of it matches is reported as one sheet removed and one added.
- Where more than 250,000 row pairs are left after matching the rows that are
  the same, the rest are paired in order from the top, so a large rewritten
  block can show more changed cells than a person would mark.
- Columns are matched on sheets of up to 160 columns; wider sheets are
  compared column by column in place.
- At most 5,000 entries are listed per sheet. The rest are counted.
- Saved results are compared as each file saved them. A formula that depends
  on a cell you edited has no saved result until Excel recalculates it, so
  its result is left out of the comparison.

## Suggested rules

- At most 16 suggested rules per workbook. They go first to one cell of each
  distinct formula (same sheet, same relative formula), "no errors" formulas
  before SUM checks, taking sheets in turn; then to a second row of the same
  formula. Divisions by a non-zero constant (`/12`, `/100`) get no rule. Add
  rules for other cells in Logic Rules.
- Up to 3 "never decreases" rules, for outputs that rise with an input at your
  values while a formula they read tests a threshold that input feeds (a tax
  band, a bulk-discount quantity). Index axes (month numbers, years, cohort
  starts) are never the varied input.

## Fuzzing

- **Input ranges are not editable.** A whole-number input is varied from 0 to
  about twice its loaded value (at least 10); a fraction or percent from 0 to
  twice its value (at least 0.25); other numbers in cents up to twice their
  value (at least 10). A negative input is varied from minus to plus that
  bound. A rule that passes means no breaking example was found inside those
  ranges, so a cliff further out (a discount at 100 units for an input of 7)
  can be missed.
- **Every number a formula reads is an input**, including thresholds and
  rates, so a breaking example can change a constant you consider fixed.
- The rules on one cell vary at most 24 inputs together. A formula over a
  large data range (`SUM(D2:D701)`) reaches hundreds of inputs; the 24 kept
  are the ones a rule names, then cells a formula names directly (a lookup
  key), then the nearest. A break that needs many rows to change at once (a
  column total reaching 0) can be missed.
- **Time budget.** A rule gets 4 s for its 10,000 planned tests. A rule whose
  single test is slow (a total that recalculates tens of thousands of
  formulas) runs a plan sized to its measured cost instead, never fewer than
  200 tests, with up to 15 s to finish them. Such a rule holds "in N of 10,000
  planned tests" and says so; it never counts as a full pass silently. On the
  350k stress workbook the consolidation rules hold on 200 to 421 tests.
  Under the test suite (Vitest) the budget is a run count instead of a clock
  (`src/core/run-budget.ts`): plans are sized from a fixed nominal cost per
  test, and no rule is cut short by time, so results do not depend on the
  machine. The browser keeps the time budget above.
- **Keep checking.** When the clock stops a check early, Patch & Export says
  how far it got ("Checked 43 of 10,000 inputs before the time limit") and
  offers Keep checking. That runs on until 200 tests held, the same bar as any
  slow rule, not all 10,000, for at most 10 minutes per check. A fix counts
  only once it reaches that bar. Stop keeps what was already proven.
- **Stop is coarse.** Stop takes effect between rules, and between stages of
  a verification or download: the step that is running finishes first (up to
  about 15 s on a slow rule).

## Automatic fixes

- Fixes cover "never shows an error" rules and rules that keep an output above
  or below a number. A "never decreases" rule (a cliff) has no automatic fix: where
  the drop belongs is a business decision. The audit shows both points of the
  drop it found, shrunk to the smallest example.
- A guard is written into every copy of the formula: the same relative formula
  down a column or along a row, across blank spacer rows and section titles.
  When a copy cannot take it, "Fix only <cell>" guards the one cell and the
  download is named partially patched with the count of unguarded copies.
- When the error starts in a cell the formula reads, the guard goes there
  (a lookup miss is guarded with `IF(ISNA(MATCH(...)),0,...)`), proven against
  that cell's own "no errors" rule.
- A second cause found while verifying (`LN(A/B)`: `B=0`, then `A/B<=0`) is
  added to the same guard, or, when it starts in a cell the formula reads,
  guarded there first; at most 2 such extra steps per verification. A cell
  still broken after a fix verifies gets a follow-up fix (a DSCR whose debt
  service can still be 0 after the payment's guard).
- `IRR(<range>)` gets a sign-change guard plus `IFERROR` on the IRR call
  alone: no formula predicts when a rate search fails, even when the cash
  flows change sign. A rate that cannot be found then shows the fallback (0)
  instead of `#NUM!`. Errors inside the cash-flow range still show, since
  `MIN`/`MAX` return them first.

## Patch export

- One file holds every verified patch. Before handing it over, the worker
  loads the written bytes again and fuzzes every audited rule with the audit's
  seed and runs. The file is named:
  - `<name>.verified.xlsx` only when every broken rule has a verified patch of
    its own and passes there, every copy of a patched formula is patched too,
    and no broken or patched cell is `Divergent`;
  - `<name>.patched.xlsx` when only a parity warning stands in the way;
  - `<name>.partially-patched.xlsx` otherwise.
- A rule that passes on the exported file only because another cell was
  patched is listed, but not counted as patched.
- Rules added after the audit are not part of the export check; changing the
  rules or the test ID marks the results out of date and blocks the download
  until the audit runs again.
- ExcelJS rewrites the whole package. Styles, defined names, formulas,
  cell-anchored pictures, and notes survive. Charts, drawing shapes and text
  boxes, pictures placed outside the cells (absolute anchors), pivot tables
  and their caches, slicers, timelines, threaded comments, form and ActiveX
  controls, and the VBA project are dropped. DreadSheet lists them at load
  (a banner and a load warning), shows "This copy will not include: …" in the
  export panel, and asks for "Download anyway" before any download that
  omits them; the receipt records the same list (`omittedParts`, contracts
  1.6.0). Other parts ExcelJS does not model (custom XML, some chart
  formatting inside kept parts) are not listed.
- Links to other workbooks (`xl/externalLinks/`) are put back after the
  ExcelJS rewrite, with their cached values as saved, so `[1]Rates!B2` still
  names the same file. DreadSheet does not open or refresh the linked files.
- Exported files set `fullCalcOnLoad`, so Excel recalculates on open and may
  show a "save changes?" prompt on close.

## Environment

- Webpack build only. Turbopack is not supported.
- Checked in desktop Chrome (headless, at 1024, 1280, and 1440 px wide; the
  start page and the storefront pages also at 375, 768, and 1920 px).
  Firefox and Safari have not been tested. The start page and the storefront
  pages work on phones; the workbook grid is not designed for them.
- Lighthouse 13.8.0 mobile on the local build: the start page scores 96 to 97
  for Performance in a Chrome that is already running, and 89 to 92 when
  Lighthouse starts its own, because Chrome's graphics process is still
  starting and holds up the first layout. That delay is outside the page (it
  costs the Pricing page the same way). The four storefront pages score 99 in
  a running Chrome.
- The Pricing, Terms, Privacy, and Refund pages are drafts: they show marked
  placeholders until the owner fills in `src/components/site/storefront.ts`
  (seller name, contact email, governing law, PDF report ship date, checkout
  links), and the legal texts need a lawyer's review before launch.
