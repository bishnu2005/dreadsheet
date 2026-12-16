# DreadSheet architecture

DreadSheet is a static web app: `next build --webpack` writes HTML, CSS, and JavaScript to `out/`, and
nothing runs on a server. A workbook is read, audited, fixed, and written in the browser tab that opened
it. This document describes how the app keeps several large workbooks open at once without freezing the
page or holding on to memory after a tab closes.

```
main thread (React, src/app + src/components)           one Web Worker per workbook tab
┌───────────────────────────────────────────┐          ┌──────────────────────────────────────┐
│ DreadSheetApp: tab bar (tab-state.ts)     │          │ dreadsheet.worker.ts: request queue  │
│  └ WorkbookWorkspace (one per tab)        │ postMsg  │  └ Session (src/worker/session.ts)   │
│     ├ DreadsheetWorkerClient ─────────────┼────────► │     ├ ExcelJS parse, HyperFormula     │
│     ├ WorkbookView (snapshot + overlay)   │ ◄────────┼─────┤ ├ Trust Ledger, scan, rules     │
│     ├ LedgerGrid (windowed rows × cols)   │ transfer │     │ ├ fuzz, verify, export          │
│     └ inspector panels                    │          │     └ src/core (pure engine)          │
└───────────────────────────────────────────┘          └──────────────────────────────────────┘
```

## Pure core boundary

`src/core/` holds the engine: workbook census and parsing (`workbook-census.ts`, `workbook-adapter.ts`,
`workbook-signature.ts`), the Excel-parity HyperFormula setup (`hf-parity.ts`, `hf-functions.ts`), the
Trust Ledger, the Structural Scan, the EARS compiler, the fuzz engine, patch synthesis and
verification, formula families (`patch-family.ts`), and the `.xlsx` exporter. It takes `ArrayBuffer`
and plain objects and returns plain objects.

It must not import React, Next.js, DOM globals (`document`, `File`), or Node's `fs`. Two checks enforce
this: the hook script `scripts/hooks/check-core-boundary.mjs` (before and after every agent write) and
ESLint rules scoped to `src/core/**`. Because of the boundary the same core runs in three places without
change: the Web Worker in the browser, Vitest in Node (`tests/`), and `tsx` tools
(`tools/generate-stress-workbooks.ts`, `tools/run-dreadsheet.ts`).

`src/worker/` adapts the core to a request/response session; `src/components/` never imports ExcelJS,
HyperFormula, or fast-check. `src/worker/protocol.ts` is type-only apart from small constants, so the
main thread can import it without pulling the engine into the page bundle.

## Off-main-thread pipeline

Every workbook tab creates one `DreadsheetWorkerClient` (`src/worker/client.ts`), which creates one
dedicated worker from `dreadsheet.worker.ts`. Webpack emits the worker and its ExcelJS and HyperFormula
chunks as separate same-origin files; they load when the first workbook opens. The editor
(`WorkbookWorkspace`) is a chunk of its own too (`src/components/workspace-chunk.ts`), so the start page
does not load or run it: it loads on hover, focus, or a drag, or when a workbook opens, and a failure
to load is reported on the start page.

- **Requests run one at a time.** The worker chains requests (`LOAD_WORKBOOK`, `COMPILE_RULES`,
  `RUN_FUZZ`, `VERIFY_PATCH`, `KEEP_CHECKING`, `EXPORT_XLSX`, `EXPORT_EDITED`, `SET_CELLS`, `REBASE`,
  `COMPARE`) on a promise queue, so a load or an edit never changes engine state under a running audit.
- **Cancel skips the queue.** `CANCEL_RUN` marks the target request. Audits check it between rules,
  verifications and exports between stages (`isCancelled`), and they yield to the event loop there
  (`yieldControl`) so the cancel message can arrive.
- **Progress streams back.** `FUZZ_PROGRESS` (rules done) and `PROGRESS` (named stages such as
  "Testing the copy of the fix in APAC!N4") reach the request's callback; the status bar shows them.
- **Large payloads are transferred, not copied.** The uploaded bytes go to the worker in the transfer
  list. The loaded workbook comes back as a `WorkbookSnapshot` whose typed arrays are transferred
  (`snapshotTransfer`); edits come back as `CellChanges` typed arrays (`changesTransfer`); exports come
  back as one transferred `ArrayBuffer`.
- **Errors are values.** The session throws `SessionError` with a code (`PARSE_FAILED`,
  `TOO_MANY_CELLS`, `PATCH_NOT_VERIFIED`, `CANCELLED`, ...) and a plain message; the worker posts it as
  `ERROR`, and the client rejects the request's promise with `WorkerRequestError`.

Inside the worker, the expensive parts are scoped. A rule on one cell runs against a HyperFormula
instance built from that cell's precedents only (`scope.ts`) unless the scope holds 90% or more of the
workbook. A rule whose single test is slow (a consolidation total that recalculates 20,000 formulas)
first runs a 16-test pilot; its plan is then sized to the measured cost, never below 200 tests, and the
result says how many tests ran out of how many were planned (`runRule`, `heldReducedText`).

## Multi-workbook isolation

`src/components/tab-state.ts` holds the tab bar as pure transitions (open, new blank tab, select,
close), tested in `tests/unit/workbook-tabs.test.ts`. `DreadSheetApp` renders one `WorkbookWorkspace`
per workbook tab and keeps them all mounted:

- Each workspace owns its client, worker, `Session`, HyperFormula instance, rules, audit results,
  verified fixes, edits, selection, and per-sheet scroll positions. Nothing is shared between tabs, so
  an audit in one tab cannot read or change another tab's workbook (two `Session`s are tested side by
  side in the same test file).
- An inactive workspace renders nothing, so only the visible tab costs DOM nodes; switching back shows
  the same sheet, scroll position, and results.
- A long task keeps running in its own tab while you work in another one: workers run in parallel.
- Request ids are per client, so a reply can only resolve the request of the tab that sent it.

## Sparse storage

A workbook with 500,000 filled cells would cost hundreds of megabytes as one JavaScript object per
cell on the main thread. DreadSheet keeps one copy of the cell objects, in the worker, and gives the
page a compact snapshot instead (`src/worker/snapshot.ts`, read by `src/components/workbook-view.ts`):

- Per sheet, the stored cells only, sorted by row and column, as parallel typed arrays: `rows`
  (`Uint32Array`), `cols` (`Uint16Array`), `kinds` and `flags` (`Uint8Array`), `nums` (`Float64Array`:
  the number, a boolean as 0/1, or an error code index), and `strs`, `formulas`, `fmts` (`Int32Array`
  indexes into one deduplicated string table). Empty cells are not stored.
- Flags carry the input marker, "value comes from DreadSheet", read errors, and the Trust Ledger
  label, so plain `Verified` and `No oracle` cells need no ledger object. Only `Divergent` and
  `Unsupported` entries travel in full, with their reasons.
- `WorkbookView` decodes a cell only when something asks for it (the grid, the formula bar, a panel).
  The first read of a sheet builds a row index (prefix sums over the sorted rows); finding a cell is
  then a binary search inside its row. Row labels and column headers for readable names come from the
  same pass.
- Edits do not touch the snapshot. `withChanges` returns a new view that shares the buffers and adds
  an overlay of typed-into cells and recalculated values, so React sees a new object while the
  buffers stay put. `rebase` (before the next audit or download) rebuilds the snapshot from the file
  plus the edits.

## 2D grid virtualization

`LedgerGrid` mounts only the cells near the viewport, in both directions:

- Rows: the visible rows plus 40 above and below, rounded to blocks of 8 so small scrolls do not
  re-render. Columns: the visible columns plus 6 on each side, found by binary search over column
  offsets (prefix sums of the saved column widths).
- Spacer elements stand in for everything outside the window, so the scrollbars keep the sheet's real
  size and position.
- About 120 rows by 20 columns are mounted at any time, whether the sheet has 50 cells or 70,000
  (`Raw_Data` in `tests/stress-workbooks/06-mega-scale-350k.xlsx`).
- A merged range that intersects the window is drawn once, as one cell spanning its rows and columns
  inside the window, anchored at its top-left corner.
- Each sheet keeps its own scroll position, so switching sheets and tabs does not jump.

## Memory cleanup on tab close

Closing a tab (its `×` button, after an inline confirm when it holds unsaved edits or undownloaded
fixes) removes it from `tab-state`, which unmounts its `WorkbookWorkspace`. The workspace's effect
cleanup calls `client.terminate()`:

1. Every request still in flight is rejected with `CANCELLED` ("The workbook was closed.").
2. `worker.terminate()` ends the worker thread. Its whole heap goes with it: the ExcelJS model, the
   HyperFormula instance (the largest part), scoped copies, the audit, and the proposals.
3. Later requests on that client reject at once; nothing is posted to the dead worker.
4. On the main thread, the snapshot buffers and the view become unreachable with the component and
   are garbage-collected.

The tab to the right of a closed active tab becomes active, as in a browser. Inside one worker, loading
another file replaces the session only after the new file loaded (`Session.load` disposes the old
HyperFormula instance then).

## Audit, verification, and export in the worker

- **Load:** the package is checked before parsing (`workbook-signature.ts` refuses encrypted, `.xls`,
  `.xlsb`, Word, PowerPoint, text, and empty files with plain messages). `zip-limits.ts` then reads the
  zip's central directory (with ZIP64) and refuses a declared expansion over the limits, and counts the
  inflated bytes as every part is streamed, so a zip bomb is stopped before it is unpacked; every later
  read of a part goes through the same counter. `workbook-census.ts` counts sheets and cells from the
  XML, refuses files over the limits, and lists what a download cannot keep (`export-loss.ts`, below).
  ExcelJS parses; HyperFormula is built with the Excel-parity configuration (a half-built instance is
  destroyed when the build throws); every formula's cached value is compared to the engine's (Trust
  Ledger). Then the Structural Scan, the dependency graph, input detection, and suggested rules.
- **Load failures** are classified in `load-failure.ts`: too large to unpack (an expansion limit, or
  an out-of-memory error), damaged packed data, a damaged XML part named in words with the first
  problem found, or a fault in DreadSheet (`INTERNAL`, with a one-line `DS-LOAD-READ` /
  `DS-LOAD-CHECK` diagnostic carrying the contracts version). Library text never reaches the user.
- **Audit:** one seeded fast-check run per rule (seed 4242 in demo mode), shrinking failures and
  recording the shrink path.
- **Verify:** a proposed guard is written into every copy of the formula (same relative formula in a
  column or row, across blank spacer rows and section titles), proven on the failing cell and sampled
  copies, and checked for unchanged values in every copy. A second cause found during verification gets
  a combined guard in the same formula (`refine`), or a guard where it starts when that is a cell the
  formula reads (`prerequisiteFor`, verified first). After a fix verifies, every failing cell it can
  change is tested again with all verified fixes in place; a cell that still breaks gets a follow-up fix.
- **Keep checking (P1-2):** a check the clock stops is reported as a `CutShort` (cell, tests done, tests
  planned), not as a failure. `KEEP_CHECKING` continues the same re-tests from where they stopped, without
  the 15 s stage limit, until `MIN_HELD_RUNS` tests held or one fails; `VERIFY_PATCH` and `RUN_FUZZ` take
  `patient: true` for the same reason. It works in 400 ms slices, so Stop takes effect within a test.
- **Export:** the verified fixes and any edits are written with ExcelJS; the written bytes are loaded
  again and every audited rule is fuzzed again with the audit's seed and runs. The file is named
  `.verified.xlsx`, `.patched.xlsx` (parity warning only), or `.partially-patched.xlsx` from what that
  re-check finds, and it is refused when a rule that held in the audit breaks on the written file.
- **Export honesty (contracts 1.6.0):** ExcelJS rewrites the whole package and drops parts its model
  has no place for. `export-loss.ts` lists them at load as `WorkbookModel.omittedParts` (charts,
  drawing shapes, absolutely anchored pictures, pivot tables and caches, slicers, timelines, threaded
  comments, form controls, the VBA project), with an `EXPORT_OMITS_PARTS` load warning; a test checks
  the list against what an export actually drops. The UI shows "This copy will not include: …" before
  either download and waits for "Download anyway" (`download-gate.ts`, `OmittedParts.tsx`); the
  export receipts carry the same `omittedParts`.
- **Fuzz budget:** `run-budget.ts` holds the process-wide budget. The browser uses `wallClock`: plans
  are sized from a measured pilot and each `fc.check` is cut off by `fc.interruptAfterTimeLimit`.
  Vitest sets `runCount` (`tests/setup/run-budget.ts`): plans are sized from a fixed nominal cost per
  test and no time limit is installed, so test results do not depend on machine speed (Requirement
  11.13 as amended in Phase 0). Whole-workbook suites have Vitest lanes of their own (`heavy`,
  `stress`) with longer timeouts, and they run in parallel with the rest. The property suite keeps
  its own wall-clock limit per property, so it runs first, alone, before the other lanes start.

## Privacy and response headers

The app sends no workbook data anywhere: `src/` calls no network API at all (no `fetch`, XHR,
beacon, WebSocket, or EventSource), there is no analytics or sign-in package, and `vercel.json` sends
a Content-Security-Policy on every route with `connect-src 'none'` (Phase 1A), `form-action 'none'`,
and no third-party host, plus `nosniff`, `Referrer-Policy: no-referrer`, a deny-all
`Permissions-Policy`, and `Cross-Origin-Opener-Policy: same-origin`.
`tests/unit/privacy-claims.test.ts` checks all of this. `node scripts/serve-out.mjs` serves the built
`out/` with the same headers for a local browser check. (`next.config.ts` cannot set headers with
`output: 'export'`; the hosting config does.)

Two consequences of `connect-src 'none'`:

- **Try Demo** (`src/components/demo-workbook.ts`) loads `demo/saas-operating-model.xlsx` through a
  dynamic `import()`. A webpack rule in `next.config.ts` inlines `.xlsx` imports as base64 `data:` URLs,
  so the workbook arrives as a script chunk (allowed by `script-src 'self'`) and is decoded with
  `atob`, never fetched. The chunk loads only when the pointer or focus reaches Try Demo, and the same
  moment starts a spare worker (`prewarmWorker` in `src/worker/client.ts`) so the worker's start-up
  overlaps the click. `tools/generate-demo-workbook.ts` writes the workbook deterministically
  (`npm run demo-workbook`); `tests/unit/demo-workbook.test.ts` checks it.
- **Page links are plain `<a href>`.** A `next/link` `<Link>` fetches the next page's data, which the
  policy blocks; the ESLint rule that asks for `<Link>` is off, and the privacy test fails on any
  `next/link` import. The storefront pages (`/pricing`, `/terms`, `/privacy`, `/refund`, `/verify`) are
  static Server Components; their settings live in `src/components/site/storefront.ts`, the one source
  file allowed to name an `https://` address.

Checkout is a plain link to a Paddle hosted checkout, so no Paddle script loads on a DreadSheet page. The
owner pastes each link into `STOREFRONT.checkout`. `Checkout.tsx` turns a button on only for an `https://`
address on `paddle.io` or `paddle.com`; with no link, or any other address, it stays off and reads
"Checkout opens soon".

## Audit Sign-Off Report

The report is made in three steps, on the main thread, from what the tab already holds:

1. `src/report/report-model.ts` (`buildReport`) turns the snapshot, the audit results, the verified fixes,
   and the download's receipts into an `AuditReport`: plain data, no PDF. The engine versions and the
   number of edits come with `FUZZ_DONE`, so the report describes the audit that ran, not the tab as it is now.
2. `src/report/make-report.ts` loads the renderer with a dynamic `import()` when "Download PDF report" is
   pressed. `pdf-lib` (about 420 KB of script) is in a chunk of its own that neither the start page nor
   the editor loads.
3. `src/report/pdf-report.ts` lays it out with `Writer` (`pdf-writer.ts`). The standard PDF fonts cover
   Latin text only. Text in other scripts is drawn by the browser on a canvas and placed as an image
   (`canvas-glyphs.ts`), so a sheet name in Hindi or Japanese reads as it does on screen.

`tests/unit/sign-off-report.test.ts` makes the PDF for the demo and for the 85k workbook, reads its text
back, and compares the SHA-256 with the files on disk and each receipt with the verification it came from.

## Batch mode

`src/components/batch/batch-runner.ts` audits up to 20 workbooks, two at a time (`BATCH_LANES`), each as
a workbook tab would: load, audit with the suggested rules, verify the fixes. Memory is what could take the
page down, so every file gets a worker of its own that ends when the file is done, a file is read when its
turn comes, and a finished file leaves its report data behind but never its cells. A file that cannot be
opened, or a worker that dies, fails its own row and the batch goes on.

The Batch tab (`BatchTab.tsx`, a lazy chunk) shows the summary table and writes the CSV (`src/core/csv.ts`,
not ExcelJS) and the reports, one by one or as a zip. The CSV quotes every field that needs it and puts an
apostrophe in front of text that a spreadsheet would run as a formula.

## Licence keys

A Pro key is `DREAD1.<payload>.<signature>`: the licence (number, plan, name, dates) as base64url JSON, and
an Ed25519 signature over the text before the last dot. `src/core/licence.ts` checks it against the public
keys in `src/core/licence-public-keys.ts`, with the verifier in `src/core/ed25519.ts`. That verifier is plain
BigInt arithmetic because `crypto.subtle` is missing on a page that is not a secure context; it takes
about 40 ms. Nothing is sent anywhere, so a key works with the connection off and cannot be revoked; a
yearly key stops on its date.

This is an honour system by design: the source is GPL-3.0, and anyone may build it with the check removed.

Keys are made by hand with `tools/licence.ts`, which is not part of the site:

```
npm run licence -- issue --plan founding --name "Name on the order"
npm run licence -- check DREAD1.…
npm run licence -- list
```

The private key and the list of issued licences are in `.dreadsheet` in the owner's home folder, outside
the repository (`--dir` changes it). Whoever has `licence-signing-key.pem` can make working keys, and
nobody can make more of them without it, so it needs a backup that is as private as the original. To change the key, run
`keygen` with a new `--dir` and add the public key it prints to the list, keeping the old one for as long as
licences signed with it should work.

The key is kept in the page's memory (`src/components/pro/licence-store.ts`). It is written to
`localStorage` only when "Remember this key in this browser" is ticked, and "Remove key" deletes it. That
is the only thing DreadSheet can store in the browser.

## Links to other workbooks on export

ExcelJS 4.4 drops `xl/externalLinks/*` and the workbook's `<externalReferences>` when it writes a
package, but keeps every formula and defined name that points through them (`[1]Rates!B2`), so an
export used to point at links it no longer had. `src/core/external-links.ts` reads the links from the
source package before the ExcelJS load, and the exporter puts them back into the written package: the
same parts, part relationships, content types, and list order, with the relationship type and
namespace copied from the source (`tests/unit/external-links.test.ts`).

## Finding links to other workbooks

`src/core/link-finder.ts` (`findExternalLinks`) reads the package XML, not the ExcelJS model, because
ExcelJS drops most of the places a link can hide. It resolves `[N]` through `<externalReferences>` and
reports, per linked file, every formula (shared formulas expanded, equal neighbours merged into a range),
defined name (hidden included), chart, data validation and conditional formatting rule (classic and
`x14`), and the rarer places listed in `KNOWN_LIMITATIONS.md`. Links Excel no longer lists under Edit
Links, such as a leftover part, are reported too. The load sends the report with the workbook; a failure
to read links never fails a load. Read-only: nothing is rewritten, and the other file is never opened.

## Comparing two workbooks

`COMPARE` takes a second file, reads it with the same reader (`readWorkbookContent`, no HyperFormula
instance), and compares it with the open workbook, edits included (`src/core/workbook-diff.ts`):

1. Sheets pair by name, then by how much of their content matches, so a rename is followed.
2. Columns pair by content, then `row-align.ts` aligns rows by row hashes: equal ends, hashes that occur
   once in both, the same with values ignored, and a best-match pass over what is left.
3. Each formula of the first version is rewritten to where its references went (`placedFormula`,
   `renameSheets` in `patch-family.ts`), as Excel does when rows, columns, or sheet names move, and only
   then compared. A shifted copy is not a change; a reference to a deleted row is.
4. The same change down a column is one entry. Defined names are compared the same way.
5. Sheets both versions have that stand in another order are reported as a changed tab order
   (`WorkbookDiff.tabOrder`); a sheet added or removed is not.

## Continuous integration

`.github/workflows/ci.yml` runs on every push and pull request. A guard job
(`scripts/ci/guard-locked.mjs`) fails when `tests/properties/` changes or `.kiro/hook-audit.log` is
committed. It checks what the push added, or the whole branch against `main` when the branch is new or
its last pushed commit was amended away (`tests/unit/guard-locked.test.ts`). Then typecheck, lint,
`npm test`, `npm run test:props`, the hook self-test, and the webpack build run. CI replaces the Kiro
hooks as the gate; `.kiro/specs/` is kept as history and new work is tracked in `docs/ROADMAP.md`.

## Limits and measured cost

Limits live in `src/core/contracts.ts`: 50 MB per file, 50 sheets, 500,000 non-empty cells
(`MAX_FILE_BYTES`, `MAX_SHEETS`, `MAX_CELLS`). They are checked from the package XML before ExcelJS
parses anything.

`tests/stress-workbooks/06-mega-scale-350k.xlsx` (350,087 cells, 20,011 formulas, 7 sheets), measured
in Node 26 on an Apple-silicon laptop with the same `Session` code the worker runs
(`/private/tmp` probe, 2026-12-05):

| Stage | Time | Result |
| --- | --- | --- |
| Load | 2.6 s | 20,011 formulas match Excel |
| Audit (12 suggested rules) | 7.4 s | 12 of 12 break |
| Verify all | 22.3 s | APAC, EMEA, AMER 2.5 s each; LATAM 14.7 s, which includes re-testing the 4 consolidation rules |
| Download | 9.1 s | `06-mega-scale-350k.verified.xlsx`, 12 of 12 rules, 20,000 of 20,000 copies |
| Re-audit of the download (new session) | 37.6 s | 12 of 12 hold; the consolidation rules ran 200 to 421 of 10,000 planned tests |

In that 2026-12-05 run the JS heap held about 350 MB after load (after GC) and rose to about 2.5 GB during
verification. The worker heap in Chrome, production build on a Windows desktop, before and after the
Phase 1B memory work (2026-12-16; peaks over five runs each, taken in turn; held figures from the two of
them with a forced collection after each stage):

| | Before (Phase 1A build) | After |
| --- | --- | --- |
| Peak over load, audit, and Verify all | 798 to 807 MB | 439 to 631 MB |
| Held after load, after a forced collection | 170 MB | 84 MB |
| Held after Verify all, after a forced collection | 251 MB | 125 MB |

The peak follows Chrome's garbage collector, so it moves from run to run on the same build (the old build
also gave one run at 686 MB and, on 2026-12-11, runs at 1,118 to 1,195 MB). The held figures were the same in both runs.

What keeps it down: `src/core/cell-index.ts` is the one per-cell index of a model (typed arrays, about
3 bytes a cell), shared by the fuzz engine, the patch verifier, the rule compiler, and the worker's
precedent graph, which work on cell ids and build key strings only when asked for one; and
`trimDependentLists` (`hf-parity.ts`) cuts HyperFormula's per-cell dependent lists to their length.
