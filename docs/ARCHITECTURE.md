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
chunks as separate same-origin files; they load when the first workbook opens.

- **Requests run one at a time.** The worker chains requests (`LOAD_WORKBOOK`, `COMPILE_RULES`,
  `RUN_FUZZ`, `VERIFY_PATCH`, `EXPORT_XLSX`, `EXPORT_EDITED`, `SET_CELLS`, `REBASE`) on a promise
  queue, so a load or an edit never changes engine state under a running audit.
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
  `.xlsb`, Word, PowerPoint, text, and empty files with plain messages; `workbook-census.ts` counts
  sheets and cells from the XML and refuses files over the limits). ExcelJS parses; HyperFormula is
  built with the Excel-parity configuration; every formula's cached value is compared to the engine's
  (Trust Ledger). Then the Structural Scan, the dependency graph, input detection, and suggested rules.
- **Audit:** one seeded fast-check run per rule (seed 4242 in demo mode), shrinking failures and
  recording the shrink path.
- **Verify:** a proposed guard is written into every copy of the formula (same relative formula in a
  column or row, across blank spacer rows and section titles), proven on the failing cell and sampled
  copies, and checked for unchanged values in every copy. A second cause found during verification gets
  a combined guard in the same formula (`refine`), or a guard where it starts when that is a cell the
  formula reads (`prerequisiteFor`, verified first). After a fix verifies, every failing cell it can
  change is tested again with all verified fixes in place; a cell that still breaks gets a follow-up fix.
- **Export:** the verified fixes and any edits are written with ExcelJS; the written bytes are loaded
  again and every audited rule is fuzzed again with the audit's seed and runs. The file is named
  `.verified.xlsx`, `.patched.xlsx` (parity warning only), or `.partially-patched.xlsx` from what that
  re-check finds, and it is refused when a rule that held in the audit breaks on the written file.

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

The JS heap held about 350 MB after load (after GC) and rose to about 2.5 GB of allocated heap during
verification; peak resident memory was 2.5 GB. Browser numbers for the same file, including the heap
before and after closing its tab, are in the end-to-end report.
