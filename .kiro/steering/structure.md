---
inclusion: always
---

# DreadSheet: structure

## Current Verified State

Checkpoint 2026-12-05 (production-hardening pass, branch `feat/production-hardening`):
- Next.js 16.5 static export builds with Webpack into `out/` (`npm run build`).
- `npm run typecheck`, `npm run lint`, `npm test` (28 files, 659 tests, the
  350k stress workbook included), `npm run test:props` (5 files, 12
  properties), `npm run test:hooks` (34 cases), and `npm run stub` pass.
- Contracts at `CONTRACTS_VERSION = "1.5.0"` in `src/core/contracts.ts`.
  Limits: 50 MB, 50 sheets, 500,000 non-empty cells.
- 5 golden fixtures in `fixtures/`; 8 stress workbooks and 13 hostile files
  in `tests/stress-workbooks/`, each with its expected behavior in `INDEX.md`
  and a case in `tests/unit/stress-workbooks.test.ts`.
- Headless Chrome on the production build: start page at 1024, 1280, and
  1440 px; 5 workbooks open at once (the 350k one included), memory freed on
  close; live editing and stale badges; the full flow on the 350k workbook
  (`.verified.xlsx`, 12 of 12 rules, re-audit clean). The run-2 audit
  workbooks were covered in Node only, not in the browser.
- How it fits together: `docs/ARCHITECTURE.md`. Live details: `.kiro/notes/state.md`.

## Folder map

| Path | Contents |
| --- | --- |
| `src/core/` | Pure engine: census and parsing, Excel-parity HyperFormula, Trust Ledger, Structural Scan, EARS compiler, fuzzing, patch synthesis and verification, formula families, `.xlsx` export. |
| `src/core/contracts.ts` | Shared types and limits; changes bump `CONTRACTS_VERSION`. |
| `src/worker/` | One Web Worker per workbook tab: `dreadsheet.worker.ts` (request queue), `session.ts` (the workbook's state and every request), `client.ts` (main-thread side), `protocol.ts` (message types), `snapshot.ts` (compact grid snapshot), plus `graph`, `inputs`, `rules`, `scope`. |
| `src/components/` | React UI: `DreadSheetApp` and `tab-state.ts` (tab bar), `WorkbookWorkspace` (one tab), `LedgerGrid` (windowed grid), `workbook-view.ts` (snapshot reader), `audit-state.ts` (pure UI logic), `inspector/` panels, `landing/` start page. |
| `src/app/` | App Router routes, layout, global CSS. One route: `/`. |
| `tests/properties/` | fast-check property suites. Protected by hook; see tech.md rule 2. |
| `tests/unit/` | Example-based Vitest tests; `support/flow.ts` runs Verify all the way the UI does. |
| `tests/stress-workbooks/` | Generated stress and hostile workbooks with `INDEX.md`. Regenerate with `npm run stress-workbooks`, never hand-edit. |
| `tests/regression-workbooks/` | Workbooks from bug reports, kept byte for byte, each with its expected load result in `INDEX.md`. Never regenerate or edit. |
| `fixtures/` | Golden `.xlsx` files. Regenerate with `npm run fixtures`, never hand-edit. |
| `tools/` | Node-side scripts run with `tsx` (fixture and stress-workbook generators, CLI runner). |
| `scripts/hooks/` | Node scripts invoked by `.kiro/hooks/*.json`. |
| `docs/` | `ARCHITECTURE.md`; `evidence/` for screenshots, receipts, and logs; `demo/` for the demo script. |
| `.kiro/notes/state.md` | Running session state. Updated after every task. |

## Core boundary (hard rule)

`src/core/` must not import or reference:
- `react`, `react-dom`, `next`, or any `next/*` module
- `window`, `document`, `File`, or other DOM globals
- Node `fs` (`fs`, `node:fs`, `fs/promises`)

Core functions take `ArrayBuffer`/`Uint8Array` and plain objects, and return
plain objects. The worker adapts browser types; tools adapt Node types.
Reason: core must run unchanged in the worker, in Vitest, and in `tsx` tools.

Enforced by `scripts/hooks/check-core-boundary.mjs` (PreToolUse and
PostToolUse) and by ESLint rules scoped to `src/core/**`.

## Data flow

`src/components` (one `WorkbookWorkspace` per tab) -> `DreadsheetWorkerClient`
-> `postMessage(WorkerRequest)` -> that tab's worker (`src/worker`) ->
`src/core` -> `WorkerResponse` (large payloads transferred) -> `src/components`.
Each tab has its own worker; closing the tab terminates it.
The main thread never imports ExcelJS or HyperFormula.
Reason: parsing and fuzzing block for seconds and would freeze the UI.

## Naming

- Core modules: `src/core/<area>.ts` with areas `workbook*`, `xlsx*`,
  `patch*`, `fuzz*`, `ears*`, `trust-ledger`, `hf-*` (HyperFormula setup and
  functions), `instant-scan`, `preflight-scanner`, `excel-functions`, `scalar`,
  `sha256`, `clock`, and `contracts`.
- Property tests: `tests/properties/<area>.prop.test.ts`.
- Unit tests: `tests/unit/<area>.test.ts`.
