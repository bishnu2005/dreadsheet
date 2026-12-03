---
inclusion: always
---

# DreadSheet: structure

## Current Verified State

Checkpoint 2026-12-03 (foundation session):
- Next.js 16.5 static export builds with Webpack into `out/`.
- `npm run typecheck`, `npm test` (fixture checks), `npm run lint` pass.
- Contracts frozen at `CONTRACTS_VERSION = "1.0.0"` in `src/core/contracts.ts`.
- 4 golden fixtures generated and round-trip verified in `fixtures/`.
- Hook scripts pass `npm run test:hooks` (34 cases).
- No engine, worker, fuzz, or UI code yet. `tests/properties/` is empty.
- Live details: `.kiro/notes/state.md`.

## Folder map

| Path | Contents |
| --- | --- |
| `src/core/` | Pure engine: workbook parsing, Trust Ledger, EARS parser, fuzzing, patching. |
| `src/core/contracts.ts` | Frozen shared types and limits. |
| `src/worker/` | Web Worker entry. Owns ExcelJS + HyperFormula instances, speaks `WorkerRequest`/`WorkerResponse`. |
| `src/components/` | React UI components (ledger grid, rule editor, shrink replay). |
| `src/app/` | App Router routes, layout, global CSS. One route: `/`. |
| `tests/properties/` | fast-check property suites. Protected by hook; see tech.md rule 2. |
| `tests/unit/` | Example-based Vitest tests. |
| `fixtures/` | Golden `.xlsx` files. Regenerate with `npm run fixtures`, never hand-edit. |
| `tools/` | Node-side scripts run with `tsx` (fixture generator, CLI runner). |
| `scripts/hooks/` | Node scripts invoked by `.kiro/hooks/*.json`. |
| `docs/evidence/` | Screenshots, receipts, and logs for the submission. |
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

`src/app` -> `postMessage(WorkerRequest)` -> `src/worker` -> `src/core`
-> `WorkerResponse` -> `src/components`.
The main thread never imports ExcelJS or HyperFormula.
Reason: parsing and fuzzing block for seconds and would freeze the UI.

## Naming

- Core modules: `src/core/<area>.ts` with areas `workbook*`, `xlsx*`,
  `patch*`, `fuzz*`, `ears*`, `ledger*`. Spec-scoped steering matches these.
- Property tests: `tests/properties/<area>.prop.test.ts`.
