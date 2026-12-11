# Implementation Plan: 02-loader-and-landing-fixes

## Overview

Finish and test the loader fix (Phase 1), stop at a checkpoint for the user's go-ahead, clean up the start page (Phase 2), then run the Verification_Chain and make two commits (Phase 3). Phase 1 starts from the uncommitted changes already in the working tree; design.md describes them.

Implementation language is TypeScript (strict). Rules that apply to every task:

- Do not edit, skip, or weaken anything under `tests/properties/` (tech.md rule 2). New property checks go in `tests/unit/` with `fc.assert`, seed 4242, and a comment above each naming the requirement it checks.
- Keep the core boundary: no `react`, `next`, `fs`, `window`, `document`, or `File` in core modules.
- Write files with Kiro write tools only. The shell exception the user approved covered only this spec's own documents.
- No new dependencies, no change to `src/core/contracts.ts`, no browser or E2E runs, no dev servers or watchers.
- Commit nothing before task 4.
- Each task ends with `npm run typecheck` and `npm run lint` passing, the tests it names passing, and an update to `.kiro/notes/state.md` (what changed, what was verified, what is next).

## Tasks

- [x] 1. Finish the loader fix (Phase 1)
  - [x] 1.1 Review and complete the core changes
    - Compare the uncommitted diff of `workbook-census.ts`, `workbook-adapter.ts`, `sha256.ts`, and `xlsx-exporter.ts` in `src/core/` with design.md (Components and Interfaces), and fix anything that disagrees
    - In `modelFromWorkbook`, compute `sha256Hex(bytes)` right after the read boundary and before `buildEvaluatedInstance`
    - Wrap every step after `buildEvaluatedInstance` returns so `hf.destroy()` runs before any error leaves `modelFromWorkbook`; keep the `LOAD_STAGES` callbacks in their current order
    - Rewrite the adapter's module comment so its pipeline list matches design.md (Architecture, Load pipeline after the fix)
    - Check once, without committing anything, that the Regression_Workbook loads with `crypto.subtle` hidden (for example with `withoutWebCrypto` from `tests/unit/support/web-crypto.ts` in a `npx tsx` one-off)
    - Run `npx vitest run tests/unit/hostile-files.test.ts tests/unit/workbook-adapter.test.ts tests/unit/workbook-scale.test.ts tests/unit/fixtures.test.ts tests/unit/xlsx-exporter.test.ts tests/unit/export-honesty.test.ts tests/unit/sha256.test.ts`
    - _Requirements: 1.1, 1.3, 1.4, 1.5, 1.6, 1.7, 2.1, 2.2, 2.4, 3.1, 3.2, 3.3, 3.4, 3.5, 3.6, 3.7, 3.8, 3.9, 4.1, 4.2, 4.3, 4.4, 4.5, 5.1_

  - [x] 1.2 Write `tests/unit/workbook-census.test.ts`
    - Build one ExcelJS test workbook with text (shared strings), a number format (styles), a formula on each of two sheets with a cross-sheet reference, a defined name, a merged range, a note, a table, and an image; add a helper that rewrites zip entry names and XML text
    - Variants, each loaded and compared with the original on sheets, cells, cached values, formulas, defined names, counts, warnings, and Trust Ledger labels:
      - a leading "/" on every entry
      - an `XL/` folder with lower-case relationship targets
      - mixed-case part names with matching targets
      - the workbook part moved to `xl/book.xml` and named in `_rels/.rels`
      - the whole `xl/` folder moved to `spreadsheet/` with `main.xml` and `page1.xml`
      - single-quoted attribute values in the workbook and relationship XML
      - the note's comments stored as `xl/comments/comment1.xml` and its VML as `xl/drawings/commentsDrawing1.vml`, with those and the table named by absolute targets (`/xl/comments/comment1.xml`, `/xl/drawings/commentsDrawing1.vml`, `/xl/tables/table1.xml`), as openpyxl writes them, and every other part under its Excel name
    - For each variant, the census count (`countNonEmptyCells`) equals `nonEmptyCellCount`; for the original, `openPackage(...).excelJsPlan` is undefined, and for the openpyxl-style variant it is defined
    - If the openpyxl-style variant is refused, make `excelJsPlan` return a plan whenever ExcelJS 4.4 would not find a part a worksheet links to, as design.md describes, and add a test that no workbook in `fixtures/`, `tests/stress-workbooks/` (the hostile suite included), or `tests/regression-workbooks/` gets a plan
    - Property 1 (25 runs) and Property 2 (50 runs) from design.md, tagged `Feature: 02-loader-and-landing-fixes, Property N`
    - The Regression_Workbook: its SHA-256 is `a7c8957becb31d8237ec23a11a99dbac58d2df001cefb5cbe16f1807655529d4`; loading it gives the sheets `APAC`, `EMEA`, `AMER`, `LATAM`, `FX_Rates`, and `Consolidated_HQ` in order, 84,858 non-empty cells, 4,686 formulas, no warnings, and 4,686 `Verified` labels; without Web Crypto it gives the same model, and `Session.load` succeeds
    - Refusals with name variants: a `.docx` with a leading "/" and upper-case names, an upper-case `.pptx`, an `.xlsb` stored as `XL/Workbook.bin`, an empty zip, and a zip whose `_rels/.rels` names `word/document.xml`, each with its Load_Message and no zip-library text
    - Error attribution: a worksheet part with unclosed XML gives `PARSE_FAILED` with the `unreadableWorkbook` Load_Message; a `crypto.subtle.digest` that rejects once gives `INTERNAL` with the file name and the reason, and no Load_Message
    - Export: `exportEdited` on the mixed-case variant and on the relocated variant, with and without Web Crypto, gives the same bytes both times, and loading the copy shows every sheet, the edited cell changed, and every other cell and defined name unchanged
    - Run `npx vitest run tests/unit/workbook-census.test.ts`; when a check fails because of the code, fix the code in `src/core/`
    - _Requirements: 1.2, 1.3, 1.4, 1.5, 1.6, 1.7, 1.8, 2.3, 3.3, 3.4, 3.8, 4.1, 4.2, 4.4, 5.1, 5.2, 6.1, 6.2, 6.3, 6.4, 6.6_

  - [x] 1.3 Finish the digest and export tests, and record the regression workbook
    - In `tests/unit/sha256.test.ts`, add Property 3 from design.md: for every byte array up to 4 KB, the digest without Web Crypto equals Node's `createHash("sha256")` (200 runs, seed 4242)
    - In `tests/unit/xlsx-exporter.test.ts`, add a case that verifies a patch on `saas-runway.xlsx` and exports it with and without Web Crypto, using the file's existing helpers, and checks that the bytes and receipts are equal
    - Time `sha256Hex` without Web Crypto on the Regression_Workbook and on a 50 MB buffer (`MAX_FILE_BYTES`), and record the times in the State_Log; tests do not assert times
    - Write `tests/regression-workbooks/INDEX.md` as described in design.md
    - Add the `tests/regression-workbooks/` row to the folder map in `.kiro/steering/structure.md`
    - Run `npx vitest run tests/unit/sha256.test.ts tests/unit/xlsx-exporter.test.ts`
    - _Requirements: 2.1, 2.2, 5.3, 6.5, 6.7_

- [x] 2. Checkpoint - Phase 1 is green, then stop for the user's go-ahead
  - Run `npm run typecheck`, `npm run lint`, and `npm test` over every test file; all must pass
  - Confirm `git diff --stat -- tests/properties` is empty
  - Update the State_Log with the Phase 1 summary: the root cause, what changed, the test counts, and the digest times
  - Ensure all tests pass, ask the user if questions arise.
  - Phase 2 starts only after the user's go-ahead
  - _Requirements: 6.8, 11.1, 11.3, 11.8_

- [x] 3. Clean up the start page (Phase 2) — closed, superseded by ROADMAP Phase 1A (P2-1 to P2-6, P1-5)
  - Closed on 10 December 2026 (ROADMAP P2-8). The Phase 1A redesign replaced this task's plan, so the points below were settled differently:
    - header links: removed instead of renamed; the top bar shows only the wordmark (P2-1)
    - headline: two lines, "Find where your spreadsheet breaks." and "Fix every copy of the formula.", highlight kept on "breaks" (P2-5)
    - Badge_Row: replaced by one privacy line (P2-5); the `Lock` import is gone
    - "Jump to a feature" links: removed (P2-5)
    - sample menu and "Try it on" buttons: removed for one Try Demo button (P2-3, P2-4); the drop hint became a dashed drop zone with a window-level drop guard (P1-5)
    - `tests/unit/landing.test.ts` was rewritten for the redesign; it passes
  - Original plan, kept for the record:
  - In `src/components/landing/Landing.tsx`, follow design.md (Landing.tsx):
    - add `nav` to `Feature` with `Scan`, `Parity`, `Stress Test`, `Auto-Patch`, and `Scale`, and show it in the header links with `whitespace-nowrap`
    - make the headline "Find where your spreadsheet breaks." and keep the highlight on "breaks"
    - use the new subtitle
    - make the Badge_Row the two badges, with each one kept on one line, and remove the "Nothing is uploaded" badge and the unused `Lock` import
    - remove the "Jump to a feature" links
  - Leave the Feature_Sections, demos, Upload button, sample menu, drop hint, alert, illustration, and footer unchanged
  - Update `tests/unit/landing.test.ts` as described in design.md (Testing Strategy), keeping the existing cases
  - Run `npx vitest run tests/unit/landing.test.ts`
  - _Requirements: 7.1, 7.2, 7.3, 8.1, 8.2, 8.3, 9.1, 9.2, 9.3, 9.4, 9.5, 10.1, 10.2, 10.3_

- [ ] 4. Final verification and commits (Phase 3) — verification done in Phase 1A; commits open
  - Updated on 10 December 2026 (ROADMAP P2-8). The Verification_Chain ran as part of the Phase 1A Done Gate (results in `.kiro/notes/state.md`). The commits below are not made: this working copy has no git repository, and nothing is committed or pushed without the owner's approval. The commit grouping below is out of date (Phase 0 and Phase 1A changed the same files); the owner decides how to commit when the copy is back in a repository.
  - Original plan, kept for the record:
  - Run the Verification_Chain: `npm run typecheck && npm run lint && npm test && npm run test:props && npm run test:hooks && npm run build`. Every step must exit 0. If a step fails, fix the code and run the chain again; never change files under `tests/properties/`
  - Confirm that the branch is `feat/production-hardening`, that `main` is still at `b2d0532`, and that `git diff --stat -- tests/properties` is empty
  - Update the State_Log with the Phase 2 changes and the Verification_Chain results before committing
  - Commit 1: stage by name the four core modules (`sha256.ts`, `workbook-adapter.ts`, `workbook-census.ts`, and `xlsx-exporter.ts` in `src/core/`), `tests/unit/workbook-census.test.ts`, `tests/unit/sha256.test.ts`, `tests/unit/support/web-crypto.ts`, `tests/unit/xlsx-exporter.test.ts`, `tests/regression-workbooks/`, `.kiro/steering/structure.md`, and `.kiro/specs/02-loader-and-landing-fixes/`. Commit with the message `fix(core): open valid .xlsx files with any part names and without Web Crypto [02-loader-and-landing-fixes 1]`
  - Commit 2: stage by name `src/components/landing/Landing.tsx`, `tests/unit/landing.test.ts`, and `.kiro/notes/state.md`, plus `AGENTS.md` if the build rewrote its Next.js block (AGENTS.md asks for that change to be committed). Commit with the message `fix(ui): plain header links, a shorter headline, and one badge row on the start page [02-loader-and-landing-fixes 3]`
  - Never use `git add -A` or `git add .`, never stage `.kiro/hook-audit.log`, never amend, and push nothing
  - Print `git log -n 4 --oneline` and `git status --short`, then stop
  - _Requirements: 11.2, 11.3, 11.4, 11.5, 11.6, 11.7, 11.8_

## Notes

- Tasks run one at a time in the order above, because they share `src/core/` and the State_Log.
- After task 2 the orchestrator stops and reports to the user (Requirement 11.1).
- The task tracker marks task 4 done after its commits, so this spec's `tasks.md` and `tasks.meta.json` can show as modified afterward (Requirement 11.7).
- Each task lists the requirement clauses it covers; design.md maps the properties to requirements.

## Task Dependency Graph

```json
{
  "waves": [
    { "id": 0, "tasks": ["1.1"] },
    { "id": 1, "tasks": ["1.2"] },
    { "id": 2, "tasks": ["1.3"] },
    { "id": 3, "tasks": ["2"] },
    { "id": 4, "tasks": ["3"] },
    { "id": 5, "tasks": ["4"] }
  ]
}
```
