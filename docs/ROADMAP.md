# DreadSheet roadmap

The single place where new work is tracked. `.kiro/specs/` stays as history; Kiro hooks are replaced by
GitHub Actions CI (`.github/workflows/ci.yml`). Each phase ends at a Done Gate and waits for the owner's
explicit go-ahead before the next phase starts.

Starting point: `main` at `d5c4660` (it already merged `feat/production-hardening` at `7e770a6`).

## Binding constraints (all phases)

- **Stack:** Next.js 16.5 App Router (`output: 'export'`), Webpack only (never Turbopack), TypeScript
  strict with no `any`, Tailwind v4, `exceljs@4.4.0` (pinned), `hyperformula` (`gpl-v3` key, GPL-3.0-only
  licence), `fast-check` v4, Vitest, npm.
- **Pure core:** `src/core/` never imports React, Next, or `fs`, and never touches `window`, `document`,
  or `File`.
- **Locked files:** never edit or weaken `tests/properties/`. Never hand-edit generated workbooks in
  `fixtures/` or `tests/stress-workbooks/`. Keep `tests/regression-workbooks/` byte for byte.
- **No dangling processes:** no dev servers or watchers left running in agent shells.
- **Design system:** paper and ink, hard shadows, red only for failures, no gradients, no pill buttons.
- **Git:** never track `.kiro/hook-audit.log`. Never push to `main` without explicit approval.

## Approved governance changes

1. `CONTRACTS_VERSION` goes from `1.5.0` to `1.6.0` to add the export-loss warning codes (P0-1).
2. Requirement 11.13: fuzz runs under test are bounded by run count, not wall-clock time (P1-1). The UI
   keeps its time budgets; `tests/properties/` stays untouched.
3. GitHub Actions CI (P1-4) replaces the Kiro hooks. `.kiro/specs/` remains as history; new work is
   tracked here.
4. `.kiro/hook-audit.log` is never tracked. Nothing is pushed to `main` without explicit approval.

---

## Phase 0: Fix and stabilize

Status is updated as each item lands. The Done Gate evidence is in `.kiro/notes/state.md` and in the
Phase 0 report.

| ID | Item | Status |
| --- | --- | --- |
| P0-1 | Export lists every part it cannot keep and needs "Download anyway" | Done |
| P0-2 | Zip decompression-bomb caps (declared sizes, ratio, running byte counter) | Done |
| P0-3 | Load errors split into FILE_TOO_LARGE, PARSE_FAILED, and INTERNAL | Done |
| P0-4 | Redo applies the redone edit and keeps Undo correct | Done |
| P0-5 | No "zero network" / "No network" claims | Done |
| P0-6 | `vercel.json` security headers and CSP | Done |
| P1-1 | Test fuzz runs bounded by run count; heavy suites in their own lanes | Deterministic: done. Runtime target not met (see P1-1) |
| P1-3 | `buildParityInstance` destroys its instance on error | Done |
| P1-4 | GitHub Actions CI | Done. Runs on GitHub since 2026-12-11 and passed on `feat/phase-1b` at `b6d869c`; the guard now also handles a branch whose pushed commit was amended |
| P2-7 | `.kiro/hook-audit.log` untracked and ignored | Done |
| P1-6 | Branch/remote sync check (only with `.git`) | Done after Phase 0, once `.git` was in place (2026-12-11) |

### P0-1 Export silently drops charts, drawings, images, pivots, comments, controls, VBA

- **Where:** `src/worker/session.ts` (`exportXlsx`), the part inventory in `src/core/workbook-census.ts`,
  warning codes in `src/core/contracts.ts` (`CONTRACTS_VERSION` to `1.6.0`).
- **Fix:** at load, inventory every OOXML part the ExcelJS rewrite cannot keep: charts, drawings, images,
  pivot tables and their caches, slicers and timelines, threaded comments, form controls, and the VBA
  project. The export panel shows "This copy will not include: …" before the download and needs an
  explicit "Download anyway" whenever parts will be left out. The Trust Ledger and the export receipt
  record the same list.
- **Done when:** a workbook with 1 chart lists "1 chart" and needs "Download anyway"; a plain workbook
  shows no list; unit and integration tests cover the inventory and the export honesty.

### P0-2 Zip decompression-bomb protection

- **Where:** `src/core/workbook-census.ts` (part reads and the cell count).
- **Fix:** before inflating, sum the declared uncompressed sizes from the zip central directory and enforce
  caps on the total, on each part, and on the compression ratio. Headers can lie, so inflation also runs
  with a byte counter that stops as soon as a cap is passed. The result is the existing `FILE_TOO_LARGE`
  code with the expanded size.
- **Done when:** decompression bombs generated in memory by the tests (about 307 KB and 2.6 MB compressed;
  never committed) are refused in under 1 s with the heap under 200 MB; the 85k regression workbook and
  the 350k stress workbook still open.

### P0-3 The catch-all load error blames the file for DreadSheet's own failures

- **Where:** `src/core/workbook-adapter.ts` (the ExcelJS parse step).
- **Fix:** three classes: allocation failures and `RangeError` give `FILE_TOO_LARGE`; recognizable zip or
  XML damage gives `PARSE_FAILED` with a plain reason; anything else gives `INTERNAL`, saying DreadSheet
  failed (not the file), with a copyable diagnostic string.
- **Done when:** each class has a unit test; with `crypto.subtle` removed,
  `tests/regression-workbooks/05-global-budget-85k.partially-patched.xlsx` and an ExcelJS-saved file
  still open.

### P0-4 Redo does nothing and corrupts the next Undo

- **Where:** `src/components/WorkbookWorkspace.tsx` (Redo applied `last.previous`; the redo branch pushed
  an inverted entry onto the undo stack).
- **Done when:** Edit, Undo, Redo restores the edited value for single-cell edits and multi-cell pastes;
  Cmd+Shift+Z, Ctrl+Y, and the toolbar Redo button work; a new edit clears the redo stack; Undo after
  Redo works. Automated tests cover each.

### P0-5 Inaccurate "zero network" / "No network" claims

- **Where:** `src/components/landing/Landing.tsx`, `src/components/landing/demos.tsx`,
  `src/components/StatusBar.tsx`, and any other occurrence.
- **Fix:** opening a workbook loads same-origin script chunks, so the copy says what is literally true:
  "Your files never leave this browser. No uploads, no accounts, no analytics." with a short "Check it
  yourself: DevTools → Network" note.
- **Done when:** no "zero network" or "No network" remains in UI copy, and every privacy claim is backed
  by the CSP or a test.

### P0-6 Production security headers and CSP

- **Where:** new `vercel.json`.
- **Headers on every route:**
  - `Content-Security-Policy: default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self'
    'unsafe-inline'; img-src 'self' data: blob:; font-src 'self' data:; worker-src 'self'; object-src
    'none'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'; connect-src 'self'`
    (tightened to `connect-src 'none'` in Phase 1 once the sample `fetch` is gone; done in Phase 1A)
  - `X-Content-Type-Options: nosniff`
  - `Referrer-Policy: no-referrer`
  - a restrictive `Permissions-Policy`
  - `Cross-Origin-Opener-Policy: same-origin`
- **Done when:** the static `out/` served with these headers runs the full flow (sample, open, audit,
  Verify all, download, 3 tabs) with 0 CSP violations.

### P1-1 Deterministic test suite under CPU load

- **Where:** `src/core/fuzz-engine.ts` (time limits and the `interruptAfterTimeLimit` plugin) and
  `vitest.config.mts`.
- **Fix:** in test mode, fuzz runs are bounded by run count instead of wall-clock time (the interactive UI
  keeps its wall-clock budgets). Heavy suites move into their own Vitest projects with explicit timeouts.
  `tests/properties/` is untouched.
- **Done when:** `npm test` passes 3 times in a row and quiet-machine runtime grows by at most 10%.
- **As built (Phase 0):**
  - Run-count budget: `src/core/run-budget.ts`, set by `tests/setup/run-budget.ts`.
  - The heavy suites have Vitest lanes of their own (`heavy`, `stress`) with explicit timeouts, but they
    run in parallel with the other lanes rather than serially. A `fileParallelism: false` lane is moved by
    Vitest into a sequential phase after everything else: about 500 s per run instead of about 340 s,
    with the same results.
  - The locked property tests keep their own 10 s wall-clock limit per property. In parallel with the
    stress lanes, P12 (200 real `.xlsx` round trips) once stopped at 195 runs, so the `properties`
    project now runs first in a Vitest sequence group of its own, and the other lanes start after it.
  - The 06 mega-scale flow moved to `tests/unit/stress-06-mega-scale.test.ts`. Its wall-clock assertions
    are now runaway guards: 180 s per Verify and 900 s for the flow.
  - Result: 3 consecutive passes (362.36 s, 364.58 s, 362.79 s). On the 16-CPU Windows workstation the
    196.46 s baseline grew by about 85%, so the runtime target is **not met**. The extra time is real
    compute: under run count, the 06 workbook's big consolidation rules run their full planned tests
    (about 330 s for the 06 flow alone), where the wall-clock budget used to cut them short. The
    owner's options are listed in the Phase 0 report.

### P1-3 HyperFormula instance leak on error paths

- **Where:** `src/core/hf-parity.ts` (`buildParityInstance`).
- **Fix:** catch, call `instance.destroy()`, rethrow.
- **Done when:** a unit test shows 50 failing builds (a rejected defined name) call `destroy()` 50 times.

### P1-4 GitHub Actions CI replacing the Kiro hooks

- **Where:** new `.github/workflows/ci.yml`.
- **Fix:** on every pull request and push: `npm run typecheck`, `npm run lint`, `npm test`,
  `npm run test:props`, `npm run build`. A guard step fails CI when `tests/properties/` or
  `.kiro/hook-audit.log` is modified or committed.

### P2-7 Stop tracking `.kiro/hook-audit.log`

- **Where:** `.gitignore` (the rule goes after the `.kiro/**` negation so it wins); delete the file from the
  working tree, and untrack it when `.git` exists.

### P1-6 Branch and remote sync (only when `.git` exists)

- Check branch and remote sync without pushing to `main`. Without `.git`, skip and say so in the report.

### Phase 0 Done Gate

- `docs/ROADMAP.md` holds the full Phase 0-3 plan.
- `npm run typecheck`, `npm run lint`, `npm test` (3 runs, no flakes), `npm run test:props`
  (`tests/properties/` untouched), `npm run test:hooks` (when it runs on Windows), and `npm run build`
  pass.
- Real browser check (when headless Chrome or Edge is available) against the built `out/` with the
  `vercel.json` CSP enforced: the hostile corpus (zip bombs, XSS, XXE, billion laughs, OLE2/encrypted,
  `.xlsm`) behaves, a chart workbook shows the omitted-parts warning and "Download anyway", Redo works,
  0 console errors, 0 CSP violations.
- A Phase 0 completion table (`Item | Status | Evidence`), then stop for the owner's go-ahead.

---

## Phase 1: Storefront, proof, and two free tools (days 13-40, about 13-15 focused days)

Split by the owner into **Phase 1A** (items 1 and 2, plus moving the 350k test out of `npm test`) and
**Phase 1B** (items 3 to 6). Phase 1A status, with evidence in `.kiro/notes/state.md`:

| ID | Item | Status |
| --- | --- | --- |
| Option (b) | The 350k stress test runs only in `npm run test:scale` and its own CI job | Done |
| Item 1 | Pricing, Terms, Privacy, Refund pages (`src/app/*/page.tsx`, `src/components/site/`) | Done as drafts: owner details and checkout links are placeholders; legal review needed |
| P2-1 | Wordmark-only top bar | Done |
| P2-2 | One continuous grid at the page root, no dividers | Done (checked at 375/768/1280/1920 px) |
| P1-5 | Dashed drop zone, Browse files, full-window overlay, window-level drop guard | Done |
| P2-3/P2-4 | One Try Demo button, demo via `import()`, `fetch` deleted, `connect-src 'none'` | Done; under 1 s with hover or focus lead, about 1.1 s without (see KNOWN_LIMITATIONS) |
| P2-5 | Two-line `h1` at 1280 px, one privacy line, no jump pills | Done |
| P2-6 | CSS and IntersectionObserver motion, reduced-motion static | Done. Lighthouse mobile on the start page: Performance 96-97 in a running Chrome (median 97), 89-92 on a fresh launch (median 91), target 90; Accessibility 100; CLS 0.001 |
| P2-8 | Kiro spec `02-loader-and-landing-fixes` tasks 3-4 | Task 3 closed (superseded); task 4 updated (commits need a git repository) |
| P2-9 | Census reads single-quoted attributes | Done |
| (found) | Export kept `[1]` references but dropped the external link parts | Fixed (`src/core/external-links.ts`) |

The demo workbook is generated (`npm run demo-workbook`) with HyperFormula-computed cached values
rather than saved by desktop Excel or LibreOffice; every formula opens as `Verified`. A copy re-saved
by Excel can replace it, and `tests/unit/demo-workbook.test.ts` checks whichever file is there.

Phase 1B status, with evidence in `.kiro/notes/state.md`:

| ID | Item | Status |
| --- | --- | --- |
| Item 3 | RAM diet on the 350k workbook | Done. Peak worker heap 439-637 MB over six runs (gate: 700 MB); the Phase 1A build peaked at 798-807 MB in the paired runs. 12/12 fixes in every run, after one press of Keep checking: on the test machine Verify all alone proves 8/12 before its time limit, as the Phase 1A build does |
| Item 4 | Diff MVP (`src/core/workbook-diff.ts`, Compare in the toolbar) | Done. Exact on 5 pairs, inserted rows included; also reports sheets that changed places |
| Item 5 | Phantom Links Finder (`src/core/link-finder.ts`, in Structural Scan) | Done. Every planted reference found on 3 fixtures, none extra |
| P1-2 | Time-limit message and Keep checking | Done. At a measured 4.45x slowdown the message appears (36 of 10,000) and Keep checking reaches 12/12 |

1. **Payments groundwork (start on day 1; Paddle approval takes calendar time).** Pricing (`Free`,
   `Pro $49/yr` or `$129 lifetime`, `$79 founding lifetime` for the first 50 buyers, `Team` waitlist),
   Terms, Privacy, and Refund pages; custom domain and the Paddle application (not invite-only Stripe
   India, not the winding-down Lemon Squeezy). The founding pre-sale opens once Paddle approves, stating
   the PDF report ship date and the refund promise.
2. **Landing page redesign and Try Demo (P1-5, P2-1 to P2-6, P2-8, P2-9).**
   - P2-1: the top bar shows only the bold `DREADSHEET` wordmark (remove the feature nav in `Landing.tsx`).
   - P2-2: move the continuous `ds-grid-paper` (`src/app/globals.css`) from the hero to the page root;
     remove the 2px `border-b-2 border-ink` dividers; an unbroken grid at 375/768/1280/1920 px with text
     contrast of at least 4.5:1.
   - P1-5: a prominent dashed hero drop zone, a "Browse files" button, a full-window drag overlay, and a
     window-level `dragover`/`drop` `preventDefault` guard (`Landing.tsx`, `DreadSheetApp.tsx`), so a drop
     anywhere (dialogs included) opens the file and a non-`.xlsx` file gets a clear refusal.
   - P2-3 and P2-4: remove `SampleMenu` and the four "Try it on …" buttons. One **Try Demo** button loads
     an Excel/LibreOffice-saved SaaS operating model (3 sheets, about 20k cells, 3 planted bug families
     including a copied-region formula that shows "fix every copy", 1 phantom external link, at most
     150 KB, opens in under 1 s) through a dynamic `import()` instead of `fetch`
     (`src/components/WorkbookWorkspace.tsx`). Delete that `fetch` and tighten the `vercel.json` CSP to
     `connect-src 'none'`.
   - P2-5: a calmer hero: the `h1` fits on 2 lines at 1280 px (5 today); one privacy line instead of the
     3 badges; no jump pills.
   - P2-6: lightweight motion only (keep the `demos.tsx` and `HowItWorks.tsx` interactions; CSS and
     `IntersectionObserver` only; respect `prefers-reduced-motion`; no video). Gate: Lighthouse mobile
     Performance at least 90, Accessibility at least 95, CLS under 0.05.
   - P2-8: close or update Kiro spec `02-loader-and-landing-fixes` tasks 3-4.
   - P2-9: the census accepts single-quoted XML attributes in worksheet XML
     (`src/core/workbook-census.ts`, the merge and cell-address patterns).
3. **Trimmed Stage 1 RAM diet.** Heap snapshots at load, audit, and Verify all on the 350k workbook
   (measured baseline peak about 1.09 GB, not 180-260 MB). Fix the top 2 retainers (found in Phase 1B:
   string-keyed per-cell indexes kept in several modules, and HyperFormula's over-reserved dependent lists;
   `pristine` is the loaded model itself, not a copy). First suspects were the duplicate
   `WorkbookModel` copies (`pristine` in `src/worker/session.ts` and the loaded model), the verification
   parity instances, and the proposal/verified maps. Gate: peak worker heap at most 700 MB at 350k cells
   while still proving 12/12 fixes on a quiet machine. (HyperFormula 3.5 and `undoLimit: 0` in
   `hf-parity.ts` are already in place.)
4. **Diff MVP.** Built on the relative-formula normalizer (`src/core/patch-family.ts`). Reports sheets
   added, removed, and renamed; rows aligned by row hashes; changes to values, formulas, and defined names
   (shifted copies of the same formula are not changes). Gate: exact on 5 fixture pairs, inserted rows
   included.
5. **Read-only Phantom Links Finder.** Lists every link to an external workbook and every place that
   references it (formulas, defined names including hidden ones, charts, data validation, conditional
   formatting). Gate: finds 100% of planted references across 3 fixtures.
6. **P1-2 Time-limit transparency and Keep checking.** In `src/components/inspector/PatchPanel.tsx`, read
   the interruption data (`src/core/fuzz-engine.ts`), show "checked N of 10,000 inputs before the time
   limit", and add a "Keep checking" button. Gate: the 350k demo under 4x CPU throttling shows the message
   and reaches 12/12 through "Keep checking".

**Deferred in Phase 1:** Bloat X-ray, Phantom Link breaker (needs the surgical writer), worker
hibernation, React tile-cache refactor, HyperFormula address-mapping experiments.

## Phase 2: Paid hook and launch (days 41-60, about 9 focused days)

Split by the owner: **Phase 2 Core** is items 1 to 4; the surgical export writer (item 5) waits for a
decision after the Core gate. Status, with evidence in `.kiro/notes/state.md`:

| ID | Item | Status |
| --- | --- | --- |
| 1 | PDF Audit Sign-Off Report | Done: hashes and receipts match on the demo and the 85k workbook |
| 2 | Batch mode | Done: 20 files in one run in Chrome |
| 3 | Offline licence keys and checkout links | Done in code; the three Paddle links wait for Paddle's approval |
| 4 (P2-10) | README, Verify it yourself page, share images | Done; live once the branch is deployed |
| 4 | Show HN, CDN counting, kill-criteria sheet | Open: launch steps for the owner |
| 5 | Surgical `.xlsx` export writer | Not started, on purpose |

1. **PDF Audit Sign-Off Report (Pro).** Lazy-loaded `pdf-lib`, fully offline: file SHA-256, engine and
   contracts versions, rules/seeds/runs, findings with before and after formulas, verification receipts,
   the omitted export parts list, and a reviewer sign-off block.
2. **Batch mode (Pro).** Up to 20 files across a 2-worker pool: a summary table, CSV export, and one PDF
   report per file.
3. **Payments and offline licences.** Paddle hosted checkout links (Paddle JS never loads on DreadSheet
   pages, so the strict `connect-src 'none'` CSP stays) and offline Ed25519-signed licence keys (a pure-JS
   verifier that works without Web Crypto; issued by hand with a local script for founding buyers). The
   GPL-3.0 open core stays as it is (honour-system keys; buyers pay for the PDF report, batch, and
   support).
4. **Launch prep and measurement without telemetry.** A real `README.md` (P2-10: what DreadSheet does,
   the privacy model, how to verify zero uploads, the GPL-3.0 licence), social share images, a "Verify it
   yourself" page, Show HN and community rollout (describing ExcelJS + HyperFormula accurately, not
   SheetJS/WASM), server-side CDN counting of worker-chunk requests (no client telemetry), and a
   kill-criteria tracking sheet.
5. **Stretch: surgical `.xlsx` export writer.** Rewrite only the changed `<c>` elements, strip
   `calcChain.xml`, and set full recalc on open, so charts, pivots, and images survive export. If it
   slips, it becomes item 1 of Phase 3.

**Deferred in Phase 2:** Team tier, Office.js add-in, Tauri desktop app, automated licence webhook,
automated PPP pricing.

**Done Gate:** a real $79 founding purchase yields a key that unlocks Pro offline (a non-secure origin
included); the PDF matches the SHA-256 and receipts on the demo and 85k files; Batch finishes 20 files
without crashing the tab; Show HN is live and the kill-criteria sheet is active.

## Phase 3: after day 60 (only if the launch numbers pass)

- **Go / no-go gate (counted from launch day):** continue if there are at least 5 founding licences by
  launch +21; stop investing in Pro if there are fewer than 5 buyers after about 1,000 targeted users
  (keep the free tools as a portfolio and SEO asset).
- **Build order:**
  1. Surgical export writer and Phantom Link breaker (if not done in Phase 2).
  2. R1C1 Formula Template Map with ExceLint-style pattern breaks (hardcoded overrides, drifted cells).
  3. Streaming XML scanner and columnar `TypedArray` store, starting with read-only Diff, Links, and
     Template Map, to open 1M+ rows without ExcelJS or HyperFormula.
  4. OPFS hibernation (only after revisiting persistence in `v2_deferred.md`).
- **Cut for this window:** WASM core, canvas grid, compiled slice fuzzing, DuckDB-WASM, AI tiers 1-3,
  MCP server.
