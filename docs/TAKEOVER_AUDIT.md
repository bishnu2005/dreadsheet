# DreadSheet: takeover audit and 60-day plan

- **Date:** 2026-12-10
- **Code audited:** `feat/production-hardening` at `7e770a6`. GitHub merged it into `main` as `d5c4660` (PR #1, 2026-12-10 04:26 UTC), so production serves this code.
- **Repo state:** untouched. Every check ran in a throwaway clone. The working tree and every tracked file were compared against a snapshot taken before the audit.

Contents:

1. Method
2. Check results
3. Findings
4. Task list (P0/P1/P2)
5. 60-day plan
6. Open decisions
7. Evidence

## 1. Method

- **npm scripts** (`typecheck`, `lint`, `test`, `test:props`, `test:hooks`, `build`) ran in a clean clone at `7e770a6`.
- **Real Chrome** was driven over the DevTools protocol on two origins:
  - a secure one, `http://127.0.0.1`;
  - a non-secure one, `http://dreadsheet.test`, mapped to 127.0.0.1. This origin reproduces the original "valid file did not open" report.
- **App behaviour in Chrome:**
  - real file drag-and-drop through `Input.dispatchDragEvent`;
  - file-input uploads;
  - keyboard editing;
  - three tabs at once;
  - the 350k-cell stress workbook, with heap readings for each worker.
- **CSP:** a static server sent the policy in enforce mode and in report-only mode, with `connect-src 'none'`.
- **Hostile files:**
  - XSS payloads in sheet names, cells and the file name;
  - XXE;
  - billion laughs;
  - decompression bombs of 307 KB and 2.6 MB;
  - OLE2 and encrypted files;
  - `.xlsm`.
- **Export fidelity:** a bar chart was added to a copy of `fixtures/saas-runway.xlsx`. The copy then went through load, audit, verify and export in the real worker `Session`.

## 2. Check results

| Check | Result |
|---|---|
| typecheck | pass |
| lint | pass |
| test | 701/701 on a quiet machine. Under CPU load, 10 fail (P1-1). |
| test:props | pass (96 s) |
| test:hooks | pass |
| build | pass |
| Skipped or todo tests | none |

## 3. Findings

### 3.1 Loader

**Root cause of the original bug: confirmed.**
- `crypto.subtle` does not exist on non-secure origins. That covers plain `http://` on a LAN IP, `0.0.0.0`, or any host other than localhost.
- The old `sha256Hex` threw after the workbook had already parsed.
- The old catch-all then reported the file as unreadable.

**Fixed in `3e24abd`.**
- `src/core/sha256.ts` falls back to a FIPS 180-4 implementation when Web Crypto is missing.
- Verified in Node and in Chrome on both origin types. These files open:
  - files saved by ExcelJS;
  - `tests/regression-workbooks/05-global-budget-85k.partially-patched.xlsx`.

**Still open.**
- `src/core/workbook-adapter.ts:306-311` catches every exception from `workbook.xlsx.load` and returns "not a valid .xlsx".
- As a result, out-of-memory errors and `RangeError`s from oversized content are blamed on the file (see 3.6).

### 3.2 Export fidelity (new finding)

**The verified copy loses charts and drawings without saying so.**
- The chart test workbook contained `xl/drawings/drawing1.xml` and `xl/charts/chart1.xml`.
- Its export, `saas-runway-with-chart.verified.xlsx`, contained neither part.
- The export payload reported `fullyPatched: true` and gave no warning.

**Cause.**
- Export rebuilds the whole file with ExcelJS (`Session.exportXlsx`, `src/worker/session.ts:2163`).
- ExcelJS does not round-trip charts.
- The handoff also notes that images are dropped when a part-rename plan applies.
- An earlier run showed sheet `pageSetup` attributes rewritten on export.

**Warnings today.**
- Pivot tables get a load warning (`src/core/workbook-adapter.ts:407`).
- Charts, drawings and images get none. The warning codes live at `src/core/contracts.ts:137-141`.

### 3.3 Editing, undo and redo

- Live editing, the name box, the formula bar and keyboard navigation work.
- **Redo is broken.**
  - `src/components/WorkbookWorkspace.tsx:501` re-applies `last.previous`, which is the value Undo already restored. So Redo changes nothing.
  - Line 480 then pushes an inverted entry, so the next Undo does nothing either.
  - No test covers redo.

### 3.4 Drag-and-drop

- **Works.** Real file drops open tabs on the landing page and while tabs are open.
- **Hard to discover.** The only cue is one sentence (`src/components/landing/Landing.tsx:195`).
- **No window-level guard.**
  - The handlers sit on the app wrapper only (`src/components/DreadSheetApp.tsx:109-124`, spread at `:160` and `:176`).
  - A drop on anything rendered outside that wrapper falls through to the browser. The browser then opens the file and leaves the app.

### 3.5 Tabs and scale

- Tab isolation, stale-audit invalidation and worker termination on close all work.
- At 350k cells:
  - load takes about 2 s;
  - the audit takes 5.3 s;
  - Verify all takes 15.6 s;
  - peak worker heap is about 1.09 GB.

### 3.6 Security and network

**XSS: safe.**
- There are no HTML sinks, and React escapes text.
- These all rendered as plain text, with no dialogs, no injected nodes and no `on*` attributes:
  - a sheet named `<svg onload=alert(1)>`;
  - cells holding payloads;
  - a file named `"><img src=x onerror=alert(document.domain)>.xlsx`.

**XML: safe.** XXE and billion-laughs files are inert.

**Decompression bombs: unprotected.**
- There is no cap on uncompressed size.
- A 307 KB file costs about 1 GB of memory.
- A 2.6 MB file:
  - peaks at 4 GB in Node;
  - freezes the Chrome worker for 14 s;
  - then reports "not a valid .xlsx".
- The census inflates whole parts into strings (`src/core/workbook-census.ts:193` and `:640`).

**Network: no third parties.** Every request in the full flow was a same-origin static file. There were no beacons and no telemetry.

**Privacy copy: false as written.**
- Opening the first workbook loads 5 script chunks, and each extra tab loads 5 more.
- That makes these claims untrue:
  - "zero network requests after the page loads" (`Landing.tsx:94`, `demos.tsx:213`);
  - "No network" (`Landing.tsx:204`, `StatusBar.tsx:25`).

**CSP: ready.** This policy ran the full flow (open, audit, verify, download, tabs) with zero violations:

```
default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline';
img-src 'self' data: blob:; font-src 'self' data:; worker-src 'self'; object-src 'none';
base-uri 'none'; form-action 'none'; frame-ancestors 'none'; connect-src 'none'
```

- The only violation came from the sample menu's `fetch` (`src/components/WorkbookWorkspace.tsx:197`).
- Next's inline bootstrap scripts need `'unsafe-inline'`, or hashes generated at build time.
- Production sends no CSP and no security headers besides HSTS. There is no `vercel.json`.

### 3.7 Tests

**What fails.**
- No tests are skipped.
- Under CPU load, 10 tests fail. They include:
  - the locked property tests P10 and P12 (`tests/properties/instant-scan.prop.test.ts`);
  - the 350k flow (`tests/unit/stress-workbooks.test.ts:338`), which proved 8 of 12 regional fixes instead of 12.

**Cause.**
- Fuzz runs stop at wall-clock limits (`src/core/fuzz-engine.ts:863`). The budgets are:
  - 2.5 s for interactive runs (`:57`);
  - 10 s for "deterministic" runs (`:60`).
- Heavy test files also run in parallel.

**User impact.** A slower laptop proves fewer fixes, and nothing tells the user why.

### 3.8 Repo and process

**Process.**
- Kiro hooks run only inside Kiro.
- There is no CI (no `.github/workflows`).

**Repo hygiene.**
- `.kiro/hook-audit.log` was committed in `7e770a6` because `.gitignore:48-49` re-includes all of `.kiro/**`. The file is one line, with nothing sensitive.
- Spec `02-loader-and-landing-fixes` still has tasks 3 and 4 open. The new landing direction supersedes task 3's nav labels.
- The README on `main` is still the create-next-app boilerplate.

**Branches.** The local `main` and `origin/main` refs are stale (last fetched at `d2c26d9`). GitHub `main` is `d5c4660`.

**Licence.** The licence is GPL-3.0-only (`LICENSE`, `package.json`). HyperFormula's `gpl-v3` key (`src/core/hf-parity.ts:94`) requires that.

**Gaps from the handoff, confirmed in code:**
- `buildParityInstance` leaks its HyperFormula instance when it throws.
  - The instance is created at `src/core/hf-parity.ts:159`.
  - Throws at `:169` and `:179` exit with no `destroy()`.
- The census regexes accept only double-quoted attributes (`src/core/workbook-census.ts:134`, `:136`).

## 4. Task list

Effort is in focused days. A focused day is 5–6 hours of deep work.

### P0: critical (before anything else ships)

**P0-1. Export drops charts, drawings and images without warning.**

Where:
- `src/worker/session.ts:2163`
- the part inventory in `src/core/workbook-census.ts`
- the warning codes at `src/core/contracts.ts:137-141`

Fix now:
- At load, list the parts the ExcelJS rewrite cannot keep:
  - charts, drawings and images;
  - pivot tables and their caches;
  - slicers and timelines;
  - threaded comments;
  - form controls;
  - the VBA project in `.xlsm` files.
- Show "This copy will not include: …" in the export panel before download.
- Record the same list in the Trust Ledger and in the receipt.
- The lasting fix is the surgical writer (a Phase 2 stretch).

Done when:
- The chart workbook lists "1 chart" and requires an explicit "Download anyway".
- A plain workbook shows no list.
- Inventory and export-honesty tests cover both cases.

Effort: 1.5.

**P0-2. No cap on decompressed size.**

Where: `src/core/workbook-census.ts:193` and `:640`.

Fix:
- Before inflating, sum the declared uncompressed sizes from the zip central directory.
- Cap the total size, the size of each part, and the compression ratio.
- Declared sizes can lie, so also inflate with a running byte count that aborts at the cap.
- Report the existing `FILE_TOO_LARGE` code (`src/core/contracts.ts:525`), with the expanded size.

Done when:
- Both bombs are rejected in under 1 s.
- The worker heap stays under 200 MB during the rejection.
- The 85k and 350k workbooks still open.
- Tests build the bombs in memory. No bomb files are committed.

Effort: 1.

**P0-3. The catch-all still blames the file.**

Where: `src/core/workbook-adapter.ts:306-311`.

Fix: sort errors into three classes.
- Allocation failures and `RangeError` become `FILE_TOO_LARGE`.
- Recognisable zip or XML damage becomes `PARSE_FAILED`, with the reason.
- Anything else becomes `INTERNAL`. Its message says DreadSheet failed, not the file, and includes a copyable diagnostic.

Done when:
- Each class has a test.
- With `crypto.subtle` removed, a test opens the 85k regression file and a file saved by ExcelJS.

Effort: 0.5.

**P0-4. Redo does nothing.**

Where: `src/components/WorkbookWorkspace.tsx`:
- line 501 should apply `last.inputs`;
- line 480 should push `stepEntry`.

Done when:
- Edit, then Undo, then Redo restores the edited value, for single edits and for multi-cell pastes.
- Cmd+Shift+Z, Ctrl+Y and the toolbar button all redo.
- A new edit clears the redo stack.
- Undo after Redo works.

Effort: 0.5.

**P0-5. Privacy copy states things that are not true.**

Where:
- `src/components/landing/Landing.tsx:94` and `:204`
- `src/components/landing/demos.tsx:213`
- `src/components/StatusBar.tsx:25`

Fix:
- Use wording that is literally true, for example "Your files never leave this browser. No uploads, no accounts, no analytics."
- Add a short "check it yourself: DevTools → Network" note.

Done when:
- Every privacy sentence in the UI is backed by the CSP (P0-6) or by a test.
- The phrases "zero network" and "No network" no longer appear.

Effort: 0.25.

**P0-6. No security headers in production.**

Where: a new `vercel.json`.

Fix: send these headers.
- The CSP from 3.6, with `connect-src 'self'` until the sample fetch is gone. It becomes `'none'` in Phase 1.
- `X-Content-Type-Options: nosniff`
- `Referrer-Policy: no-referrer`
- A restrictive `Permissions-Policy`
- `Cross-Origin-Opener-Policy: same-origin`

Done when:
- On a Vercel preview, the full flow runs with zero CSP reports: sample, open, audit, Verify all, download, three tabs.
- `curl -I` shows the headers.

Effort: 0.5.

### P1: high

**P1-1. Tests depend on machine speed.**

Where: `src/core/fuzz-engine.ts:57`, `:60` and `:863`; `vitest.config.mts`.

Fix:
- Bound fuzz runs in test mode by run count instead of time. Keep the time budget for the UI.
- Move the heavy suites into a serial Vitest project with explicit timeouts.
- Leave `tests/properties/` unedited.

Done when:
- `npm test` passes 3 times in a row with every core busy.
- Run time on a quiet machine grows by no more than 10%.

Effort: 1.

**P1-2. The UI doesn't say when the time limit cut a check short.**

Where:
- the patch panel, `src/components/inspector/PatchPanel.tsx`;
- the job result, which already carries the interruption data (`src/core/fuzz-engine.ts:976`).

Fix:
- Show "checked N of 10,000 inputs before the time limit".
- Offer a "Keep checking" button.

Done when: with the CPU throttled 4×, the 350k demo shows the message, and Keep checking reaches 12 of 12.

Effort: 1.

**P1-3. The parity instance leaks on error paths.**

Where: `src/core/hf-parity.ts:159-198`.

Fix: catch the error, call `destroy()`, then rethrow.

Done when: 50 builds with a rejected defined name call `destroy` 50 times.

Effort: 0.25.

**P1-4. No CI, and the Kiro guard rails don't run.**

Where: a new `.github/workflows/ci.yml`.

Fix:
- On every PR and every push, run `typecheck`, `lint`, `test`, `test:props` and `build`.
- Add a step that fails if `tests/properties/` or `.kiro/hook-audit.log` changes.

Done when: the workflow is green on the Phase 0 PR. Making it a required check is a GitHub setting the owner controls.

Effort: 0.5.

**P1-5. Drag-and-drop isn't obvious and has no window guard.**

Where: `src/components/landing/Landing.tsx:195` and `src/components/DreadSheetApp.tsx:109-124`.

Fix:
- Add a large dashed drop zone to the hero, with a "Browse files" button.
- Show a full-window overlay while a file is dragged.
- Add window-level `dragover` and `drop` handlers that call `preventDefault` for files.

Done when:
- A drop anywhere, including on a dialog, opens the file.
- Dropping a file that isn't `.xlsx` gives a clear rejection.
- The keyboard path still works.

Effort: 0.5, done together with the landing work.

**P1-6. Local `main` is stale.**

Fix: fetch, then fast-forward local `main` to `d5c4660`. Nothing is pushed (decision 1).

Effort: 5 minutes.

### P2: polish (part of the Phase 1 landing work unless noted)

**P2-1. The top bar shows only the DREADSHEET wordmark.**

Where: remove the feature nav at `Landing.tsx:168-174`.

**P2-2. One continuous grid across the page.**

Where:
- Move `ds-grid-paper` (`src/app/globals.css:215-217`) from the hero (`Landing.tsx:178`) to the page root (`:164`).
- Remove `border-b-2 border-ink` at `:109`, `:166` and `:178`.

Done when:
- The grid runs unbroken from header to footer at 375, 768, 1280 and 1920 px.
- There are no 2 px black rules.
- Text over the grid keeps a contrast ratio of at least 4.5:1.

**P2-3. One Try Demo button.**

Where:
- Remove `SampleMenu` (`Landing.tsx:17` and `:193`).
- Remove the four "Try it on …" buttons (`:141-142`).
- Load the demo bytes with a dynamic `import()`. That counts as a script load, not a `fetch`.
- Delete the fetch at `src/components/WorkbookWorkspace.tsx:197`, then set `connect-src 'none'`.

Done when:
- The page has one demo button.
- The demo opens in under 1 s.
- The run with `connect-src 'none'` enforced is clean.
- The demo bytes stay out of the landing bundle until someone clicks.

**P2-4. A better demo workbook.**

See decision 3.

**P2-5. A calmer hero.**

Changes:
- The h1 fits in 2 lines at 1280 px. Today it takes 5.
- One privacy line replaces the three badges (`Landing.tsx:202-212`).
- The "Jump to a feature" pills go (`:218-224`).

**P2-6. Lightweight motion only.**

Changes:
- Keep the interactions in `demos.tsx` and `HowItWorks.tsx`.
- Use CSS and IntersectionObserver only.
- Respect `prefers-reduced-motion`.
- Add no video.

Done when Lighthouse mobile scores at least 90 for performance and 95 for accessibility, with CLS under 0.05.

**P2-7. Stop tracking the hook log.**

Add `.kiro/hook-audit.log` after the negation at `.gitignore:48-49`, then untrack the file. This one ships in Phase 0.

**P2-8. Bring the open Kiro spec up to date.**

Close or rewrite tasks 3 and 4 in `.kiro/specs/02-loader-and-landing-fixes/tasks.md`.

**P2-9. The census accepts single-quoted attributes.**

Where: `src/core/workbook-census.ts:134` and `:136`.

Done when a single-quoted fixture and a double-quoted fixture produce the same census.

**P2-10. A real README.**

It should cover:
- what DreadSheet does;
- the privacy model;
- how to check for yourself that it makes no network calls;
- the licence.

This one is part of Phase 2 launch prep.

## 5. 60-day plan

### Assumptions

- **Time:** part-time, about 3 to 3.5 focused days a week. Sixty days is therefore roughly 26 to 30 focused days.
- **Marketing** (posts, replies, DMs) comes on top of the engineering estimates.
- **The three reports are inputs.** Where they disagree with the code or the measurements, the measurements win (see 5.5).

### Phase 0: fix and stabilize

About 6 focused days, days 1–12.

**Scope:** P0-1 to P0-6, P1-1, P1-3, P1-4, P1-6, P2-7.

**Deferred:** every visual change and every new feature.

**Done gate:**
- The work lands as one PR into `main`, merged by the owner.
- CI is green.
- `npm test` is green three times in a row under CPU load.
- The hostile corpus passes in Chrome:
  - zip bombs;
  - XSS;
  - XXE;
  - billion laughs;
  - OLE2 and encrypted files;
  - `.xlsm`.
- The chart workbook shows the "not included" list.
- A Vercel preview runs the full flow under the enforced CSP.
- No false claims remain in the UI.

### Phase 1: storefront, proof and two free tools

About 13–15 focused days, days 13–40.

**Scope, in order:**

1. **Payments groundwork first, because Paddle approval takes calendar time.**
   - Add pricing, terms, privacy and refund pages. Pricing:
     - Free;
     - Pro at $49/yr or $129 lifetime;
     - a $79 founding lifetime for the first 50 buyers;
     - a Team waitlist.
   - Get a custom domain.
   - Submit the Paddle application on the first day of the phase.
2. **Landing redesign and Try Demo** (P1-5, P2-1 to P2-6). Then switch the CSP to `connect-src 'none'`.
3. **Stage 1 RAM diet, trimmed down:**
   - Take heap snapshots at load, audit and Verify all on the 350k workbook.
   - Fix the two biggest retainers. Candidates to check:
     - two full `WorkbookModel` copies (`pristine` at `src/worker/session.ts:584`, plus the loaded model);
     - the parity instances built during verification;
     - the proposal and verified maps (`session.ts:585-592`).
4. **Diff MVP**, built on the existing relative-formula normalizer (`src/core/patch-family.ts:159`). It reports:
   - sheets added, removed or renamed;
   - rows aligned by row hashes;
   - changes to values, formulas and defined names.

   Shifted copies of the same formula do not count as changes.
5. **Phantom Links finder** (read-only). It lists every link to an external workbook and every place that uses it:
   - formulas;
   - defined names, including hidden ones;
   - charts;
   - data validation;
   - conditional formatting.
6. **P1-2:** the "checked N of 10,000" message and the Keep checking button.

**Founding pre-sale:**
- Opens as soon as Paddle approves.
- The checkout states when the PDF report ships, and promises a refund if it doesn't.

**Deferred:**
- Bloat X-ray.
- The link breaker, which needs the surgical writer.
- Worker hibernation.
- The React tile-cache refactor.
- HyperFormula address-mapping experiments.

**Done gate:**
- The new landing is live, with `connect-src 'none'` enforced on the app and zero violations in the full flow.
- Lighthouse mobile scores at least 90 for performance and 95 for accessibility.
- At 350k cells, peak worker heap is 700 MB or less (down from about 1.09 GB), and all 12 fixes are still proven on a quiet machine.
- Diff reports exactly the known changes on 5 fixture pairs, including inserted rows.
- Phantom Links finds every planted reference in 3 fixtures.
- The pricing and legal pages are live, and the Paddle application is in.

### Phase 2: paid hook and launch

About 9 focused days, days 41–60.

**Scope:**

1. **PDF sign-off report (Pro).**
   - It contains:
     - the file's SHA-256;
     - the engine and contracts versions;
     - the rules, seeds and runs used;
     - the findings, with before and after formulas for each fix;
     - the receipts;
     - the parts the export leaves out;
     - a reviewer sign-off block.
   - Built with `pdf-lib`, loaded only when needed, and fully offline.
2. **Batch (Pro).** Up to 20 files go through a pool of 2 workers. The output is:
   - a summary table;
   - a CSV;
   - one PDF per file.
3. **Payments and licences.**
   - Use Paddle hosted checkout links. Paddle's script never loads on DreadSheet pages, so the strict CSP stays in place.
   - Licence keys are offline and signed with Ed25519:
     - For founding buyers, a local script issues them, and the owner emails them by hand.
     - A small pure-JS verifier checks them, so they work without Web Crypto.
4. **Launch prep:**
   - the README (P2-10);
   - share images;
   - a "verify it yourself" page.

   After that, Show HN and the market report's community plan.

**Stretch: a surgical export writer.** It:
- rewrites only the changed `<c>` cells;
- removes `calcChain.xml`;
- sets full recalculation on open.

Charts, pivots and images then survive export. If it slips, it becomes the first item of Phase 3.

**Measurement without telemetry:**
- Count server-side CDN requests for the worker chunk. That needs no cookies and no client beacon.
- Read it alongside the Paddle and community numbers.

**Deferred:**
- the Team tier;
- the Office.js add-in;
- the desktop app;
- an automatic licence webhook;
- automated PPP pricing.

**Done gate:**
- A real $79 founding purchase yields a key that unlocks Pro offline, including on a non-secure origin.
- The PDF report for the demo and for the 85k workbook matches the file hash and the receipts.
- Batch finishes 20 files without crashing the tab.
- The Show HN post is live, and a sheet tracks the kill criteria.

### Phase 3: after day 60, only if the launch numbers pass

**Gate.** Use the market report's checkpoints, counted from launch day:
- Continue with at least 5 founding licences by launch +21.
- Stop investing in Pro if fewer than 5 people pay after about 1,000 targeted users.

**Order:**
1. The surgical export writer, if it isn't done, plus the Phantom Link breaker.
2. A template map with breaks, built on the R1C1 normalizer. Breaks are overrides and drifted cells inside a formula run. This becomes a free health check.
3. A streaming scanner and columnar store. They serve the read-only tools first (Diff, Links, Template map), so those tools open million-row files without ExcelJS or HyperFormula.
4. OPFS hibernation, only after a decision on persistence. `v2_deferred.md` rules persistence out today.

**Cut for this window:**
- the WASM core;
- the canvas grid;
- compiled slice fuzzing;
- DuckDB-WASM;
- AI tiers 1–3;
- the MCP server.

### 5.5 Where the reports and the code disagree

**RAM baseline.**
- The architecture report assumes 180–260 MB per 350k-cell worker. The measured peak is about 1.09 GB.
- Its Stage 1 estimate of 30–45% savings, applied to the measured peak, gives roughly 600–750 MB. That is the basis for the 700 MB gate.

**Stage 1 items already done.**
- HyperFormula is at 3.5; the report asks for 3.3 or newer.
- `undoLimit: 0` is already set (`src/core/hf-parity.ts:104`).

**Show HN wording.** The market report's suggested post mentions SheetJS/WASM. DreadSheet uses ExcelJS and HyperFormula.

**"Open-source the repo."**
- It already is: GPL-3.0-only, and HyperFormula's licence requires that.
- Licence checks are therefore honour-system. What buyers pay for is the report, batch and support.

**Kill criteria versus zero network.**
- The kill criteria need session counts.
- The zero-network promise rules out client analytics.
- Server-side request counts fill the gap.

**The AI report's hardening step.**
- Its "zero-network hardening before any AI" is covered by Phases 0 and 1.
- AI itself waits.

## 6. Open decisions (needed before Phase 0)

**1. Branch, `main` and production.**
- GitHub `main` already holds PR #1 (`d5c4660`), and production serves it.
- Recommendation:
  - Fetch and fast-forward local `main`, with no push.
  - Cut `fix/phase-0` from it.
  - Ship Phase 0 as one PR that the owner merges.
- If hackathon judging is still open and the live site must stay as submitted, Phase 0 goes to a Vercel preview only.

**2. Frozen surfaces.**
- P0-1 adds warning codes. That bumps `CONTRACTS_VERSION` from 1.5.0 to 1.6.0.
- P1-1 bounds test runs by run count instead of time. That changes Requirement 11.13; `tests/properties/` stays untouched.
- Kiro hooks give way to CI checks. `.kiro/specs` stays as history, and new work is tracked in `docs/ROADMAP.md`.
- Recommendation: approve all three.

**3. Try Demo workbook.** Recommendation: one Excel-saved "SaaS operating model".
- Size: 3 sheets, about 20k cells.
- Planted problems:
  - 3 bug families, one of them copied across a region so that "fix every copy" shows;
  - 1 phantom external link for the Links tool.
- Loading: lazy, 150 KB or smaller, opens in under 1 s.
- It needs one save in desktop Excel or LibreOffice, so that cached values exist for the parity check.

**4. Money setup for the first 60 days.**
- Recommendation:
  - Paddle hosted checkout.
  - Offline signed keys, issued by hand. That needs no backend and stays in line with `v2_deferred.md`.
  - The GPL-3.0 open core as it stands.
  - A custom domain before the Paddle application.
- Alternatives:
  - a commercial HyperFormula licence, needed only for closed Pro code;
  - a webhook backend.

## 7. Evidence (in `evidence/`)

`<scratch>` and `<repo>` stand for the original working folders. Replace them with real paths before running any script.

**`browser/`**
- Contents:
  - the DevTools-protocol driver (`cdp.mjs`);
  - the static server with CSP modes (`serve.mjs`);
  - one script per run, with its JSON results;
  - screenshots.
- Runs:
  - root cause: `rootcause`;
  - landing and drag-and-drop: `landing`;
  - three tabs at 350k: `tabs`;
  - editing: `editing`;
  - CSP and zip bombs: `csp`;
  - XSS: `xss`.

**`node/`**
- `rootcause.mts` and `load-one.mts` load files through the real adapter.
- `make_hostile.py` generates the hostile corpus, including the decompression bombs. Run it only in a scratch folder.

**`export-fidelity/`**
- `add_chart.py` builds the chart workbook.
- `export.mts` runs it through load, audit, verify and export.
- Both workbooks are included.

**`tests/`**
- the exit code of each script;
- the 10 tests that failed under load;
- the end of the quiet rerun of the failing files, where 102 of 102 passed in 107 s.
