# DreadSheet session state

Updated after every task (tech.md rule 4). Read by the PreCompact hook.

## Phase 2 Core: PDF report, Batch, licence keys, launch prep (2026-12-16, `docs/ROADMAP.md`)

Branch `feat/phase-2`, cut from `feat/phase-1b` at `9ca0295`. That commit was pushed on 2026-12-16 with the
owner's go-ahead and passed CI (guard, checks, scale). `main` is untouched. Phase 2 Core (`b127e21`) was
pushed on 2026-12-16 with the owner's go-ahead and passed CI: the scale job first failed in `npm ci`
(exit 152, the test never started) and passed on a re-run of the same commit. The surgical export writer, Team tier, Office.js, Tauri,
licence webhooks, and PPP pricing stay deferred.

- **PDF Audit Sign-Off Report (item 1):** `src/report/` (model, text, writer, canvas painter), shown in
  Patch & Export by `src/components/pro/ReportSection.tsx`. `FUZZ_DONE` now carries `engines` and `editCount`.
  Gate, `tests/unit/sign-off-report.test.ts` (10, `heavy` lane): the PDF's text is read back and compared
  with the file and the receipts, for the demo (`f3ecdabb…cca09`, 3 receipts) and the 85k workbook
  (`a7c8957b…529d4`, 7 receipts). `pdf-lib` is a chunk of its own (421,785 bytes) that loads on the first
  report. The start page grew by 0.9 KB gzip (190,666 to 191,542 bytes).
- **Batch mode (item 2):** `src/components/batch/`. One worker per file, two at a time, ended after each
  file. `tests/unit/batch-runner.test.ts` (10): 20 files, results equal to a tab's own audit, a bad file and a
  crashed worker fail alone, Stop, the CSV.
- **Licence keys (item 3):** `src/core/ed25519.ts` and `licence.ts` (pure, no Web Crypto), the owner's CLI
  `tools/licence.ts` (`npm run licence`), `src/components/pro/`. `tests/unit/licence.test.ts` (15) checks the
  verifier against Node's own Ed25519. The private key and the list of issued licences are in `.dreadsheet`
  in the owner's home folder, never in the repository. The app stores a key only when "Remember this key"
  is ticked; `/privacy` says so.
- **Checkout (item 3):** `src/components/site/Checkout.tsx` turns a Pricing button on for a Paddle address
  only. The three links in `storefront.ts` are still empty, so the buttons read "Checkout opens soon".
- **Launch prep (item 4):** `README.md`, `/verify`, share images (`tools/share-image.html` is the template),
  a DreadSheet icon in place of the Next.js one. Pricing, Terms, and Refund no longer promise a ship date
  for the report, because it exists.
- **Browser check** (headless Chrome, `out/` with the `vercel.json` headers, final build):
  - Licence, report, and download on three setups: `http://127.0.0.1` (secure context), the same with the
    connection off, and a plain-http host name where `crypto.subtle` is missing. A damaged key is refused, a
    real one unlocks in about 40 ms, the PDF's two SHA-256 values match the demo and its download, 3
    receipts. 0 CSP violations, 0 console errors, 0 exceptions, GET requests only, one host. With the
    connection off, audit, Verify all, unlock, and the `.xlsx` download work; the first PDF report says it
    needs the connection once, and Chrome logs those 3 script files as not loaded. On plain http Chrome
    logs that it ignores Cross-Origin-Opener-Policy there.
  - Batch: 20 files (350k, two 85k, two unreadable) in 129 s, at most 2 workers, page heap at most 28 MB,
    no crash. 18 reports, each with the SHA-256 of its file; the 2 unreadable files say why. The 350k file
    is "Partly fixed" (8 of 12): 4 checks reached the time limit, as Verify all does in a tab.
  - Hindi and Japanese names print correctly. No page is wider than a 375 or 768 px screen.
- **Found by the browser check and fixed:** a report did not say when the time limit was why a fix is
  unproven (350k workbook; now in the PDF, the Batch table, and the CSV); the key form pushed the fixes
  down the panel (now behind "Enter licence key"); `/verify` and the start page's feature sections were
  wider than a 375 px screen.
- **Edits after a re-check (older than this phase), fixed in a commit of its own:** after Re-check or an
  audit on an edited workbook the page counted 0 edits, so "Download edited copy" and the unsaved warning
  went away, and Undo left the edited value on screen while the worker had the file's. `WORKBOOK_REBASED`
  carries `editCount`; `WorkbookView.rebased` keeps it and knows that its snapshot holds edits. The
  unsaved warning (`hasUnsavedWork`) now ends when a downloaded file holds the edits: an edited copy, or a
  fixed copy. `tests/unit/edit-history.test.ts` (4 new). Seen before and after in Chrome. Checks, all exit 0:
  typecheck, lint, `test:hooks`, build, `npm test` 49 files, 947 tests, 177 s; `test:props` 12, 23 s.
- **The live site** (`siteUrl`) still serves the build of 2026-12-10 from `main`, without a
  Content-Security-Policy header. `README.md` and `/verify` tell readers to look for that header, so they are
  true only once this branch is deployed.
- **Done Gate (final code), all exit 0:** `npm run typecheck` 5 s; `npm run lint` 19 s; `npm test` 49 files,
  943 tests, 172 s; `npm run test:props` 5 files, 12 tests, 21 s; `npm run test:hooks` 4 s; `npm run build`.
  `npm run test:scale` 1 test, 286 s, run after the push.
- **Locked files:** `tests/properties/`, `fixtures/`, `tests/stress-workbooks/`, and
  `tests/regression-workbooks/` are unchanged.
- **Open for the owner:** seller name, contact email, governing law, and the three Paddle links in
  `storefront.ts`; the Paddle application; a lawyer's review; a backup of the signing key.
- **Next:** wait for the owner: push the edit-count fix, decide when to merge into `main`, and decide on the
  surgical export writer.

## Phase 1B: RAM diet, Diff, Phantom Links, Keep checking (2026-12-16, `docs/ROADMAP.md`)

Branch `feat/phase-1b`, cut from `feat/phase-0-1a`. `main` is untouched. `b6d869c` was pushed on
2026-12-16 with the owner's go-ahead and passed CI on GitHub (guard, checks, scale). Deferred
items stay deferred (Bloat X-ray, link breaker, worker hibernation, all of Phase 2).

- **RAM diet (item 3):** `pristine` was not a duplicate: it is the same object as the loaded model. The
  two real retainers were (1) per-cell indexes keyed by strings, built separately by the fuzz engine,
  the patch verifier, the rule compiler, and the precedent graph, plus one object per detected input,
  and (2) HyperFormula's dependent lists, which reserve room for 17 entries and mostly hold one. Now
  `src/core/cell-index.ts` keeps one typed-array index per model (about 3 bytes a cell),
  `src/worker/graph.ts` and `src/worker/inputs.ts` work on cell ids, and `trimDependentLists` in
  `hf-parity.ts` cuts the lists to length.
- **Heap on the 350k workbook** (Chrome, production build, `wallClock` budget, worker heap sampled over the
  DevTools protocol, old and new builds run in turn on the same machine):
  | Run | Phase 1A build: peak | Phase 1B build: peak |
  | --- | --- | --- |
  | Natural collection, 3 runs each | 807, 804, 805 MB | 631, 504, 494 MB |
  | Forced collection between stages, 2 runs each | 798, 799 MB | 442, 439 MB |
  | Held after load / audit / Verify all (forced) | 170 / 248 / 251 MB | 84 / 105 / 125 MB |

  Outside the pairs: the 1B build also peaked at 637 MB, the 1A build at 686 MB, and the 1A build at
  1,118-1,195 MB on 2026-12-11. The peak follows Chrome's collector, so judge by repeated runs or by
  the held figures, never by one run. Every 1B run ended at 12/12 after one press of Keep checking
  (about 15 s); Verify all alone proves 8/12 on this machine, and the 1A build stops there. At a measured
  4.45x slowdown (a CPU cap on Chrome's renderer processes, since DevTools throttling does not slow
  workers): "Checked 36 of 10,000 inputs before the time limit", then 12/12 after 138 s, peak 365 MB.
  Comparing the 350k workbook with a second copy of itself: 2.7 s, peak 478 MB. 0 CSP violations and 0
  console errors in all runs.
- **Keep checking (P1-2, item 6):** a re-test the clock stops is a `CutShort` (cell, tests done, tests
  planned), shown in Patch & Export as "Checked N of 10,000 inputs before the time limit: …" with a Keep
  checking button. `KEEP_CHECKING` goes on from the test it stopped at until 200 tests held
  (`MIN_HELD_RUNS`, the same bar as before; it does not run all 10,000), at most 10 minutes a check, and
  Stop keeps the tests made. Rules the audit could not finish get the same button.
  `tests/unit/keep-checking.test.ts` (7).
- **Phantom Links Finder (item 5):** pure `src/core/link-finder.ts` and `package-xml.ts` read the package
  XML (ExcelJS drops most places a link hides). Formulas, defined names with hidden ones, charts, data
  validation, conditional formatting, also sparklines, shapes, form controls, tables, and pivot
  sources. Shown in Structural Scan (`LinksSection.tsx`). `tests/unit/link-finder.test.ts` (17): three
  planted fixtures, each compared with the exact list, so a missed or an extra place fails.
- **Diff (item 4):** pure `src/core/workbook-diff.ts` and `row-align.ts`; `placedFormula` and
  `renameSheets` in `patch-family.ts` move each old formula to where its references went before
  comparing. Worker request `COMPARE`; toolbar button Compare; `DiffView.tsx` takes the workbook area
  until it is closed or an audit starts. Edits in the open workbook are part of the comparison.
  `tests/unit/workbook-diff.test.ts` (5 pairs, exact output, plus the reverse direction and external
  references) and `tests/unit/diff-text.test.ts` (7).
- **Found by the browser check and fixed:** a re-saved `[1]Rates!$B$2` came back as `'[1]Rates'!$B$2` and
  was listed as a changed name; Re-check dropped the links list; Start audit ran hidden behind an open
  comparison.
- **Browser check** (headless Chrome 158 against `out/` with the `vercel.json` headers): the demo's one
  planted link is listed, also after an edit and Re-check; a changed copy of the demo gives exactly the
  planted changes ("1 sheet added and 2 rows added. 1 value and 24 formulas changed."), Swap sides,
  click-to-cell, and a refused file work; 0 CSP violations, 0 console errors, 0 exceptions, 0 fetch/XHR,
  0 off-origin requests.
- **Done Gate (final code):**
  all exit 0: `npm run typecheck` 5 s; `npm run lint` 20 s; `npm test` 44 files, 883 tests, 130.70 s;
  `npm run test:props` 5 files, 12 tests, 19.09 s; `npm run test:hooks` 34/34, with the core boundary
  scan; `npm run test:scale` 1 test, 280.70 s; `npm run build` 6 static routes. The browser check was run
  again on that build and passed.
- **Locked files:** `tests/properties/`, `fixtures/`, `tests/stress-workbooks/`, and
  `tests/regression-workbooks/` are unchanged.
- **Known limits** (`KNOWN_LIMITATIONS.md`): links built as text (`INDIRECT`) and `HYPERLINK` targets are
  not found; Compare ignores formats, charts, and column widths; rewritten blocks over 250,000 row
  pairs are paired in order.
- **Still open for the owner (from 1A):** the placeholders in `src/components/site/storefront.ts`, the
  refund window, and a lawyer's review of the legal pages.
- **Review after the push (2026-12-16), three fixes in a commit of their own:**
  - `scripts/ci/guard-locked.mjs` failed a push whose last pushed commit had been amended away (the red run
    of `feat/phase-0-1a` at `a8cda9f`): a CI checkout lacks that commit. It now checks the whole branch
    against `main` then, and stops with exit 2 when `main` itself was rewritten. Replayed with that push:
    the old script exits 2, the new one passes. `tests/unit/guard-locked.test.ts` (4). The old run stays red.
  - Compare said nothing when only the order of the sheets had changed (a 3D reference such as
    `SUM(Jan:Mar!A1)` depends on it). `WorkbookDiff.tabOrder`, a sentence in the summary, and a "Tab order"
    entry in the list. The list's own entries can no longer be mistaken for a sheet called "names".
  - Outdated lines here, in `docs/ROADMAP.md`, and in `KNOWN_LIMITATIONS.md`.
  - Extra check, not kept as a test: 4,000 random sheets, each compared with itself and with one edit, one
    inserted row, and one deleted row; every report was right.
  - Checks, all exit 0: typecheck 6 s; lint 18 s; `test:hooks` 34/34; build 29 s; `npm test` 45 files,
    891 tests, 126.14 s; `test:props` 12, 18.48 s; `test:scale` 1, 271.28 s. Browser check on that build:
    the Phase 1B flow and a copy of the demo with its tabs reordered; 0 CSP violations, 0 console errors,
    0 fetch/XHR.
- **Next:** wait for the owner. Pushing the review fixes and starting Phase 2 each need a go-ahead.

## Phase 1A: storefront, landing redesign, Try Demo (2026-12-10, `docs/ROADMAP.md`)

Approved by the owner after Phase 0, with Phase 1 split into 1A and 1B. Phase 1B
(RAM diet, Diff MVP, Phantom Links Finder, P1-2) is the section above.

- **Option (b):** `vitest.config.mts` has a `scale` project holding only
  `tests/unit/stress-06-mega-scale.test.ts`. `npm test` runs `--project=!scale`; `npm run test:scale`
  runs it alone; CI has a separate `scale` job (45 min timeout). First measured run of `npm test`
  without it: 142 s (36 files, 814 tests), against ~363 s with it and the 196.46 s baseline.
- **Demo workbook:** `tools/generate-demo-workbook.ts` (`npm run demo-workbook`) writes
  `demo/saas-operating-model.xlsx` deterministically (same bytes on every run; sha256 `f3ecdabb…cca09`,
  124,206 bytes): Assumptions (2 named inputs), Customers (1,600 accounts), Model (24 months of
  actuals); 19,449 cells, 3,297 formulas, all `Verified`. Three planted families: `Customers!K2:K1601`
  `=J2/H2` (1,600 copies, the "fix every copy" case), `Model!F5:F28` `=(B5-C5)/B5`, `Model!I5:I28`
  `=(E5-MinCash)/H5`; one phantom link (`FX_EUR_USD` → `[1]Rates!$B$2` in "FX Rates 2024.xlsx", read by
  no formula). Every formula reads its own row and named inputs only: a month-on-month cash chain made
  Verify all take ~60 s, the row-local design takes ~15 s. Node session flow: load 0.53 s, audit 1.0 s
  (6 rules fail, 3 candidates), Verify all 14.6 s (3/3), download 1.9 s (`.verified.xlsx`, 1,648 family
  cells patched, nothing omitted, the link kept), re-audit 6/6 passed. `tests/unit/demo-workbook.test.ts`
  (3, `heavy` lane) checks the properties, not the bytes, so an Excel-saved copy can replace the file.
- **External links on export (found while building the demo):** ExcelJS 4.4 dropped
  `xl/externalLinks/*` and `<externalReferences>` but kept `[1]…` formulas and names. New pure
  `src/core/external-links.ts`; `writeWorkbook` restores the links (relationship type and namespace
  copied from the source). `tests/unit/external-links.test.ts` (4); `export-loss.test.ts` still 28/28.
- **Try Demo without fetch:** `next.config.ts` adds an always-inline `asset` rule for `.xlsx` (Next's
  asset generator `filename` option breaks `asset/inline`); `src/components/demo-workbook.ts` does
  `import("../../demo/saas-operating-model.xlsx")` and decodes with `atob`; source kind `sample` became
  `demo`; the `fetch` in `WorkbookWorkspace.tsx` is gone. `SampleMenu.tsx`, `scripts/copy-fixtures.mjs`,
  the predev/prebuild hooks, the `public/fixtures` copy and its ignore rule, and the `page.tsx` readdir
  are deleted. Hover or focus on Try Demo loads the chunk and starts a spare worker
  (`prewarmWorker`, `src/worker/client.ts`); Browse files prewarms the worker too.
- **CSP:** `vercel.json` `connect-src 'none'`. `privacy-claims.test.ts`: no network API at all, the demo
  loads by `import()`, no `next/link` import (it prefetches page data), absolute URLs only as https
  checkout links in `src/components/site/storefront.ts`. ESLint `@next/next/no-html-link-for-pages` is
  off with the reason in `eslint.config.mjs`.
- **Landing (P1-5, P2-1 to P2-6):** `Landing.tsx` rewritten: `ds-grid-paper` on the root (it now also
  sets the paper background colour), wordmark-only `SiteHeader`, two-line `h1`, dashed drop zone with
  Browse files and Try Demo, one privacy line, feature sections without dividers or buttons, footer
  links (not inside a new tab). Window-level capture-phase `dragenter/dragover/dragleave/drop` guard
  and one full-window overlay in `DreadSheetApp.tsx`. `use-reveal.ts`: IntersectionObserver fade-up
  for sections below the fold and paused demo loops off screen; static under reduced motion.
  Refusals no longer repeat the file name ("report.pdf is not an .xlsx workbook…").
- **Storefront (item 1):** `/pricing`, `/terms`, `/privacy`, `/refund` (`src/app/*/page.tsx`, static,
  metadata) with `src/components/site/SiteChrome.tsx` and `storefront.ts`. Owner placeholders (shown
  marked until set): seller legal name, contact email, governing law, PDF report ship date, three
  Paddle checkout links; refund window 30 days is a proposed default. Legal texts need a lawyer's
  review. `tests/unit/storefront.test.ts` (6).
- **P2-8:** Kiro spec `02-loader-and-landing-fixes`: task 3 closed as superseded, task 4 updated
  (verification ran here; its commits need a git repository and the owner).
- **P2-9:** `workbook-census.ts` merge and cell-address patterns accept single quotes; test in
  `workbook-scale.test.ts`.
- **Browser check:** installed Chrome 158, headless, temporary
  profile, driven over the DevTools protocol (`scratchpad/chrome-check.mjs`) against `out/` served by
  `scripts/serve-out.mjs` with the `vercel.json` headers. Start page at 375/768/1280/1920 and the four
  storefront pages at 375/1280: 0 console errors, 0 exceptions, 0 CSP violations, 0 fetch/XHR, 0
  off-origin requests, no horizontal overflow, grid on the root covering the page with no band over
  it, minimum text contrast 5.27:1. `h1` lines: 2 at 1280 and 1920, 3 at 768, 5 at 375. Motion: 4
  sections wait below the fold and all show after scrolling; under reduced motion none wait and 0
  animations run. Drops through Chrome's own drag events: a PDF gets the refusal alert and the page
  stays; an `.xlsx` on the page margin opens in a tab; an `.xlsx` dropped on a modal `<dialog>` over a
  workbook opens in a new tab. The demo opens on Logic Rules (6 rules) and its audit reports "6
  problems found · 3 fixes ready to verify". Try Demo press to grid (final build): 0.82-0.91 s with a
  150-300 ms hover (cold or warm cache); 1.03-1.10 s with no hover (the worker's own load is ~0.75 s).
  Mobile 375 px at 4x CPU slowdown over three runs: CLS 0, LCP 136-348 ms, load 608-723 ms, 813 KB,
  13 requests (localhost, no network throttling). Print media shows every section (a print rule added
  after a full-page capture showed unscrolled sections blank).
- **Lighthouse (2026-12-11, 13.8.0 mobile, installed in the scratchpad only, local `out/` without
  compression):** start page over three runs: Performance 84/86/85, Accessibility 98, Best Practices
  100, SEO 91; FCP and LCP 1.1 s, TBT 540-630 ms, CLS 0.001. Pricing, Terms, Privacy, Refund:
  Performance 94/95/97/96, Accessibility 100. The SEO 91 is caused by our own CSP: `connect-src 'none'`
  blocks Lighthouse's fetch of robots.txt.
- **Start page speed (2026-12-11, the P2-6 gate):** the first diagnosis (looping animations) was wrong:
  scores fall near 85 or near 95 at random on the same build, and with every loop off it still scored
  85. The causes: (1) when Lighthouse launches Chrome, the main thread waits for Chrome's graphics
  process (60-110 ms, times 4), which pushes the first layout into the counted window; as built,
  `--disable-gpu` gave 93-96 in five of five runs, and Pricing loses points the same way; (2) layout of
  five off-screen sections, twice (the web font's arrival is the second); (3) the workbook editor in
  the start page's script. Fixes: `content-visibility: auto` with measured placeholder heights on
  `[data-reveal]` sections, and on the "How it works" tile on phones; loops (`[data-loops]`) run only
  while `use-reveal.ts` reports them on screen, so none run while the page loads; the editor moved to its
  own chunk (`src/components/workspace-chunk.ts`; start page script 174 KB to 50 KB), preloaded on
  hover, focus, or drag, with a plain error and a working retry if it fails to load; `<main>` on the
  start page. Tried and dropped: removing the Arial fallback face (CLS 0.095).
  After: Performance 96-97 in a running Chrome (7 runs, median 97; 93-95 before), 89-92 on a fresh
  launch (7 runs, median 91, the stall in all seven; 82-94 before, median 85); Accessibility 100; CLS
  0.001; storefront pages 99 in a running Chrome. Browser check: 24 checks, 0 errors; at 412, 768, and
  1280 px no loop runs off screen and no scroll jump; Try Demo 0.78-0.91 s with hover, 0.99-1.10 s
  without (unchanged). Three new tests in `tests/unit/landing.test.ts`. Checks, all exit 0: typecheck,
  lint, `npm test` (39 files, 838 tests, 138.19 s), `test:props` (12), `test:hooks` (34), build.
  `test:scale` was not re-run: no engine code changed.
- **Git (2026-12-11):** `.git` sat one folder above the project, so it showed every tracked file as
  deleted. It is now in the project root, and Phase 0 and Phase 1A are on `feat/phase-0-1a`, branched
  from `origin/main` at `d5c4660`. Earlier "no `.git`" notes are out of date. The branch stops tracking
  `.kiro/hook-audit.log` (P2-7). Nothing is pushed without the owner's approval.
- **Done Gate (all exit 0):** `npm run typecheck` 5 s; `npm run lint` 18 s; `npm test` 39 files, 835
  tests, 138.28 s (wall 141 s; baseline 196.46 s); `npm run test:props` 5 files, 12 tests, 19.91 s;
  `npm run test:hooks` 34/34 with the core-boundary scan; `npm run test:scale` 1 test, 344.31 s;
  `npm run build` (6 static routes: `/`, `/pricing`, `/terms`, `/privacy`, `/refund`, `/_not-found`).
  The print CSS rule came after the test run; the final build and browser check include it.
- **Locked files:** against the original ZIP, `tests/properties/`, `tests/regression-workbooks/`,
  `fixtures/`, `tests/stress-workbooks/` 0 differ; 48 modified, 38 added, 3 deleted
  (`.kiro/hook-audit.log`, `scripts/copy-fixtures.mjs`, `SampleMenu.tsx`).
- **Next (done):** the owner reviewed Phase 1A and approved Phase 1B.

## Phase 0: fix and stabilize (2026-12-10, `docs/ROADMAP.md`)

Workspace: a ZIP of `main` at `d5c4660` on a Windows 11 machine (16 logical CPUs, 16 GB, Node 24.16.0,
npm 11.13.0). There is no `.git`, so nothing is committed or pushed, P1-6 is skipped, and the P2-7
untrack step does not apply. Only Phase 0 is done; Phase 1 waits for the owner's approval.

- **P0-4 Redo:** pure `src/components/edit-history.ts` (`runEdit`, `editShortcut`); the workspace and
  grid use it. `tests/unit/edit-history.test.ts` (27).
- **P1-3 HF leak:** `buildParityInstance` destroys a half-built instance. `hf-parity-build.test.ts` (3).
- **P0-2 Zip bombs:** `src/core/zip-limits.ts` (central directory + ZIP64, then a streaming inflate
  counter; 256 MB total, 128 MB per part, ratio 250 over 16 MB, 20,000 entries); every census read goes
  through it. `load-limits.test.ts` (15) with generated bombs from `tests/unit/support/zip-bomb.ts`.
- **P0-3 Error classes:** `src/core/load-failure.ts`; the adapter's catch-all is split into
  FILE_TOO_LARGE (limits, out of memory), PARSE_FAILED (damaged data, a damaged part named in words),
  ENGINE_FAILED, and INTERNAL with a `DS-LOAD-*` diagnostic. `load-errors.test.ts` (31).
- **P1-1 Deterministic tests:** `src/core/run-budget.ts`; Vitest sets `runCount`
  (`tests/setup/run-budget.ts`), so no `interruptAfterTimeLimit` and nominal plan costs; the browser
  keeps `wallClock`. Vitest projects: unit, properties, heavy, stress (own timeouts, all in parallel:
  `fileParallelism: false` put them in a trailing sequential phase, ~500 s against ~340 s). Requirement
  11.13 amended. The 06 flow moved to `stress-06-mega-scale.test.ts`; its time checks are runaway
  guards (180 s per Verify, was 45 s; 900 s per flow, was 240 s). Under run count the flow is about
  330 s here: load 9, audit 25-28, Verify all 80-85 (LATAM 56-59, 200 consolidation retests), export 34,
  re-audit 176-182 (I9-I12 run 776/776/200/200 planned tests at 33-37 s each). Real cost per work unit
  is ~2.5e-4 ms here against the nominal 3e-5. A larger heap changes nothing (8 GB: 332 s).
  `npm test` took ~340 s with every lane in parallel and ~363 s with properties first, against the
  196.46 s baseline: the ≤10% target is not met.
  With every lane in parallel, one of six runs failed. P12 in `tests/properties/` (locked; its own
  10 s `interruptAfterTimeLimit`) stopped after 195 of its 200 `.xlsx` round trips. The `properties`
  project now runs first in its own `sequence.groupOrder` group (Vitest awaits each group before the
  next), and unit, heavy and stress run together after it.
- **Done Gate (final tree, 2026-12-10):**
  - `typecheck` and `lint`: exit 0.
  - `npm test` ×3: 37 files and 815 tests each, in 362.36 s, 364.58 s and 362.79 s.
  - `test:props`: 5 files, 12 tests.
  - `test:hooks`: 34/34.
  - `build`: exit 0.
  - Against the ZIP, all four locked folders have 0 differing files. 34 files changed, 22 were added
    and 1 deleted (`.kiro/hook-audit.log`).
- **P0-1 Export honesty:** contracts 1.6.0 (`EXPORT_OMITS_PARTS`, `OmittedPart`,
  `WorkbookModel.omittedParts`, `VerificationReceipt.omittedParts`); `src/core/export-loss.ts` lists
  at load what ExcelJS 4.4 drops (found by exporting each kind: charts, shapes, absolute pictures,
  pivots and caches, slicers, timelines, threaded comments, controls, VBA; cell-anchored pictures and
  notes survive). UI: list before download, "Download anyway" for both downloads, banner and load
  warning, receipt line. `export-loss.test.ts` (28) checks the list equals what an export drops.
- **P0-5 Privacy copy:** "No network" claims replaced ("Your files never leave this browser", "No
  uploads · No accounts · No analytics", "Check it yourself: DevTools → Network").
  `privacy-claims.test.ts` backs them (source scan, dependencies, CSP).
- **P0-6 Headers:** `vercel.json` (CSP and hardening headers on `/(.*)`); `scripts/serve-out.mjs`
  serves `out/` with them for the browser check.
- **P1-4 CI:** `.github/workflows/ci.yml` + `scripts/ci/guard-locked.mjs` (checked in a scratch git
  repo: passes clean changes, fails edits/deletes under `tests/properties/` and a committed log).
- **P2-7:** `.kiro/hook-audit.log` ignored after the `.kiro/**` negation and deleted (172 bytes). The
  hook self-test's `--scan` case wrote the real log when it failed; it now uses the temporary log like
  the other cases (`scripts/hooks/selftest.mjs`).
- **Found at the gate:** `load-failure.ts` matched pako's "invalid window size", and the core-boundary
  scan reads the word `window` as the global. That message only comes from zlib headers, which jszip
  never inflates (`raw: true`), so the alternative was removed. CI sets `NEXT_TELEMETRY_DISABLED`.
- **Browser check** (built `out/` served by `scripts/serve-out.mjs` with the `vercel.json` headers, in
  the desktop app's browser pane):
  - All 16 refusals were plain messages: zip bombs at 300 MB, 2.6 GB, a lying directory and ZIP64 5 GB;
    XXE; billion laughs; csv, docx, pptx, xls, xlsb; an empty file and an empty zip; encrypted;
    truncated; `.xlsm`. Each took 0.2-0.6 s including the fetch. The first, the 300 MB bomb, was read
    after a fixed 2.5 s wait, so it was not timed.
  - `vba-inside`, `xss-payloads` and `dde-cmd` open in tabs with no script run (`alert` never called).
  - `chart-plan`: banner, "will not include: 1 chart" list, "Download anyway" (Cancel and confirm,
    both for the verified file and for the edited copy), receipt line, "Not included" parts.
  - `plain-plan` and the `saas-runway` sample: no list and no prompt; audit, Verify all, download.
  - Redo works through Ctrl+Y, Ctrl+Shift+Z and the button.
  - 6 workbook tabs open at once; 0 console messages, 0 CSP violations, every request same-origin.

## Spec 02-loader-and-landing-fixes (in progress, nothing committed or staged)

Task 1.1 (review and complete the core changes), 2026-12-05:
- Changed `src/core/workbook-adapter.ts`: `sha256Hex` runs right after the read boundary, before
  `buildEvaluatedInstance`; every step after the build is in a try that calls `hf.destroy()` before
  the error leaves (it becomes INTERNAL); the module comment lists design.md's 9-step pipeline.
- Changed `src/core/workbook-census.ts`: in a package that gets an `excelJsPlan`, the comments, VML
  drawings, tables, and drawings (with the drawing's `.rels`) that its worksheets reach are renamed
  too. Reason: ExcelJS 4.4 throws in `worksheet-xform.js` `reconcile` when a sheet refers to one it
  skipped, so an `XL/` or relocated package with a note or a table gave "not a valid .xlsx
  workbook". `excelJsPlan` is now async and reads sheet `.rels` only when a plan exists; worksheet
  numbering moved into the shared `numberedNames`. `sha256.ts` and `xlsx-exporter.ts` matched
  design.md and are unchanged.
- Verified: typecheck and lint clean; the 7 test files of task 1.1 pass (132 tests); `npm test`
  29 files, 664 tests; `tests/properties/` 0 diff lines. One-off tsx probes in
  `/private/tmp/dreadsheet-probe/` (deleted): the Regression_Workbook without Web Crypto gives the
  same model and ledger as with it (6 sheets, 84,858 cells, 4,686 formulas, 0 warnings, 4,686
  Verified, sha256 `a7c8957b...29d4`, about 0.35 s); a workbook with notes, a table, an image, a
  hyperlink, a merge, and a defined name loads the same under all 6 design.md variants, with
  census count = `nonEmptyCellCount`; `exportEdited` on the XL/, mixed-case, and relocated
  variants gives the same bytes with and without Web Crypto and reloads with both sheets, the
  edit, and the name; none of the 26 fixture, stress, hostile, and regression workbooks gets a plan.
- Open for the orchestrator: design.md (workbook-census section, Decision 3) still says comments,
  drawings, and tables keep their names and are left out of an export; they are now kept. Media
  still keep their names, so images in an XL/ or relocated package are dropped from an export.
  Unchanged from before this spec: comments outside ExcelJS's layout in a package whose main parts
  use Excel's names (for example `xl/comments/comment1.xml`) still fail, since no plan is made.
- Next (done below): task 1.2.

Task 1.2 (`tests/unit/workbook-census.test.ts`), 2026-12-05:
- New `tests/unit/workbook-census.test.ts`, 35 tests: one ExcelJS workbook (shared strings,
  number formats, formulas on 2 sheets with cross-sheet references, a defined name, a merge, a
  note, a table, an image, a hyperlink) and 7 variants (leading "/", `XL/`, mixed case with
  matching targets, `xl/book.xml` named in `_rels/.rels`, `spreadsheet/` with `main.xml` and
  `page1.xml`, single-quoted workbook and `.rels` XML, openpyxl-style comments, VML, and table
  targets), each compared with the original on the whole model (but `byteLength` and `sha256`)
  and every ledger entry, with census count = `nonEmptyCellCount`; 9 single-link cases; the
  `xl/workbook.xml` fallback; Property 1 (25 runs) and Property 2 (50 runs), seed 4242; the
  Regression_Workbook with and without Web Crypto and through `Session.load`; 6 refusals; 3
  error-attribution cases (unclosed worksheet XML, a throwing read after ExcelJS parsed, a
  rejected digest); edited copies of the mixed-case and relocated variants.
- The openpyxl-style variant was refused before the change (PARSE_FAILED `unreadableWorkbook`;
  ExcelJS threw "Cannot read properties of undefined (reading 'comments')"), and so were an
  absolute table or VML target alone and a drawing, comments part, VML, or table part in other
  letter case. A drawing's `.rels` in other letter case loaded but lost the image.
- Changed `src/core/workbook-census.ts`: `excelJsPlan` reads every worksheet's `.rels` on every
  load and returns a plan when `excelJsFindsLinks` is false, that is when the key ExcelJS 4.4
  looks a comments, VML (only for a sheet with notes), table, or drawing target up by is not the
  key it files the part under, or a drawing's `.rels` is filed under another name. `SHEET_LINKS`
  now carries ExcelJS's load pattern, key, and lookup for each kind. A plan may rename nothing;
  `excelJsBytes` then only rewrites the targets. This resolves the open point above.
- Verified: `npm run typecheck` and `npm run lint` exit 0; the new file passes (35 of 35, about
  2.3 s); the 8 earlier files (hostile-files, workbook-adapter, workbook-scale, fixtures,
  xlsx-exporter, export-honesty, sha256, stress-workbooks) pass (154 of 154); `npm test` 30 files,
  699 tests; `tests/properties/` 0 diff lines. None of the 18 workbook packages in `fixtures/`,
  `tests/stress-workbooks/` (hostile suite included), and `tests/regression-workbooks/` gets a plan.
- Known and not covered: images are lost in the `XL/`, mixed-case, and relocated variants, on load
  and in the edited copy (media keep their names, design.md Decision 3); the census reads merges
  and cell addresses in worksheet XML only in double quotes (Requirement 1.6 covers the workbook
  and `.rels` XML only).
- Next (done below): task 1.3.

Task 1.3 (digest and export tests, the regression workbook's record), 2026-12-05:
- `tests/unit/sha256.test.ts`: Property 3 (tag `Feature: 02-loader-and-landing-fixes, Property 3`), 200 runs,
  seed 4242, inside `withoutWebCrypto`: `sha256Hex` equals Node's `createHash("sha256")` on byte arrays up to
  4,096 bytes. It uses `fc.uint8Array({ maxLength: 4096, size: "max" })`. Reason: fast-check 4.11's default
  size ("small") caps the arrays at 10 bytes even with `maxLength`, so without `size` no run would leave the
  first 64-byte block. With it, the seed-4242 sample spans 0 to 4,087 bytes (median 1,609; 177 of 200 over
  64 bytes). The 5 earlier cases are unchanged.
- `tests/unit/xlsx-exporter.test.ts`: new describe "exportPatched without Web Crypto (02-loader-and-landing-fixes,
  Requirement 5.3)". One verified `saas-runway.xlsx` patch (the file's `verified` helper and runway rules),
  exported with and without `crypto.subtle`, gives equal bytes and equal receipts, and `patchedSha256` equals
  Node's SHA-256 of the bytes. Other cases unchanged.
- New `tests/regression-workbooks/INDEX.md`: purpose, the file table, where the file came from, why it is kept,
  what loading it must give, the test that checks it, and how to add a file. Size 756,321 bytes and SHA-256
  `a7c8957b...29d4` checked with `wc -c` and `shasum -a 256`; byte-identical to
  `~/Downloads/05-global-budget-85k.partially-patched.xlsx`. Correction to the task brief: the export guards
  9 FX divisions, not 14 (`APAC!N2:N3`, `EMEA!N2:N3`, `AMER!N2`, `Consolidated_HQ!B2:B5`), counted in the
  sheet XML and in the loaded model; the source workbook holds no `IF`.
- `.kiro/steering/structure.md`: one folder-map row for `tests/regression-workbooks/`, nothing else.
- Digest timings of `sha256Hex` (its private copy of the input included), 3 runs each, Apple M5 (`uname -m`
  arm64), 16 GB, Node v26.10.0, one-off `npx tsx` script in `/private/tmp/ds-sha-timing/` (deleted). Every
  digest matched Node's. The first run of each row includes warm-up.

  | Input | Bytes | Path | Runs (ms) | Min (ms) | Median (ms) |
  | --- | ---: | --- | --- | ---: | ---: |
  | Regression_Workbook | 756,321 | JavaScript | 8.5, 2.6, 2.6 | 2.6 | 2.6 |
  | Regression_Workbook | 756,321 | Web Crypto | 2.5, 0.4, 0.4 | 0.4 | 0.4 |
  | `new Uint8Array(MAX_FILE_BYTES)` | 52,428,800 | JavaScript | 179.3, 176.8, 171.8 | 171.8 | 176.8 |
  | `new Uint8Array(MAX_FILE_BYTES)` | 52,428,800 | Web Crypto | 36.5, 18.8, 18.2 | 18.2 | 18.8 |

  The JavaScript path hashes about 280 MB/s, 6 to 9 times slower than Web Crypto; at the 50 MB limit it adds
  under 0.2 s per digest on this machine.
- Verified: `npx vitest run tests/unit/sha256.test.ts tests/unit/xlsx-exporter.test.ts` 2 files, 35 of 35
  (6 and 29); `tests/unit/workbook-census.test.ts` still 35 of 35 with `INDEX.md` in the folder it scans;
  `npm run typecheck` and `npm run lint` exit 0; `tests/properties/` 0 diff lines. Nothing staged or committed.
- Next (done below): task 2, the Phase 1 checkpoint: `npm run typecheck`, `npm run lint`, `npm test` over every
  file, the `tests/properties` diff check, and the Phase 1 summary here, then stop for the user's go-ahead.

Phase 1 checkpoint (task 2), 2026-12-06. Phase 1 is done; nothing is staged or committed:
- Root cause: on a browser page without `crypto.subtle` (the static export opened over plain http from an
  address other than `localhost`), `sha256Hex` threw after ExcelJS had parsed the file, and `loadWorkbook`
  reported every failure after parsing as the file's `unreadableWorkbook` Load_Message. It is the only cause
  found that reproduces the reported message; how the reporter opened the app is not confirmed. Separately,
  the census read fixed part names, so valid packages with case or path variants were refused or lost
  sheets, and ExcelJS 4.4 threw on worksheets whose comments, VML, tables, or drawings were not under its
  own names (for example openpyxl's absolute targets).
- What changed (uncommitted):
  - `src/core/workbook-census.ts`: finds the workbook part through `_rels/.rels` (any case, leading "/",
    single or double quotes) and the worksheets through its relationships; `excelJsPlan` and `excelJsBytes`
    give ExcelJS a stored copy with Excel_Part_Names and rewritten targets whenever ExcelJS 4.4 would miss a
    part, and a private copy of the original bytes otherwise; `excelJsBytesOf` for the exporter.
  - `src/core/workbook-adapter.ts`: ExcelJS parses `excelJsBytes`; one read boundary (`WorkbookReadError`,
    PARSE_FAILED `unreadableWorkbook`); the digest runs before `buildEvaluatedInstance`; `hf.destroy()` runs
    before any later error leaves; any other error is INTERNAL ("DreadSheet read X but could not finish
    checking it: reason"); the module comment lists the 9-step pipeline.
  - `src/core/sha256.ts`: FIPS 180-4 SHA-256 in JavaScript when `crypto.subtle` is missing; hashes a private
    copy; a Web Crypto that rejects still reaches the adapter as INTERNAL.
  - `src/core/xlsx-exporter.ts`: `writeWorkbook` loads `excelJsBytesOf(copy)`, so it reads the parts the
    adapter loaded and writes every sheet.
  - `tests/unit/workbook-census.test.ts` (new, 35 tests), `tests/unit/sha256.test.ts` (new, 6 tests, Property 3
    included), `tests/unit/support/web-crypto.ts` (new, `withoutWebCrypto`), `tests/unit/xlsx-exporter.test.ts`
    (1 new case, Requirement 5.3).
  - `tests/regression-workbooks/`: the Regression_Workbook (756,321 bytes, `a7c8957b...29d4`) and `INDEX.md`.
  - `.kiro/steering/structure.md`: the `tests/regression-workbooks/` folder-map row.
  - `.kiro/specs/02-loader-and-landing-fixes/`: requirements, design, and tasks (with `tasks.meta.json`).
- Verified: `npm run typecheck` exit 0; `npm run lint` exit 0; `npm test` exit 0, 30 of 30 files and 701 of
  701 tests in 106.45 s (the 5 property files and their 12 tests included; 28 files and 659 tests before
  this spec); `git diff --stat -- tests/properties` and `git status --short -- tests/properties` empty;
  branch `feat/production-hardening`; `main` at `b2d053277bbf0b8b75ac37675c941d23288b0d15`; nothing staged.
- Digest times (task 1.3, median of 3 runs, Apple M5, Node v26.10.0): JavaScript 2.6 ms on the
  Regression_Workbook and 176.8 ms on a 50 MB buffer; Web Crypto 0.4 ms and 18.8 ms.
- Next: wait for the user's go-ahead on Phase 2 (task 3, the start page in `Landing.tsx` and
  `tests/unit/landing.test.ts`), then Phase 3 (task 4, the Verification_Chain and the two commits).

## Last updated

2026-12-10: Phase 1 committed as `3e24abd` after the full chain passed (typecheck, lint, 30 files and
701 tests, 12 properties, 34 hook cases, build). `feat/production-hardening` pushed to origin, and
Vercel's preview build succeeded. `origin/main` is at `d2c26d9` (a README fix) and production deploys
from it, so production has none of this branch yet. The branch merges cleanly into it; merging needs
the user's approval. Next: the browser check of the regression file on the preview, then Phase 2
(task 3) and Phase 3 (task 4).

2026-12-06: spec `02-loader-and-landing-fixes` Phase 1 (the loader fix) is done and verified, and
uncommitted. Phase 2 waits for the user's go-ahead; see the spec 02 section above.

2026-12-05, production-hardening pass on branch `feat/production-hardening` (from `main` at `b2d0532`;
`main` untouched), committed in four commits tagged `[production-hardening]` (engine, UI, stress
workbooks and tests, docs). Not pushed. The spec is the user's "Kiro Master Prompt" plus its STEP 0-6
follow-up. No new dependencies. `tests/properties/` has 0 diff lines.

## Production-hardening pass

- Done: STEP 0 (branch), STEP 1 (multi-cause fixes), STEP 2 (350k speed), STEP 3 (tests),
  STEP 4 (docs: `docs/ARCHITECTURE.md`, `KNOWN_LIMITATIONS.md`, `INDEX.md`, steering
  `spreadsheet-engines.md`, `structure.md`, `design-system.md`, and `v2_deferred.md`), STEP 5, STEP 6
  (four commits on `feat/production-hardening`; `main` untouched; not pushed).
- STEP 5 is complete by the user's decision: the full-flow browser runs on the run-2 workbooks
  02, 05, and 06 legacy were skipped, since Node tests and the probe sweep cover them.
- Headless Chrome results on the production build (raw CDP driver in `/private/tmp`, since deleted):
  start page at 1024/1280/1440 px 18 of 18 checks; 5 tabs at once (03, 04, 05, xss, 350k) 16 of 16,
  worker heap 195 MB -> 16 MB after closing the 350k tab; live editing 10 of 10; 350k full flow
  11 of 11 (load 2.3 s, audit 5.4 s, Verify all 18.5 s, download 6.9 s `.verified.xlsx` 12/12,
  re-audit 29.3 s "No break found"; worker heap after GC 179 MB loaded, 263 MB after Verify all,
  0 MB after closing both tabs; page heap 23 -> 4 MB). 0 console errors, 0 exceptions, 0 requests
  to another origin in every run.
- Bugs found in the browser and fixed: Enter in the formula bar committed twice (two undo steps)
  and Escape committed the draft (`FormulaBar.tsx` `leave()`); a no-op edit no longer records an
  undo step (`applyEdit`).
- Never commit `.kiro/hook-audit.log`, `out/`, `public/fixtures/`, or temp files.
- Verified 2026-12-05: `npx tsc --noEmit` clean, `npx eslint .` clean, `npx vitest run` 28 files,
  659 tests (566 before this step), 112 s. The 350k case alone takes about 75 s.
- Engine (src/worker/session.ts):
  - Multi-cause: `refine` (second cause in the same formula: combined guards, `refinedFrom`);
    `prerequisiteFor` (second cause upstream, e.g. LN over a VLOOKUP that can miss: the lookup's
    guard is verified first, then the fix again; `PATCH_VERIFIED.prerequisites`,
    `PatchCandidate.prerequisiteOf`); follow-ups after a verified fix (`retestOpen`, `followUpOf`).
  - `failedPatchIds`: a failed proposal stops blocking cells (`pendingCells`); `recheckWaiting` tests
    the cells that waited on it under the fix they waited with. `settleWaiting` keeps every verified
    fix's waiting/uncovered lists current; changes go to the UI as `PATCH_VERIFIED.rechecked`.
  - Retests credit each rule that held (`RetestOutcome.held`), so a cliff rule on the same cell no
    longer hides a proven no-error rule.
  - Bug fixed: `siblingChecks` hung forever for a family with exactly 4 sampled copies (float LCG
    multiply). Now `sampleIndexes` with `Math.imul` and a bounded fallback.
  - 350k: pilot-sized plans (`runRule`, min 200 runs, disclosed via `planned`/`costMs`), combined
    consolidation retest on the session instance (`withFixesWritten` + `retestTogether`).
- UI: `tab-state.ts` (pure tab transitions, used by DreadSheetApp); `candidatesAfterVerify` and
  `verificationsAfterVerify` in audit-state.ts (used by WorkbookWorkspace); `~origin` rule ids are
  named after the guarded cell (`withOriginRules`, `ruleIdsText`); PatchPanel lists only cells still
  open (`fixedSubjects`).
- New tests: `tests/unit/{workbook-tabs,live-editing,chained-fixes,stress-workbooks,
  production-helpers,landing}.test.ts`, helper `tests/unit/support/flow.ts` (Verify all as the UI runs it).
- Probes (not in the repo): `/private/tmp/ds-probe/` (`audit-all.mts`, `multi.mts`, `stress-facts.mts`).
  Sweep on 2026-12-05: stress 01-05 and run-2 01-06 match the results above (run-2 04 14/14, 05
  16/16, 06 legacy 9/9 verified; run-2 02 3/4, cliff open by design).

## Earlier pass

2026-12-05, TDD hardening pass on branch `kiro/final-fixes`, committed as
`[fix-tdd-master] fix P0 truthfulness, _xlfn.XLOOKUP, hostile files, and UX clarity`. Not pushed, not
merged. The user's prompt is the spec (audits #1-#3 in `../dreadsheet-audits/repo-audits/`). No new
dependencies. `tests/properties/` has 0 diff lines; `UNLOCK_PROPERTIES` was never created.

## TDD hardening pass ([fix-tdd-master])

- Process: new tests written first and run red (42 assertion failures + 3 missing modules), then fixed.
  New: `tests/unit/{hostile-files,engine-parity,export-honesty,audit-state,format}.test.ts`. Updated unit
  tests that pinned the old bugs: raw ExcelJS message for non-zip bytes (adapter), INDIRECT dependents
  labeled `Verified` (preflight-ledger, 2 tests), all-number/mixed ID columns flagged (instant-scan).
- Contracts 1.3.0 -> 1.4.0, additive: `CellTrustEntry.dependsOnUnsupported`, `FuzzFailureReport.monotonicPair`
  (`MonotonicPair`). Protocol: `FUZZ_DONE.parityWarnings`, `PatchCandidate.family`,
  `PATCH_VERIFIED.fixedValue`, `ExportCoverage.{alsoPassingRuleIds, familyCells, patchedFamilyCells,
  uncoveredFamilies, parityWarnings}`.
- Core: `workbook-signature.ts` (OLE2 / non-PK / `.xlsm` messages; pure, also used by the main thread);
  census `hasWorkbookPart`; adapter returns plain `PARSE_FAILED` messages, `properties?.date1904`, catch-all
  for half-built ExcelJS state. `hf-parity.ts`: `engineFormula` strips `_xlfn./_xlws./_xlpm./_xludf.`
  outside strings before HF; `buildEvaluatedInstance` = one cached-only rule for adapter, verifier,
  exporter (scanner constructs + Excel functions HF lacks via new `excel-functions.ts` catalog + add-in
  calls + defined names HF reports unknown while Excel cached a normal value, one rebuild). Trust ledger:
  dependents of Unsupported cells are `Unsupported` with `dependsOnUnsupported` (roots); `#NAME?` reasons
  name the unrecognized function. Compiler 7.7 rejects only root Unsupported subjects; fuzz engine names
  the root cell. `instant-scan.ts`: count/period headers never IDs; numbers flagged only with evidence
  (padded text, `000000` format, fixed-width ZIP/SKU shorter values). `patch-family.ts`: R1C1 relative
  form + contiguous column/row runs.
- P3 conflict (kept P3): "any `#NAME?` vs normal cache is Unsupported" would fail P3 for `NO_SUCH_FUNCTION()`
  (expects `Divergent`). Resolved by flagging only real Excel functions HF lacks, add-in prefixes, and
  unknown defined names; names neither Excel nor HF knows stay `Divergent` with the name in the reason.
- Worker: rules skip non-zero literal divisors, one rule per template (sheet + relative formula) before
  siblings, sheets interleaved, ids in workbook order. Session: rejected outcome naming the INDIRECT/OFFSET
  root instead of "No detected input"; parity warnings; `fixedValue`; export counts a rule only with its
  own verified patch; names `.verified` / `.patched` (parity only) / `.partially-patched` (family or rule).
- UI: `audit-state.ts` pure helpers (auditVerdict, patchCoverage, cellDisplayState, staleness,
  narrateState, replayStepMs, auditBlockedReason, prominentNotices). No tab/sheet/scroll change on audit
  start or end; narrator in the status bar is the single `role="status"` with one action button; 4 grid
  states (`ds-whatif`, `ds-chain`, `ds-broken`, `ds-fixed`, new `cool` token) + legend + "Show original
  values"; formula bar "Test value: X (your value: Y)" hides trust badge; Verify all; stale results block
  download; disabled buttons say why; drop during audit warns; replay capped at 2.5 s; percent fix;
  Technical details collapsibles; landing badge moved to a bottom strip, 3-step strip (04 removed).
- Node check (temp script in /tmp, deleted) on the audit workbooks: s7d zips -> typed messages; s1b, 01
  no false zero findings, s4/02/03/06 still flagged; 03 B16/B17 Unsupported; s6 B7 rule names B2/INDIRECT;
  s2 exports `.verified.xlsx`; s7a exports `.partially-patched.xlsx` "10 of 1,248"; 01 suggested rules now
  include Dashboard!B6/B9 and PnL margins (several time out at 2.5 s, honest).
- Open for the user: `design-system.md` still bans the landing page and lists the old palette (now also
  the `cool` token); formula families are counted, not auto-guarded; IRR non-convergence (no plugin yet);
  2.5 s rule/verify limit on large models; browser check not run (prompt ruled out CDP scripts).
- Follow-up commit (user asked for gaps 2 and 3, TDD again, red run: 19 failures):
  - Plain language at the source: verifier reasons/messages ("with the failing test values", "a cell this
    formula reads", "No automatic fix available: ...", interrupted messages name the stage and no patch
    id), fuzz-engine and compiler 7.7 messages ("cannot be tested"), session export/cancel messages.
    UI: `nameRules` swaps "rule I2" for the rule's sentence (never a cell address like `S!R2`),
    `verifyFailureText` replaces raw `errorMessage`, `trustDisplay` shows "No oracle" as "No Excel value",
    rule ids moved to hover on the Logic Rules list. Unit tests updated: 2 compiler, 4 verifier, 1 fuzz.
  - Disabled controls: `busyReason` gives the specific wait reason; shown next to Upload/Start audit
    (one toolbar line), rule checkboxes/remove, Verify fix/Verify all/Download, the test ID field; titles on
    step buttons and cell-less warnings; visible note for the fixed input selector.
  - Gap 1 stays open by decision: P3 requires `NO_SUCH_FUNCTION()` + saved value = Divergent.
  - Verified: typecheck, lint 0, test 538/538, test:props 12/12, test:hooks 34/34, build, stub 60/60; a
    temporary Node scan of 37 real reason/verify/outcome texts from 6 audit workbooks found 0 jargon hits.

## Scale limits, windowed grid, IRR patches ([fix-scale-patch])

- Limits: `contracts.ts` 1.2.0 -> 1.3.0 (additive). New `MAX_FILE_BYTES` (15 MB), `MAX_SHEETS` (50),
  `MAX_CELLS` (100,000) are the only source; `UPLOAD_LIMITS` now derives from them (kept, old name).
  New `src/core/workbook-census.ts` counts worksheets (ExcelJS's own discovery: workbook.xml sheet ->
  rel target -> `xl/worksheets/sheetN.xml`, chart sheets skipped) and non-empty cells (`<f>`, `<is>`,
  non-empty `<v>`, merge slaves excluded) from the zip, so `TOO_MANY_SHEETS`/`TOO_MANY_CELLS` return
  before ExcelJS parses anything (spy test). The ExcelJS-based checks stay as the authoritative second
  pass. A census that cannot open the zip falls through so ExcelJS reports `PARSE_FAILED` (message test
  unchanged). Census counts equal `nonEmptyCellCount` on all 4 fixtures (test). Messages now name both
  numbers, e.g. "big.xlsx is 15,728,641 bytes (15.0 MB); the limit is 15,728,640 bytes (15 MB)."
- Found and fixed the real scale blocker: HyperFormula 3.5 `hf.batch()` is O(n^2) in the number of writes
  (`UndoRedo.clearRedoStack` re-scans the batch undo entry on every write; CPU profile). 98,606 cells:
  `buildParityInstance` 20.7 s -> 0.16 s by writing inside `suspendEvaluation()` instead (same engine
  state with `undoLimit: 0`). Fuzz writes still use `hf.batch()` (few cells per batch).
- Other O(n^2) paths removed: new `src/core/workbook-grid.ts` range index (rows touched + cells returned)
  in trust-ledger, fuzz-engine `WorkbookIndex`, instant-scan, worker graph; trust-ledger skips the
  Unsupported walk when nothing is flagged (4.7 s -> 31 ms); worker reader counts use row events instead of
  range expansion; per-sheet labels in one pass; rule inference walks closures only for cells with a
  proposal. Recursive walks (trust ledger, fuzz `inputChain`) now use `src/core/workbook-walk.ts`
  `foldDepthFirst` (explicit stack; property test vs. the recursion; 200,000-node chain).
- Smart input scoping (worker): inputs stay "numbers some formula reads"; new `MAX_INPUTS_PER_SUBJECT = 24`
  per subject, ranked: named by a rule, fewer precedent steps, named directly by a formula (not only via a
  range), defined name, workbook order. `FUZZ_DONE.scopes` reports reached vs fuzzed per subject.
- Scoped workbooks (new `src/worker/scope.ts`): each subject's rules run on a copy holding only the
  subject's transitive precedents (same contents, all sheets and names kept), unless the scope is >= 90%
  of the workbook or the workbook has array formulas / expression names (`canScope`). Test: deep-equal
  `FuzzJobSummary` (counterexamples, shrink traces) on scope vs full for every inferred rule of 5
  workbooks. Verification uses the scope only for patches the session synthesized (their guards read
  only cells the original formula reads); any other patch verifies on the full workbook.
- Measured (Node, seed 4242, 10,000 runs/rule): 15,322-cell all-passing table 12.7 s -> 0.8 s;
  in-memory 12,500-cell workbook 1.4-1.8 s; 98,606-cell load 25.8 s -> 0.47 s. Chrome worker: 40,010
  cells 3.0 s, where the 4,000-row total rule hits the 2.5 s per-rule limit ("Timed out", honest; noted
  in KNOWN_LIMITATIONS.md).
- Grid (`LedgerGrid.tsx`): windowed rows and columns (40 rows / 6 columns overscan, steps of 8), spacer
  rows/cols, merges clipped to the window, measured row height, per-sheet scroll positions (recorded on
  scroll; a long sheet's offset no longer leaks into a short one). Removed the 1,000-row cap (now up to
  600,000 drawn rows). `jumpTo(key)` in `DreadSheetApp`: sheet, selection, red target, one-shot scroll
  request (smooth, `auto` under reduced motion). Items in all 4 panels jump: scan findings and load
  warnings, rule sentences, trigger inputs and root-cause cells, patch candidates and the subject title.
  Target style `.ds-target`: 2px `#B0141E` outline, red ink on red wash. A grid click on another cell
  clears it. Rule builder menus list at most 2,000 outputs/inputs ("Use <cell>" picks any other).
- IRR template (`patch-verifier.ts`): `#NUM!` from `IRR(<range or name>[, number guess])` ->
  `IF(AND(MIN(v)<0,MAX(v)>0),<expr with IFERROR(IRR(...),fb)>,fb)`, so loan-irr gets exactly the user's
  `IF(AND(MIN(B2:B7)<0,MAX(B2:B7)>0),IFERROR(IRR(B2:B7),0),0)`. Only when the guarded call is not an error
  under the counterexample and returns the loaded value. A cell guess gets no template. This is the one
  IFERROR (spec Req 13.9 bans blanket wrappers): it wraps the IRR call only, after the explicit
  sign-change guard, for Newton-Raphson non-convergence, which no formula predicts (`[1,-1,1]` test).
  Other argument-guard misses now give exactly "No automatic guard available: no boundary condition
  cleared the counterexample while preserving loaded outputs." (`NO_AUTOMATIC_GUARD`; this reason does
  not name the rule, the UI shows rule ids next to it).
- Verifier: Fix fresh runs = `max(VERIFY_NUM_RUNS, config.numRuns)` (10,000 from the UI), so a re-audit
  with the same seed cannot find a break the proof missed. Preservation adds the workbook as loaded
  (after the 200 seeded assignments, only when every rule passes as loaded) and compares only the patched
  cell and its dependents. `synthesizePatch(..., { hf })` reuses the session instance (inputs restored;
  test), no rebuild per candidate.
- Export (worker): one file with every verified patch. The worker re-loads the written bytes and fuzzes
  every audited rule with the audit's seed/runs/inputs (scoped per rule), then compares every formula
  cell's loaded value. `<name>.verified.xlsx` only when every failing rule passes there; otherwise
  `<name>.partially-patched.xlsx`. Refused when a rule that held now breaks, or a loaded value changed
  although every rule held as loaded. A new audit clears earlier receipts. Protocol: `FUZZ_DONE.scopes`,
  `PATCH_VERIFIED.preservationRuns`, `XLSX_EXPORTED.fullyPatched/coverage/elapsedMs`.
- Patch & Export panel: "Patched X of Y failures", lime "All verified" or amber hatched "Partially
  patched" badge with the unpatched rule ids and the file name it will get, candidate list with status,
  one export button ("Download verified .xlsx" / "Download partially patched .xlsx"), and the re-audit
  report after download (rules fuzzed, seed, runs, preserved cells, patched SHA-256).
- Property lock: the prompt asked to unlock `tests/properties/`, point "the TOO_MANY_CELLS property test"
  at `MAX_CELLS`, and relock. No such property exists (grep of `tests/properties/` and of its git history:
  no TOO_MANY_CELLS, no 10000 limit). The TOO_MANY_CELLS tests are unit tests in
  `tests/unit/workbook-adapter.test.ts`; they used `UPLOAD_LIMITS` and now use `MAX_*` (one stale
  "9,999 numbers" comment fixed). With nothing to edit, the Unlock_File was not created.
- Docs: `spreadsheet-engines.md` upload-limit section (new numbers, census, suspendEvaluation note),
  `v2_deferred.md` limit row, `KNOWN_LIMITATIONS.md` (input cap, per-rule time on huge totals, IRR guard,
  export re-audit). `.kiro/specs/01-engine-core/` still states the old limits (historical spec, untouched).
- Verified (all exit 0): `npm run typecheck`, `npm run lint`, `npm test` (430/430 in 17 files),
  `npm run test:props` (12/12, untouched), `npm run test:hooks` (34/34), `npm run build`. `npm run stub`
  twice: 60 checks, stdout SHA-256 `b71a5544...` byte-identical to the instant-scan entry, so the core
  rewrites changed no deterministic output. Temporary `npx tsx` proof (deleted): loan-irr Load -> Scan ->
  Fuzz -> both patches verified (10,000 fresh runs, seed 4242) -> export `loan-irr.verified.xlsx` ->
  re-load in a fresh session -> re-fuzz seed 4242: I1/I2/I3 passed, 0 failing; 4/4 loaded formula values
  identical; every exported formula `Verified`. 12,500-cell in-memory workbook: load 69 ms, scan 13 ms,
  audit 1.37 s, 0 interrupted, input cap applied (24 of 4,992).
- Browser check: built export on a self-exiting static server under `/tmp`, headless Chrome over CDP,
  both motion settings, scratch deleted. 19/19: coverage 0/1/2 of 2, amber badge and
  `loan-irr.partially-patched.xlsx`, then `loan-irr.verified.xlsx` with the re-audit report; red-ink
  targets (`rgb(176, 20, 30)` outline) from Patch, Rules, Scan, and Trigger items, scrolled into view;
  40,010-cell sheet mounts 72-120 of 4,005 rows; per-sheet scroll restore; 0 console errors/warnings
  (page and worker); 0 off-origin requests.
- Next / open for the user: the Excel `Financial Sample.xlsx` itself was not on this machine (tested with
  generated look-alikes up to 98,606 cells); IFERROR in the IRR template vs Req 13.9; rules over very large
  totals can time out at 2.5 s; `design-system.md` still describes the pre-redesign palette.

## UI redesign ([ui-redesign])

- Steering conflict (open for the user): `.kiro/steering/design-system.md` still bans a landing page/hero,
  drop shadows, and more than 3 animations, and lists the old palette. The user's prompt explicitly asked for
  all of these, so the prompt was followed; the steering file was not edited. It auto-loads for `src/app/**` and
  `src/components/**` and will argue against this design until it is updated.
- Visual system (`src/app/globals.css`): tokens `paper` #EEF1E8, `grid` #D4D9CC, `ink` #181A17, `lime`
  #B7E479 (selection), `red-ink` #B0141E / `red-wash` #FCEBEC (failures only), `amber` #B86B00 (hatch);
  `shadow-brutal` 4px 4px 0 ink. Component classes `nb`, `nb-btn` (2px border, hard shadow, press-in),
  `ds-display`. Old `rule` token removed. Numbers use Archivo `tabular-nums`; no monospace font was added
  (steering says Archivo only; read "Monospace / tabular numbers" as tabular digits).
- Animations, all CSS, each with a reduced-motion static state: landing hover outline (70 ms transition),
  capability reticle + tooltip pop-in, fx preview pulse, "How it works" 6 s four-phase loop, cell cascade,
  red-ink blast along the precedent chain, input flicker while auditing, timed shrink replay.
- Landing (`src/components/landing/`): 16x30 grid (A-P, 1-30) drawn once (memoized); hover tracked by
  `data-row/col`, lime headers + outline, fx bar name box shows the cell. Hero split card with the user's copy,
  `UPLOAD .XLSX`, `LOAD SAMPLE .XLSX` menu (public/fixtures). Capability buttons 01-04: on hover/focus a lime
  reticle labeled with the real background-grid range under the button (measured), fx preview, and a tooltip
  card (1-2 sentences + "Or open the sample saas-runway.xlsx"). Click opens the file picker; the loaded workbook
  opens on the matching inspector tab (Stress Test -> Minimal Trigger). "How it works" is an illustration,
  labeled as such (static numbers, never engine output). Logo returns to the landing; the workbook stays loaded
  and the hero offers "Back to <file>" (not in the prompt; avoids losing an audit to a stray click).
- Cascade (`CellCascade.tsx`): 16x10 tiles, opaque paper -> lime -> clear along the diagonal, 0.24 s each,
  delays up to 0.21 s, removed after 480 ms. Plays on every successful load and on "Back to"; skipped under
  reduced motion.
- Workspace: toolbar (logo, file name, Upload new .xlsx, trust badges Verified/Divergent/Unsupported plus
  No oracle only when > 0, START AUDIT / Stop), fx bar, grid (selected cell and its header letters lime), sheet
  tabs, status bar (Local only, editable seed, SHA-256, status). The "Engine: QuickCheck-XLSX" label was dropped
  (the prompt's new status bar list omits it).
- Inspector (`src/components/inspector/`): 2x2 button tabs with count badges and `?` tooltips (CSS group
  hover/focus, role=tooltip). Panels: `ScanPanel` (count tiles, findings, Possible loop tag, Intentional mute,
  load warnings), `RulesPanel` (plain-English rule sentences from the AST via `labels.ts`, EARS text in the
  title; sentence builder "When [input] changes/rises, [output] shall [not show an error | not drop below N |
  not decrease | equal the sum of range]" + optional "Only if" trigger; the input select is enabled only for
  "not decrease", since the fuzzer varies every input that feeds the output), `TriggerPanel` (progress, step
  buttons "Step 1 -> Minimal trigger", prev/next for traces over 8 steps, smallest inputs, root cause),
  `PatchPanel` (Original vs Guarded diff with the guard marked lime, Verify fix, Download verified .xlsx,
  receipt). START AUDIT switches to Minimal Trigger.
- Verified (all exit 0): `npm run typecheck`, `npm run lint`, `npm test` (403/403), `npm run test:props`
  (12/12), `npm run test:hooks` (34/34), core-boundary `--scan`, `npm run build`.
- Browser check: built export on a self-exiting static server under `/tmp`, headless Chrome 158 over CDP,
  scratch files deleted afterward. Five runs: capability 03 + real file-chooser intercept (saas-runway),
  sample menu + builder adds "not drop below 0" at 1280x800 (unit-margin; verify correctly fails, download
  stays off), drag-and-drop of a scratch workbook with a loop, merged trap, and lost zeros (scan items turn
  cells red, Intentional mutes them), reduced motion via capability 04 (loan-irr; no cascade, replay at the
  minimal step), capability 01 (saas-runway). All: landing hover + reticle range + tooltip + fx preview seen,
  cascade 160 tiles gone by about 0.25 s, the right tab opened, verified `.xlsx` downloaded where the fix holds,
  0 console errors/warnings/exceptions (page and worker), 0 off-origin requests. `npm run dev` not started
  (tech.md rule 3).
- Next / open: update `design-system.md` to this design if it is the keeper; run `npm run dev` by hand.

## Worker bridge + UI ([ui-worker])

- Worker (`src/worker/`):
  - `protocol.ts`: type-only discriminated unions. Requests `LOAD_WORKBOOK`, `COMPILE_RULES`, `RUN_FUZZ`,
    `VERIFY_PATCH`, `EXPORT_XLSX`, `CANCEL_RUN`; responses `WORKBOOK_LOADED`, `RULES_COMPILED`, `FUZZ_PROGRESS`,
    `FUZZ_DONE`, `PATCH_VERIFIED`, `XLSX_EXPORTED`, `ERROR`. Built from contracts types. The frozen
    `WorkerRequest`/`WorkerResponse` in contracts 1.2.0 cannot carry the scan report, inputs, or per-rule
    outcomes, and core had to stay untouched, so the contract unions are now unused (not removed).
    `COMPILE_RULES` is a sixth request beyond the prompt's five: the rule builder needs compiler feedback.
  - `session.ts`: all core calls (`loadWorkbook`, `runInstantScan`, `compileRules`/`printRule`, `runFuzzJob`,
    `synthesizePatch`, `verifyPatch` with `systemClock`, `exportPatched`). No worker globals; Vitest drives it.
  - `dreadsheet.worker.ts`: FIFO request queue; `CANCEL_RUN` skips the queue; boundary shape check.
  - `client.ts`: main-thread wrapper, `new Worker(new URL("./dreadsheet.worker.ts", import.meta.url),
    { type: "module" })`. Finding: webpack (no `output.module` in Next) rewrites `type` to `undefined`, so the
    built worker is a classic dedicated worker loading its chunks via `importScripts` (same origin).
  - `graph.ts`: read-only precedent graph from the HF_Instance (names resolved like the fuzz engine).
  - `inputs.ts`: inputs = literal numbers read directly by a formula, no read error, not date-formatted.
    Domains from the loaded value: percent or |v|<1 fraction -> cents [0, max(0.25, 2|v|)]; whole ->
    integer [0, max(10, 2|v|)]; other -> cents [0, max(10, 2|v|)]; negatives symmetric.
  - `rules.ts`: inferred rules (ids I1..), max 12, workbook order, compiled by the core: "have no errors" when a
    formula divides or calls an error-prone function; SUM(range) gets conservation + monotonic. Skips cells fed
    by Unsupported cells or circular loops. `>= 0` is not inferred (a margin may be negative); the builder adds it.
- Decisions (not dictated by the prompt; the user may want to review):
  - One `runFuzzJob` per rule (progress and cancel at rule boundaries; a rule runs up to 2,500 ms). Rules on
    the same subject share one input set (detected inputs reaching any cell the rule names), so per-rule results
    equal one job over the subject's rules and the subject's `verifyConfig` reproduces the counterexamples.
  - Seed 4242 -> mode `demo`, other seeds -> `explore`. 10,000 runs per rule, `INTERACTIVE_TIME_LIMIT_MS`.
  - Export is one verified patch per file: combined patches are never re-verified by the core (task 9 finding).
    The session only exports patches it verified itself; the exporter re-checks the receipt anyway.
  - UI rule ids are stable (`I*` inferred, `R*` analyst); the worker sets `ast.id` to the UI id after compiling.
  - Fixture picker: `scripts/copy-fixtures.mjs` (npm `predev`/`prebuild`) copies `fixtures/*.xlsx` to the
    git-ignored `public/fixtures/`; `page.tsx` lists it at build time; the picker fetches the same-origin file.
    Uploads never touch the network.
  - Palette: the prompt's hex values override `design-system.md` (`ink` #181A17, `amber` #B86B00, new `grid`
    #D4D9CC and `red-wash` #FCEBEC; `rule` #B9CBB4 kept for panel lines). The steering file was not edited.
    Trust "pills" are square tags (rounded pills are banned). Red appears only on failing cells/rules/findings.
  - Motion: flicker on inputs while fuzzing, red bleed along `precedents -> subject`, timed shrink replay; under
    reduced motion the first two are static and the replay jumps to the minimal step (Play hidden).
- UI (`src/components/`): `DreadSheetApp` (state + worker), `TopBar`, `FormulaBar`, `LedgerGrid` (renders at
  most 1,000 rows x 52 columns per sheet with a note), `SheetTabs`, `StatusBar`, `inspector/` sections 01-04,
  `format.ts` (Excel number formats subset, 1900 date serials), `types.ts`.
- Verified (all exit 0): `npm run typecheck`, `npm run lint`, `npm test` (403/403 in 15 files; new
  `tests/unit/worker-session.test.ts` 14 tests), `npm run test:props` (12/12), `npm run test:hooks` (34/34),
  `check-core-boundary.mjs --scan`, `npm run build` (static `/`; ExcelJS and HyperFormula only in worker chunks).
- Browser check: production export served by a self-exiting static server under `/tmp`, driven by headless
  Chrome 158 over CDP (scripts and server deleted afterward). Five runs: saas-runway (upload), loan-irr
  (picker, reduced motion), unit-margin (picker, builder adds `>= 0`, 1280x800), ugly-edge-cases, and a
  scratch workbook with a loop, a merged trap, and lost zeros. All: 0 console errors/warnings or exceptions
  (page and worker), 0 off-origin requests. saas-runway, loan-irr, and the scratch file verified and downloaded
  a patched `.xlsx`; unit-margin with `>= 0` correctly fails the Fix property (COGS > Revenue), so download
  stayed disabled. `npm run dev` was not started (tech.md rule 3).
- Next / open for the user: run `npm run dev` once by hand; contract bump to carry the scan in the official
  `WorkerResponse` if wanted; editable input domains; combined-patch verification; finer progress needs a core
  progress hook; `structure.md` "Current Verified State" still describes the foundation session.

## Instant scan (P10-P12)

- Done. No spec folder exists for this work; the user's prompt is the spec. No new dependencies, no new
  fixture files, no UI or worker code. Nothing in P1-P9 or `tests/properties/support.ts` changed.
- Changes:
  - `src/core/contracts.ts`: `CONTRACTS_VERSION` 1.1.0 -> 1.2.0. Additive types only: `CircularLoop`,
    `MergedCellTrap`, `LostLeadingZerosFinding`, `InstantScanCounts`, `InstantScanReport`. Every 1.1.0 export
    keeps its shape. The worker protocol (`WorkerResponse.loaded`) does not carry the report yet.
  - `src/core/preflight-scanner.ts`: new export `calledFunctions(formula)` (same call-token rule as
    `scanFormula`: strings and quoted sheet names masked, `_xlfn.`/`_xlws.` stripped). `scanFormula` unchanged.
  - New `src/core/instant-scan.ts`: `runInstantScan(model: WorkbookModel, hf: HfInstance)`. The prompt named
    the parameter type `ParsedWorkbook`; no such type exists, `WorkbookModel` is the parsed workbook.
    Also exports `MERGED_CELL_TIP`, `BRANCHING_FUNCTIONS`, `IDENTIFIER_TOKENS`, `isIdentifierHeader`.
  - `tools/run-dreadsheet.ts`: runs the scan after the ledger checks and before rule compilation, prints
    counts and each finding, adds one check per fixture ("instant scan leaves the WorkbookModel and the
    HF_Instance unchanged", JSON of model + `getAllSheetsSerialized` + named expressions), and prints totals
    in the summary. 56 -> 60 checks.
  - New `tests/unit/instant-scan.test.ts` (48 tests) and `tests/properties/instant-scan.prop.test.ts`
    (P10 300 runs, P11 300, P12 200; seed 4242).
- Design decisions (not dictated by the prompt; the user may want to review):
  - Graph nodes are the cells HyperFormula holds as formulas (`doesCellHaveFormula`). Value cells cannot be
    in a loop. Unsupported cells (loaded from cache) and read-error cells are not nodes, so a loop through an
    INDIRECT cell is not reported (unit test pins this).
  - Names: HF reports a precedent through a defined name as a `sheet: -1` vertex. The scanner calls
    `getCellPrecedents` on that vertex to follow the name (probe: works in HF 3.5 for cell, block, and
    whole-column names). This vertex address is not documented API; P11 fails if a future HF release breaks
    it. A throw there is caught and the name gets no edges.
  - Range expansion clamps to the max row/column of stored cells; HF reports `A:A` with `end.row = Infinity`.
    Expansions are cached per clamped rectangle. Tarjan is iterative (no recursion depth limit).
  - Chain order: `A -> B` means B's formula reads A (calculation order), starting at the first member in
    workbook order. For components that are not one simple cycle, the chain is a closed walk that moves to
    the nearest unvisited member each step, so a member can appear twice in `chainText`; `cells` lists each
    member once. Cross-sheet loops qualify every address with the (quoted) sheet name.
  - Labels: nearest literal text to the left in the same row, else nearest above in the same column
    (merged label cells count). `labels[i]` is "" when none is found.
  - `isPossibleLoop` uses `calledFunctions`, so `_xlfn.IFS` counts and `"IF("` in a string does not. Finding:
    HyperFormula 3.5 does not parse `_xlfn.IFS(...)` (probe: `#ERROR!`, no precedents), so a loop whose only
    closing edge is inside an `_xlfn.`-prefixed call is invisible to the scanner and to the Trust Ledger. Not
    fixed (would need prefix stripping before HF, a parity change).
  - Data table: header = a run of contiguous occupied columns (merged ranges count as occupied) whose stored
    cells are all literal text, at least two of them; then at least two rows with a value or merge in those
    columns; ends at the first row with none. Tables are found top-down and a header inside an earlier table
    is skipped. A merged title with one label is not a header, so a title directly above the header is not
    flagged. A merged range is a trap when it overlaps a table; single-cell merges are ignored.
  - Lost leading zeros: tokens split on non-alphanumerics, camelCase, and letter/digit boundaries. Only
    literal data cells count (formula results do not). Numbers with a date/time `numFmt` are not IDs.
    Precedence: zero-padded text next to shorter IDs, then numbers mixed with digit-only text, then numbers
    only. `affectedCells` = the numeric cells plus, in the padded case, the shorter digit-only text.
    Known false-positive risk: any header with a token, e.g. `Invoice Amount` or `No. of Units` holding whole
    numbers, is flagged. Not filtered because the prompt fixed the token rule.
- Verified (all exit 0): `npm run typecheck`, `npm run lint` (no output), `npm test` (389/389 in 14 files),
  `npm run test:props` (12/12 in 5 files; P10 1.1 s, P11 1.0 s, P12 1.3 s), `npm run test:hooks` (34/34),
  `check-core-boundary.mjs --scan`, `npm run stub` twice (60 checks passed, 0 failed, stderr empty, stdout
  byte-identical, SHA-256 `b71a5544adb32961f26de5cdfe59e29429c688d4d8e2d7c1fa3b3d14564c0cea`). All four
  fixtures report 0 loops, 0 merged traps, 0 lost-leading-zeros columns (no fixture plants one; the
  ugly-edge-cases merge `A15:B15` is not in a table).
- Property checks before locking: drafted in `tests/props-draft/` (deleted), then written to
  `tests/properties/` once; `diff` showed only the `./support` import line differs. Generator coverage over
  300 grid samples: 206 with a loop, 133 with a self loop, 96 cross-sheet, 106 with propagated `#CYCLE!`
  outside loops; 200 table samples: k = 0..4+ (37/55/62/21/25), 162 with an outside merge. Mutations, each
  reverted: ignoring name vertices fails P11; reporting singletons without a self edge fails P10; breaking
  Tarjan's low-link update fails P10; flagging merges outside tables and ignoring merges in header runs
  each fail P12.
- Unlock_File log:
  - Created `.kiro/notes/UNLOCK_PROPERTIES` at 2026-12-04T09:08:15Z (file birth time). Purpose:
    "instant-scan Property_Setup_Step: add P10-P12 in `tests/properties/instant-scan.prop.test.ts`".
    The user's prompt asked the agent to create it. Nothing under `tests/properties/` was written before
    this. P1-P9 are not touched.
  - Deleted `.kiro/notes/UNLOCK_PROPERTIES` at 2026-12-04T09:22:41Z, right after the one write of
    `tests/properties/instant-scan.prop.test.ts`. The lock is back on. No error occurred in the window,
    so no error-path cleanup was needed.
  - The window was about 14 minutes: between creation and the write the agent logged the creation here and
    re-read the draft. The first version of the Unlock_File held a placeholder time (written before the clock
    was read); it was rewritten with the real birth time before this log entry. Only one file under
    `tests/properties/` was written in the window.
- Next: open for the user: carry `InstantScanReport` in the worker's `loaded` response (needs a contract
  change), the `_xlfn.` parsing gap, the identifier-header false-positive risk, and a fixture that plants
  each finding if CLI coverage is wanted (the prompt ruled out new fixtures for now).

## Spec 01-engine-core progress

- Task 13 done (final verification). Scope: Req 1.5, 1.6, 16.10, 16.12, 16.13, 17.3, 17.15.
  - First run failed one check: `npm run fixtures` exited 0, but `git status fixtures/` showed all four
    golden workbooks modified. The unzipped parts were byte-identical (`docProps/core.xml` included);
    only the zip entry dates differed, because ExcelJS's `writeBuffer` lets JSZip date every entry with
    `new Date()`. The fix was outside the task's allowed fix scope, so the run stopped and the user chose
    option A (normalize zip dates in the generator) over B (compare unzipped content).
  - Fix (user-approved scope extension): `tools/generate-fixtures.ts` now re-zips the ExcelJS output with
    every entry dated 1980-01-01T00:00:00Z (`FIXED_PACKAGE_DATE_MS`, `withFixedEntryDates`), the same
    value and method as `src/core/xlsx-exporter.ts`. The round-trip check runs on the re-zipped bytes.
    JSZip writes DOS dates from UTC fields, so the bytes do not depend on the local timezone. No new
    dependency (`jszip` was already a devDependency). `src/core/` unchanged.
  - Fixtures regenerated once and committed. Unzipped parts identical to the previous commit; only the
    entry dates changed. Sizes unchanged. New SHA-256:
    - `saas-runway.xlsx` `c18fc0a96ea49a61da7a0ea8178e0e73bb1221337282be1f9566ed63cf94d9da`
      (was `614d9389...`)
    - `unit-margin.xlsx` `d2a851f337b389d0156327ba42ba9bd6b0be14f0e055f7f22ee7ee2636487ed4`
      (was `7d0149bb...`)
    - `loan-irr.xlsx` `2c450a56be243fd280e69f15d401ba1c0bd53def66def83f7c2c5f1507c480e2`
      (was `6e702d7d...`)
    - `ugly-edge-cases.xlsx` `196174ea611642b319289ef7d377565306e520888256f02e5300e512023cebdd`
      (was `4cc81ece...`)
  - Verified, all exit 0:
    - `npm run fixtures` after staging the regenerated files: `git diff --exit-code fixtures/` clean and
      SHA-256 stable; also stable with `TZ=Pacific/Kiritimati`.
    - `npm run typecheck`, `npm run lint` (no output), `npm test` (338/338 in 12 files),
      `npm run test:props` (9/9 in 4 files), `npm run test:hooks` (34/34, includes
      `check-core-boundary.mjs --scan`).
    - `npm run stub` twice: 56 checks passed, 0 failed, stderr empty, 0.81 s and 0.64 s, stdout
      byte-identical, SHA-256 `c7bb2ba13bf8fc2636d3eefbd7264664579801e5ba45d80ce3e6d1e595d00bdb`
      (was `9f3327af...` before the regeneration). Versus the old output only the three `sourceSha256`
      receipt lines changed; every `patchedSha256` is the same, since the exporter re-dates its output.
  - Lock state: `.kiro/notes/UNLOCK_PROPERTIES` absent; `.kiro/hooks/protect-properties.json` still has
    both the `write` and `shell` entries. Nothing under `tests/properties/` changed.
  - Unconfirmed assumptions (still open, isolated to one place each):
    - Open decision 1: `TOO_MANY_SHEETS` is checked before `TOO_MANY_CELLS` when both limits are
      exceeded (task 3.1, `src/core/workbook-adapter.ts`; unit test tagged
      `[unconfirmed assumption: sheets before cells]`).
    - Open decision 2: HyperFormula `CYCLE`/`ERROR`/`LIC` map to `#CALC!` (task 2.3, the
      `toCellError` table in `src/core/hf-parity.ts`; unit tests tagged
      `[unconfirmed assumption: open decision 2]`). A real circular reference is labeled `Divergent`.
  - The 3.5/3.6 unit-test edits and `tasks.meta.json` stay uncommitted (not this task's changes); the
    338 count includes them.
- Next: spec `01-engine-core` is complete. Open for the user: decisions 1 and 2 above, the HF/ExcelJS
  gaps listed under task 11 (candidates for `KNOWN_LIMITATIONS.md`), and the structure.md
  "Current Verified State" refresh (still says contracts 1.0.0).

- Task 12 done (12.1): new `tools/run-dreadsheet.ts`, the only `fs` user (`node:fs/promises` `readFile`).
  No core changes, no new dependencies, `contracts.ts` unchanged (1.1.0), nothing under `tests/properties/`
  touched (Unlock_File absent). Scope: Req 16.1-16.12, 16.14-16.16.
  - Flow per fixture in `FIXTURE_SPECS` order: read bytes into a fresh `ArrayBuffer` -> `loadWorkbook` ->
    every `expectedLabel` vs the ledger -> `translateRules(fileName, model, stubTranslator)` -> `compileRules`
    -> `runFuzzJob` (mode `demo`, seed 4242, numRuns 200, `DETERMINISTIC_TIME_LIMIT_MS`, clock fixed at
    `1970-01-01T00:00:00.000Z`) -> print each failure (counterexample, observed, precedents, Replay_Token,
    Shrink_Spine) -> `synthesizePatch` -> `verifyPatch` (same config, rules filtered to the patched cell) ->
    `exportPatched` in memory -> `loadWorkbook` on the bytes -> Req 15.6 and 15.7 checks.
  - Fuzz domains live in the runner (`PLANS`); the spec does not fix them. They match
    `tests/unit/patch-verifier.test.ts` / `xlsx-exporter.test.ts`: Revenue/OpEx cents [0, 1e8];
    UnitsSold/Returns integer [0, 1000]; Principal cents [1e5, 1e8], AnnualRate cents [0, 25] (a `rate`
    domain draws tiny rates where HF PMT returns #NUM!, so the guard would not verify), TermMonths integer
    [0, 360]; Edge!B3:B6 cents [-1e5, 1e5].
  - Checks beyond the literal task text (decisions, the user may want to review):
    - ugly-edge-cases: both stub rules must pass, and every failure elsewhere must be on the planted subject.
    - `interrupted: true` with every rule settled (shrinking cut short) is a failed check, because the
      counterexample would then depend on timing and break byte-identical stdout (Req 16.12).
    - Req 16.7 "no INDIRECT given to HyperFormula": scans every HF cell formula and named expression with
      `scanFormula`, after loading and again after fuzzing; Edge!D2 must be `Unsupported`, list INDIRECT,
      and have no engine value.
    - Req 15.6 "HF_Instance value" is the reloaded workbook's own HyperFormula recomputation of the patched cell.
  - Output: stdout only, `ok`/`FAIL <fixture>: <check> (<detail>)` lines, summary, exit 1 on any failed
    check, exit 2 on a missing or wrong `--mode`. Thrown errors print the message on stdout, stack on stderr.
  - Verified, all exit 0: `npm run typecheck`, `npm run lint`, `npm test` (338/338, 12 files),
    `npm run test:props` (9/9, 4 files), `npm run stub` (56 checks passed). Two stub runs: same stdout
    SHA-256 (`9f3327af...`; superseded by `c7bb2ba1...` in task 13 after the fixture regeneration), about
    1 s each. `check-core-boundary.mjs --scan` exit 0; no `fs` import in `src/core/`.
  - Failure paths exercised in a scratch cwd under `/tmp` (deleted): wrong workbook under a fixture name
    (ledger + compile FAILs), non-zip bytes (`PARSE_FAILED` FAIL), no `fixtures/` (ENOENT FAILs), and a
    faked `performance.now` (+6 s per call) that interrupts every rule (FAIL naming fixture and rule id).
    All exit 1. `--mode explore` and no args exit 2.
  - Shell note: a backgrounded `npx tsx` without `< /dev/null` got suspended on tty output and hung the
    tool call; run tsx with stdin from `/dev/null`.
  - The 3.5/3.6 unit-test edits and `tasks.meta.json` stay uncommitted (not this task's changes).
- Next: task 13 (final verification across all 4 fixtures, including `npm run fixtures` + `git status
  fixtures/`, `npm run test:hooks`, two timed stub runs, and the two unconfirmed assumptions in state.md).

- Task 11 (Property_Setup_Step) Unlock_File log (Req 17.16, 17.17):
  - Created `.kiro/notes/UNLOCK_PROPERTIES` at 2026-12-04T06:00:02Z. Purpose: "Property_Setup_Step
    for 01-engine-core: writing P1-P9". Nothing under `tests/properties/` was written before this.
  - Deleted `.kiro/notes/UNLOCK_PROPERTIES` at 2026-12-04T06:04:58Z (Req 17.18, 17.19), right after the
    last of the 6 files under `tests/properties/` was written. The lock is back on.
- Task 11 done. Scope: Req 17.1-17.21 (P1-P9). No new dependencies, `contracts.ts` unchanged (1.1.0),
  `.kiro/hooks/protect-properties.json` and `scripts/hooks/protect-properties.mjs` untouched (both
  `write` and `shell` matchers still present).
  - Files (all under the lock now):
    - `workbook.prop.test.ts`: P1 ExcelJS round-trip (200 runs), P3 Trust Ledger classification (300),
      P8 non-mutation across fuzz jobs and patch verifications (200).
    - `engine.prop.test.ts`: P2 differential check (1000 runs); `reference-evaluator.ts` is the
      Reference_Evaluator (exact BigInt rationals, Excel semantics, no floating point).
    - `fuzz.prop.test.ts`: P4 seed determinism, P5 replay, P6 shrink sanity (100 runs each), P7 domain
      soundness (1000).
    - `ears.prop.test.ts`: P9 print/parse round-trip and idempotence (100 runs x 20 rules, one per
      EarsPattern x Rule_Kind pair, every run).
    - `support.ts` (not in the task's file list): shared seed/params, a Scalar_Equality written from the
      glossary (the properties do not reuse `src/core/scalar.ts`), fixture loading, the fixture-job
      generator for P4/P5/P6/P8, and `runJob` / `verifyOrFail`, which fail the property on interruption
      (Req 17.14). Every `FuzzJobConfig` uses `DETERMINISTIC_TIME_LIMIT_MS` (Req 17.13).
  - Process: the suite was drafted and run in a scratch folder `tests/props-draft/` before the unlock,
    so the files under `tests/properties/` were written once, verbatim (`cmp` confirmed), then locked.
    The scratch folder and `/tmp` probes are deleted.
  - Bug found and fixed in core (P7): `buildArbitrary({ kind: "double" | "rate", min: 0, max: -0 })` threw
    "fc.double constraints.min must be smaller or equal to constraints.max" (fast-check orders -0 below 0;
    the domain is valid because 0 <= -0). Fix in `src/core/ears-compiler.ts`: bounds pass through
    `positiveZero` before `fc.double` and `withBoundaries`. P7 failed before the fix and passes after.
  - Generator scope decisions (documented in the property files; the user may want to review):
    - P2 skips (`fc.pre`) expressions where `ROUND` gets a computed value lying exactly on a decimal tie,
      and literals have at most 2 decimals. Reason: HyperFormula 3.5 rounds as
      `Math.round(x * 10^n) / 10^n` on the binary double. Confirmed: `ROUND(398/80,2)` = 4.97,
      `ROUND(4.975,2)` = 4.97, `ROUND(1.005,2)` = 1 (Excel: 4.98, 4.98, 1.01). Ties on 2-decimal literals
      were all correct over a 2.5M-case grid, so those stay in. 60,000 stress samples had 0 mismatches
      outside the skip.
    - P1 leaves out empty-string cached formula results: ExcelJS 4.4 writes `<v></v>` (as Excel does) but
      its reader drops it, so such cells load with `cached: undefined` and get `No oracle`.
    - P3 engine strings contain no `"`: HyperFormula 3.5 cannot parse doubled quotes (`"x""y"` gives
      ERROR, mapped to `#CALC!`; Excel gives `x"y`).
  - Findings for the user (not fixed, outside core or outside this task):
    - The three HF/ExcelJS gaps above. Candidates for `KNOWN_LIMITATIONS.md`.
    - ExcelJS 4.4 writer does not escape literal `_xHHHH_` text (`"_x0041_"` reads back as `"A"`), so
      such strings change on patch export.
  - Verified, all exit 0: `npm run test:props` (9/9 in 4 files, ~4.4 s), `npm run typecheck`, `npm test`
    (338/338 in 12 files: 329 unit + 9 properties), `npm run lint`, `npm run test:hooks` (34/34),
    `check-core-boundary.mjs --scan`. Unlock_File absent.
  - Commit: tagged `[01-engine-core 11]`. The user's prompt said `[01-engine-core 1]`; the task ID was
    used per tech.md, as for tasks 5-10. The 3.5/3.6 test edits and `tasks.meta.json` stay uncommitted.
- Next: task 12 (CLI_Runner `tools/run-dreadsheet.ts`).

- Task 10 done (checkpoint). No code changed; only this file and the tasks.md checkbox.
  - Scope: Req 1.1 (zero Forbidden_Imports), 1.5 (strict typecheck), 1.6 (zero ESLint errors).
    The task names no correctness property. P1-P9 cannot run yet: `tests/properties/` holds only
    `.gitkeep` until task 11.
  - Verified, all exit 0: `npm run typecheck`, `npm run lint` (no output), `npm test` (329/329 in
    8 files), `npm run test:hooks` (34/34), `check-core-boundary.mjs --scan`.
  - Independent grep of `src/core/*.ts`: the only external imports are `exceljs`, `fast-check`,
    `hyperformula`, `jszip`; no `react`/`next`/`fs` specifier, no `window`/`document`/`File`, no
    `Math.random`/`Date.now`. ESLint `no-restricted-imports`/`no-restricted-globals` cover
    `src/core/**`. `CONTRACTS_VERSION` still `"1.1.0"`; no diff to `contracts.ts` or
    `tests/properties/` since task 1.
  - The 329 count includes the uncommitted 3.5/3.6 edits in `tests/unit/workbook-adapter.test.ts`
    and `tests/unit/preflight-ledger.test.ts`. They and `tasks.meta.json` stay uncommitted.
  - Still open for the user: open decisions 1 (sheets before cells) and 2 (`#CALC!` mapping);
    HF subnormal-NaN, `OFFSET_RATE` lexer, and tiny-rate `PMT` findings; `jszip` in
    `devDependencies` while imported by core; combined patches never re-verified (task 9 entry).
  - Commit: tagged `[01-engine-core 10]`. The user's prompt said `[01-engine-core 1]`; the task ID
    was used per tech.md, as for tasks 5-9.
- Next: task 11 (Property_Setup_Step: unlock, write P1-P9, relock, `npm run test:props`).

- Task 9 done (9.1-9.2): new `src/core/xlsx-exporter.ts` and `tests/unit/xlsx-exporter.test.ts`
  (28 tests). No new dependencies, `contracts.ts` unchanged (still 1.1.0), no other `src/core/`
  module changed, nothing under `tests/properties/` touched.
  - Scope: Req 1.2, 15.1-15.9. Req 15.6/15.7 are checked by reloading with `loadWorkbook` in the
    unit tests; task 12 repeats that check in the CLI runner (Req 16.9).
  - API:
    - `exportPatched(originalBytes, model, patches)` -> `Promise<ExportResult | ExportError>`.
    - `ExportPatch = { patch, receipt? }`; `ExportResult = { bytes: Uint8Array, receipts }`
      (input receipts copied, in input order, each with `patchedSha256`).
    - `ExportError = { code, message, patchId? }`, codes `PATCH_NOT_VERIFIED`, `PARSE_FAILED`,
      `ENGINE_FAILED`, `INTERNAL` (a subset of `WorkerErrorCode`); guard `isExportError`.
  - Verified, all exit 0: `npm run typecheck`, `npm test` (329/329 in 8 files; xlsx-exporter 28),
    `npm run lint`, `npm run test:hooks` (34/34), core-boundary `--scan`. Mutation check: removing
    the shared-group rewrite fails the 3 shared-group tests; removing the fixed zip dates fails the
    determinism test.
  - Deviations from the design.md signature (decide whether to fold them into design.md):
    - No `hf` parameter. The exporter builds its own HF_Instance from the model with every patch
      applied, reads the patched values after the batch, and destroys it. The caller's instance
      holds the original formulas and `verifyPatch` destroys its patched instance, so a
      caller-supplied "patched instance" would mean exporting the verifier's builder internals.
    - `receipt` is optional in `ExportPatch`, so "a patch that lacks a receipt" is expressible; the
      error carries a `message` and the offending `patchId` for the worker's error response.
  - Decisions (not dictated by the spec):
    - `PATCH_NOT_VERIFIED` (whole export refused, ExcelJS never writes) also when: the receipt's
      `patchId` is another patch's; its `sourceSha256` is not the SHA-256 of the bytes; the bytes
      are not the ones `model` was loaded from; the target holds no readable formula; the
      `beforeFormula` is stale; `afterFormula` is empty, starts with `=`, or has an Unsupported
      construct; two patches target one cell; the patch list is empty.
    - Shared groups: the whole group of a patched cell is rewritten as single formulas (each member
      keeps its translated text and its ExcelJS cached result), for a patched master and a patched
      child alike. Reason: ExcelJS re-shares children whose `sharedFormula` points at a rewritten
      master, so they would translate the patched formula; and leaving a group `ref` that spans a
      non-member cell relies on reader tolerance. Reloaded members have `formulaKind: "single"`;
      Req 15.7 compares only `formula` and `cached`.
    - Deterministic bytes: JSZip dates every zip entry with `new Date()`, and ExcelJS writes the
      current time into `docProps/core.xml` when the original has no created/modified date. The
      exporter re-zips with every entry dated 1980-01-01T00:00:00Z (compressed data reused) and
      fills only missing core dates with that value. Same inputs give the same bytes and
      `patchedSha256` (test fakes `Date` to 2031 and 2042). Keeps wall-clock time out of the core
      (Req 1.8) and lets task 12 print post-export receipts byte-identically (Req 16.12).
      Alternative not chosen: inject a `Clock` and date entries with it.
    - Cached results: `null` and non-finite HF values (the HF subnormal-NaN bug) write no `<v>`;
      errors write `t="e"` including `#CALC!`/`#SPILL!` (ExcelJS typings omit them, so one cast);
      `0` and `false` are written (ExcelJS's `FormulaValue` constructor keeps falsy results).
    - Non-patched cells keep their cached values even when they depend on a patched cell;
      `fullCalcOnLoad` makes Excel recompute. ExcelJS does not read `calcPr` back, so the exporter
      always sets it (a test confirms it on a workbook that never had it).
  - Findings for the user:
    - Each patch is verified alone (`verifyPatch` applies one patch). `exportPatched` accepts
      several, but their combination is never re-verified: if patch A's cell is a precedent of
      patch B's cell, the combined workbook was never fuzzed. Each fixture in task 12 has one
      patch; the worker spec should decide whether to re-verify combined patches before export.
    - A patched array formula (`formulaKind: "array"`) becomes a single formula; the other cells of
      its range keep their stored values as constants. Not handled (dynamic arrays are v2).
  - Commit: tagged `[01-engine-core 9]`. The user's prompt said `[01-engine-core 1]`; the task ID
    was used per tech.md, as for tasks 5-8. The 3.5/3.6 test edits and `tasks.meta.json` remain
    uncommitted.
- Next: task 10 (checkpoint: typecheck, lint, test, test:hooks, core boundary).

- Task 8 done (8.1-8.3): new `src/core/patch-verifier.ts` and `tests/unit/patch-verifier.test.ts`
  (44 tests). One additive export in `src/core/fuzz-engine.ts`. No new dependencies,
  `contracts.ts` unchanged (still 1.1.0), nothing under `tests/properties/` touched.
  - Scope: Req 13.1-13.13, 14.1-14.8. Property P8 (non-mutation across patch verifications,
    Req 14.1/17.11) and Req 17.13-17.14 (verifier time limit, interruption fails the property)
    apply to this code but are written in task 11; unit tests cover the same behavior meanwhile.
  - API:
    - `synthesizePatch(model, ledger, failures, rules, guardFallback?)` -> `{ patch } | { reason }`.
    - `verifyPatch(model, patch, config, now)` -> `Promise<VerificationReceipt | PatchVerifyError>`.
    - `PatchVerifyError = { code, message, patchId, ruleId?, cell? }`, codes `INVALID_PATCH`,
      `ENGINE_FAILED`, `INTERRUPTED`, plus every `FuzzPreErrorCode`; guard `isPatchVerifyError`.
    - Constants `VERIFY_NUM_RUNS = 200`, `EXCELJS_VERSION = "4.4.0"`, `ENGINE_VERSIONS`.
    - fuzz-engine: new `assignmentChecker(model, hf, ledger, config)` (same pre-run checks as
      `runFuzzJob`; exposes the seeded assignment arbitrary, `write`, `allRulesPass`, `restore`).
      Existing functions unchanged; fuzz-engine tests still 30/30.
  - Verified, all exit 0: `npm run typecheck`, `npm test` (301/301 in 7 files; patch-verifier 44),
    `npm run lint`, `npm run test:hooks` (34/34), core-boundary `--scan`.
  - Fixture results (seed 4242): saas-runway `IF(MonthlyBurn<=0,0,Cash/MonthlyBurn)` for R1+R2;
    unit-margin `IF((UnitsSold-Returns)=0,0,GrossProfit/(UnitsSold-Returns))`;
    loan-irr `IF(TermMonths<=0,0,PMT(AnnualRate/12,TermMonths,-Principal))`. All three verify
    `passed: true` with empty `ledgerChanges`.
  - Deviations from the design.md signatures (decide whether to fold them into design.md):
    - `synthesizePatch` takes `rules` (the job's `config.rules`) before `guardFallback`.
      `FuzzFailureReport` has no rule kind or subject, and Non_Negative_Division_Subject depends
      on whether a `>= 0` Bound rule exists in the rule set, not only on failing rules.
    - `verifyPatch` can return `PatchVerifyError` instead of a receipt: bad patch (stale
      `beforeFormula`, leading `=`, Unsupported construct, unparsable, non-formula or
      Unsupported target), rejected config, or interruption. `VerificationReceipt` has no
      `interrupted` field, so an interrupted verification issues no receipt (code
      `INTERRUPTED`); task 11 can fail a property on that code (Req 17.14).
  - Decisions (not dictated by the spec):
    - Counterexamples: the worker protocol's `verifyPatch` request carries no failure report,
      so the verifier reruns the job on a fresh original instance to recover each shrunk
      counterexample, then replays every one on the patched workbook with its Replay_Token.
    - Fix_Property covers every rule in `config.rules`, as Req 14.2 says. A caller verifying
      one cell's patch must pass only that cell's rules (task 12 / worker).
    - Preservation: same seeded assignment stream as the fuzz engine, 200 runs, `endOnFailure`
      (first changed assignment, no shrinking). A `monotonic` rule counts as passing on a single
      assignment. The report has `ruleId = patch.ruleId`, `numShrinks 0`, `precedents []`,
      `observed` = patched values of the changed cells.
    - Synthesizer guard operands are slices of `beforeFormula` (small span-keeping parser in the
      module). A #DIV/0! or #NUM! raised in a precedent cell gets a reason, not a guard (13.10).
    - #NUM! argument choice: an argument that is `<= 0` under the counterexample, `> 0` as
      loaded, and clears the error when given its loaded value. Without the last check the
      loan-irr counterexample (AnnualRate 0, TermMonths 0) would guard `AnnualRate/12`.
    - A Bound failure whose subject is an error gets that error's guard (spec names only
      No_Errors for those templates). Strict bounds (`>`, `<`) and `=`/`<>` get a reason, since
      a MAX/MIN clamp cannot satisfy them. Clamps also apply to non-`>= 0` bounds on a division.
    - One proposal per cell: `ruleId` = first failure's rule; `rationale` names all rule ids;
      `patchId = patch:<jobId>:<Sheet!A1>:<R1+R2>`.
    - `EXCELJS_VERSION` is a constant (ExcelJS has no runtime version); a unit test compares it
      with `node_modules/exceljs/package.json`.
  - Finding for the user: HyperFormula 3.5 `PMT(AnnualRate/12,60,-1000)` returns `#NUM!` for tiny
    positive AnnualRate (probe: 1e-300, 1e-20, 1e-17, 1e-16, 1e-15 fail; 1e-12 works; 5e-324 works
    because /12 underflows to 0). With a `rate` domain for
    AnnualRate, fast-check draws such tiny doubles, so the TermMonths guard does not verify
    (pinned by a "finding" test). Task 12 should give AnnualRate a whole-percent domain such as
    `cents(0, 25)` (used in the unit tests), or a `rate` domain with a min like 0.0001.
  - Commit: tagged `[01-engine-core 8]`. The user's prompt said `[01-engine-core 1]`; the task
    ID was used per tech.md, as for tasks 5-7. The 3.5/3.6 test edits and `tasks.meta.json`
    remain uncommitted.
- Next: task 9.1 (`exportPatched` in `src/core/xlsx-exporter.ts`).

- Task 7 done (checkpoint). No code changed; only this file and the tasks.md checkbox.
  - Task 7 has no `_Requirements_` line. It gates tasks 1-6 (Req 1-12 clauses those tasks
    list). P1-P9 are not run: `tests/properties/` still holds only `.gitkeep` (task 11 writes it).
  - Verified, all exit 0: `npm run typecheck`, `npm run lint` (no output), `npm test`
    (257/257 in 6 files: scalar 48, fixtures 17, preflight-ledger 59, ears-compiler 83,
    fuzz-engine 30, workbook-adapter 20), `npm run test:hooks` (34/34), core-boundary `--scan`
    (no forbidden imports or DOM globals in `src/core/`). `CONTRACTS_VERSION` still `"1.1.0"`;
    no diff under `src/core/` or `tests/properties/`.
  - The 257 count includes the uncommitted 3.5/3.6 edits in `tests/unit/workbook-adapter.test.ts`
    and `tests/unit/preflight-ledger.test.ts`. They are still uncommitted, as is `tasks.meta.json`.
  - Still open for the user: open decisions 1 (sheets before cells) and 2 (`#CALC!` mapping);
    the HF subnormal-NaN and `OFFSET_RATE` lexer findings (task 6 and 3.6 entries); `jszip` in
    `devDependencies` while imported by core.
  - Commit: tagged `[01-engine-core 7]`. The user's prompt said `[01-engine-core 1]`; the task
    ID was used per tech.md, as for tasks 5 and 6.
- Next: task 8.1 (patch synthesizer in `src/core/patch-verifier.ts`).

- Task 6 done (6.1-6.3): new `src/core/fuzz-engine.ts` and `tests/unit/fuzz-engine.test.ts`
  (30 tests). No new dependencies, `contracts.ts` unchanged (still 1.1.0), nothing under
  `tests/properties/` touched, no other `src/core/` module changed.
  - API: `INTERACTIVE_TIME_LIMIT_MS = 2500`, `DETERMINISTIC_TIME_LIMIT_MS = 10000`,
    `runFuzzJob(model, hf, ledger, config, now)` -> `FuzzJobSummary | FuzzPreError`,
    `replayRule(model, hf, ledger, config, ruleId, { seed, path })` ->
    `FuzzFailureReport | FuzzPreError | ReplayMiss`, guards `isFuzzPreError`, `isReplayMiss`.
    `FuzzPreError = { code, message, ruleId?, cell? }`, codes `INVALID_CONFIG`, `INPUT_NOT_FOUND`,
    `INPUT_IS_FORMULA`, `INPUT_UNREADABLE`, `INVALID_DOMAIN`, `INVALID_RULE`,
    `UNSUPPORTED_PRECEDENT`, `RULE_NOT_FOUND`.
  - Verified: `npm run typecheck`, `npm test` (257/257 in 6 files), `npm run lint` (no warnings),
    `npm run test:hooks` (34/34), core-boundary `--scan`, all exit 0.
  - Tests observe fast-check through a pass-through `vi.mock("fast-check")` (records `fc.check`
    params and `interruptAfterTimeLimit` budgets; one test shortens the first rule's budget to 0)
    and observe HF through spies using `hf.isEvaluationSuspended()` to tell inside/outside a batch.
  - Decisions (not dictated by the spec):
    - errorMessage: fast-check 4.11 sets `errorInstance` to `Error("Property failed by returning
      false")` when a predicate returns false, so it is never absent for a plain violation
      (resolved decision 12 assumed it would be). The property throws a `RuleViolation` whose
      message is the default text `Rule R1 failed: "<printRule text>".`, so `errorMessage` comes
      from `errorInstance` (Req 12.6) and reads as Req 12.10 intends. The same text is the
      fallback for an absent/empty `errorInstance`. If `printRule` throws, `source` is quoted.
    - Monotonic: each run draws the base assignment plus a second value for the varied input;
      the lower value is evaluated first; equal draws pass. `counterexample` and the spine use the
      lower assignment; the violation message appends both subject values and both input values.
      The trigger must hold under both assignments. The varied operand must be a fuzz input.
    - Comparisons use Numeric_Tolerance (`<`/`>` need a difference beyond it, `<=`/`>=` accept
      equal-within-tolerance); an empty value counts as 0; any comparison with an error is false;
      non-numbers compare only with `=`/`<>` via Scalar_Equality. Conservation needs numbers.
    - `precedents` = the subject's transitive precedents that are fuzz inputs or depend on one,
      inputs first, then by distance from the inputs, ties in workbook order. The subject and
      non-input branches (e.g. `Cash`) are excluded; `observed` = precedents + subject.
    - Precedents through names: HF reports `sheet: -1`; resolved via
      `getNamedExpressionsFromFormula` -> `namedRanges`, like the trust ledger. Cells HF holds as
      values (including Unsupported cells) are leaves.
    - A counterexample found before the time limit cut shrinking short is still a failure; such a
      rule also sets `interrupted: true`. Interrupted-before-counterexample rules are in neither list.
    - `runsCompleted` = sum of `runDetails.numRuns` over rules; `numShrinks` = spine length - 1.
    - `now` is unused (`FuzzJobSummary` has no time field); kept for the design signature with a
      scoped `eslint-disable-next-line` that states the reason.
    - Replay validates the path (`^\d+(:\d+)*$`) and requires the first index < `numRuns`. Before
      that check, a probe with path `"1e9"` hung (fast-check generates every run up to the first
      index) and `"-1"` was accepted. A stale shrink path (fast-check throws "Unable to replay")
      returns `ReplayMiss`.
  - Findings for the user:
    - HyperFormula 3.5 `Exporter.cellValueRounding` returns NaN for any |x| < 1e-295
      (`10^(precisionRounding - floor(log10|x|))` overflows to Infinity). `fc.double` over
      [-1000, 1000] with seed 4242 draws such values often (146 subnormals in 1,000 samples), so with
      double domains the ugly-edge-cases Conservation rule fails at `Edge!B4 = -5e-324` (HF reads
      back NaN for B4 and D1). `toScalar` passes NaN through as a number. Not fixed here (task 2 and
      task 5 code); options: flush |x| < 1e-295 to 0 in `buildArbitrary`, or map NaN to an error in
      `toScalar`. Unit tests use cents domains for ugly-edge-cases. Matters for task 12 domains and P4/P6.
    - Equality-planted failures depend on domain width: unit-margin with integer [0, 5000] first
      draws Returns = UnitsSold at run ~211 (seed 4242); [0, 1000] finds it at run 16. Equal pairs do
      not shrink (tuple shrinking moves one value at a time), e.g. `{997, 997}` has 0 shrinks.
      saas-runway (cents [0, 1e8]) and loan-irr (TermMonths integer [0, 360]) find theirs quickly.
  - Commit: tagged `[01-engine-core 6]`. The user's prompt said `[01-engine-core 1]`; task 6 was
    used per tech.md, as for task 5. The 3.5/3.6 test edits and `tasks.meta.json` remain uncommitted.
- Next: task 7 (checkpoint), then task 8.1 (patch synthesizer).

- Task 5 done (5.1-5.5): new `src/core/ears-compiler.ts` and `tests/unit/ears-compiler.test.ts`
  (83 tests). No new dependencies, `contracts.ts` unchanged (still 1.1.0), nothing under
  `tests/properties/` touched.
  - `compileRules(texts, model, ledger)` -> `{ asts } | { error }` (`CompileResult`). Scannerless
    recursive descent; returns the first error. Grammar is in the module header comment.
  - `printRule(ast)`: uppercase keywords, lowercase assertion phrases, single spaces, `, `
    between summed operands, `String(n)` numbers (`1e+21`), sheets quoted only when needed
    (`''` escape). Throws for shapes `compileRules` never produces (`isNumber`, string/boolean
    operands, nested `or` inside `and`, missing/extra trigger).
  - `buildArbitrary(domain)` -> `fc.Arbitrary<number> | DomainError`
    (`{ code: "INVALID_DOMAIN", field, message }`, guard `isDomainError`). Never throws, also
    for malformed runtime input (`field: "kind"`).
  - `RuleTranslatorPort`, `stubTranslator`, `translateRules(text, model, translator = stub)`,
    `FIXTURE_RULE_SETS` (a `Map`, so `"constructor"` is not a hit).
  - Verified: `npm run typecheck`, `npm run lint`, `npm test` (227/227 in 5 files),
    `npm run test:hooks` (34/34), core-boundary `--scan`, all exit 0.
  - Grammar decisions (not dictated by the spec):
    - Keywords are case-insensitive; operands resolve case-insensitively (Req 7.14-7.15).
    - Triggers: comparisons joined by `AND`/`OR`, AND binds tighter, no parentheses, no NOT.
      AST is OR of ANDs, single clauses unwrapped. Trigger right side is a number or an operand.
    - No string or boolean literals. Bound right side is a number only. Conservation takes
      one or more operands. `$` is accepted in addresses. A trailing `.` is a grammar error.
    - A cell operand must be a cell the model stores (value or formula); empty cells are
      "absent" (Req 7.6). Unknown sheet, unknown cell, and unknown name each have a message.
    - Req 7.7 checks only the subject. A defined-name subject is checked only when the name
      refers to one cell; range names skip the check. Unsupported non-subject operands are
      allowed (the fuzz engine's Req 11.8 precedent check still applies).
  - Arbitrary_Builder: seed-4242 sampling showed fast-check's default bias misses bounds
    (int [-1000,1000] misses min; double [-1e6,1e6] and rate [-0.05,0.25] miss both), so
    `fc.constantFrom(shrinkTarget, min, max)` is mixed in at weight 1:4. Shrink_Target is
    first because `constantFrom` shrinks toward its first value; a probe over 18 shrink spines
    found the distance to the Shrink_Target non-increasing (relevant to P6). Cents mix at the
    integer level, then divide by 100. Integer/cents bounds must also be safe integers.
  - Fixture rule sets: saas-runway `RunwayMonths` no errors + `>= 0` (covers the
    one-guard-for-both template, Req 13.4); unit-margin `MarginPerNetUnit` no errors only (so it
    is not a Non_Negative_Division_Subject and gets the `=0` template, Req 13.1); loan-irr
    `Payment` no errors; ugly-edge-cases Conservation and Monotonic on `Edge!D1 = SUM(B3:B6)`,
    which should pass. Task 12 decides whether to fuzz ugly-edge-cases.
  - Stub_Translator returns any non-fixture text unchanged as one rule, so `compileRules`
    reports the parse error for non-EARS text.
  - Notes for later tasks:
    - Name operands stay `{ kind: "name" }`; the fuzz engine resolves them through `namedRanges`.
    - Ids come from list position, so P9 should compile printed texts in the original order.
  - Commit: tagged `[01-engine-core 5]`. The user's prompt said `[01-engine-core 1]`; task 5
    was used per tech.md (task 1 already has that tag). The commit includes this file and
    tasks.md, which also carry the earlier uncommitted 3.5/3.6/4 notes and checkboxes; the
    3.5/3.6 test edits and `tasks.meta.json` remain uncommitted.
- Next: task 6.1 (fuzz engine job execution).

- Task 3.6 verified and completed: mapped every checklist item and Req 4.6, 5.2, 5.8, 5.9,
  6.9-6.14 to `tests/unit/preflight-ledger.test.ts` (was 40 tests, now 59). No `src/core/`
  change; no DreadSheet bug found. Added or strengthened:
  - Req 5.8 call-token rule: `INDIRECT+1`, `SUM(Offset)`, `Sheet1!OFFSET*2` stay unflagged;
    `indirect\t(A1)` is flagged (tab before `(`).
  - Req 5.9 at the cell level (was scanner-only): a built workbook with `IF(A1="INDIRECT",1,0)`
    and `OFFSET_RATE*2` (defined name) gets no `UNSUPPORTED_FUNCTION` warning and no
    `unsupportedFunctions`; the string-literal cell is `Verified`.
  - Req 6.10-6.13: reason test is now table-driven over every glossary form
    (`Sheet1:Sheet3!A1`, `'Q1 Data:Q4 Data'!B2:B5`, `Table1[Column]`, `[@Column]`,
    `Table1[#All]`, `[1]Sheet1!A1`, `'[Book.xlsx]Sheet1'!A1`); each checks the phrase plus the
    quoted exact text, one sentence, `unsupportedFunctions` absent/empty, and a warning naming
    the cell and text. Before, only three forms were checked through the ledger.
  - Req 6.14: `OFFSET(A1,0,0)+SUM(Table1[Column])` lists `["OFFSET"]` and names both constructs.
  - Req 6.9: per-fixture loop asserts it checked at least one `expectedLabel`; the `0.1+0.2`
    cell is looked up from `tools/fixtures-spec.ts` by formula.
  - Req 4.6: each of the five evaluations is its own test, looks up its cell by formula in
    the spec, and asserts `hf.getCellFormula` is the formula, so a cached-value load would fail.
  - `toCellError`: `CYCLE`/`ERROR`/`LIC` -> `#CALC!` split into tests tagged
    `[unconfirmed assumption: open decision 2]`; a test checks the cases equal
    `Object.values(ErrorType)` (10 members, no `NULL`); real HF evaluations map `1/0`,
    `NOSUCHFN(1)`, `"a"+1`, `SQRT(-1)`, `NA()`, and a two-cell cycle (`#CALC!`, tagged).
  - Verified: `npm run typecheck`, `npm run lint`, `npm test` (144/144 in 4 files), all exit 0.
    Nothing under `tests/properties/` touched. Not committed (task 3.5 changes are also
    still uncommitted in the working tree).
  - Finding for the user: HyperFormula 3.5's lexer matches its OFFSET token with
    `new RegExp("OFFSET", "i")` and no word boundary (`parser/LexerConfig.js`), so any
    defined name starting with `OFFSET` (e.g. `OFFSET_RATE`) fails to parse
    (`#ERROR!` -> `#CALC!`) and the cell is labeled `Divergent`. Req 5.9 forbids flagging it,
    so the scanner is correct. Candidate entry for `KNOWN_LIMITATIONS.md`, or a spec change
    to label such cells `Unsupported`.
- Next: task 5.1 (EARS compiler parser).

- Task 3.5 verified and completed: mapped every checklist item to `tests/unit/workbook-adapter.test.ts`
  (was 14 tests, now 20). No `src/core/` change; no bugs found. Added or strengthened:
  - Req 2.1 + 2.6 (bytes dimension): a real 20-sheet, 10,000-cell workbook padded to
    5,242,881 bytes returns `FILE_TOO_LARGE`, and a call-through spy on ExcelJS
    `Xlsx.prototype.load` shows it is never invoked (the same spy records one call for a
    within-limit fixture, so it observes the adapter's ExcelJS).
  - Req 2.3/2.4: formula cells and whitespace-only strings count as non-empty (9,998 numbers
    + 1 formula + `"   "` loads with `nonEmptyCellCount` 10,000; one more number gives
    `TOO_MANY_CELLS`).
  - Req 2.5: the `PARSE_FAILED` test now asserts the message equals the one ExcelJS throws for
    the same bytes (it only checked non-empty before).
  - Req 3.4: `fillFormula("B2:C3", "A2*$A$1+A$1")` checks row and column shifting with `$`
    anchors kept (the fixture only covers a vertical range).
  - Req 3.3: `readCell` with a throwing `formula`, `result`, or `numFmt` getter (only `value`
    was covered).
  - Verified: `npm run typecheck`, `npm run lint`, `npm test` (125/125 in 4 files), all exit 0.
    Nothing under `tests/properties/` touched.
- Next (at the time): task 3.6 verify-and-complete pass, since done (see the entry above).

- Task 2.4 re-verified and completed: the tracker still showed it queued, but the existing
  `tests/unit/scalar.test.ts` (36 tests, from the task 2 commit) already covered most of it.
  Added 12 tests (now 48) and changed no `src/core/` code:
  - Tolerance: difference exactly at the 1e-9 floor passes while the next double above it
    fails (`nextUp` helper over a DataView, no BigInt because tsconfig targets ES2017); the
    `max(1, ...)` floor below magnitude 1 (`0.25` vs `0.25 + 2^-30` passes, which a purely
    relative tolerance would reject); 1e12 with tolerance 1000 at the boundary and one ULP
    (2^-13) over, for positive and negative values.
  - `scalarEqual`: `-0` vs `0`, `false` vs `false`, `"a"` vs `"a "`, `null` vs `false`,
    `1` vs `true`, `true` vs `"TRUE"`, error vs number; errors compare by `code` alone even
    when a runtime object carries an extra field.
  - `sha256Hex`: FIPS `"abc"` digest from an `ArrayBuffer` and empty digest from a
    `Uint8Array` (the other two combinations were already covered).
  - Verified: `npm run typecheck`, `npm run lint`, `npm test` (119/119), all exit 0.
  - No bugs found. Nothing under `tests/properties/` touched.
- Next (at the time): task 3.5 verify-and-complete pass, since done (see the entry above).

- Task 3 done (3.1-3.6): no new dependencies, `contracts.ts` unchanged, nothing under `tests/properties/` touched.
  - `src/core/workbook-adapter.ts`: `loadWorkbook(bytes, fileName)` -> `LoadResult | LoadError`
    (+ `isLoadError`). Order: bytes (before ExcelJS) -> ExcelJS load (`PARSE_FAILED` with its
    message) -> sheets -> non-empty cells (early exit) -> model -> jszip part scan -> preflight
    -> `buildParityInstance` (HF throw -> `ENGINE_FAILED`) -> `buildLedger`. ExcelJS and jszip get
    private copies of the bytes. `readCell(cell, sheet)` is the per-cell failure boundary (exported,
    takes a structural `ExcelCellLike`). A formula-typed cell with no formula text (unresolved
    shared formula) is treated as a read failure.
  - `src/core/preflight-scanner.ts`: `scanFormula(formula)` -> `PreflightFinding | null`, plus
    `describeConstruct`/`describeFinding`. Masks `"..."` and `'...'` spans; function calls are
    whole tokens followed by `(` (optional whitespace), `_xlfn.`/`_xlws.` prefixes stripped.
  - `src/core/trust-ledger.ts`: `buildLedger(model, hf, findings)`. Transitive Unsupported
    precedents via `hf.getCellPrecedents` plus `getNamedExpressionsFromFormula` -> `namedRanges`
    (HF reports name precedents as `sheet: -1`). Memoized DFS; flagged cells are leaves.
  - `src/core/hf-parity.ts`: added `toScalar(CellValue)` (errors via `toCellError`, -0 -> 0).
  - Tests: `tests/unit/workbook-adapter.test.ts` (14) and `tests/unit/preflight-ledger.test.ts` (40).
    Limit tests pad packages to exactly 5,242,880 bytes with a STORE'd jszip part, so every
    "one over, others at limit" case is real.
  - Verified: `npm run typecheck`, `npm test` (107/107), `npm run lint`, `npm run test:hooks`
    (34/34), core-boundary `--scan`, all exit 0. All four fixtures match every `expectedLabel`.
  - Decisions / deviations (internal shapes only, no contract change):
    - `PreflightFinding` has no `ref` field: `scanFormula` only sees formula text, and the
      findings map is keyed by `CellKey`.
    - Merged-range slave cells are not stored and not counted as non-empty (ExcelJS echoes the
      master's value there; the file stores none). `tests/unit/fixtures.test.ts` counts them
      via `eachCell`, so ugly-edge-cases is 29 there vs `nonEmptyCellCount` 28.
    - Multi-area defined names are stored with ranges joined by `,`; HyperFormula rejects
      those, so such a workbook returns `ENGINE_FAILED` today.
    - Unsupported reason wording keeps the construct phrase lowercase:
      `DreadSheet does not evaluate this cell because 3D reference "S1:S3!A1" is not supported.`
  - Findings for the user:
    - `jszip` is imported by `src/core/workbook-adapter.ts` but listed in `devDependencies`
      (it is also a runtime dependency of exceljs). Consider moving it to `dependencies`.
    - HyperFormula output is rounded to ~11 significant digits, so PMT/NPV cells are
      `Verified` with nonzero `absDelta` (up to 4.4e-7 on 19665.3), well inside tolerance.
    - Open decision 1 (sheets before cells) is implemented and tagged in the test name;
      still unconfirmed. Open decision 2 (`#CALC!`) still unconfirmed.
- Next: task 4 (checkpoint), then task 5 (EARS compiler).

- Task 2 done (2.1-2.4): new core modules, no new dependencies, contracts unchanged.
  - `src/core/scalar.ts`: `normalizeScalar(unknown)` (numbers with -0 -> 0, Date -> 1900
    serial using ExcelJS's own `dateToExcel` epoch 25569 so stored serials round-trip,
    `{error}` -> `CellError`, rich text / hyperlink -> plain text, `{formula,result}` ->
    normalized result). Never throws; returns `undefined` for NaN/Infinity, invalid dates,
    unknown error codes, unknown shapes. `withinTolerance`, `scalarEqual`.
  - `src/core/sha256.ts`: `sha256Hex` via `globalThis.crypto.subtle`, hashes a private copy.
  - `src/core/clock.ts`: `Clock = () => string`, `systemClock` (only time read in core).
  - `src/core/hf-parity.ts`: frozen `PARITY_CONFIG` (exactly 11 glossary fields),
    `HfInstance` type, `cellKey(cell)`, `buildParityInstance(model, { cachedOnly })`
    (TRUE/FALSE names -> sheets in order -> defined names -> one `hf.batch()` of
    `setCellContents`). Cells in `cachedOnly` or with `readError` load `cached` (or empty),
    never their formula. Literal strings load with a leading `'` so HF keeps them as text.
    `toCellError` uses one `Record<ErrorType, ExcelErrorCode>` table.
  - `tests/unit/scalar.test.ts`: 36 cases (tolerance boundaries, -0, dates, errors,
    rich text, cross-kind inequality, SHA-256 FIPS vectors, input unchanged).
  - Verified: `npm run typecheck`, `npm test` (53/53), `npm run lint`, core-boundary scan,
    `npm run test:hooks` (34/34), all exit 0. Probed `buildParityInstance` with tsx:
    cachedOnly cells load cached/empty, named range across a quoted sheet name works,
    `DATE(1900,2,29)=60`, `IF(A1>0,TRUE,FALSE)=TRUE`, CYCLE/ERROR -> `#CALC!`.
  - Findings for the user:
    - HyperFormula 3.5.0 `ErrorType` has no `NULL` member (design.md research summary
      says it does). `#NULL!` can never come from `toCellError`. Unknown future
      ErrorTypes fall back to `#CALC!`.
    - HF cannot represent literal `#NULL!` / `#CALC!` cell values; they load as text.
    - Open decision 2 (`CYCLE`/`ERROR`/`LIC` -> `#CALC!`) is still unconfirmed.
  - Not covered yet (by plan): `buildParityInstance` / `toCellError` unit tests are task 3.6.

- Task 1 done: `src/core/contracts.ts` now has `CONTRACTS_VERSION = "1.1.0"` and two
  additive `EarsPredicate` variants, `monotonic { subject, input }` and
  `conservation_sum { subject, operands }`. All 1.0.0 variants and other types
  unchanged. No existing code consumes `EarsPredicate`, so no other file changed.
  Verified: `npm run typecheck`, `npm test` (17/17), `npm run lint`, all exit 0.
- Note: `.kiro/steering/structure.md` "Current Verified State" still says 1.0.0
  (foundation checkpoint); refresh it at the next steering update.

## Foundation session (earlier)

## Verified (commands run, all exit 0)

- `npm run typecheck` (tsc --noEmit, strict)
- `npm test` (Vitest: 17 fixture tests in `tests/unit/fixtures.test.ts`)
- `npm run test:hooks` (34 synthetic hook events, exit codes as expected)
- `npm run lint`
- `npm run build` (`next build --webpack`, static export to `out/`, routes `/` and `/_not-found`)
- `npm run fixtures` (writes 4 fixtures and round-trip checks formulas + cached results)

## Toolchain

- npm 11.19 (pnpm not installed), Node 26.10
- next 16.5.0 (webpack), react 19.3.1, typescript 5, tailwindcss 4.3.5 via @tailwindcss/postcss
- exceljs 4.4.0 (exact), hyperformula 3.5.0, fast-check 4.11.0 (range ^4.10.0), lucide-react 1.87
- dev: vitest 5.1.2, @fast-check/vitest 0.6.1, tsx 4.23, jszip 3.10 (reads xl/workbook.xml in tests)

## Decisions

- Removed scaffold `cacheComponents`/`partialPrefetching` and `turbopack` config: Next 16.5 docs say they are unsupported with `output: 'export'`.
- Root layout uses an explicit props type instead of the generated `LayoutProps` global, so `tsc --noEmit` works without `next typegen`.
- Removed `start` script (`next start` does not serve static exports).
- `.gitignore` ends with `!.kiro/` and `!.kiro/**`.
- Hook matchers use category tags `write` and `shell`, one hook entry per matcher.
- HyperFormula 3.5 has no `INDIRECT`; `PMT`, `IRR`, `NPV`, `COUNTIF`, `DATE` exist.
- HF returns 0.3 for `0.1+0.2`; ledger tolerance `1e-9` relative keeps it `Verified`.

## Not done / blocked

- `.kiro/settings/mcp.json` and `.kiroignore`: agent write tools are denied by permission policy for these paths. Human must create them (content in the foundation session summary).
- (Resolved in task 12: `tools/run-dreadsheet.ts` exists and `npm run stub` exits 0.)
- `tests/properties/` has only `.gitkeep`, so `npm run test:props` exits 1 ("No test files found") until the first property suite lands.
- ExcelJS has not been bundled into a client/worker chunk yet; the webpack `resolve.fallback` is configured but unexercised.
- Hook trigger names `PostTaskExec` and `PreCompact` come from Kiro docs; confirm they fire in the IDE Agent Hooks panel.
- README.md is still the create-next-app default.

## Next

1. Spec `01-engine-core`: `src/core/workbook*.ts` (ExcelJS reader with limits), `src/core/ledger*.ts` (Trust Ledger), first property suite.
2. `src/worker/` entry that bundles ExcelJS + HyperFormula; confirm webpack build.

## Kiroween Frankenstein demo package (2026-12-05)

- Added the deterministic `fixtures/kiro-demo-excelsheet.xlsx` presentation workbook. It has the proven two-sheet loan/IRR model: `PMT(AnnualRate/12,TermMonths,-Principal)` and `IRR(B2:B7)` are both initially Trust-Ledger Verified, then fuzz to independent `#NUM!` failures and targeted, exportable guards.
- Added it to `tools/fixtures-spec.ts`, the fixture runner plan, and `FIXTURE_RULE_SETS` so every fixture-tool path recognizes the new file. `npm run build` copies it to `public/fixtures/kiro-demo-excelsheet.xlsx` for the deployed sample menu.
- Added the presenter-ready, 2:40 Frankenstein-focused recording plan at `docs/evidence/kiro-demo-presentation.md`. It includes exact clicks, Hinglish-friendly voiceover, the technology stitching narrative, the accurate zero-new-Network-requests setup, and explicit guardrails against unsupported scale claims.
- Verified: `npm run fixtures` generated and round-trip verified 5 fixtures; `npm run typecheck`; `npm run stub` (75 checks, 0 failures); `npm test` (545/545); `npm run lint`; `npm run build` all passed. A direct worker-session proof loaded this exact workbook, inferred Payment/IRR/NPV rules, found 2 failures, verified both patches, exported `kiro-demo-excelsheet.verified.xlsx`, and re-audited all 3 rules as passed.
- Next: record with the local drag-and-drop path, after clearing DevTools Network; do not use the sample menu if the visual proof needs zero new Network rows.

## Large reliable Kiroween demo workbook (2026-12-05)

- Replaced `fixtures/kiro-demo-excelsheet.xlsx` with a deterministic 5,027-cell, three-sheet presentation workbook. `Loan` holds the PMT patch flow, `Cashflows` holds the direct IRR sign-change patch flow, and `Archive!A1:A5001` holds 5,001 literal cells to demonstrate sheet switching and windowed scrolling without feeding thousands of values into fuzzing.
- The workbook has exactly three formula cells, all Trust Ledger `Verified`, a clean structural scan (zero loops, merged traps, and lost-leading-zero findings), and exactly two worker-inferred safety rules: `Payment` and `IRRResult`. Both fuzz to deterministic `#NUM!` failures with seed 4242, synthesize/verify targeted guards, export as `kiro-demo-excelsheet.verified.xlsx`, then re-audit as two passing rules.
- Updated `docs/evidence/kiro-demo-presentation.md` for the 5,027-cell workbook and Archive scroll demonstration. The static build copied the new fixture to `public/fixtures/kiro-demo-excelsheet.xlsx`.
- Verified: `npm run fixtures`; direct worker proof (5,027 cells, 3 sheets, all three ledger entries Verified, exactly two inferred rules/failures, both patches verified, verified export, re-audit both passed); `npm run typecheck`; `npm run stub` (74 checks, 0 failures); `npm test` (545/545); `npm run lint`; and `npm run build` all passed.
- Next: record the local drag-and-drop demo and use Archive for the scale/virtualization shot before showing the PMT and IRR audit flow.
