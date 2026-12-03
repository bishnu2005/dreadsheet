# DreadSheet session state

Updated after every task (tech.md rule 4). Read by the PreCompact hook.

## Last updated

2026-12-03, spec `01-engine-core` task 5 (EARS compiler, printer, arbitrary builder, stub translator).

## Spec 01-engine-core progress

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
- `tools/run-dreadsheet.ts` does not exist yet, so `npm run stub` fails until it is written.
- `tests/properties/` has only `.gitkeep`, so `npm run test:props` exits 1 ("No test files found") until the first property suite lands.
- ExcelJS has not been bundled into a client/worker chunk yet; the webpack `resolve.fallback` is configured but unexercised.
- Hook trigger names `PostTaskExec` and `PreCompact` come from Kiro docs; confirm they fire in the IDE Agent Hooks panel.
- README.md is still the create-next-app default.

## Next

1. Spec `01-engine-core`: `src/core/workbook*.ts` (ExcelJS reader with limits), `src/core/ledger*.ts` (Trust Ledger), first property suite.
2. `src/worker/` entry that bundles ExcelJS + HyperFormula; confirm webpack build.
