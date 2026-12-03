# Implementation Plan: 01-engine-core

## Overview

Build the pure-TypeScript engine core under `src/core/` in pipeline order: contract change, boundary helpers, workbook adapter (limits, defensive parse, parity engine, preflight scanner, trust ledger), EARS compiler, fuzz engine, patch synthesizer and verifier, xlsx exporter. Then write the locked property suite P1-P9 in one Property_Setup_Step, build the headless CLI runner `tools/run-dreadsheet.ts`, and finish with the full verification chain over all four fixtures.

Implementation language is TypeScript (strict), as used throughout design.md. Rules that apply to every task:

- Core modules under `src/core/` import nothing from `react`, `react-dom`, `next`, `next/*`, `fs`, `node:fs`, `fs/promises`, and never reference `window`, `document`, or `File`. Only `tools/run-dreadsheet.ts` uses Node `fs`.
- Values crossing a core module boundary use the types in `src/core/contracts.ts`. Internal shapes (`LoadResult`, `PreflightFinding`, `UnsupportedConstruct`, `DomainError`, `FuzzPreError`, `Clock`) stay in their own modules.
- No `Math.random()` or `Date.now()` in the core. Randomness comes from seeded fast-check arbitraries; time comes from the injected `Clock`.
- HyperFormula values are read only after `hf.batch()` returns.
- Files under `tests/properties/` are written only inside task 11 (Property_Setup_Step). Every other task uses `tests/unit/` for tests and must not touch `tests/properties/` or `.kiro/hooks/protect-properties.json`.
- Each task ends with `npm run typecheck` and `npm run lint` passing, plus `npm run test` when it adds unit tests, and an update to `.kiro/notes/state.md`.

## Tasks

- [ ] 1. Apply the contracts 1.1.0 change in `src/core/contracts.ts`
  - Add the `{ kind: "monotonic"; subject: EarsOperand; input: EarsOperand }` variant to `EarsPredicate`
  - Add the `{ kind: "conservation_sum"; subject: EarsOperand; operands: readonly EarsOperand[] }` variant to `EarsPredicate`
  - Change `CONTRACTS_VERSION` from `"1.0.0"` to `"1.1.0"` in the same change
  - Leave every 1.0.0 `EarsPredicate` variant and every other exported type unchanged
  - Fix any existing consumer that switches exhaustively over `EarsPredicate` so `npm run typecheck` passes; later producers and consumers (compiler, fuzz engine, verifier, printer) are written against the 1.1.0 union from the start
  - Verify with `npm run typecheck`, `npm run lint`, `npm run test` (existing `tests/unit/fixtures.test.ts` still passes)
  - _Requirements: 1.3, 1.4, 1.9, 1.10, 1.11, 1.12_

- [ ] 2. Implement boundary helpers
  - [ ] 2.1 Implement `src/core/scalar.ts`
    - `normalizeScalar` for ExcelJS values: dates to 1900-system serials, ExcelJS error values to `CellError`, rich text concatenated to plain text, `-0` to `0`
    - `withinTolerance(a, b)` implementing `|a - b| <= 1e-9 * max(1, |a|, |b|)`
    - `scalarEqual(a, b)` implementing Scalar_Equality (numbers by tolerance, `CellError` by `code`, strings and booleans strict, `null` only with `null`, different kinds unequal)
    - _Requirements: 3.7, 6.4, 6.5, 6.6, 1.2_

  - [ ] 2.2 Implement `src/core/sha256.ts` and `src/core/clock.ts`
    - `sha256Hex(bytes: Uint8Array | ArrayBuffer): Promise<string>` using `crypto.subtle.digest`, with no Node-only import
    - `export type Clock = () => string` and a `systemClock` default; the core never calls `Date.now()` outside `systemClock`
    - _Requirements: 1.1, 1.8, 3.1, 3.12_

  - [ ] 2.3 Implement `src/core/hf-parity.ts`
    - Export `PARITY_CONFIG` with exactly the Parity_Config fields from the glossary
    - Export `buildParityInstance(model)`: `HyperFormula.buildEmpty(PARITY_CONFIG)`, then named expressions `TRUE` (`=TRUE()`) and `FALSE` (`=FALSE()`), one HF sheet per `WorkbookSheet` with the same name, every `NamedRange` registered as an HF named expression, cell contents loaded via `setCellContents` inside `hf.batch()` in sheet order
    - Accept a per-cell override so cells with an Unsupported_Construct load their `cached` value, or an empty cell when `cached` is `undefined`, with no `WorkerErrorCode`
    - Export `toCellError(DetailedCellError)` mapping `DIV_BY_ZERO`, `NUM`, `NA`, `NAME`, `REF`, `VALUE`, `NULL`, `SPILL` to their Excel codes
    - **Assumption (open decision 2, not yet confirmed by the user):** map `CYCLE`, `ERROR`, and `LIC` to `#CALC!`. Keep the mapping in one table so it is a one-line change if the user picks a different target
    - _Requirements: 4.1, 4.2, 4.3, 4.4, 4.5, 4.7, 4.8_

  - [ ]* 2.4 Write unit tests for `scalar.ts` and `sha256.ts` in `tests/unit/scalar.test.ts`
    - Tolerance boundary cases, `-0` normalization, error equality by code, cross-kind inequality, a known SHA-256 test vector
    - _Requirements: 3.7, 6.4, 6.5_

- [ ] 3. Implement the Workbook_Adapter and its collaborators
  - [ ] 3.1 Implement upload limits and defensive parsing in `src/core/workbook-adapter.ts`
    - `loadWorkbook(bytes, fileName)` returns `LoadResult | LoadError` and never throws for input errors
    - Check byte length against `UPLOAD_LIMITS.maxBytes` before invoking ExcelJS (`FILE_TOO_LARGE`); return `PARSE_FAILED` with the ExcelJS message when the package fails to open
    - Count worksheets, then Non_Empty_Cells (value not `null`/`undefined`, including formulas and whitespace strings); a value exactly at a limit is within
    - **Assumption (open decision 1, not yet confirmed by the user):** check sheets before cells, so a workbook over both limits returns `TOO_MANY_SHEETS`. A single exceeding dimension returns its own code when the others sit exactly at their limits
    - Build the `WorkbookModel` (`contractsVersion`, `fileName`, `byteLength`, hex `sha256`, sheets in workbook order, all `namedRanges`, `nonEmptyCellCount`, `formulaCount`)
    - Read `cell.value`, `cell.formula`, `cell.result` inside a per-cell `try/catch`; on throw set `readError`, add a `CELL_READ_FAILED` warning naming the cell, and continue
    - Shared-formula children store the master-translated formula from the ExcelJS `.formula` getter with `formulaKind: "sharedChild"` and `sharedMaster`; masters get `"sharedMaster"`
    - Store formulas without a leading `=` and with comma separators; store `cached` via `normalizeScalar`, or `undefined` when there is no cached result
    - Add `DATE_1904`, `VBA_PRESENT` (`xl/vbaProject.bin`), and `PIVOT_PRESENT` (`xl/pivotTables/`) warnings, inspecting package parts with `jszip`
    - Never mutate the input `ArrayBuffer` (copy before handing bytes to ExcelJS or jszip if either may mutate)
    - _Requirements: 1.2, 2.1, 2.2, 2.3, 2.4, 2.5, 2.6, 3.1, 3.2, 3.3, 3.4, 3.5, 3.6, 3.7, 3.8, 3.9, 3.10, 3.11, 3.12_

  - [ ] 3.2 Implement `src/core/preflight-scanner.ts`
    - `scanFormula(formula)` returns `PreflightFinding | null`
    - Mask string literals before scanning; match `UNSUPPORTED_FUNCTIONS` names case-insensitively only as call tokens followed by `(`, never inside longer identifiers such as `OFFSET_RATE`
    - Flag every `OFFSET(` call, including all-constant arguments, through the `OFFSET` entry
    - Detect 3D references, structured table references (`Table1[Column]`, `[@Column]`, `Table1[#All]`), and external references (`[1]Sheet1!A1`, `'[Book.xlsx]Sheet1'!A1`), capturing the exact matched text in `UnsupportedConstruct.text`
    - _Requirements: 5.1, 5.2, 5.3, 5.4, 5.5, 5.8, 5.9_

  - [ ] 3.3 Implement `src/core/trust-ledger.ts`
    - `buildLedger(model, hf, findings)` returns one `CellTrustEntry` per formula cell without `readError`
    - Labels: flagged -> `Unsupported` with `engineValue` `undefined`; `cached === undefined` -> `No oracle` with `excelValue` `undefined`; Scalar_Equal -> `Verified`; otherwise `Divergent`
    - `absDelta = |excelValue - engineValue|` when both are numbers
    - `unsupportedFunctions` lists function names only (`OFFSET` for every `OFFSET` call) and stays absent or empty for 3D/table/external-only findings
    - `reason` is one sentence naming the cause; for non-function constructs it states "3D reference", "structured table reference", or "external workbook reference" and quotes the exact reference text; when a transitive precedent is `Unsupported` it names that precedent
    - _Requirements: 5.1, 6.1, 6.2, 6.3, 6.4, 6.5, 6.6, 6.7, 6.8, 6.10, 6.11, 6.12, 6.13, 6.14_

  - [ ] 3.4 Wire the parity engine, preflight scanner, and trust ledger into `loadWorkbook`
    - Run `scanFormula` over every formula cell; add `UNSUPPORTED_FUNCTION` warnings naming the cell and construct, and `EXTERNAL_LINK` warnings for external references
    - Build the HF_Instance with `buildParityInstance`, passing the Unsupported override so no `INDIRECT` or other flagged formula is ever given to HyperFormula
    - Call `buildLedger` after the batch returns and return `{ model, ledger, hf }`
    - _Requirements: 4.1, 4.3, 4.4, 4.5, 4.6, 4.7, 4.8, 5.6, 5.7, 6.9_

  - [ ]* 3.5 Write unit tests for limits and parsing in `tests/unit/workbook-adapter.test.ts`
    - Each limit just over, exactly at, and one dimension over with the others at their limits; sheets-before-cells precedence (tagged as an unconfirmed assumption in the test name)
    - `PARSE_FAILED` on non-xlsx bytes; `CELL_READ_FAILED` continuing past a bad cell; shared master/child formulas; input bytes unchanged
    - _Requirements: 2.1, 2.2, 2.3, 2.4, 2.5, 2.6, 3.3, 3.4, 3.5, 3.12_

  - [ ]* 3.6 Write unit tests for preflight, ledger, and parity in `tests/unit/preflight-ledger.test.ts`
    - `"INDIRECT"` in a string literal and `OFFSET_RATE` stay unflagged; constant-argument `OFFSET` is flagged; reason text for 3D/table/external references
    - Every fixture's ledger labels match `expectedLabel` in `tools/fixtures-spec.ts`, including `Verified` for `0.1+0.2` and `No oracle` for `Edge!D10`
    - `ugly-edge-cases.xlsx` evaluations: `DATE(1900,2,29)=60`, `"abc"="ABC"` is `TRUE`, `COUNTIF(A10:A12,"inv*")=2`, `B20+1=1`, `IF(B3>0,TRUE,FALSE)` is `TRUE`
    - `toCellError` mapping, including the `#CALC!` assumption for `CYCLE`/`ERROR`/`LIC`
    - _Requirements: 4.6, 5.2, 5.8, 5.9, 6.9, 6.10, 6.11, 6.12, 6.13, 6.14_

- [ ] 4. Checkpoint - Ensure all tests pass
  - Run `npm run typecheck`, `npm run lint`, `npm run test`. Ensure all tests pass, ask the user if questions arise.

- [ ] 5. Implement the EARS_Compiler in `src/core/ears-compiler.ts`
  - [ ] 5.1 Implement the parser and operand resolution
    - `compileRules(texts, model, ledger)` returns `{ asts }` or `{ error: EarsParseError }`
    - Recursive-descent parser over the five `EarsPattern` prefixes and the four Rule_Kinds (No_Errors, Bound, Monotonic, Conservation)
    - Ids `R1, R2, ...` in input order; `source` equals the input text; deterministic output for identical input
    - Resolve operands to defined names (case-insensitive) or `Sheet!A1` references (sheet name and column letters case-insensitive), storing the `WorkbookModel` spelling and an uppercase address
    - Predicates: No_Errors -> `not(isError)`; Bound -> `compare`; Monotonic -> `monotonic`; Conservation -> `conservation_sum`
    - Errors: grammar mismatch with 0-based `offset` of the first unexpected token and the expected token; unknown operand with `offset` at the operand; `Unsupported` subject with a "cannot be fuzzed" message
    - _Requirements: 7.1, 7.2, 7.3, 7.4, 7.5, 7.6, 7.7, 7.8, 7.9, 7.10, 7.12, 7.14, 7.15, 7.16_

  - [ ] 5.2 Implement the EARS_Printer `printRule(ast)`
    - Canonical text for every pattern and Rule_Kind that `compileRules` accepts; printing a compiled printer output returns identical text
    - _Requirements: 8.1, 8.2, 8.3_

  - [ ] 5.3 Implement the Arbitrary_Builder `buildArbitrary(domain)`
    - `cents` -> `fc.integer({ min: minCents, max: maxCents })` divided by 100; `integer` -> `fc.integer`; `double`/`rate` -> `fc.double({ min, max, noNaN: true, noDefaultInfinity: true })`
    - Map every `-0` to `0`
    - Return a `DomainError` naming the field for `min > max`, a non-finite bound, or a non-integer `cents`/`integer` bound
    - Confirm the bias toward `min`, `max`, and `0` so 1,000 samples with seed `4242` include them; add explicit `fc.constantFrom` mixing only if sampling shows fast-check's default bias does not cover them
    - _Requirements: 10.1, 10.2, 10.3, 10.4, 10.5, 10.6_

  - [ ] 5.4 Implement the Rule_Translator_Port and Stub_Translator
    - `RuleTranslatorPort` interface and `stubTranslator` default: EARS-valid text returned unchanged; a Fixture_Set file name returns its fixed rule set; deterministic; zero network requests
    - Define the fixture rule sets inside the core (do not import from `tools/`); cover the planted failures for `RunwayMonths`, `MarginPerNetUnit`, and `Payment`
    - _Requirements: 9.1, 9.2, 9.3, 9.4, 9.5, 9.6_

  - [ ]* 5.5 Write unit tests for the compiler in `tests/unit/ears-compiler.test.ts`
    - Parse-error offsets and messages, unknown-operand offsets, `Unsupported` subject error, case-insensitive resolution yielding deep-equal ASTs, `DomainError` cases, stub translator outputs per fixture
    - _Requirements: 7.5, 7.6, 7.7, 7.14, 7.15, 7.16, 9.3, 9.4, 10.5, 10.6_

- [ ] 6. Implement the Fuzz_Engine in `src/core/fuzz-engine.ts`
  - [ ] 6.1 Implement job execution
    - Export `INTERACTIVE_TIME_LIMIT_MS = 2500` and `DETERMINISTIC_TIME_LIMIT_MS = 10000`
    - `runFuzzJob(model, hf, ledger, config, now)` returns `FuzzJobSummary | FuzzPreError`
    - Pre-run rejections naming the cell: a `FuzzInput` on a formula cell or an absent cell; a rule whose subject has an `Unsupported` transitive precedent (name the rule and the cell)
    - Seed: `DEMO_SEED` when `mode === "demo"` or no seed is supplied
    - One `fc.check` per rule with `seed`, `numRuns`, `verbose: fc.VerbosityLevel.VeryVerbose`, and the v4 plugin form `plugins: [fc.interruptAfterTimeLimit(timeLimitMs)]` with `failOnInterrupt` left `false` (equivalent of `markInterruptAsFailure: false`)
    - Write each assignment in one `hf.batch()` with `setCellContents`; read values after the batch returns
    - Evaluate `monotonic` at two assignments differing only in the named input (second greater), passing when the second subject value is `>=` the first; evaluate `conservation_sum` with Numeric_Tolerance
    - Per-rule interruption: interrupted rules are in neither `passedRuleIds` nor `failures`, remaining rules still run with their own budget, `interrupted` is `true` iff at least one rule was interrupted
    - Restore every input cell to its pre-job content in one batch after the job
    - _Requirements: 1.7, 7.11, 7.13, 11.1, 11.2, 11.3, 11.4, 11.5, 11.6, 11.7, 11.8, 11.9, 11.10, 11.11, 11.12, 11.13, 11.14, 11.15, 11.16, 11.17, 11.18_

  - [ ] 6.2 Implement failure reports and replay
    - `counterexample` from `runDetails.counterexample`; Shrink_Spine walked depth-first along failing nodes of `executionSummary`, `depth` from 0, every step `failed: true`, last assignment equal to `counterexample`, `numShrinks` = spine length minus 1
    - `seed`/`path` from `runDetails.seed`/`runDetails.counterexamplePath`
    - `precedents` via `hf.getCellPrecedents`, mapping `sheet: -1` named-expression precedents back to cells through `namedRanges`, ordered inputs to subject; `observed` under the counterexample (restore cells afterward)
    - `errorMessage` from `errorInstance` when present, else a default naming the rule id and quoting `printRule` text; never empty
    - Export a replay entry point that reruns one rule with `{ seed, path }` and returns the counterexample
    - _Requirements: 12.1, 12.2, 12.3, 12.4, 12.5, 12.6, 12.7, 12.8, 12.9, 12.10, 12.11_

  - [ ]* 6.3 Write unit tests for the fuzz engine in `tests/unit/fuzz-engine.test.ts`
    - Pre-run rejections, demo-seed forcing, planted failures on the three fixtures (Revenue = OpEx, Returns = UnitsSold, TermMonths = 0), interruption bookkeeping with a tiny time limit, input restoration, default `errorMessage`
    - _Requirements: 11.2, 11.7, 11.8, 11.10, 11.14, 11.17, 12.10, 16.4, 16.5, 16.6_

- [ ] 7. Checkpoint - Ensure all tests pass
  - Run `npm run typecheck`, `npm run lint`, `npm run test`. Ensure all tests pass, ask the user if questions arise.

- [ ] 8. Implement patch synthesis and verification in `src/core/patch-verifier.ts`
  - [ ] 8.1 Implement the Patch_Synthesizer `synthesizePatch(model, ledger, failures, guardFallback?)`
    - Templates: `IF(<denominator>=0,<fallback>,<expr>)` for `#DIV/0!` on a non-division subject; `IF(<argument><=0,<fallback>,<expr>)` for `#NUM!` from an argument `<= 0`; `IF(<denominator><=0,<fallback>,<expr>)` for No_Errors or `>= 0` Bound on a Non_Negative_Division_Subject, one guard covering both rules; `MAX(<lower>,<expr>)` / `MIN(<upper>,<expr>)` for bound crossings, nested inside any `IF` guard on the same cell
    - `<fallback>` is the supplied Guard_Fallback or `0`; zero Blanket_Error_Wrappers; no leading `=`; comma separators; operands as written in `beforeFormula`
    - Check `afterFormula` with `validateFormula`/`calculateFormula` (no parse error, no `#NAME?`)
    - `rationale` is one sentence naming the guarded condition and the rule id; return `{ reason }` naming the rule when no template matches
    - _Requirements: 13.1, 13.2, 13.3, 13.4, 13.5, 13.6, 13.7, 13.8, 13.9, 13.10, 13.11, 13.12, 13.13_

  - [ ] 8.2 Implement the Patch_Verifier `verifyPatch(model, patch, config, now)`
    - Build a separate HF_Instance from the same `WorkbookModel` and apply `afterFormula`; leave the original untouched
    - Fix_Property: rule passes on the shrunk counterexample and on 200 fresh `fc.check` runs with the job seed for every rule in `config.rules`
    - Preservation_Property: for every generated assignment where all rules pass on the original, every formula cell of the patched workbook is Scalar_Equal to the original
    - Receipt: `passed`, `numRuns: 200`, `seed`, `ruleIdsChecked`, `sourceSha256`, `engines`, `createdAt: now()`; `remainingFailure` on Fix failure or the first changed assignment on Preservation failure; `ledgerChanges` for entries whose label differs
    - `passed` derives only from the two properties
    - _Requirements: 14.1, 14.2, 14.3, 14.4, 14.5, 14.6, 14.7, 14.8_

  - [ ]* 8.3 Write unit tests for synthesis and verification in `tests/unit/patch-verifier.test.ts`
    - Each template on its fixture (`saas-runway`, `unit-margin`, `loan-irr`), custom Guard_Fallback, no Blanket_Error_Wrappers in output, no-template reason, positive-denominator values unchanged, a deliberately bad patch yielding `passed: false`
    - _Requirements: 13.1, 13.2, 13.3, 13.4, 13.5, 13.8, 13.9, 13.13, 14.5, 14.6_

- [ ] 9. Implement the Xlsx_Exporter
  - [ ] 9.1 Implement `exportPatched` in `src/core/xlsx-exporter.ts`
    - Return `{ code: "PATCH_NOT_VERIFIED" }` with zero bytes if any patch lacks a `passed: true` receipt
    - Reopen the original bytes with ExcelJS; write each patch as `{ formula: afterFormula, result: <patched HF value> }`; a patched shared master or child becomes a single formula while the rest of the group keeps its values
    - Set `workbook.calcProperties.fullCalcOnLoad = true`, write `.xlsx` only, return a `Uint8Array`, and set `patchedSha256` on each receipt to the SHA-256 of the returned bytes
    - _Requirements: 1.2, 15.1, 15.2, 15.3, 15.4, 15.5, 15.8, 15.9_

  - [ ]* 9.2 Write unit tests for the exporter in `tests/unit/xlsx-exporter.test.ts`
    - `PATCH_NOT_VERIFIED`; reload with `loadWorkbook` shows patched `formula === afterFormula` with Scalar_Equal `cached`, and non-patched cells, named ranges, and sheet names unchanged; shared-group cell patched
    - _Requirements: 15.2, 15.4, 15.6, 15.7_

- [ ] 10. Checkpoint - Ensure all tests pass and the core boundary holds
  - Run `npm run typecheck`, `npm run lint`, `npm run test`, `npm run test:hooks`
  - Confirm zero Forbidden_Imports under `src/core/` (the `check-core-boundary` hook script covers this)
  - Ensure all tests pass, ask the user if questions arise.
  - _Requirements: 1.1, 1.5, 1.6_

- [ ] 11. Property_Setup_Step: write the mandatory P0 property suite P1-P9
  - This is the only task allowed to write under `tests/properties/`. It is mandatory (P0) and must not be skipped. Do not edit `.kiro/hooks/protect-properties.json` or `scripts/hooks/protect-properties.mjs`
  - (a) Unlock: create `.kiro/notes/UNLOCK_PROPERTIES`, then append to `.kiro/notes/state.md` the creation time and purpose ("Property_Setup_Step for 01-engine-core: writing P1-P9"). Do both before writing any file under `tests/properties/`
  - (b) Write the suite. Every property uses fast-check via `@fast-check/vitest` (no hand-rolled generators), seed `4242`, at least 100 runs, `timeLimitMs: DETERMINISTIC_TIME_LIMIT_MS` (10000) in every `FuzzJobConfig`, and fails if any Fuzz_Engine or Patch_Verifier call returns `interrupted: true`. Each property is preceded by a comment naming the EARS requirement it checks and tagged `Feature: 01-engine-core, Property {n}: {text}`
    - `tests/properties/workbook.prop.test.ts`: P1 ExcelJS round-trip (Req 3.1, 3.6, 3.7, 17.4); P3 Trust Ledger classification (Req 6.2-6.5, 17.6); P8 workbook non-mutation isolation across fuzz jobs and patch verifications (Req 3.12, 11.6, 14.1, 17.11)
    - `tests/properties/engine.prop.test.ts`: P2 differential reference evaluator for `+ - * / SUM MIN MAX ABS ROUND IF` (Req 4.1, 4.6, 17.5), with the test-only Reference_Evaluator in `tests/properties/reference-evaluator.ts`
    - `tests/properties/fuzz.prop.test.ts`: P4 seed determinism (Req 11.2, 11.3, 11.11, 17.7); P5 `{ seed, path }` replay (Req 12.5, 12.9, 17.8); P6 monotonic shrink sanity (Req 12.2, 12.3, 12.4, 17.9); P7 generator domain soundness (Req 10.1-10.4, 17.10)
    - `tests/properties/ears.prop.test.ts`: P9 EARS print/parse round-trip and idempotence over every Rule_Kind and `EarsPattern` (Req 7.4, 8.2, 8.3, 8.4, 17.12)
  - (c) Relock: delete `.kiro/notes/UNLOCK_PROPERTIES` immediately after the last property file is written, then append the deletion time to `.kiro/notes/state.md`. If this task stops with an error at any point after (a), still delete the Unlock_File and log the deletion before stopping
  - (d) After relocking, run `npm run test:props`. If a property fails, fix the code under `src/core/`; never weaken, skip, or delete a property. If a property file itself is wrong, stop and ask the user rather than reopening the lock
  - _Requirements: 17.1, 17.2, 17.3, 17.4, 17.5, 17.6, 17.7, 17.8, 17.9, 17.10, 17.11, 17.12, 17.13, 17.14, 17.15, 17.16, 17.17, 17.18, 17.19, 17.20, 17.21_

- [ ] 12. Build the headless CLI_Runner
  - [ ] 12.1 Implement `tools/run-dreadsheet.ts`
    - Parse `--mode stub`; read each Fixture_Set workbook from `fixtures/` with Node `fs` and pass an `ArrayBuffer` to `loadWorkbook`
    - Use `stubTranslator`, seed `4242`, a clock returning `1970-01-01T00:00:00.000Z`, and `timeLimitMs: DETERMINISTIC_TIME_LIMIT_MS` for every Fuzz_Engine and Patch_Verifier config
    - Check every ledger label against `expectedLabel` in `tools/fixtures-spec.ts`; assert the planted failures (RunwayMonths with Revenue = OpEx, MarginPerNetUnit with Returns = UnitsSold, Payment with TermMonths = 0); confirm `Edge!D2` is `Unsupported` and no `INDIRECT` was given to HyperFormula
    - For each failure print the Shrink_Spine, Replay_Token, `PatchProposal`, and `VerificationReceipt`; export the patched workbook in memory, reload it with `loadWorkbook`, and confirm Requirement 15.6 and 15.7
    - Treat an interrupted rule (configured but in neither `passedRuleIds` nor `failures`) as a failed check naming the fixture and rule id
    - Print the fixture and failed check and exit non-zero on any failed check or thrown core call; exit `0` when all pass. Keep stdout free of timings, paths, or other run-varying text so repeat runs are byte-identical
    - _Requirements: 16.1, 16.2, 16.3, 16.4, 16.5, 16.6, 16.7, 16.8, 16.9, 16.10, 16.11, 16.12, 16.14, 16.15, 16.16_

- [ ] 13. Final verification: run the full chain across all 4 fixtures with seed 4242
  - Run `npm run fixtures`, then confirm `git status fixtures/` shows no changes to the four golden workbooks
  - Run `npm run typecheck`, `npm run lint`, `npm run test`, `npm run test:props`, `npm run test:hooks`; all exit `0`
  - Run `npm run stub` twice (seed `4242`, Deterministic_Time_Limit), capture stdout both times, confirm both exit `0`, the outputs are byte-identical, and each run finishes within 60 seconds
  - Confirm `.kiro/notes/UNLOCK_PROPERTIES` does not exist and `.kiro/hooks/protect-properties.json` still has both `write` and `shell` entries
  - Fix failures in `src/core/` or `tools/run-dreadsheet.ts` only; update `.kiro/notes/state.md` with the results, including the two unconfirmed assumptions (sheets-before-cells precedence, `#CALC!` mapping)
  - Ensure all tests pass, ask the user if questions arise.
  - _Requirements: 1.5, 1.6, 16.10, 16.12, 16.13, 17.3, 17.15_

## Notes

- Tasks marked with `*` are optional unit-test sub-tasks and can be skipped for a faster MVP. The property suite (task 11) is mandatory P0 and is not marked optional.
- Property tests are grouped into task 11 because the protect-properties hook blocks writes under `tests/properties/` outside the Property_Setup_Step window. Module tasks use `tests/unit/` instead.
- Two design defaults are unconfirmed assumptions: `TOO_MANY_SHEETS` is checked before `TOO_MANY_CELLS` (task 3.1), and HyperFormula `CYCLE`/`ERROR`/`LIC` map to `#CALC!` (task 2.3). Both are isolated so a user decision changes one place.
- `INTERACTIVE_TIME_LIMIT_MS` and `DETERMINISTIC_TIME_LIMIT_MS` are exported from `src/core/fuzz-engine.ts`; they are constants, not boundary shapes, so no further contract change is needed.
- Fixture rule sets for the Stub_Translator live in the core because core modules cannot import from `tools/`.
- Each task references specific requirement clauses for traceability; checkpoints run the `npm run` scripts from `package.json`.

## Task Dependency Graph

```json
{
  "waves": [
    { "id": 0, "tasks": ["1"] },
    { "id": 1, "tasks": ["2.1", "2.2"] },
    { "id": 2, "tasks": ["2.3", "2.4"] },
    { "id": 3, "tasks": ["3.1", "3.2"] },
    { "id": 4, "tasks": ["3.3", "3.5"] },
    { "id": 5, "tasks": ["3.4"] },
    { "id": 6, "tasks": ["3.6"] },
    { "id": 7, "tasks": ["4"] },
    { "id": 8, "tasks": ["5.1"] },
    { "id": 9, "tasks": ["5.2"] },
    { "id": 10, "tasks": ["5.3"] },
    { "id": 11, "tasks": ["5.4"] },
    { "id": 12, "tasks": ["5.5", "6.1"] },
    { "id": 13, "tasks": ["6.2"] },
    { "id": 14, "tasks": ["6.3"] },
    { "id": 15, "tasks": ["7"] },
    { "id": 16, "tasks": ["8.1"] },
    { "id": 17, "tasks": ["8.2"] },
    { "id": 18, "tasks": ["8.3", "9.1"] },
    { "id": 19, "tasks": ["9.2"] },
    { "id": 20, "tasks": ["10"] },
    { "id": 21, "tasks": ["11"] },
    { "id": 22, "tasks": ["12.1"] },
    { "id": 23, "tasks": ["13"] }
  ]
}
```
