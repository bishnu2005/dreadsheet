# Requirements Document

## Introduction

This spec covers DreadSheet's pure-TypeScript engine core under `src/core/` and the headless CLI runner `tools/run-dreadsheet.ts`. The core loads a real `.xlsx` workbook with ExcelJS, recomputes it with HyperFormula under the Excel-parity configuration, labels every formula cell in a 4-state Trust Ledger, compiles plain-English EARS rules into typed ASTs and bounded fast-check arbitraries, fuzzes the workbook with a fixed seed, records the shrink path of each failure, synthesizes an explicit guard patch, proves the patch with a Fix Property and a Preservation Property, and exports a patched `.xlsx` as a `Uint8Array`.

The core reuses the frozen types in `src/core/contracts.ts`, which this spec moves from `CONTRACTS_VERSION = "1.0.0"` to `"1.1.0"` by adding the `monotonic` and `conservation_sum` `EarsPredicate` variants (Requirement 1): `WorkbookModel`, `WorkbookCell`, `WorkbookWarning`, `CellTrustEntry`, `TrustLabel`, `EarsRuleAst`, `EarsParseError`, `FuzzDomain`, `FuzzJobConfig`, `FuzzJobSummary`, `ShrinkStep`, `FuzzFailureReport`, `PatchProposal`, `VerificationReceipt`, `EngineVersions`, `WorkerErrorCode`, `UPLOAD_LIMITS`, `DEMO_SEED`, and `UNSUPPORTED_FUNCTIONS`.

All requirements in this document are **P0** (required for the Kiroween 2026 build). The Web Worker entry (`src/worker/`) and the UI (`src/app/`, `src/components/`) are out of scope; they consume this core in later specs. Items listed in `v2_deferred.md` remain out of scope.

Commands referenced below are the `package.json` scripts: `npm run test`, `npm run test:props`, `npm run stub`, `npm run typecheck`, `npm run lint`, `npm run fixtures`.

## Glossary

- **Core**: All TypeScript modules under `src/core/`. Runs unchanged in a Web Worker, in Vitest, and in `tsx` tools.
- **Forbidden_Import**: Any import of or reference to `react`, `react-dom`, `next`, `next/*`, `fs`, `node:fs`, `fs/promises`, `window`, `document`, or `File`.
- **Workbook_Adapter**: The module `src/core/workbook-adapter.ts`. Parses `.xlsx` bytes into a `WorkbookModel`, builds the HF_Instance, and runs the Preflight_Scanner and Trust_Ledger.
- **HF_Instance**: One HyperFormula instance built from one loaded `WorkbookModel`, owned by the caller of the Workbook_Adapter and reused across fuzz runs.
- **Parity_Config**: The HyperFormula configuration `{ licenseKey: 'gpl-v3', useArrayArithmetic: true, ignoreWhiteSpace: 'any', evaluateNullToZero: true, leapYear1900: true, nullDate: { year: 1899, month: 12, day: 31 }, caseSensitive: false, accentSensitive: true, useWildcards: true, matchWholeCell: true, undoLimit: 0 }` plus the named expressions `TRUE` (`=TRUE()`) and `FALSE` (`=FALSE()`).
- **Non_Empty_Cell**: A worksheet cell whose ExcelJS value is not `null` and not `undefined`, including formula cells and whitespace-only strings.
- **Preflight_Scanner**: The part of the Workbook_Adapter that inspects formula text before evaluation and flags Unsupported_Constructs.
- **Unsupported_Construct**: Any of: a call to a function in `UNSUPPORTED_FUNCTIONS` (every `OFFSET` call counts as dynamic `OFFSET`), a 3D reference (`Sheet1:Sheet3!A1`), a structured table reference (`Table1[Column]`, `[@Column]`, `Table1[#All]`), or an external workbook reference (`[1]Sheet1!A1`, `'[Book.xlsx]Sheet1'!A1`).
- **Trust_Ledger**: The part of the Workbook_Adapter that produces one `CellTrustEntry` per formula cell.
- **Numeric_Tolerance**: Two numbers `a` and `b` are equal within Numeric_Tolerance when `|a - b| <= 1e-9 * max(1, |a|, |b|)`.
- **Scalar_Equality**: Equality of two `CellScalar` values: numbers by Numeric_Tolerance, `CellError` values by `code`, strings and booleans by strict equality, `null` only with `null`; values of different kinds are unequal.
- **EARS_Compiler**: The module `src/core/ears-compiler.ts`. Parses EARS rule text into `EarsRuleAst` and builds fuzz arbitraries.
- **EARS_Printer**: The function in the EARS_Compiler that formats an `EarsRuleAst` back into canonical EARS rule text.
- **Rule_Kind**: One of the four supported rule shapes: **No_Errors** ("THE RunwayMonths SHALL have no errors"), **Bound** ("THE RunwayMonths SHALL be >= 0"), **Monotonic** ("THE Payment SHALL be non-decreasing in Principal"), and **Conservation** ("THE Total SHALL equal the sum of A, B, C").
- **Arbitrary_Builder**: The function in the EARS_Compiler that turns a `FuzzDomain` into a fast-check v4 arbitrary.
- **Rule_Translator_Port**: An injectable interface that turns free-form analyst text into EARS rule text.
- **Stub_Translator**: The default Rule_Translator_Port implementation used by `--mode stub`. Deterministic, with zero network requests.
- **Fuzz_Engine**: The module `src/core/fuzz-engine.ts`. Runs fast-check against an HF_Instance and produces a `FuzzJobSummary`.
- **Shrink_Spine**: The ordered `ShrinkStep[]` obtained by walking `runDetails.executionSummary` depth-first along failing nodes, from the original counterexample (depth 0) to the smallest counterexample.
- **Replay_Token**: The pair `{ seed, path }` taken from `runDetails.seed` and `runDetails.counterexamplePath`, stored as `FuzzFailureReport.seed` and `FuzzFailureReport.path`.
- **Shrink_Target**: For a fuzz input domain `[min, max]`, the value `0` when `min <= 0 <= max`, otherwise the bound closest to `0`.
- **Patch_Synthesizer**: The part of `src/core/patch-verifier.ts` that turns a `FuzzFailureReport` into a `PatchProposal`.
- **Guard_Fallback**: An optional finite number passed to the Patch_Synthesizer that an Explicit_Guard returns when the guarded condition holds. Defaults to `0`.
- **Non_Negative_Division_Subject**: A rule subject whose formula has the form `<numerator>/<denominator>` and that is constrained by a Bound rule with lower bound `>= 0`, for example `RunwayMonths` (`Cash/MonthlyBurn`) in `saas-runway.xlsx`.
- **Explicit_Guard**: A formula wrapper whose condition tests a named precedent value, of the forms `IF(<denominator>=0,<fallback>,<expr>)`, `IF(<denominator><=0,<fallback>,<expr>)`, `IF(<argument><=0,<fallback>,<expr>)`, `MAX(<lower>,<expr>)`, or `MIN(<upper>,<expr>)`.
- **Blanket_Error_Wrapper**: A formula wrapper that hides every error without testing a cause: `IFERROR(...)`, `IFNA(...)`, or `IF(ISERROR(...),...)`.
- **Patch_Verifier**: The part of `src/core/patch-verifier.ts` that proves a `PatchProposal` and produces a `VerificationReceipt`.
- **Fix_Property**: A patch satisfies the Fix_Property when the rule passes on the shrunk counterexample and on 200 fresh fast-check runs with the job seed.
- **Preservation_Property**: A patch satisfies the Preservation_Property when, for every generated input assignment on which all checked rules pass against the original workbook, every formula cell of the patched workbook has a value Scalar_Equal to the original workbook value.
- **Xlsx_Exporter**: The module `src/core/xlsx-exporter.ts`. Writes verified patches into the original workbook and returns `.xlsx` bytes.
- **CLI_Runner**: The Node script `tools/run-dreadsheet.ts`, run by `npm run stub` (`tsx tools/run-dreadsheet.ts --mode stub`).
- **Fixture_Set**: The four golden workbooks in `fixtures/` (`saas-runway.xlsx`, `unit-margin.xlsx`, `loan-irr.xlsx`, `ugly-edge-cases.xlsx`) described by `tools/fixtures-spec.ts`.
- **Reference_Evaluator**: A test-only TypeScript evaluator for expressions built from `+`, `-`, `*`, `/`, `SUM`, `MIN`, `MAX`, `ABS`, `ROUND`, and `IF`, implementing Excel semantics.
- **Property_Suite**: The fast-check property tests P1 through P9 in `tests/properties/<area>.prop.test.ts`, run by `npm run test:props`.
- **Property_Guard_Hook**: The `protect-properties` hook defined in `.kiro/hooks/protect-properties.json` and implemented by `scripts/hooks/protect-properties.mjs`. Blocks write-tool and shell edits under `tests/properties/` while the Unlock_File is absent.
- **Unlock_File**: The marker file `.kiro/notes/UNLOCK_PROPERTIES`. While the Unlock_File exists, the Property_Guard_Hook allows edits under `tests/properties/`.
- **Property_Setup_Step**: The single task that initially writes the Property_Suite files P1 through P9 under `tests/properties/`.
- **State_Log**: The session state file `.kiro/notes/state.md`.
- **Deterministic_Mode**: A run of `npm run test:props` or of the CLI_Runner with `--mode stub`.
- **Deterministic_Time_Limit**: `10000` ms, the `FuzzJobConfig.timeLimitMs` value used in Deterministic_Mode.
- **Interactive_Time_Limit**: `2500` ms, the `FuzzJobConfig.timeLimitMs` value used for fuzz runs started from the browser UI.

## Requirements

### Requirement 1: Core boundary and toolchain (P0)

**User Story:** As a DreadSheet maintainer, I want the engine core to be pure TypeScript with no UI or filesystem dependencies, so that the same code runs in the Web Worker, in Vitest, and in the CLI_Runner.

#### Acceptance Criteria

1. THE Core SHALL contain zero Forbidden_Imports.
2. THE Core SHALL accept workbook bytes only as `ArrayBuffer` or `Uint8Array` and SHALL return only plain objects, `ArrayBuffer`, or `Uint8Array`.
3. THE Core SHALL use the types and constants exported by `src/core/contracts.ts` for every value that crosses a Core module boundary listed in the Introduction.
4. IF a requirement in this spec needs a shape that `src/core/contracts.ts` does not define, THEN THE Core SHALL receive that shape through a `CONTRACTS_VERSION` bump with every producer and consumer updated in the same commit.
5. WHEN `npm run typecheck` runs, THE Core SHALL compile under TypeScript strict mode with zero errors.
6. WHEN `npm run lint` runs, THE Core SHALL report zero ESLint errors, including zero `no-explicit-any` violations.
7. THE Core SHALL obtain randomness only from fast-check arbitraries seeded through `FuzzJobConfig.seed`.
8. THE Core SHALL obtain the current time only from an injected clock function.
9. THE Core SHALL use an `EarsPredicate` union in `src/core/contracts.ts` that adds a `monotonic` variant naming the subject and the varied input operand.
10. THE Core SHALL use an `EarsPredicate` union in `src/core/contracts.ts` that adds a `conservation_sum` variant naming the subject and the list of summed operands.
11. THE Core SHALL set `CONTRACTS_VERSION` to `"1.1.0"` in the same commit that adds the `monotonic` and `conservation_sum` variants.
12. THE Core SHALL keep every `EarsPredicate` variant that exists in contracts version `1.0.0` with an unchanged shape.

### Requirement 2: Upload limits (P0)

**User Story:** As Priya, an FP&A analyst, I want oversized workbooks rejected immediately with a clear reason, so that the audit tool stays responsive on my laptop.

#### Acceptance Criteria

1. IF the input byte length exceeds `UPLOAD_LIMITS.maxBytes` (5,242,880 bytes), THEN THE Workbook_Adapter SHALL return error code `FILE_TOO_LARGE` before invoking ExcelJS.
2. IF the parsed workbook contains more than `UPLOAD_LIMITS.maxSheets` (20) worksheets, THEN THE Workbook_Adapter SHALL return error code `TOO_MANY_SHEETS` before constructing the HF_Instance.
3. IF the parsed workbook contains more than `UPLOAD_LIMITS.maxNonEmptyCells` (10,000) Non_Empty_Cells, THEN THE Workbook_Adapter SHALL return error code `TOO_MANY_CELLS` before constructing the HF_Instance.
4. WHEN the input byte length is less than or equal to `UPLOAD_LIMITS.maxBytes`, the worksheet count is less than or equal to `UPLOAD_LIMITS.maxSheets`, and the Non_Empty_Cell count is less than or equal to `UPLOAD_LIMITS.maxNonEmptyCells`, THE Workbook_Adapter SHALL accept the input under the upload limits.
5. IF ExcelJS fails to open the input bytes as an `.xlsx` package, THEN THE Workbook_Adapter SHALL return error code `PARSE_FAILED` with the ExcelJS error message.
6. IF one upload-limit dimension exceeds its limit while every other dimension is exactly at its limit, THEN THE Workbook_Adapter SHALL return the error code that criteria 1 to 3 assign to the exceeding dimension.

### Requirement 3: Defensive workbook parsing (P0)

**User Story:** As Priya, I want one malformed cell to be reported rather than abort the whole audit, so that I still get results for the rest of my model.

#### Acceptance Criteria

1. WHEN a valid `.xlsx` input within limits is provided, THE Workbook_Adapter SHALL return a `WorkbookModel` with `contractsVersion` equal to `CONTRACTS_VERSION`, `fileName`, `byteLength`, hex `sha256` of the input bytes, one `WorkbookSheet` per worksheet in workbook order, all defined names in `namedRanges`, `nonEmptyCellCount`, and `formulaCount`.
2. THE Workbook_Adapter SHALL read `cell.value`, `cell.formula`, and `cell.result` of each cell inside a separate failure boundary per cell.
3. IF reading any property of a cell throws, THEN THE Workbook_Adapter SHALL set `readError` on that `WorkbookCell`, add a `CELL_READ_FAILED` warning that names the cell, and continue with the next cell.
4. WHEN a cell is a shared-formula child, THE Workbook_Adapter SHALL store the formula translated from the master cell with relative references shifted by the row and column offset, set `formulaKind` to `"sharedChild"`, and set `sharedMaster` to the master address.
5. WHEN a cell is a shared-formula master, THE Workbook_Adapter SHALL set `formulaKind` to `"sharedMaster"`.
6. THE Workbook_Adapter SHALL store every formula without a leading `=` and with comma argument separators.
7. WHEN a formula cell carries a cached result, THE Workbook_Adapter SHALL store the result in `cached` as a `CellScalar`, converting dates to 1900-system serial numbers, error results to `CellError`, rich text to its concatenated plain text, and `-0` to `0`.
8. WHEN a formula cell carries no cached result, THE Workbook_Adapter SHALL set `cached` to `undefined`.
9. IF the workbook uses the 1904 date system, THEN THE Workbook_Adapter SHALL add a `DATE_1904` warning.
10. IF the workbook package contains a VBA project, THEN THE Workbook_Adapter SHALL add a `VBA_PRESENT` warning.
11. IF the workbook package contains a pivot table, THEN THE Workbook_Adapter SHALL add a `PIVOT_PRESENT` warning.
12. THE Workbook_Adapter SHALL leave the input `ArrayBuffer` byte-for-byte unchanged.

### Requirement 4: HyperFormula parity engine (P0)

**User Story:** As Priya, I want DreadSheet to recompute my workbook with Excel semantics, so that fuzz results reflect how Excel would behave.

#### Acceptance Criteria

1. WHEN the Workbook_Adapter builds an HF_Instance, THE Workbook_Adapter SHALL configure the HF_Instance with exactly the Parity_Config.
2. WHEN the Workbook_Adapter builds an HF_Instance, THE Workbook_Adapter SHALL add the named expressions `TRUE` (`=TRUE()`) and `FALSE` (`=FALSE()`) after construction.
3. THE Workbook_Adapter SHALL create one HF sheet per `WorkbookSheet` with the same name and SHALL register every `NamedRange` as an HF named expression.
4. WHEN a formula cell contains an Unsupported_Construct and has a cached value, THE Workbook_Adapter SHALL load the cached value into the HF_Instance in place of the formula.
5. THE Workbook_Adapter SHALL read HF_Instance values only after every `hf.batch()` call has returned.
6. WHEN the `ugly-edge-cases.xlsx` fixture is loaded, THE HF_Instance SHALL evaluate `DATE(1900,2,29)` to `60`, `"abc"="ABC"` to `TRUE`, `COUNTIF(A10:A12,"inv*")` to `2`, `B20+1` to `1`, and `IF(B3>0,TRUE,FALSE)` to `TRUE`.
7. WHEN a formula cell contains an Unsupported_Construct and has `cached` equal to `undefined`, THE Workbook_Adapter SHALL load an empty cell into the HF_Instance in place of the formula.
8. WHEN a formula cell contains an Unsupported_Construct and has `cached` equal to `undefined`, THE Workbook_Adapter SHALL complete the load of that cell without returning a `WorkerErrorCode`.

### Requirement 5: Pre-flight unsupported-formula scanner (P0)

**User Story:** As Priya, I want formulas DreadSheet cannot evaluate faithfully to be flagged before evaluation, so that I never see a guessed result presented as fact.

#### Acceptance Criteria

1. WHEN a formula calls a function listed in `UNSUPPORTED_FUNCTIONS`, THE Preflight_Scanner SHALL flag the cell as Unsupported and SHALL list the function name in `CellTrustEntry.unsupportedFunctions`.
2. WHEN a formula calls `OFFSET` with any arguments, including all-constant arguments, THE Preflight_Scanner SHALL flag the cell as Unsupported through the `OFFSET` entry in `UNSUPPORTED_FUNCTIONS`.
3. WHEN a formula contains a 3D reference, THE Preflight_Scanner SHALL flag the cell as Unsupported with a reason that names the 3D reference.
4. WHEN a formula contains a structured table reference, THE Preflight_Scanner SHALL flag the cell as Unsupported with a reason that names the structured reference.
5. WHEN a formula contains an external workbook reference, THE Preflight_Scanner SHALL flag the cell as Unsupported with a reason that names the external reference.
6. WHEN a formula contains an external workbook reference, THE Workbook_Adapter SHALL add an `EXTERNAL_LINK` warning for the cell.
7. WHEN the Preflight_Scanner flags a cell, THE Workbook_Adapter SHALL add an `UNSUPPORTED_FUNCTION` warning that names the cell and the Unsupported_Construct.
8. THE Preflight_Scanner SHALL match function names case-insensitively and only as call tokens followed by `(`.
9. WHEN an unsupported function name appears only inside a string literal or as part of a longer identifier (for example `"INDIRECT"` or `OFFSET_RATE`), THE Preflight_Scanner SHALL leave the cell unflagged.

### Requirement 6: Parity Trust Ledger (P0)

**User Story:** As Priya, I want each formula cell labeled by whether DreadSheet's recomputation matches Excel's cached value, so that I know which fuzz results I can trust.

#### Acceptance Criteria

1. THE Trust_Ledger SHALL produce exactly one `CellTrustEntry` for each formula cell that has no `readError`, with `label` drawn from `TRUST_LABELS`.
2. WHEN the Preflight_Scanner flags a cell, THE Trust_Ledger SHALL label the cell `Unsupported` and set `engineValue` to `undefined`.
3. WHEN a non-flagged formula cell has `cached` equal to `undefined`, THE Trust_Ledger SHALL label the cell `No oracle` and set `excelValue` to `undefined`.
4. WHEN a non-flagged formula cell has a cached value that is Scalar_Equal to the HF_Instance value, THE Trust_Ledger SHALL label the cell `Verified`.
5. WHEN a non-flagged formula cell has a cached value that is not Scalar_Equal to the HF_Instance value, THE Trust_Ledger SHALL label the cell `Divergent`.
6. WHEN both `excelValue` and `engineValue` are numbers, THE Trust_Ledger SHALL set `absDelta` to `|excelValue - engineValue|`.
7. THE Trust_Ledger SHALL set `reason` to one sentence that names the label's cause.
8. WHEN a formula cell has an `Unsupported` cell among its transitive precedents, THE Trust_Ledger SHALL name that precedent in `reason`.
9. WHEN any fixture in the Fixture_Set is loaded, THE Trust_Ledger SHALL assign each cell the `expectedLabel` given in `tools/fixtures-spec.ts`, including `Verified` for `0.1+0.2` and `No oracle` for `ugly-edge-cases.xlsx` cell `Edge!D10`.
10. WHEN the Preflight_Scanner flags a cell for a 3D reference, THE Trust_Ledger SHALL set `reason` to a sentence that states "3D reference" and quotes the exact reference text from the formula.
11. WHEN the Preflight_Scanner flags a cell for a structured table reference, THE Trust_Ledger SHALL set `reason` to a sentence that states "structured table reference" and quotes the exact reference text from the formula.
12. WHEN the Preflight_Scanner flags a cell for an external workbook reference, THE Trust_Ledger SHALL set `reason` to a sentence that states "external workbook reference" and quotes the exact reference text from the formula.
13. WHEN the Preflight_Scanner flags a cell only for non-function Unsupported_Constructs, THE Trust_Ledger SHALL leave `unsupportedFunctions` absent or empty.
14. WHEN the Preflight_Scanner flags a cell for an `OFFSET` call, THE Trust_Ledger SHALL list `OFFSET` in `unsupportedFunctions`.

### Requirement 7: EARS rule compilation (P0)

**User Story:** As Priya, I want to write rules about my model in plain English and have them compiled the same way every time, so that a failing rule means the same thing on every run.

#### Acceptance Criteria

1. WHEN EARS rule text of any Rule_Kind in any `EarsPattern` is provided with a loaded `WorkbookModel`, THE EARS_Compiler SHALL return an `EarsRuleAst` with `source` equal to the input text.
2. THE EARS_Compiler SHALL resolve each rule operand to a defined name in `WorkbookModel.namedRanges` or to a `Sheet!A1` cell reference.
3. THE EARS_Compiler SHALL assign rule ids `R1`, `R2`, ... in input order.
4. WHEN identical rule text and an identical `WorkbookModel` are compiled twice, THE EARS_Compiler SHALL return deep-equal ASTs.
5. IF rule text does not match the EARS grammar, THEN THE EARS_Compiler SHALL return an `EarsParseError` with the 0-based `offset` of the first unexpected token and a message naming the expected token.
6. IF rule text references a name or cell absent from the `WorkbookModel`, THEN THE EARS_Compiler SHALL return an `EarsParseError` whose `offset` points to the unknown operand.
7. IF the rule subject is a cell labeled `Unsupported` in the Trust_Ledger, THEN THE EARS_Compiler SHALL return an `EarsParseError` stating that the subject cannot be fuzzed.
8. THE EARS_Compiler SHALL compile a No_Errors rule into an assertion that the subject is not an error.
9. THE EARS_Compiler SHALL compile a Bound rule into a `compare` assertion between the subject and the numeric bound.
10. THE EARS_Compiler SHALL compile a Monotonic rule into an `EarsPredicate` of kind `monotonic`.
11. WHEN a `monotonic` assertion is evaluated, THE Fuzz_Engine SHALL evaluate the subject at two assignments that differ only in the named input, with the second input value greater than the first, and SHALL pass the assertion when the second subject value is greater than or equal to the first.
12. THE EARS_Compiler SHALL compile a Conservation rule into an `EarsPredicate` of kind `conservation_sum`.
13. WHEN a `conservation_sum` assertion is evaluated, THE Fuzz_Engine SHALL pass the assertion when the subject equals the sum of the listed operands within Numeric_Tolerance.
14. WHEN the EARS_Compiler resolves a rule operand to a defined name, THE EARS_Compiler SHALL match the operand text against `WorkbookModel.namedRanges` case-insensitively.
15. WHEN the EARS_Compiler resolves a rule operand to a `Sheet!A1` cell reference, THE EARS_Compiler SHALL match the sheet name and the column letters case-insensitively.
16. WHEN the EARS_Compiler resolves a rule operand, THE EARS_Compiler SHALL store the defined name, sheet name, and address in the `EarsRuleAst` with the spelling used in the `WorkbookModel`, with the address in uppercase.

### Requirement 8: EARS pretty printer and round-trip (P0)

**User Story:** As a DreadSheet maintainer, I want every compiled rule printable back to canonical text, so that parser bugs are caught by round-trip testing and rules display consistently.

#### Acceptance Criteria

1. THE EARS_Printer SHALL format every `EarsRuleAst` produced by the EARS_Compiler into EARS rule text that the EARS_Compiler accepts.
2. FOR ALL `EarsRuleAst` values produced by the EARS_Compiler, compiling the EARS_Printer output SHALL produce an AST deep-equal to the original in every field except `source` (round-trip property).
3. FOR ALL canonical rule texts produced by the EARS_Printer, printing the compiled AST SHALL return the identical text (idempotence).
4. THE Property_Suite SHALL check criteria 2 and 3 of this requirement as property P9 (Requirement 17).

### Requirement 9: Rule Translator Port (P0)

**User Story:** As Priya, I want a translation step from my own wording to EARS rules that runs entirely offline, so that my confidential numbers never leave the device.

#### Acceptance Criteria

1. THE Core SHALL define the Rule_Translator_Port as an injectable interface that takes analyst text and a `WorkbookModel` and returns EARS rule texts.
2. WHERE no Rule_Translator_Port is injected, THE Core SHALL use the Stub_Translator.
3. WHEN the Stub_Translator receives text that the EARS_Compiler accepts, THE Stub_Translator SHALL return the text unchanged.
4. WHEN the Stub_Translator receives a Fixture_Set file name, THE Stub_Translator SHALL return the fixed rule set defined for that fixture.
5. WHEN identical input is given to the Stub_Translator twice, THE Stub_Translator SHALL return identical output.
6. WHILE the Stub_Translator is active, THE Core SHALL issue zero network requests.

### Requirement 10: Bounded financial arbitraries (P0)

**User Story:** As Priya, I want fuzz inputs to stay inside the ranges I set and to be finite numbers, so that every counterexample is a scenario my model could face.

#### Acceptance Criteria

1. WHEN a `cents` domain is given, THE Arbitrary_Builder SHALL generate integers in `[minCents, maxCents]` and divide each by 100.
2. WHEN an `integer` domain is given, THE Arbitrary_Builder SHALL generate integers in `[min, max]`.
3. WHEN a `double` or `rate` domain is given, THE Arbitrary_Builder SHALL generate doubles in `[min, max]` with `noNaN: true` and `noDefaultInfinity: true`.
4. THE Arbitrary_Builder SHALL convert every generated `-0` to `0`.
5. WHEN 1,000 values are sampled with seed `4242` from a domain, THE Arbitrary_Builder SHALL include `min`, `max`, and `0` (when `min <= 0 <= max`) among the samples.
6. IF a domain has `min > max`, a non-finite bound, or a non-integer bound for `cents` or `integer`, THEN THE Arbitrary_Builder SHALL return an error naming the domain field.

### Requirement 11: Seeded fuzz execution (P0)

**User Story:** As Priya, I want fuzz runs to be reproducible from a seed, so that a counterexample I show a colleague reappears on their machine.

#### Acceptance Criteria

1. WHEN a `FuzzJobConfig` is run, THE Fuzz_Engine SHALL call `fc.check` once per rule with `seed`, `numRuns`, `verbose: fc.VerbosityLevel.VeryVerbose`, `interruptAfterTimeLimit: timeLimitMs`, and `markInterruptAsFailure: false`.
2. WHILE `FuzzJobConfig.mode` is `"demo"`, THE Fuzz_Engine SHALL use `DEMO_SEED` (`4242`) as the seed.
3. WHEN no seed is supplied by the CLI_Runner or a test, THE Fuzz_Engine SHALL use `DEMO_SEED`.
4. WHEN a fuzz run assigns input values, THE Fuzz_Engine SHALL write the values to the reused HF_Instance inside one `hf.batch()` call with `setCellContents`.
5. WHEN a fuzz run evaluates a rule, THE Fuzz_Engine SHALL read subject and trigger values from the HF_Instance only after the `hf.batch()` call has returned.
6. WHEN a fuzz job finishes, THE Fuzz_Engine SHALL restore every input cell of the HF_Instance to its pre-job content.
7. IF a `FuzzInput` targets a formula cell or a cell absent from the `WorkbookModel`, THEN THE Fuzz_Engine SHALL return an error naming the cell before any run starts.
8. IF a rule subject has an `Unsupported` cell among its transitive precedents, THEN THE Fuzz_Engine SHALL return an error naming the rule and the `Unsupported` cell before any run starts.
9. WHEN a rule finishes without a counterexample and without interruption, THE Fuzz_Engine SHALL add the rule id to `FuzzJobSummary.passedRuleIds`.
10. WHEN the time limit interrupts a rule before a counterexample is found, THE Fuzz_Engine SHALL omit the rule id from `passedRuleIds`.
11. WHEN identical `WorkbookModel`, `FuzzJobConfig`, and seed are run twice without interruption, THE Fuzz_Engine SHALL return deep-equal `FuzzJobSummary` values.
12. THE Core SHALL export the Interactive_Time_Limit (`2500` ms) as the `timeLimitMs` value for fuzz runs started from the browser UI.
13. THE Core SHALL export the Deterministic_Time_Limit (`10000` ms) as the `timeLimitMs` value for Deterministic_Mode. WHILE the run budget is `runCount`, which the Vitest setup file `tests/setup/run-budget.ts` sets for every test run, THE Fuzz_Engine and THE Patch_Verifier SHALL bound each `fc.check` by `numRuns` alone and SHALL NOT install `fc.interruptAfterTimeLimit`, so that a test's result does not depend on the speed of the machine. Fuzz runs started from the browser UI keep the `wallClock` budget and the Interactive_Time_Limit (criterion 12). *(Amended in Phase 0 P1-1 with the owner's approval: test fuzz runs are bounded by run count, not wall-clock time. `tests/properties/` is unchanged.)*
14. WHEN the time limit interrupts one rule, THE Fuzz_Engine SHALL continue the job by running every remaining rule in `FuzzJobConfig.rules` with its own `timeLimitMs` budget.
15. WHEN a rule that runs after an interrupted rule finishes without a counterexample and without interruption, THE Fuzz_Engine SHALL add that rule id to `FuzzJobSummary.passedRuleIds`.
16. WHEN the time limit interrupts a rule before a counterexample is found, THE Fuzz_Engine SHALL omit that rule from `FuzzJobSummary.failures`.
17. WHEN the time limit interrupts at least one rule in a job, THE Fuzz_Engine SHALL set `FuzzJobSummary.interrupted` to `true`.
18. WHEN every rule in a job finishes without interruption, THE Fuzz_Engine SHALL set `FuzzJobSummary.interrupted` to `false`.

### Requirement 12: Shrink trace, precedents, and replay (P0)

**User Story:** As Priya, I want to see how a failure was shrunk to its smallest form and which cells led to it, so that I understand why the formula breaks.

#### Acceptance Criteria

1. WHEN a rule fails, THE Fuzz_Engine SHALL produce one `FuzzFailureReport` with `counterexample` equal to the smallest failing assignment.
2. WHEN a rule fails, THE Fuzz_Engine SHALL set `shrinkTrace` to the Shrink_Spine extracted from `runDetails.executionSummary`, with `depth` starting at `0` and increasing by `1` per step.
3. THE Fuzz_Engine SHALL set `failed` to `true` on every `ShrinkStep` in the Shrink_Spine.
4. THE Fuzz_Engine SHALL make the last `ShrinkStep.assignment` equal to `counterexample` and SHALL set `numShrinks` to the Shrink_Spine length minus 1.
5. WHEN a rule fails, THE Fuzz_Engine SHALL set `seed` and `path` from `runDetails.seed` and `runDetails.counterexamplePath`.
6. WHEN a rule fails, THE Fuzz_Engine SHALL set `errorMessage` from `runDetails.errorInstance` when `errorInstance` is present.
7. WHEN a rule fails, THE Fuzz_Engine SHALL set `precedents` to the transitive precedent chain from the fuzz inputs to the subject, obtained with `hf.getCellPrecedents()` and ordered from inputs to subject.
8. WHEN a rule fails, THE Fuzz_Engine SHALL set `observed` to the HF_Instance values of the subject and every cell in `precedents` under the counterexample assignment.
9. WHEN the Fuzz_Engine replays a rule with a Replay_Token from a `FuzzFailureReport`, THE Fuzz_Engine SHALL reproduce a deep-equal `counterexample`.
10. WHEN a rule fails and `runDetails.errorInstance` is absent, THE Fuzz_Engine SHALL set `errorMessage` to a default description that names the rule id and quotes the canonical EARS_Printer text of the failing rule.
11. WHEN a rule fails, THE Fuzz_Engine SHALL set `errorMessage` to a non-empty string.

### Requirement 13: Patch synthesis (P0)

**User Story:** As Priya, I want a proposed fix that names the cause of the failure, so that the patched formula still surfaces errors I have not understood.

#### Acceptance Criteria

1. WHEN a No_Errors rule fails with `#DIV/0!` on a subject that is not a Non_Negative_Division_Subject and a division denominator in the subject's precedent chain evaluates to `0` under the counterexample, THE Patch_Synthesizer SHALL propose `IF(<denominator>=0,<fallback>,<expr>)`.
2. WHEN a No_Errors rule fails with `#NUM!` from a function argument that is `<= 0` under the counterexample (for example `PMT` with `TermMonths = 0`), THE Patch_Synthesizer SHALL propose `IF(<argument><=0,<fallback>,<expr>)`.
3. WHEN a No_Errors rule or a `>= 0` Bound rule fails on a Non_Negative_Division_Subject, THE Patch_Synthesizer SHALL propose `IF(<denominator><=0,<fallback>,<expr>)`, so that zero and negative denominators both satisfy the bound.
4. WHEN both a No_Errors rule and a `>= 0` Bound rule fail on the same Non_Negative_Division_Subject, THE Patch_Synthesizer SHALL propose one `IF(<denominator><=0,<fallback>,<expr>)` guard that addresses both rules.
5. WHEN a patched Non_Negative_Division_Subject is evaluated under an assignment whose denominator is greater than `0`, THE HF_Instance SHALL return a value Scalar_Equal to the value of `beforeFormula` under the same assignment.
6. WHEN a Bound rule fails because the subject crosses the bound on a subject that is not a Non_Negative_Division_Subject, THE Patch_Synthesizer SHALL propose `MAX(<lower>,<expr>)` for a lower bound or `MIN(<upper>,<expr>)` for an upper bound, nested inside any Explicit_Guard required by another failing rule on the same cell.
7. WHERE no Guard_Fallback is supplied, THE Patch_Synthesizer SHALL use `0` as `<fallback>` in every `IF` Explicit_Guard.
8. WHERE a Guard_Fallback is supplied, THE Patch_Synthesizer SHALL use the supplied Guard_Fallback as `<fallback>` in every `IF` Explicit_Guard.
9. THE Patch_Synthesizer SHALL emit `afterFormula` composed only of Explicit_Guards around the original expression, with zero Blanket_Error_Wrappers.
10. THE Patch_Synthesizer SHALL emit `afterFormula` without a leading `=`, with comma separators, and with operands written as the defined names or references used in `beforeFormula`.
11. WHEN the Patch_Synthesizer emits a `PatchProposal`, THE HF_Instance SHALL accept `afterFormula` without a parse error or `#NAME?` result.
12. THE Patch_Synthesizer SHALL set `rationale` to one sentence that names the guarded condition and the failing rule id.
13. IF no Explicit_Guard template matches a `FuzzFailureReport`, THEN THE Patch_Synthesizer SHALL return a result with no `PatchProposal` and a reason naming the failing rule.

### Requirement 14: Patch verification (P0)

**User Story:** As Priya, I want every proposed fix re-checked before I can export it, so that I never ship a guess into my model.

#### Acceptance Criteria

1. WHEN a `PatchProposal` is verified, THE Patch_Verifier SHALL apply `afterFormula` to a separate HF_Instance built from the same `WorkbookModel`, leaving the original HF_Instance unchanged.
2. WHEN a `PatchProposal` is verified, THE Patch_Verifier SHALL evaluate the shrunk counterexample against the patched workbook and SHALL run 200 fresh fast-check runs with the job seed for every rule in `FuzzJobConfig.rules`.
3. WHEN a `PatchProposal` is verified, THE Patch_Verifier SHALL compare, for every generated assignment on which all checked rules pass against the original workbook, every formula cell value of the patched workbook against the original by Scalar_Equality.
4. WHEN both the Fix_Property and the Preservation_Property hold, THE Patch_Verifier SHALL return a `VerificationReceipt` with `passed: true`, `numRuns: 200`, the job `seed`, `ruleIdsChecked`, `sourceSha256`, `engines` versions, and `createdAt` from the injected clock.
5. IF the Fix_Property fails, THEN THE Patch_Verifier SHALL return a `VerificationReceipt` with `passed: false` and `remainingFailure` set to the new `FuzzFailureReport`.
6. IF the Preservation_Property fails, THEN THE Patch_Verifier SHALL return a `VerificationReceipt` with `passed: false` and a `remainingFailure` whose `counterexample` is the first assignment with a changed value.
7. THE Patch_Verifier SHALL set `ledgerChanges` to the `CellTrustEntry` values whose label differs between the original and patched workbooks.
8. THE Patch_Verifier SHALL determine `VerificationReceipt.passed` from the Fix_Property and Preservation_Property results alone, independent of any verified or status flag supplied with the `PatchProposal`.

### Requirement 15: Verified `.xlsx` export (P0)

**User Story:** As Priya, I want a patched `.xlsx` I can open in Excel tomorrow, so that the fix lands in the workbook I already use.

#### Acceptance Criteria

1. WHEN the Xlsx_Exporter receives the original bytes and `PatchProposal`s whose `VerificationReceipt`s all have `passed: true`, THE Xlsx_Exporter SHALL return the patched workbook as a `Uint8Array`.
2. IF any supplied patch lacks a `VerificationReceipt` with `passed: true`, THEN THE Xlsx_Exporter SHALL return error code `PATCH_NOT_VERIFIED` and zero bytes.
3. THE Xlsx_Exporter SHALL write each patched formula as `{ formula, result }` with no leading `=`, comma separators, and `result` set to the HF_Instance value of the patched cell.
4. WHEN a patched cell was a shared-formula child or master, THE Xlsx_Exporter SHALL write the patched cell as a single formula and keep every other cell of the shared group evaluating to the same values as before.
5. THE Xlsx_Exporter SHALL set `workbook.calcProperties.fullCalcOnLoad = true` before writing the buffer.
6. WHEN the exported bytes are loaded by the Workbook_Adapter, THE Workbook_Adapter SHALL return each patched cell with `formula` equal to `afterFormula` and `cached` Scalar_Equal to the HF_Instance value.
7. WHEN the exported bytes are loaded by the Workbook_Adapter, THE Workbook_Adapter SHALL return every non-patched cell with `formula` and `cached` Scalar_Equal to the original `WorkbookModel`, and with `namedRanges` and sheet names equal to the original.
8. WHEN export succeeds, THE Xlsx_Exporter SHALL set `patchedSha256` on each receipt to the hex SHA-256 of the returned bytes.
9. THE Xlsx_Exporter SHALL write `.xlsx` output only.

### Requirement 16: Headless CLI oracle (P0)

**User Story:** As a DreadSheet maintainer, I want one Node command that runs the full pipeline on every fixture, so that I can prove the core works end to end before any UI exists.

#### Acceptance Criteria

1. WHEN `npm run stub` runs, THE CLI_Runner SHALL load each workbook in the Fixture_Set from `fixtures/` and pass the bytes to the Core as an `ArrayBuffer`.
2. WHILE `--mode stub` is active, THE CLI_Runner SHALL use the Stub_Translator, seed `4242`, and a clock that returns the fixed timestamp `1970-01-01T00:00:00.000Z`.
3. WHEN a fixture is loaded, THE CLI_Runner SHALL check every Trust_Ledger label against `expectedLabel` in `tools/fixtures-spec.ts`.
4. WHEN `saas-runway.xlsx` is fuzzed, THE CLI_Runner SHALL report a failure of the RunwayMonths rule whose counterexample has Revenue equal to OpEx.
5. WHEN `unit-margin.xlsx` is fuzzed, THE CLI_Runner SHALL report a failure of the MarginPerNetUnit rule whose counterexample has Returns equal to UnitsSold.
6. WHEN `loan-irr.xlsx` is fuzzed, THE CLI_Runner SHALL report a failure of the Payment rule whose counterexample has TermMonths equal to `0`.
7. WHEN `ugly-edge-cases.xlsx` is loaded, THE CLI_Runner SHALL confirm that `Edge!D2` is labeled `Unsupported` and that the HF_Instance never evaluated an `INDIRECT` call.
8. WHEN a fixture failure is reported, THE CLI_Runner SHALL print the Shrink_Spine, the Replay_Token, the `PatchProposal`, and the `VerificationReceipt`.
9. WHEN a patch is verified, THE CLI_Runner SHALL export the patched workbook in memory, reload the bytes with the Workbook_Adapter, and confirm Requirement 15 criteria 6 and 7.
10. WHEN every check passes, THE CLI_Runner SHALL exit with code `0`.
11. IF any check fails or any Core call throws, THEN THE CLI_Runner SHALL print the fixture name and the failed check and exit with a non-zero code.
12. WHEN `npm run stub` runs twice on unchanged fixtures with seed `4242` and the Deterministic_Time_Limit, THE CLI_Runner SHALL print byte-identical stdout.
13. WHEN `npm run stub` runs, THE CLI_Runner SHALL complete within 60 seconds.
14. WHILE `--mode stub` is active, THE CLI_Runner SHALL pass `timeLimitMs` equal to the Deterministic_Time_Limit (`10000` ms) in every `FuzzJobConfig` given to the Fuzz_Engine and the Patch_Verifier.
15. IF a rule is interrupted by the time limit while `--mode stub` is active, THEN THE CLI_Runner SHALL report the interruption as a failed check that names the fixture and the rule id.
16. WHEN a `FuzzJobSummary` has `interrupted: true`, THE CLI_Runner SHALL identify each interrupted rule as a rule id in `FuzzJobConfig.rules` that appears in neither `passedRuleIds` nor `failures`.

### Requirement 17: Mandatory P0 property-based test suite (P0)

**User Story:** As a DreadSheet maintainer, I want the core's correctness properties encoded as fast-check tests, so that regressions are found automatically and cannot be hidden by editing tests.

#### Acceptance Criteria

1. THE Property_Suite SHALL contain the 9 mandatory P0 properties P1 through P9 in files named `tests/properties/<area>.prop.test.ts`, each preceded by a comment stating the EARS requirement it checks.
2. THE Property_Suite SHALL run every property with seed `4242` and at least 100 runs.
3. WHEN `npm run test:props` runs, THE Property_Suite SHALL exit with code `0`.
4. FOR ALL generated workbook specifications of literal values and formulas with cached results, writing with ExcelJS then loading with the Workbook_Adapter SHALL yield formulas equal to the originals and cached values Scalar_Equal to the originals (P1, ExcelJS round-trip).
5. FOR ALL generated expressions over finite numbers built from `+`, `-`, `*`, `/`, `SUM`, `MIN`, `MAX`, `ABS`, `ROUND`, and `IF`, the HF_Instance value SHALL be Scalar_Equal to the Reference_Evaluator value (P2, differential reference evaluator).
6. FOR ALL generated triples of cached value, engine value, and unsupported flag, the Trust_Ledger SHALL assign exactly the label given by Requirement 6 criteria 2 to 5 (P3, Trust Ledger classification).
7. FOR ALL generated fixture, rule, and domain combinations, two Fuzz_Engine runs with seed `4242` and `timeLimitMs` equal to the Deterministic_Time_Limit SHALL return deep-equal `FuzzJobSummary` values with `interrupted: false` (P4, seed determinism).
8. FOR ALL failing rules, replaying with the reported Replay_Token SHALL reproduce a deep-equal `counterexample` (P5, `{ seed, path }` replay).
9. FOR ALL Shrink_Spines, `depth` SHALL increase by 1 per step, every step SHALL have `failed: true`, the last assignment SHALL equal `counterexample`, and each input's distance from its Shrink_Target SHALL be non-increasing along the spine (P6, monotonic shrink sanity).
10. FOR ALL valid `FuzzDomain` values, every generated value SHALL be finite, SHALL lie in the domain bounds, SHALL differ from `-0`, and for `cents` domains SHALL equal an integer divided by 100 (P7, generator domain soundness).
11. FOR ALL fuzz jobs and patch verifications, the `WorkbookModel` SHALL deep-equal its pre-job snapshot, the input bytes SHALL keep the same SHA-256, and every HF_Instance cell SHALL hold its pre-job content after the job (P8, workbook non-mutation isolation).
12. FOR ALL `EarsRuleAst` values compiled from generated rule texts covering every Rule_Kind and every `EarsPattern`, compiling the EARS_Printer output SHALL produce an AST deep-equal to the original in every field except `source`, and printing that AST SHALL return the identical canonical text (P9, EARS print/parse round-trip, in `tests/properties/ears.prop.test.ts`).
13. WHILE `npm run test:props` runs, THE Property_Suite SHALL pass `timeLimitMs` equal to the Deterministic_Time_Limit (`10000` ms) in every `FuzzJobConfig` given to the Fuzz_Engine and the Patch_Verifier.
14. IF a Fuzz_Engine or Patch_Verifier call made by the Property_Suite is interrupted by the time limit, THEN THE Property_Suite SHALL fail the property that made the call.
15. THE Property_Guard_Hook SHALL remain configured in `.kiro/hooks/protect-properties.json` with both the `write` and the `shell` matcher entries.
16. WHEN the Property_Setup_Step starts, THE Property_Setup_Step SHALL create the Unlock_File before writing any file under `tests/properties/`.
17. WHEN the Property_Setup_Step creates the Unlock_File, THE Property_Setup_Step SHALL record the creation time and purpose in the State_Log.
18. WHEN the Property_Setup_Step finishes writing P1 through P9, THE Property_Setup_Step SHALL delete the Unlock_File before any other task starts.
19. WHEN the Property_Setup_Step deletes the Unlock_File, THE Property_Setup_Step SHALL record the deletion in the State_Log.
20. IF the Property_Setup_Step stops with an error, THEN THE Property_Setup_Step SHALL delete the Unlock_File and record the deletion in the State_Log.
21. WHILE any implementation or bugfix task other than the Property_Setup_Step is active, THE Property_Guard_Hook SHALL block every write-tool and shell edit under `tests/properties/`.

## Resolved decisions

The user approved these requirements and resolved every open question. No open questions remain. All resulting criteria are P0.

1. **Contract change for Monotonic and Conservation rules (approved).** `EarsPredicate` in `src/core/contracts.ts` gains additive `monotonic` and `conservation_sum` variants, and `CONTRACTS_VERSION` moves from `1.0.0` to `1.1.0`. Existing variants keep their shapes. Captured in Requirement 1 criteria 9 to 12 and Requirement 7 criteria 10 to 13.
2. **Locked property files (approved).** The Property_Guard_Hook stays intact. The tasks phase must include an explicit Property_Setup_Step that creates `.kiro/notes/UNLOCK_PROPERTIES`, logs it in `.kiro/notes/state.md`, writes P1 through P9 under `tests/properties/`, then deletes the Unlock_File immediately and logs the deletion. Property tests stay read-only during every other implementation and bugfix task. Captured in Requirement 17 criteria 15 to 21.
3. **Guard fallback value (approved).** The default fallback stays `0` and is configurable through an optional Guard_Fallback parameter. For `>= 0` Bound rules on division formulas such as `RunwayMonths = Cash/MonthlyBurn`, the guard tests `<denominator><=0`, so negative denominators also satisfy the bound, and every positive-denominator output stays identical. Captured in Requirement 13 criteria 1 to 8.
4. **Ninth property (approved).** The EARS print/parse round-trip is promoted to P9 in `tests/properties/ears.prop.test.ts`. The suite has 9 mandatory P0 properties, P1 through P9, run by `npm run test:props` with seed `4242`. Captured in Requirement 8 criterion 4 and Requirement 17 criteria 1 and 12.
5. **OFFSET handling (approved).** Every `OFFSET` call is classified `Unsupported` through `UNSUPPORTED_FUNCTIONS`. Detecting a "static" `OFFSET` is not attempted. Captured in Requirement 5 criterion 2 and Requirement 6 criterion 14.
6. **Non-function references (approved).** 3D references, structured table references, and external workbook references are classified `Unsupported`. The Trust Ledger `reason` names the construct type and quotes the exact reference text. Because these are not function names, `unsupportedFunctions` stays absent or empty for them. Captured in Requirement 5 criteria 3 to 6 and Requirement 6 criteria 10 to 13.
7. **Time limit (approved).** Deterministic_Mode (`npm run test:props` and `--mode stub`) uses the Deterministic_Time_Limit of `10000` ms, so seed `4242` runs finish by `numRuns` and do not flake. Interactive browser fuzz runs keep the Interactive_Time_Limit of `2500` ms for `interruptAfterTimeLimit`. An interruption in Deterministic_Mode counts as a failure instead of passing silently. Of the two approved options (disable the limit, or use `10000` ms), this spec uses `10000` ms because it still bounds a hung run. Captured in Requirement 11 criteria 12 and 13, Requirement 16 criteria 12, 14, and 15, and Requirement 17 criteria 7, 13, and 14. **Amended (Phase 0 P1-1, approved):** under Vitest the run budget is `runCount`, so test fuzz runs end by `numRuns` and are never interrupted by wall-clock time; the `--mode stub` CLI and the browser keep their time limits. See `src/core/run-budget.ts` and `docs/ROADMAP.md`.

8. **Unsupported cell with no cached value (auto-resolved).** A formula cell with an Unsupported_Construct and no cached value always loads as an empty HF cell. This case has no other failure state and returns no `WorkerErrorCode`. The `UNSUPPORTED_FUNCTION` warning from Requirement 5 criterion 7 still applies. Captured in Requirement 4 criteria 4, 7, and 8.
9. **Receipt issuance (approved).** A `passed: true` `VerificationReceipt` is issued whenever the Fix_Property and Preservation_Property both hold. No verified or status flag on the `PatchProposal` affects the result; the frozen `PatchProposal` contract has no such field. Captured in Requirement 14 criteria 4 and 8.
10. **Upload limit boundaries (approved).** The input passes the upload limits only when bytes, sheets, and Non_Empty_Cells are all within their limits, and a value exactly at its limit counts as within. A single exceeding dimension is rejected with its own error code even when the other dimensions sit exactly at their limits. Captured in Requirement 2 criteria 4 and 6.
11. **Case-insensitive operand resolution (approved).** Case-insensitive matching applies to every defined-name resolution and every cell-reference resolution (sheet name and column letters). Resolved operands are stored with the `WorkbookModel` spelling and an uppercase address, so differently cased rule texts compile to deep-equal ASTs apart from `source`. Captured in Requirement 7 criteria 2, 14, 15, and 16.
12. **Default `errorMessage` (approved).** Every `FuzzFailureReport` has a non-empty `errorMessage`. When `runDetails.errorInstance` is absent, for example on a plain assertion violation, the message names the rule id and quotes the rule's canonical EARS_Printer text, which keeps the message deterministic for Requirement 11 criterion 11. Captured in Requirement 12 criteria 6, 10, and 11.
13. **Per-rule interruption (approved).** The time limit applies to each rule's `fc.check` call. An interrupted rule is left out of `passedRuleIds` and `failures`, the remaining rules still run and can pass, and `FuzzJobSummary.interrupted` is `true` when at least one rule was interrupted. No contract change is needed: interrupted rule ids are the configured rules found in neither list. This stays consistent with Deterministic_Mode, where any interruption is a failed check: the CLI_Runner reports each interrupted rule and exits non-zero (Requirement 16 criteria 11, 15, and 16), and the Property_Suite fails the calling property (Requirement 17 criterion 14). Captured in Requirement 11 criteria 10 and 14 to 18.

Carried over without change: `FuzzJobSummary` has no field for rules skipped because of an `Unsupported` precedent, so Requirement 11 criterion 8 rejects such a job before any run starts. This needs no contract change.
