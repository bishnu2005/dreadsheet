# Design Document

## Overview

This design implements the DreadSheet engine core: a pure-TypeScript pipeline under `src/core/` that loads a real `.xlsx` workbook, recomputes it with HyperFormula under Excel-parity settings, labels every formula cell in a 4-state Trust Ledger, compiles plain-English EARS rules into typed ASTs and bounded fast-check arbitraries, fuzzes the workbook with a fixed seed, records each failure's shrink path, synthesizes an explicit guard patch, proves the patch with a Fix Property and a Preservation Property, and exports a patched `.xlsx` as a `Uint8Array`. A headless CLI runner (`tools/run-dreadsheet.ts`, `npm run stub`) drives the whole pipeline over the four golden fixtures as an end-to-end oracle.

The core is the boundary between the Web Worker, Vitest, and `tsx` tools. It touches no React, Next, DOM, or Node `fs` API. Only the CLI runner, which lives in `tools/` (outside the core), reads fixture bytes from disk and hands them to the core as an `ArrayBuffer`. All values crossing a core module boundary use the frozen types in `src/core/contracts.ts`. This spec bumps `CONTRACTS_VERSION` from `"1.0.0"` to `"1.1.0"` by adding the additive `monotonic` and `conservation_sum` `EarsPredicate` variants, with every producer and consumer updated in the same commit (Requirement 1).

Addresses: Requirements 1-17.

### Research summary

Library APIs were verified against the installed type definitions and by probing the live engine (`node_modules/hyperformula@3.5.0`, `exceljs@4.4.0`, `fast-check@4.11.0`):

- **HyperFormula config.** Every field named in the Parity_Config (`useArrayArithmetic`, `ignoreWhiteSpace: 'any'`, `evaluateNullToZero`, `leapYear1900`, `nullDate`, `caseSensitive`, `accentSensitive`, `useWildcards`, `matchWholeCell`, `undoLimit`, `licenseKey`) exists in `typings/ConfigParams.d.ts`. `smartRounding` defaults to `true`; a live probe confirmed `0.1+0.2 === 0.3` and `DATE(1900,2,29) === 60`. Named expressions `TRUE`/`FALSE` must be added after `buildEmpty` because HyperFormula 3.5 does not parse bare `TRUE`/`FALSE`.
- **`hf.batch(fn)`** exists and returns `ExportedChange[]`; the steering rule is that getters must not be called inside the callback. `setCellContents(addr, content)` and `addNamedExpression(name, '=...', scope?)` confirmed.
- **`hf.getCellPrecedents(addr)`** returns `(SimpleCellRange | SimpleCellAddress)[]`. A live probe showed that precedents resolved through named expressions come back with `sheet: -1` (the global named-expression scope), which the Fuzz_Engine must map back to real cells via the `WorkbookModel.namedRanges` table.
- **Errors.** HyperFormula returns a `DetailedCellError` with a `.type` (`ErrorType` enum: `DIV_BY_ZERO`, `NUM`, `NAME`, `NA`, `REF`, `VALUE`, `NULL`, `CYCLE`, `SPILL`, `ERROR`, `LIC`) and a `.value` (the `#DIV/0!`-style string). A live probe confirmed `PMT(0.01,0,-1000)` yields `#NUM!` and a 3D reference `Sheet1:Sheet3!A1` yields `#NAME?`. `validateFormula(str)` returns a boolean; `calculateFormula(str, sheetId)` evaluates ad-hoc.
- **fast-check v4.** `fc.check(property, params)` returns `RunDetails` with `failed`, `interrupted`, `counterexample`, `counterexamplePath: string | null`, `seed`, `numShrinks`, `errorInstance: unknown | null`, and `executionSummary: ExecutionTree<Ts>[]` where each node is `{ status: ExecutionStatus, value, children }` and `ExecutionStatus` is `Success = 0 | Skipped = -1 | Failure = 1`. `VerbosityLevel.VeryVerbose = 2` populates successes and skips too. In 4.10+ `interruptAfterTimeLimit` moved to a plugin (`{ plugins: [fc.interruptAfterTimeLimit(ms)] }`, `failOnInterrupt` option); the legacy `interruptAfterTimeLimit`/`markInterruptAsFailure` `Parameters` fields are still accepted but deprecated. This design uses the plugin form and reports `interrupted` from `RunDetails`.
- **ExcelJS.** `CellFormulaValue` is `{ formula, result?, date1904? }` and `CellSharedFormulaValue` is `{ sharedFormula, readonly formula?, result?, date1904? }`. A shared child's `.formula` getter calls `_getTranslatedFormula()`, which runs `slideFormula(master.formula, master.address, childAddress)` to shift relative references. `workbook.calcProperties.fullCalcOnLoad: boolean` and `workbook.properties.date1904` exist. `CellErrorValue.error` is the `#...` string.

## Architecture

### Module boundary

```
tools/run-dreadsheet.ts        (Node fs: reads fixtures/, prints report)  <-- only fs user
        |  ArrayBuffer in, plain objects / Uint8Array out
        v
+-------------------------------------------------------------+
| src/core/                                                   |
|                                                             |
|  workbook-adapter.ts   bytes -> WorkbookModel + HF_Instance |
|     |  (limits, defensive parse, parity engine,            |
|     |   preflight scanner, trust ledger)                   |
|     v                                                       |
|  ears-compiler.ts      rule text + model -> EarsRuleAst     |
|     |  (parser, printer, arbitrary builder, stub xlator)   |
|     v                                                       |
|  fuzz-engine.ts        config + HF_Instance -> JobSummary   |
|     |  (fc.check per rule, shrink spine, replay)           |
|     v                                                       |
|  patch-verifier.ts     failure -> PatchProposal -> Receipt  |
|     |  (synthesizer, fix + preservation properties)        |
|     v                                                       |
|  xlsx-exporter.ts      model + verified patches -> Uint8Array|
|                                                             |
|  helpers: scalar.ts, hf-parity.ts, sha256.ts, clock.ts      |
+-------------------------------------------------------------+
```

The worker (`src/worker/`) and UI (`src/app/`, `src/components/`) are out of scope and consume this core later.

```mermaid
flowchart TD
    A[.xlsx bytes ArrayBuffer] --> B[workbook-adapter<br/>limits + parse]
    B -->|WorkbookModel| C[workbook-adapter<br/>HF_Instance + Parity_Config]
    C --> D[preflight-scanner<br/>Unsupported_Constructs]
    D --> E[trust-ledger<br/>4-state labels]
    F[EARS rule text] --> G[ears-compiler<br/>AST + printer]
    G --> H[arbitrary-builder<br/>FuzzDomain -> fc arbitrary]
    E --> I[fuzz-engine<br/>fc.check per rule]
    H --> I
    I -->|FuzzFailureReport| J[patch-synthesizer<br/>Explicit_Guard]
    J -->|PatchProposal| K[patch-verifier<br/>Fix + Preservation]
    K -->|VerificationReceipt passed| L[xlsx-exporter<br/>Uint8Array]
```

### Boundary helpers (justified)

Five small modules keep each pipeline stage focused and testable in isolation. They hold no state and import nothing outside the core boundary:

- `src/core/scalar.ts` - `CellScalar` normalization (dates to 1900 serials, errors to `CellError`, rich text to plain text, `-0` to `0`), `Numeric_Tolerance`, and `Scalar_Equality`. Shared by the adapter, trust ledger, fuzz engine, patch verifier, and exporter, so it lives in one place to guarantee one definition of equality.
- `src/core/hf-parity.ts` - the `PARITY_CONFIG` constant, `buildParityInstance(model)`, and the `DetailedCellError` -> `CellError` mapping. One definition prevents config drift (steering requires exactly this config everywhere).
- `src/core/sha256.ts` - hex SHA-256 over `Uint8Array`, used by the adapter (`WorkbookModel.sha256`), verifier (`sourceSha256`), and exporter (`patchedSha256`). Uses the Web Crypto `crypto.subtle` API available in the worker, Node 20+, and jsdom; exposed as an async function so no Node-only module is imported.
- `src/core/clock.ts` - the injected `Clock = () => string` type and a `systemClock` default, satisfying "time only from an injected clock" (Requirement 1.8).
- `src/core/preflight-scanner.ts` and `src/core/trust-ledger.ts` - split out of the adapter because Requirements 5 and 6 are large and independently property-tested (P3). They are called by `workbook-adapter.ts`; the Introduction lists the adapter as the owning module, and these are its internal collaborators, not new boundary types.

No helper introduces a shape that crosses a boundary listed in the Introduction, so none needs a contract change beyond the `EarsPredicate` additions (Requirement 1.3, 1.4).

## Components and Interfaces

All signatures below are internal core APIs. Types without a definition here come from `src/core/contracts.ts`. `HfInstance` is the HyperFormula instance type; `Clock` is `() => string`.

### workbook-adapter.ts

```ts
export interface LoadResult {
  readonly model: WorkbookModel;
  readonly ledger: readonly CellTrustEntry[];
  readonly hf: HfInstance;        // caller owns; reused across fuzz runs
}
export type LoadError = { readonly code: WorkerErrorCode; readonly message: string };

export async function loadWorkbook(
  bytes: ArrayBuffer | Uint8Array,
  fileName: string,
): Promise<LoadResult | LoadError>;
```

Pipeline inside `loadWorkbook`:

1. **Upload limits (Requirement 2).** Check byte length against `UPLOAD_LIMITS.maxBytes` before invoking ExcelJS; return `FILE_TOO_LARGE` if over. Open the package with ExcelJS; on throw return `PARSE_FAILED` with the ExcelJS message. Count worksheets, then Non_Empty_Cells (ExcelJS value not `null`/`undefined`, including formulas and whitespace strings). A value exactly at a limit is within (`<=`). **Precedence when more than one dimension is over** (open item, see Open Decisions): check sheets before cells, returning `TOO_MANY_SHEETS` then `TOO_MANY_CELLS`. Each exceeding dimension returns its own code even if the others sit exactly at their limits (Requirement 2.6).
2. **Defensive parse (Requirement 3).** Build the `WorkbookModel`: `contractsVersion = CONTRACTS_VERSION`, `fileName`, `byteLength`, hex `sha256`, one `WorkbookSheet` per worksheet in workbook order, all defined names in `namedRanges`, `nonEmptyCellCount`, `formulaCount`. Read `cell.value`, `cell.formula`, and `cell.result` of each cell inside a per-cell `try/catch`; on throw set `readError`, add a `CELL_READ_FAILED` warning naming the cell, and continue. Shared children (`cell.model.shareType === 'shared'` with a `sharedFormula` master) store the master-translated formula (ExcelJS `slideFormula` output via the `.formula` getter), `formulaKind: 'sharedChild'`, and `sharedMaster`; masters get `formulaKind: 'sharedMaster'`. Store every formula without a leading `=` and with comma separators. Store `cached` as a normalized `CellScalar` (dates to 1900 serials, error results to `CellError`, rich text concatenated to plain text, `-0` to `0`), or `undefined` when no cached result. Add `DATE_1904`, `VBA_PRESENT`, and `PIVOT_PRESENT` warnings by inspecting `workbook.properties.date1904` and the unzipped package parts (`xl/vbaProject.bin`, `xl/pivotTables/`) via `jszip`, which is already a dependency. Never mutate the input `ArrayBuffer`.
3. **Parity engine (Requirement 4).** Build the HF_Instance with exactly `PARITY_CONFIG` through `buildEmpty`, then add named expressions `TRUE` (`=TRUE()`) and `FALSE` (`=FALSE()`). Add one HF sheet per `WorkbookSheet` with the same name; register every `NamedRange` as an HF named expression. Load cell contents through `setCellContents` in sheet order. For a cell carrying an Unsupported_Construct: load its `cached` value if present, else load an empty cell (no `WorkerErrorCode`). Read HF values only after each `hf.batch()` returns.
4. **Preflight + ledger** delegate to the two helpers below.

### preflight-scanner.ts (Requirement 5)

```ts
export interface PreflightFinding {
  readonly ref: CellRef;
  readonly unsupportedFunctions: readonly string[];     // e.g. ["OFFSET"]
  readonly constructs: readonly UnsupportedConstruct[];  // 3D / table / external
}
export interface UnsupportedConstruct {
  readonly kind: "func" | "ref3d" | "tableRef" | "externalRef";
  readonly text: string;   // exact source text, quoted in the ledger reason
}
export function scanFormula(formula: string): PreflightFinding | null;
```

Scanning works on formula text before evaluation. Function names in `UNSUPPORTED_FUNCTIONS` match case-insensitively and only as a call token immediately followed by `(`; a name inside a string literal (`"INDIRECT"`) or as part of a longer identifier (`OFFSET_RATE`) is ignored (Requirement 5.8, 5.9). Every `OFFSET(` call, including all-constant arguments, is flagged through the `OFFSET` entry (Requirement 5.2). Regex detectors flag 3D references (`Sheet1:Sheet3!A1`), structured table references (`Table1[Column]`, `[@Column]`, `Table1[#All]`), and external references (`[1]Sheet1!A1`, `'[Book.xlsx]Sheet1'!A1`), each capturing the exact matched text. String literals are masked out before reference detection so a bracketed table-like substring inside a quoted string is not flagged.

### trust-ledger.ts (Requirement 6)

```ts
export function buildLedger(
  model: WorkbookModel,
  hf: HfInstance,
  findings: ReadonlyMap<CellKey, PreflightFinding>,
): readonly CellTrustEntry[];
```

One `CellTrustEntry` per formula cell without a `readError`, `label` from `TRUST_LABELS`:

- Flagged by preflight -> `Unsupported`, `engineValue = undefined`. `unsupportedFunctions` lists function names only (e.g. `OFFSET`); for 3D/table/external-only findings it stays absent or empty. `reason` names the construct type and quotes the exact reference text, e.g. `3D reference "Sheet1:Sheet3!A1" is not supported.`
- Not flagged, `cached === undefined` -> `No oracle`, `excelValue = undefined`.
- Not flagged, `cached` Scalar_Equal to the HF value -> `Verified`.
- Not flagged, `cached` not Scalar_Equal -> `Divergent`.
- `absDelta = |excelValue - engineValue|` when both are numbers. `reason` is one sentence naming the label's cause; when a formula has an `Unsupported` transitive precedent the reason names that precedent.

Fixture expectations from `tools/fixtures-spec.ts` (`expectedLabel`) are checked by the CLI runner and P3, including `Verified` for `0.1+0.2` (smart rounding) and `No oracle` for `Edge!D10` (`B3+B4`, no cached result).

### ears-compiler.ts (Requirements 7-10)

```ts
export function compileRules(
  texts: readonly string[],
  model: WorkbookModel,
  ledger: readonly CellTrustEntry[],
): { readonly asts: readonly EarsRuleAst[] } | { readonly error: EarsParseError };

export function printRule(ast: EarsRuleAst): string;                 // EARS_Printer
export function buildArbitrary(domain: FuzzDomain): fc.Arbitrary<number> | DomainError;

export interface RuleTranslatorPort {
  translate(analystText: string, model: WorkbookModel): readonly string[];
}
export const stubTranslator: RuleTranslatorPort;                     // default, offline
```

- **Parser.** A small recursive-descent parser over the five `EarsPattern` prefixes (`ubiquitous`/`event`/`state`/`unwanted`/`optional`) and the four Rule_Kinds (No_Errors, Bound, Monotonic, Conservation). Returns `EarsRuleAst` with `source` equal to the input, ids `R1, R2, ...` in input order. On grammar mismatch returns `EarsParseError` with the 0-based `offset` of the first unexpected token and the expected token; on an unknown operand, an error pointing at the operand; if the subject cell is labeled `Unsupported`, an error stating the subject cannot be fuzzed. Operand resolution matches defined names and `Sheet!A1` references (sheet name and column letters) case-insensitively, storing the `WorkbookModel` spelling and an uppercase address, so differently cased texts produce deep-equal ASTs apart from `source`. Identical text + model compiled twice yields deep-equal ASTs.
- **New predicate variants.** No_Errors -> `isError` negated (`not`/`isError`); Bound -> `compare`; Monotonic -> `{ kind: "monotonic", subject, input }`; Conservation -> `{ kind: "conservation_sum", subject, operands }`. These are the two additive variants that drive `CONTRACTS_VERSION = "1.1.0"`.
- **Printer.** Formats any compiled AST back to canonical EARS text the compiler accepts; round-trip and idempotent (P9).
- **Arbitrary builder (Requirement 10).** `cents` -> `fc.integer({ min: minCents, max: maxCents })` divided by 100; `integer` -> `fc.integer({ min, max })`; `double`/`rate` -> `fc.double({ min, max, noNaN: true, noDefaultInfinity: true })`. Every `-0` normalized to `0`. Invalid domains (`min > max`, non-finite bound, non-integer `cents`/`integer` bound) return a `DomainError` naming the field.
- **Stub translator (Requirement 9).** Returns EARS-valid input unchanged; returns the fixed rule set for a Fixture_Set file name; deterministic; issues zero network requests (the whole core does).

### fuzz-engine.ts (Requirements 11, 12)

```ts
export function runFuzzJob(
  model: WorkbookModel,
  hf: HfInstance,
  ledger: readonly CellTrustEntry[],
  config: FuzzJobConfig,
  now: Clock,
): FuzzJobSummary | FuzzPreError;   // FuzzPreError for the pre-run rejections below
```

- **Pre-run checks.** If a `FuzzInput` targets a formula cell or a cell absent from the model, return an error naming the cell before any run. If a rule subject has an `Unsupported` transitive precedent, return an error naming the rule and that cell before any run (`FuzzJobSummary` has no "skipped" field, so the job is rejected).
- **Per rule.** Call `fc.check` once per rule with `seed`, `numRuns`, `verbose: fc.VerbosityLevel.VeryVerbose`, and `{ plugins: [fc.interruptAfterTimeLimit(config.timeLimitMs)] }` (the v4 plugin form; `failOnInterrupt` left default `false`, matching `markInterruptAsFailure: false`). `mode === "demo"` and "no seed supplied" both force `DEMO_SEED` (4242). Each assignment is written to the reused HF_Instance in one `hf.batch()` with `setCellContents`; subject and trigger values are read only after the batch returns. Monotonic assertions evaluate the subject at two assignments differing only in the named input (second input greater) and pass when the second subject value is `>=` the first. Conservation assertions pass when the subject equals the sum of the listed operands within Numeric_Tolerance.
- **Per-rule interruption (Requirement 11.10, 11.14-11.18).** The time limit applies to each rule's `fc.check`. A rule that completes with no counterexample and no interruption joins `passedRuleIds`; an interrupted rule is in neither `passedRuleIds` nor `failures`; remaining rules still run with their own budget; `interrupted` is `true` iff at least one rule was interrupted.
- **Restore.** After the job, restore every input cell to its pre-job content (one batch) so the HF_Instance and `WorkbookModel` are unchanged (P8).
- **Failure report (Requirement 12).** On failure build a `FuzzFailureReport`: `counterexample` = `runDetails.counterexample`; `shrinkTrace` = the Shrink_Spine walked depth-first along failing nodes of `runDetails.executionSummary`, `depth` from 0 increasing by 1, every step `failed: true`, last `assignment` equal to `counterexample`, `numShrinks` = spine length minus 1; `seed`/`path` from `runDetails.seed`/`runDetails.counterexamplePath`; `precedents` = transitive chain from inputs to subject via `hf.getCellPrecedents`, mapping named-expression precedents (returned with `sheet: -1`) back to real cells through `namedRanges`, ordered inputs-to-subject; `observed` = subject and precedent values under the counterexample; `errorMessage` from `runDetails.errorInstance` when present, else a default naming the rule id and quoting the canonical `printRule` text; always a non-empty string. Replaying with `{ seed, path }` reproduces a deep-equal `counterexample` (P5).

### patch-verifier.ts (Requirements 13, 14)

```ts
export function synthesizePatch(
  model: WorkbookModel,
  ledger: readonly CellTrustEntry[],
  failures: readonly FuzzFailureReport[],   // grouped by target cell
  guardFallback?: number,                   // Guard_Fallback, default 0
): { readonly patch: PatchProposal } | { readonly reason: string };

export async function verifyPatch(
  model: WorkbookModel,
  patch: PatchProposal,
  config: FuzzJobConfig,
  now: Clock,
): Promise<VerificationReceipt>;
```

**Synthesizer (Requirement 13).** Emits `afterFormula` built only from Explicit_Guards around the original expression, zero Blanket_Error_Wrappers:

- No_Errors `#DIV/0!` on a non-division-subject whose precedent denominator is `0` -> `IF(<denominator>=0,<fallback>,<expr>)`.
- No_Errors `#NUM!` from an argument `<= 0` (e.g. `PMT` with `TermMonths = 0`) -> `IF(<argument><=0,<fallback>,<expr>)`.
- No_Errors or `>= 0` Bound on a Non_Negative_Division_Subject (`<num>/<denom>`, e.g. `RunwayMonths = Cash/MonthlyBurn`) -> `IF(<denominator><=0,<fallback>,<expr>)`, so zero and negative denominators both satisfy the bound. When both a No_Errors and a `>= 0` Bound fail on the same such subject, one `IF(<denom><=0,...)` guard addresses both.
- Bound crossed on a non-division subject -> `MAX(<lower>,<expr>)` (lower) or `MIN(<upper>,<expr>)` (upper), nested inside any `IF` guard required by another failing rule on the same cell.
- `<fallback>` is the supplied Guard_Fallback or `0`. `afterFormula` has no leading `=`, comma separators, operands written as in `beforeFormula`, and HyperFormula accepts it with no parse error or `#NAME?` (checked with `validateFormula`/`calculateFormula`). `rationale` is one sentence naming the guarded condition and the failing rule id. If no template matches, return a result with no `PatchProposal` and a reason naming the rule.

**Verifier (Requirement 14).** Apply `afterFormula` to a separate HF_Instance built from the same `WorkbookModel`, leaving the original untouched. **Fix_Property:** the rule passes on the shrunk counterexample and on 200 fresh `fc.check` runs with the job seed for every rule. **Preservation_Property:** for every generated assignment on which all checked rules pass against the original workbook, every formula cell of the patched workbook is Scalar_Equal to the original. Both hold -> `VerificationReceipt { passed: true, numRuns: 200, seed, ruleIdsChecked, sourceSha256, engines, createdAt: now() }`. Fix fails -> `passed: false`, `remainingFailure` = new report. Preservation fails -> `passed: false`, `remainingFailure.counterexample` = first assignment with a changed value. `ledgerChanges` = entries whose label differs between original and patched. `passed` derives only from the two properties, independent of any flag on the proposal (the frozen contract has none).

### xlsx-exporter.ts (Requirement 15)

```ts
export async function exportPatched(
  originalBytes: ArrayBuffer | Uint8Array,
  model: WorkbookModel,
  hf: HfInstance,                           // patched instance (values to cache)
  patches: readonly { patch: PatchProposal; receipt: VerificationReceipt }[],
): Promise<{ bytes: Uint8Array; receipts: readonly VerificationReceipt[] }
          | { code: "PATCH_NOT_VERIFIED" }>;
```

Reopen the original bytes with ExcelJS, apply each patch whose receipt has `passed: true` as `cell.value = { formula: afterFormula, result: <patched HF value> }` (no leading `=`, comma separators). If any supplied patch lacks a `passed: true` receipt, return `PATCH_NOT_VERIFIED` with zero bytes. A patched shared-formula cell becomes a single formula while the rest of the shared group keeps its prior values. Set `workbook.calcProperties.fullCalcOnLoad = true` before `writeBuffer()`; write `.xlsx` only. Reloading the output with `loadWorkbook` yields each patched cell with `formula === afterFormula` and `cached` Scalar_Equal to the HF value, and every non-patched cell, named range, and sheet name Scalar_Equal/equal to the original. Set `patchedSha256` on each receipt to the hex SHA-256 of the returned bytes.

### tools/run-dreadsheet.ts (Requirement 16, outside core)

`npm run stub` (`--mode stub`) reads each Fixture_Set workbook from `fixtures/` as an `ArrayBuffer`, uses the Stub_Translator, seed `4242`, a clock fixed at `1970-01-01T00:00:00.000Z`, and `timeLimitMs = 10000` (Deterministic_Time_Limit). For each fixture it checks every Trust_Ledger label against `expectedLabel`, fuzzes with the fixture rule set, and asserts the planted failures: `saas-runway` RunwayMonths with Revenue = OpEx; `unit-margin` MarginPerNetUnit with Returns = UnitsSold; `loan-irr` Payment with TermMonths = 0; `ugly-edge-cases` has `Edge!D2` labeled `Unsupported` and no `INDIRECT` ever evaluated. It prints the Shrink_Spine, Replay_Token, `PatchProposal`, and `VerificationReceipt` for each failure, exports and reloads the patched workbook in memory to confirm Requirement 15.6-15.7, and exits `0` when all checks pass. Any failed check, thrown core call, or interruption (a configured rule in neither `passedRuleIds` nor `failures` when `interrupted: true`) prints the fixture and failed check and exits non-zero. Two runs on unchanged fixtures produce byte-identical stdout within 60 seconds.

## Data Models

The core adds no new boundary types beyond the two `EarsPredicate` variants. The contract change in `src/core/contracts.ts`:

```ts
export const CONTRACTS_VERSION = "1.1.0" as const;   // was "1.0.0"

export type EarsPredicate =
  | { readonly kind: "compare"; readonly op: ComparisonOp; readonly left: EarsOperand; readonly right: EarsOperand }
  | { readonly kind: "isNumber"; readonly operand: EarsOperand }
  | { readonly kind: "isError"; readonly operand: EarsOperand }
  | { readonly kind: "and"; readonly clauses: readonly EarsPredicate[] }
  | { readonly kind: "or"; readonly clauses: readonly EarsPredicate[] }
  | { readonly kind: "not"; readonly clause: EarsPredicate }
  // added in 1.1.0 (additive; every 1.0.0 variant keeps its shape):
  | { readonly kind: "monotonic"; readonly subject: EarsOperand; readonly input: EarsOperand }
  | { readonly kind: "conservation_sum"; readonly subject: EarsOperand; readonly operands: readonly EarsOperand[] };
```

All existing 1.0.0 variants are unchanged (Requirement 1.12). Every producer (`ears-compiler.ts`) and consumer (`fuzz-engine.ts`, `patch-verifier.ts`, and the `printRule` printer) is updated in the same commit as the version bump (Requirement 1.4, 1.11).

Internal, non-boundary shapes (`LoadResult`, `PreflightFinding`, `UnsupportedConstruct`, `DomainError`, `FuzzPreError`, `Clock`) live in their own modules and never cross a boundary listed in the Introduction, so they stay out of `contracts.ts`.

Normalization rules (in `scalar.ts`): dates to 1900-system serials; HyperFormula `DetailedCellError` to `CellError` by mapping `ErrorType` to `ExcelErrorCode` (`DIV_BY_ZERO` -> `#DIV/0!`, `NUM` -> `#NUM!`, `NA` -> `#N/A`, `NAME` -> `#NAME?`, `REF` -> `#REF!`, `VALUE` -> `#VALUE!`, `NULL` -> `#NULL!`, `SPILL` -> `#SPILL!`, `CYCLE`/`ERROR`/`LIC` -> `#CALC!`); rich text concatenated to plain text; `-0` to `0`.

## Correctness Properties

*A property is a characteristic or behavior that should hold true across all valid executions of a system - essentially, a formal statement about what the system should do. Properties serve as the bridge between human-readable specifications and machine-verifiable correctness guarantees.*

This feature is a pipeline of pure functions over structured data (parsers, serializers, a formula engine, a differential comparator, a generator layer), so property-based testing applies directly. The prework analysis classified each acceptance criterion; the nine mandatory P0 properties below are exactly those required by Requirement 17. UI concerns, infrastructure wiring, and vague goals were classified not-testable or out of scope for PBT (there is no UI in this spec).

All properties run via `npm run test:props` with seed `4242` and at least 100 runs, and pass `timeLimitMs = 10000` (Deterministic_Time_Limit) into every `FuzzJobConfig`. A fast-check library (`fast-check@^4.10.0` with `@fast-check/vitest`) implements each property with a single property-based test; none is hand-rolled. An interruption of any Fuzz_Engine or Patch_Verifier call made by a property fails that property (Requirement 17.14).

### Property 1: ExcelJS round-trip

*For all* generated workbook specifications of literal values and formulas with cached results, writing with ExcelJS then loading with the Workbook_Adapter yields formulas equal to the originals and cached values Scalar_Equal to the originals.

**Validates: Requirements 3.1, 3.6, 3.7, 17.4**

### Property 2: Differential reference evaluator

*For all* generated expressions over finite numbers built from `+`, `-`, `*`, `/`, `SUM`, `MIN`, `MAX`, `ABS`, `ROUND`, and `IF`, the HF_Instance value is Scalar_Equal to the Reference_Evaluator value.

**Validates: Requirements 4.1, 4.6, 17.5**

### Property 3: Trust Ledger classification

*For all* generated triples of cached value, engine value, and unsupported flag, the Trust_Ledger assigns exactly the label given by Requirement 6 criteria 2 to 5 (`Unsupported`, `No oracle`, `Verified`, `Divergent`).

**Validates: Requirements 6.2, 6.3, 6.4, 6.5, 17.6**

### Property 4: Seed determinism

*For all* generated fixture, rule, and domain combinations, two Fuzz_Engine runs with seed `4242` and `timeLimitMs` equal to the Deterministic_Time_Limit return deep-equal `FuzzJobSummary` values with `interrupted: false`.

**Validates: Requirements 11.11, 11.2, 11.3, 17.7**

### Property 5: `{ seed, path }` replay

*For all* failing rules, replaying with the reported Replay_Token reproduces a deep-equal `counterexample`.

**Validates: Requirements 12.9, 12.5, 17.8**

### Property 6: Monotonic shrink sanity

*For all* Shrink_Spines, `depth` increases by 1 per step, every step has `failed: true`, the last assignment equals `counterexample`, and each input's distance from its Shrink_Target is non-increasing along the spine.

**Validates: Requirements 12.2, 12.3, 12.4, 17.9**

### Property 7: Generator domain soundness

*For all* valid `FuzzDomain` values, every generated value is finite, lies within the domain bounds, differs from `-0`, and for `cents` domains equals an integer divided by 100.

**Validates: Requirements 10.1, 10.2, 10.3, 10.4, 17.10**

### Property 8: Workbook non-mutation isolation

*For all* fuzz jobs and patch verifications, the `WorkbookModel` deep-equals its pre-job snapshot, the input bytes keep the same SHA-256, and every HF_Instance cell holds its pre-job content after the job.

**Validates: Requirements 11.6, 3.12, 14.1, 17.11**

### Property 9: EARS print/parse round-trip

*For all* `EarsRuleAst` values compiled from generated rule texts covering every Rule_Kind and every `EarsPattern`, compiling the EARS_Printer output produces an AST deep-equal to the original in every field except `source`, and printing that AST returns the identical canonical text.

**Validates: Requirements 8.2, 8.3, 7.4, 17.12**

### Redundancy review

The nine properties are fixed by Requirement 17 and were reviewed for redundancy. Each targets a distinct stage: P1 the ExcelJS reader, P2 the parity engine against an independent oracle, P3 the ledger classifier, P4 run determinism, P5 replay, P6 shrink-spine shape, P7 the generator layer, P8 non-mutation, P9 the EARS parser/printer. P5 and P6 both touch failure reports but check different invariants (replay reproducibility vs. spine monotonicity) and are not redundant. P4 (two runs equal) does not subsume P8 (nothing mutated), because determinism can hold even if a run leaves residue that a later differently-shaped run would expose. No property is dropped or merged.

## Error Handling

- **Upload limits.** `FILE_TOO_LARGE`, `TOO_MANY_SHEETS`, `TOO_MANY_CELLS`, `PARSE_FAILED` as `LoadError` values returned (never thrown) from `loadWorkbook`, each before the stage it guards. Sheets are checked before cells (Open Decisions).
- **Malformed cells.** One failing cell sets `readError` + a `CELL_READ_FAILED` warning and parsing continues; it never aborts the load.
- **Unsupported constructs.** Flagged pre-evaluation; the cell is labeled `Unsupported` and never evaluated (`INDIRECT`, every `OFFSET`, 3D/table/external refs). Warnings `UNSUPPORTED_FUNCTION` and `EXTERNAL_LINK` are added as specified.
- **EARS errors.** `EarsParseError` with precise `offset` and message for grammar mismatch, unknown operand, or an `Unsupported` subject.
- **Fuzz pre-run rejections.** A `FuzzInput` on a formula/absent cell, or a rule whose subject has an `Unsupported` precedent, is rejected by name before any run; no partial job state.
- **Interruption.** In Deterministic_Mode an interruption is a failure: the CLI runner reports each interrupted rule and exits non-zero (Requirement 16.15), and a property that triggers one fails (Requirement 17.14). Interactive runs use `timeLimitMs = 2500` and simply report `interrupted: true`.
- **Patch synthesis miss.** No matching Explicit_Guard template returns a reason, not an exception; nothing is exported.
- **Export guard.** `PATCH_NOT_VERIFIED` with zero bytes if any supplied patch lacks a `passed: true` receipt.
- **Determinism discipline.** Randomness only from seeded fast-check arbitraries; time only from the injected `Clock`; no `Math.random()` or `Date.now()` in the core.

## Testing Strategy

### Property tests (P1-P9)

The mandatory suite in `tests/properties/<area>.prop.test.ts`, run by `npm run test:props`, seed `4242`, `>= 100` runs each, every `FuzzJobConfig` using `timeLimitMs = 10000`. Each property test is preceded by a comment naming the EARS requirement it checks and tagged **Feature: 01-engine-core, Property {n}: {property text}**. Suggested file split: `workbook.prop.test.ts` (P1, P3, P8), `engine.prop.test.ts` (P2), `fuzz.prop.test.ts` (P4, P5, P6, P7), `ears.prop.test.ts` (P9, required name by Requirement 17.12). The Reference_Evaluator for P2 is a test-only TypeScript evaluator for `+ - * / SUM MIN MAX ABS ROUND IF` with Excel semantics.

#### Property Guard setup (Requirement 17.15-17.21)

The protect-properties hook (`.kiro/hooks/protect-properties.json` with both `write` and `shell` matcher entries) stays configured and intact. A single Property_Setup_Step task is the only task that writes `tests/properties/`. It (1) creates `.kiro/notes/UNLOCK_PROPERTIES` and logs the creation time and purpose in `.kiro/notes/state.md` before writing any property file, (2) writes P1-P9, (3) deletes the Unlock_File immediately after and logs the deletion before any other task starts. If it stops with an error it still deletes the Unlock_File and logs it. During every other implementation or bugfix task the hook blocks all write-tool and shell edits under `tests/properties/`. Property files are never weakened, skipped, or deleted to make a check pass; the code is fixed instead.

### Unit / example tests (`tests/unit/`, `npm test`)

Example and edge-case coverage that complements the properties: EARS parse-error offsets and messages (Requirement 7.5-7.7); the specific `ugly-edge-cases` evaluations (`DATE(1900,2,29)=60`, `"abc"="ABC"=TRUE`, `COUNTIF(...,"inv*")=2`, `B20+1=1`, `IF(B3>0,...)`); preflight string-literal and identifier non-flagging (`"INDIRECT"`, `OFFSET_RATE`); the three upload-limit boundary cases and the sheets-before-cells precedence; shared-formula master/child parsing; `PATCH_NOT_VERIFIED`; and each synthesizer template on its fixture (`saas-runway`, `unit-margin`, `loan-irr`). The existing `tests/unit/fixtures.test.ts` continues to guard the fixtures.

### End-to-end oracle

`npm run stub` is the integration test over all four fixtures (Requirement 16), asserted to exit `0`, run under 60 s, and print byte-identical stdout on repeat runs.

### Library and determinism constraints

`exceljs@4.4.0` (pinned), `hyperformula@^3.5.0`, `fast-check@^4.10.0` (v4 plugin form of `interruptAfterTimeLimit`, `VerbosityLevel.VeryVerbose`, `executionSummary`), `@fast-check/vitest`. `npm run typecheck` (strict) and `npm run lint` (including `no-explicit-any`) must pass with zero errors across the core.

## Open Decisions (for user review)

1. **Upload-limit precedence (open item in requirements).** Requirement 2 criteria 1-3 return `TOO_MANY_SHEETS` and `TOO_MANY_CELLS`, and criterion 6 covers one dimension over while others sit at their limits, but the order when *both* sheets and cells exceed is unspecified. **Proposed:** check sheets before cells, so a workbook over both limits returns `TOO_MANY_SHEETS`. Rationale: sheet count is known first and cheaply from the package structure, and the sheet cap is the coarser gate. If you prefer cells-first or a combined error, say so and I will adjust the design (requirements.md is left unchanged per instructions).
2. **`#CALC!` mapping for `CYCLE`/`ERROR`/`LIC`.** `ExcelErrorCode` has no cycle-specific code, so these map to `#CALC!`. Flag if you want a different target.
