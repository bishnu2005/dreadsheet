/**
 * DreadSheet core contracts (frozen).
 *
 * These types are the boundary between the pure engine in `src/core/`, the
 * Web Worker in `src/worker/`, and the UI in `src/app/` + `src/components/`.
 * Changing a shape here is a breaking change: bump CONTRACTS_VERSION and update
 * every producer and consumer in the same commit.
 *
 * Rules for this file:
 * - Pure TypeScript types and constants only. No runtime imports.
 * - No browser or Node APIs (core boundary, see .kiro/steering/structure.md).
 * - Every field is readonly; producers build new objects instead of mutating.
 * - Workbook bytes cross the worker boundary as ArrayBuffer (transferable).
 */

// 1.6.0 (Phase 0 P0-1) added the EXPORT_OMITS_PARTS warning, `OmittedPart`,
// and the optional `omittedParts` of WorkbookModel and VerificationReceipt.
// Every 1.5.0 shape is unchanged.
export const CONTRACTS_VERSION = "1.6.0" as const;

// ---------------------------------------------------------------------------
// Limits and fixed settings
// ---------------------------------------------------------------------------

// Upload limits: the single source of truth. 1.3.0 raised them from 5 MB,
// 20 sheets, and 10,000 non-empty cells, and added these three exports.
// 1.5.0 raised them from 15 MB and 100,000 cells. Every consumer reads these
// constants (census, adapter, messages, UI copy), so raising them again is a
// one-line change here.

/** Largest accepted `.xlsx` package: 50 MB (52,428,800 bytes). */
export const MAX_FILE_BYTES = 50 * 1024 * 1024;

/** Most worksheets an accepted workbook may hold. Chart sheets do not count. */
export const MAX_SHEETS = 50;

/** Most non-empty cells (values and formulas, over every sheet) an accepted workbook may hold. */
export const MAX_CELLS = 500_000;

/** The same limits under their pre-1.3.0 names. Derived from the constants above; do not edit here. */
export const UPLOAD_LIMITS = Object.freeze({
  maxBytes: MAX_FILE_BYTES,
  maxSheets: MAX_SHEETS,
  maxNonEmptyCells: MAX_CELLS,
});

/** Fixed fast-check seed used in Demo and CI mode. */
export const DEMO_SEED = 4242 as const;

/** Functions DreadSheet refuses to evaluate, regardless of engine support. */
export const UNSUPPORTED_FUNCTIONS = Object.freeze([
  "INDIRECT",
  "OFFSET",
  "GETPIVOTDATA",
  "CUBEVALUE",
  "WEBSERVICE",
] as const);

// ---------------------------------------------------------------------------
// Cell primitives
// ---------------------------------------------------------------------------

export type ExcelErrorCode =
  | "#NULL!"
  | "#DIV/0!"
  | "#VALUE!"
  | "#REF!"
  | "#NAME?"
  | "#NUM!"
  | "#N/A"
  | "#SPILL!"
  | "#CALC!";

export interface CellError {
  readonly kind: "error";
  readonly code: ExcelErrorCode;
}

/**
 * Normalized scalar value. Dates are Excel serial numbers (1900 system,
 * including the 1900 leap-year bug). `-0` is normalized to `0`.
 */
export type CellScalar = number | string | boolean | null | CellError;

/** Absolute reference to one cell. `row` and `col` are 1-based. */
export interface CellRef {
  readonly sheet: string;
  /** A1-style address without sheet prefix or `$`, e.g. "B5". */
  readonly address: string;
  readonly row: number;
  readonly col: number;
}

/** Stable key for maps and React keys: `${sheet}!${address}`. */
export type CellKey = `${string}!${string}`;

// ---------------------------------------------------------------------------
// Workbook model (parsed from .xlsx by ExcelJS)
// ---------------------------------------------------------------------------

export type FormulaKind = "single" | "sharedMaster" | "sharedChild" | "array";

export interface WorkbookCell {
  readonly ref: CellRef;
  /** Cached value stored in the file. `undefined` means no cached value. */
  readonly cached: CellScalar | undefined;
  /** Formula text WITHOUT a leading `=`, comma argument separators. */
  readonly formula?: string;
  readonly formulaKind?: FormulaKind;
  /** For shared children: address of the master cell on the same sheet. */
  readonly sharedMaster?: string;
  readonly numFmt?: string;
  /** Set when ExcelJS threw while reading `cell.value` or `cell.formula`. */
  readonly readError?: string;
}

export interface WorkbookSheet {
  readonly name: string;
  /** 0-based position in the workbook. */
  readonly index: number;
  readonly rowCount: number;
  readonly columnCount: number;
  readonly cells: readonly WorkbookCell[];
  readonly merges: readonly string[];
  /**
   * Added in 1.5.0. Column widths saved in the file, in Excel character
   * units, by 0-based column; 0 where the file sets none. Display only.
   */
  readonly columnWidths?: readonly number[];
}

export interface NamedRange {
  readonly name: string;
  /** Range text as stored, e.g. "Runway!$B$1" or "Loan!$B$1:$B$3". */
  readonly range: string;
}

export type WorkbookWarningCode =
  | "CELL_READ_FAILED"
  | "UNSUPPORTED_FUNCTION"
  | "EXTERNAL_LINK"
  | "VBA_PRESENT"
  | "PIVOT_PRESENT"
  | "DATE_1904"
  /**
   * Added in 1.6.0. The workbook holds parts a copy written by DreadSheet
   * cannot keep (ExcelJS rewrites the whole package): `WorkbookModel.omittedParts`
   * lists them, and the message names them in words.
   */
  | "EXPORT_OMITS_PARTS";

export interface WorkbookWarning {
  readonly code: WorkbookWarningCode;
  readonly message: string;
  readonly cell?: CellRef;
}

/**
 * Added in 1.6.0. Kinds of package content ExcelJS 4.4 drops when it writes
 * a workbook back, found by exporting a workbook that holds each one:
 * charts, drawing shapes (text boxes, connectors, groups), pictures it does
 * not read (in headers, groups, or absolute anchors), pivot tables and their
 * data caches, slicers, timelines, threaded comments, form and ActiveX
 * controls, and the VBA project. Pictures in cell-anchored drawings and
 * legacy notes are written back and never listed.
 */
export type OmittedPartKind =
  | "chart"
  | "shape"
  | "image"
  | "pivotTable"
  | "pivotCache"
  | "slicer"
  | "timeline"
  | "threadedComment"
  | "formControl"
  | "vbaProject";

/** Added in 1.6.0. Content of one kind that a copy written by DreadSheet does not include. */
export interface OmittedPart {
  readonly kind: OmittedPartKind;
  /** How many: charts, shapes, pictures, pivot tables, caches, slicers, timelines, comment threads, controls; 1 for the VBA project. */
  readonly count: number;
  /** The package parts that hold them, as stored (e.g. "xl/charts/chart1.xml"), sorted. */
  readonly parts: readonly string[];
}

export interface WorkbookModel {
  readonly contractsVersion: typeof CONTRACTS_VERSION;
  readonly fileName: string;
  readonly byteLength: number;
  /** Hex SHA-256 of the uploaded bytes. */
  readonly sha256: string;
  readonly sheets: readonly WorkbookSheet[];
  readonly namedRanges: readonly NamedRange[];
  readonly nonEmptyCellCount: number;
  readonly formulaCount: number;
  readonly warnings: readonly WorkbookWarning[];
  /**
   * Added in 1.6.0. What a copy written by DreadSheet will not include, one
   * entry per kind in `OmittedPartKind` order; absent when it keeps everything.
   */
  readonly omittedParts?: readonly OmittedPart[];
}

// ---------------------------------------------------------------------------
// Trust Ledger (Excel cached value vs HyperFormula recomputation)
// ---------------------------------------------------------------------------

export type TrustLabel = "Verified" | "Divergent" | "Unsupported" | "No oracle";

export const TRUST_LABELS: readonly TrustLabel[] = Object.freeze([
  "Verified",
  "Divergent",
  "Unsupported",
  "No oracle",
]);

export interface CellTrustEntry {
  readonly ref: CellRef;
  readonly label: TrustLabel;
  readonly formula: string;
  /** Value Excel cached in the file. `undefined` when label is "No oracle". */
  readonly excelValue: CellScalar | undefined;
  /** HyperFormula result. `undefined` when label is "Unsupported". */
  readonly engineValue: CellScalar | undefined;
  /** Absolute difference for numeric comparisons, when both sides are numbers. */
  readonly absDelta?: number;
  /** Functions in this formula that DreadSheet or HyperFormula cannot evaluate. */
  readonly unsupportedFunctions?: readonly string[];
  /**
   * Added in 1.4.0. Set when the label is `Unsupported` only because the
   * formula reads (directly or through other cells) cells that are never
   * evaluated: those root cells, in workbook order. Absent on the root
   * cells themselves and on every other label.
   */
  readonly dependsOnUnsupported?: readonly CellKey[];
  /** One plain sentence explaining the label. */
  readonly reason: string;
}

// ---------------------------------------------------------------------------
// EARS rules (Easy Approach to Requirements Syntax) compiled to an AST
// ---------------------------------------------------------------------------

export type EarsPattern =
  | "ubiquitous" // THE <cell> SHALL <assertion>
  | "event" // WHEN <trigger> THE <cell> SHALL <assertion>
  | "state" // WHILE <trigger> THE <cell> SHALL <assertion>
  | "unwanted" // IF <trigger> THEN THE <cell> SHALL <assertion>
  | "optional"; // WHERE <trigger> THE <cell> SHALL <assertion>

/** A cell reference or a workbook-level defined name. */
export type EarsOperand =
  | { readonly kind: "cell"; readonly ref: CellRef }
  | { readonly kind: "name"; readonly name: string }
  | { readonly kind: "number"; readonly value: number }
  | { readonly kind: "string"; readonly value: string }
  | { readonly kind: "boolean"; readonly value: boolean };

export type ComparisonOp = "=" | "<>" | "<" | "<=" | ">" | ">=";

export type EarsPredicate =
  | {
      readonly kind: "compare";
      readonly op: ComparisonOp;
      readonly left: EarsOperand;
      readonly right: EarsOperand;
    }
  | { readonly kind: "isNumber"; readonly operand: EarsOperand }
  | { readonly kind: "isError"; readonly operand: EarsOperand }
  | { readonly kind: "and"; readonly clauses: readonly EarsPredicate[] }
  | { readonly kind: "or"; readonly clauses: readonly EarsPredicate[] }
  | { readonly kind: "not"; readonly clause: EarsPredicate }
  // Added in 1.1.0. Every 1.0.0 variant above keeps its shape.
  /**
   * The subject does not decrease when `input` increases and every other
   * input is held fixed.
   */
  | {
      readonly kind: "monotonic";
      readonly subject: EarsOperand;
      readonly input: EarsOperand;
    }
  /** The subject equals the sum of `operands` within numeric tolerance. */
  | {
      readonly kind: "conservation_sum";
      readonly subject: EarsOperand;
      readonly operands: readonly EarsOperand[];
    };

export interface EarsRuleAst {
  /** Stable id, e.g. "R1". */
  readonly id: string;
  /** Original rule text as the analyst typed it. */
  readonly source: string;
  readonly pattern: EarsPattern;
  /** Precondition. Absent for "ubiquitous". */
  readonly trigger?: EarsPredicate;
  /** The output the rule constrains. */
  readonly subject: EarsOperand;
  readonly assertion: EarsPredicate;
}

export interface EarsParseError {
  readonly source: string;
  /** 0-based character offset of the problem. */
  readonly offset: number;
  readonly message: string;
}

// ---------------------------------------------------------------------------
// Fuzzing (fast-check v4)
// ---------------------------------------------------------------------------

/**
 * Input domain for one fuzzed cell. Financial inputs use scaled integers
 * ("cents") or bounded doubles with NaN/Infinity excluded.
 */
export type FuzzDomain =
  | { readonly kind: "cents"; readonly minCents: number; readonly maxCents: number }
  | { readonly kind: "integer"; readonly min: number; readonly max: number }
  | { readonly kind: "double"; readonly min: number; readonly max: number }
  | { readonly kind: "rate"; readonly min: number; readonly max: number };

export interface FuzzInput {
  readonly ref: CellRef;
  readonly domain: FuzzDomain;
}

export type FuzzMode = "demo" | "explore";

export interface FuzzJobConfig {
  readonly jobId: string;
  /** "demo" forces `seed = DEMO_SEED` for reproducible runs. */
  readonly mode: FuzzMode;
  readonly seed: number;
  readonly numRuns: number;
  /** Passed to fast-check `interruptAfterTimeLimit`. */
  readonly timeLimitMs: number;
  readonly inputs: readonly FuzzInput[];
  readonly rules: readonly EarsRuleAst[];
}

/** Assignment of fuzzed values to input cells, keyed by CellKey. */
export type FuzzAssignment = Readonly<Record<CellKey, number>>;

/** One node of the fast-check shrink path, flattened from executionSummary. */
export interface ShrinkStep {
  /** 0 = original counterexample, increasing as the value shrinks. */
  readonly depth: number;
  readonly assignment: FuzzAssignment;
  /** Whether the rule still failed at this step. */
  readonly failed: boolean;
}

export interface FuzzFailureReport {
  readonly jobId: string;
  readonly ruleId: string;
  readonly seed: number;
  /** fast-check replay path, e.g. "12:3:0". */
  readonly path: string;
  readonly numRuns: number;
  readonly numShrinks: number;
  /** Smallest failing assignment after shrinking. */
  readonly counterexample: FuzzAssignment;
  /** Values the subject and its precedents took for the counterexample. */
  readonly observed: Readonly<Record<CellKey, CellScalar>>;
  readonly shrinkTrace: readonly ShrinkStep[];
  /** Precedent chain from inputs to the subject, for highlighting. */
  readonly precedents: readonly CellKey[];
  /** Message from fast-check `errorInstance`, if any. */
  readonly errorMessage?: string;
  /** Added in 1.4.0. Both points of a failed `monotonic` rule. */
  readonly monotonicPair?: MonotonicPair;
}

/**
 * Added in 1.4.0. The two assignments of a failed `monotonic` rule differ only
 * in `input`; the subject dropped when the input rose. The lower point is the
 * report's `counterexample`.
 */
export interface MonotonicPair {
  readonly input: CellKey;
  readonly inputBefore: number;
  readonly inputAfter: number;
  /** The subject cell; absent when the subject is not a cell. */
  readonly subject?: CellKey;
  readonly subjectBefore: CellScalar;
  readonly subjectAfter: CellScalar;
}

export interface FuzzJobSummary {
  readonly jobId: string;
  readonly seed: number;
  readonly runsCompleted: number;
  readonly interrupted: boolean;
  readonly passedRuleIds: readonly string[];
  readonly failures: readonly FuzzFailureReport[];
}

// ---------------------------------------------------------------------------
// Patches and verification
// ---------------------------------------------------------------------------

export interface PatchProposal {
  readonly patchId: string;
  /** Rule whose failure this patch addresses. */
  readonly ruleId: string;
  readonly target: CellRef;
  /** Current formula, WITHOUT leading `=`. */
  readonly beforeFormula: string;
  /** Replacement formula, WITHOUT leading `=`, comma separators. */
  readonly afterFormula: string;
  readonly rationale: string;
  /**
   * Added in 1.5.0. Every other copy of `beforeFormula` in the target's
   * formula family (same sheet, same column or row, same relative form),
   * each with the guard translated to its own position, as Excel's fill
   * would write it. The patch writes the target and every sibling, and is
   * verified and exported as one unit. Absent for a single-cell patch.
   */
  readonly siblings?: readonly PatchSibling[];
}

/** Added in 1.5.0. One more cell a family patch rewrites. */
export interface PatchSibling {
  readonly target: CellRef;
  /** The sibling's current formula, WITHOUT leading `=`. */
  readonly beforeFormula: string;
  /** The target's `afterFormula` translated to this cell, WITHOUT leading `=`. */
  readonly afterFormula: string;
}

export interface EngineVersions {
  readonly hyperformula: string;
  readonly exceljs: string;
  readonly fastCheck: string;
}

export interface VerificationReceipt {
  readonly patchId: string;
  readonly sourceSha256: string;
  /** SHA-256 of the exported patched .xlsx. Absent until export succeeds. */
  readonly patchedSha256?: string;
  readonly seed: number;
  readonly numRuns: number;
  readonly ruleIdsChecked: readonly string[];
  readonly passed: boolean;
  /** Present when the patched formula still fails a rule. */
  readonly remainingFailure?: FuzzFailureReport;
  /** Trust labels for cells whose label changed after the patch. */
  readonly ledgerChanges: readonly CellTrustEntry[];
  readonly engines: EngineVersions;
  /** ISO-8601 timestamp. */
  readonly createdAt: string;
  /** Added in 1.5.0. Cells the patch writes: 1 plus `siblings.length` of the proposal. */
  readonly cellsPatched?: number;
  /**
   * Added in 1.5.0. Siblings of a family patch that were fuzzed with the
   * patch's rules restated for that sibling (first, last, and seeded picks),
   * on top of the target's own rules.
   */
  readonly familyCellsChecked?: readonly CellKey[];
  /**
   * Added in 1.5.0. Cells that show an error in the workbook as loaded and a
   * value with the patch (siblings whose own divisor or argument is already
   * 0, and cells that read them). Only a family patch may change these.
   */
  readonly loadedErrorsFixed?: readonly CellKey[];
  /**
   * Added in 1.6.0. Set on export when the written copy does not include
   * content of the source workbook (`WorkbookModel.omittedParts`): the same
   * list the analyst confirmed with "Download anyway".
   */
  readonly omittedParts?: readonly OmittedPart[];
}

// ---------------------------------------------------------------------------
// Instant scan: structural diagnostics on load, before any fuzzing.
// Added in 1.2.0. Every 1.1.0 export keeps its shape.
// ---------------------------------------------------------------------------

/**
 * A circular reference: one strongly connected component of the precedent
 * graph, or a single cell whose formula reads itself.
 */
export interface CircularLoop {
  /** Stable id from the first member in workbook order, e.g. "loop:Loan!C9". */
  readonly id: string;
  /** Every member, once each, in the order the chain first reaches it. */
  readonly cells: readonly CellRef[];
  /** Nearby row or column label of `cells[i]`; "" when none was found. */
  readonly labels: readonly string[];
  /**
   * Closed chain in calculation order: in `A -> B`, B's formula reads A.
   * E.g. "Interest (C9) -> Closing Balance (C12) -> Avg Balance (C10) -> Interest (C9)".
   */
  readonly chainText: string;
  /** A member formula calls IF, IFS, IFERROR, or SWITCH, so the loop may be a guarded iteration. */
  readonly isPossibleLoop: boolean;
  /** Set when the analyst marks the loop as deliberate. The scanner always reports `false`. */
  readonly intentional: boolean;
}

/** A merged range inside a data table, where sorting, filtering, and lookups break. */
export interface MergedCellTrap {
  /** Stable id, e.g. "merge:Sheet1!B3:C4". */
  readonly id: string;
  readonly sheet: string;
  /** A1 range without `$`, e.g. "B3:C4". */
  readonly range: string;
  /** 1-based header row of the table the range sits in. */
  readonly headerRow: number;
  readonly tip: string;
}

/** An identifier column whose values show (or invite) stripped leading zeros. */
export interface LostLeadingZerosFinding {
  /** Stable id from the header cell, e.g. "zeros:Sheet1!B1". */
  readonly id: string;
  readonly sheet: string;
  /** Column letters, e.g. "B". */
  readonly column: string;
  /** Header text, trimmed. */
  readonly header: string;
  /** Data cells holding the ID in a form that breaks text lookups. */
  readonly affectedCells: readonly CellRef[];
  readonly reason: string;
}

export interface InstantScanCounts {
  readonly loops: number;
  readonly mergedTraps: number;
  readonly lostLeadingZeros: number;
}

export interface InstantScanReport {
  readonly loops: readonly CircularLoop[];
  readonly mergedTraps: readonly MergedCellTrap[];
  readonly lostLeadingZeros: readonly LostLeadingZerosFinding[];
  readonly counts: InstantScanCounts;
}

// ---------------------------------------------------------------------------
// Worker protocol (main thread <-> src/worker)
// ---------------------------------------------------------------------------

export type WorkerRequest =
  | {
      readonly type: "load";
      readonly requestId: string;
      readonly fileName: string;
      readonly bytes: ArrayBuffer;
    }
  | {
      readonly type: "fuzz";
      readonly requestId: string;
      readonly config: FuzzJobConfig;
    }
  | {
      readonly type: "verifyPatch";
      readonly requestId: string;
      readonly patch: PatchProposal;
      readonly config: FuzzJobConfig;
    }
  | {
      readonly type: "exportPatched";
      readonly requestId: string;
      readonly patchIds: readonly string[];
    }
  | { readonly type: "cancel"; readonly requestId: string };

export type WorkerErrorCode =
  | "FILE_TOO_LARGE"
  | "TOO_MANY_SHEETS"
  | "TOO_MANY_CELLS"
  | "PARSE_FAILED"
  | "NO_WORKBOOK"
  | "ENGINE_FAILED"
  | "PATCH_NOT_VERIFIED"
  | "CANCELLED"
  | "INTERNAL";

export type WorkerResponse =
  | {
      readonly type: "loaded";
      readonly requestId: string;
      readonly model: WorkbookModel;
      readonly ledger: readonly CellTrustEntry[];
    }
  | {
      readonly type: "progress";
      readonly requestId: string;
      readonly runsCompleted: number;
      readonly numRuns: number;
    }
  | {
      readonly type: "fuzzDone";
      readonly requestId: string;
      readonly summary: FuzzJobSummary;
    }
  | {
      readonly type: "verified";
      readonly requestId: string;
      readonly receipt: VerificationReceipt;
    }
  | {
      readonly type: "exported";
      readonly requestId: string;
      readonly fileName: string;
      readonly bytes: ArrayBuffer;
      readonly receipts: readonly VerificationReceipt[];
    }
  | {
      readonly type: "error";
      readonly requestId: string;
      readonly code: WorkerErrorCode;
      readonly message: string;
    };
