/**
 * Message protocol between the UI (main thread) and `dreadsheet.worker.ts`.
 *
 * Type-only module: the main thread imports it without pulling ExcelJS,
 * HyperFormula, or fast-check into its bundle. Every payload is built from
 * `src/core/contracts.ts` shapes produced by the real core inside the worker.
 *
 * The frozen `WorkerRequest`/`WorkerResponse` unions in contracts 1.3.0 have
 * no field for the instant-scan report, detected inputs, or per-rule fuzz
 * outcomes, and `src/core/` stays untouched, so this protocol composes the
 * contract types instead of extending that union.
 */
import type {
  CellKey,
  CellScalar,
  CellTrustEntry,
  EarsParseError,
  EarsRuleAst,
  FuzzFailureReport,
  FuzzInput,
  FuzzJobConfig,
  FuzzJobSummary,
  InstantScanReport,
  PatchProposal,
  VerificationReceipt,
  WorkbookModel,
  WorkerErrorCode,
} from "../core/contracts";
import type { FuzzPreErrorCode } from "../core/fuzz-engine";
import type { PatchVerifyErrorCode } from "../core/patch-verifier";

// ---------------------------------------------------------------------------
// Shared payload shapes
// ---------------------------------------------------------------------------

/** A rule as the analyst sees it. `id` is assigned by the UI and stays stable. */
export interface RuleSpec {
  readonly id: string;
  /** EARS text in the compiler's grammar. */
  readonly text: string;
  readonly origin: "inferred" | "analyst";
  /** Why the worker proposed this rule (inferred rules only). */
  readonly basis?: string;
}

/** Compile result for one RuleSpec, from `compileRules` in the worker. */
export type CompiledRule =
  | {
      readonly ok: true;
      readonly spec: RuleSpec;
      /** The compiler's AST with `id` set to `spec.id`. */
      readonly ast: EarsRuleAst;
      /** Canonical text from `printRule`. */
      readonly canonical: string;
      /** Resolved subject cell, when the subject names one cell. */
      readonly subjectKey?: CellKey;
    }
  | { readonly ok: false; readonly spec: RuleSpec; readonly error: EarsParseError };

/** A value cell the worker fuzzes, with the domain it inferred from the loaded value. */
export interface DetectedInput {
  readonly key: CellKey;
  readonly input: FuzzInput;
  /** Defined name or nearby row label; "" when none. */
  readonly label: string;
  /** Formula cells that read this input directly. */
  readonly readBy: number;
}

/** Outcome of one rule in a fuzz run. */
export type RuleOutcome =
  | { readonly kind: "passed"; readonly ruleId: string; readonly runsCompleted: number }
  | {
      readonly kind: "failed";
      readonly ruleId: string;
      readonly runsCompleted: number;
      /** The time limit cut shrinking short; the counterexample may not be minimal. */
      readonly shrinkInterrupted: boolean;
      readonly failure: FuzzFailureReport;
    }
  /** The time limit stopped the rule before a counterexample. Not a pass. */
  | { readonly kind: "interrupted"; readonly ruleId: string; readonly runsCompleted: number }
  /** `runFuzzJob` rejected the rule before any run. */
  | { readonly kind: "rejected"; readonly ruleId: string; readonly code: FuzzPreErrorCode; readonly message: string }
  /** The rule did not compile, or no detected input reaches its cells. */
  | { readonly kind: "skipped"; readonly ruleId: string; readonly message: string };

/** The inputs a fuzz run used for one rule subject, after the per-subject cap. */
export interface InputScope {
  readonly subjectKey: CellKey;
  /** Detected inputs that feed the subject or another cell its rules name. */
  readonly reached: number;
  /** Inputs actually fuzzed: all of `reached`, or the first `MAX_INPUTS_PER_SUBJECT` by priority. */
  readonly fuzzed: number;
}

/**
 * A rule subject (or patched cell) whose Trust Ledger label is Divergent:
 * Excel's saved value and DreadSheet's recalculation differ, so results for
 * the cell may not carry over to Excel.
 */
export interface ParityWarning {
  readonly cell: CellKey;
  /** Rules on this cell, in rule order. */
  readonly ruleIds: readonly string[];
  readonly excelValue: CellScalar | undefined;
  readonly engineValue: CellScalar | undefined;
  readonly message: string;
}

/** The run of identical formulas (same relative form) a cell belongs to, e.g. `Ledger!J2:J26`. */
export interface FamilySpan {
  readonly range: string;
  readonly cells: number;
}

/** A family with members the exported file leaves unpatched. */
export interface UncoveredFamily extends FamilySpan {
  /** Members that carry a verified patch. */
  readonly patched: number;
}

/**
 * What the exported file was checked against: the worker re-loads the bytes it
 * is about to hand over and fuzzes every audited rule again with the audit's
 * seed, runs, inputs, and domains, as a re-audit of that file would.
 */
export interface ExportCoverage {
  /** Rules that broke in the audit. */
  readonly failures: number;
  /**
   * Of those, rules with their own verified patch in the file that pass on it. The same count the
   * UI badge shows; a rule that passes only because another cell was patched is not in it.
   */
  readonly patched: number;
  readonly patchedRuleIds: readonly string[];
  /** Broken rules the exported file does not fix with a patch of their own, or that still break after re-load. */
  readonly unpatchedRuleIds: readonly string[];
  /** Unpatched rules that pass on the exported file anyway, because a patch on a cell they read fixed them. */
  readonly alsoPassingRuleIds: readonly string[];
  /** Cells in the formula families of the patched cells (patched cells included). */
  readonly familyCells: number;
  /** Of those, cells that carry a verified patch. */
  readonly patchedFamilyCells: number;
  /** Families with unpatched identical formulas, which block the `.verified.xlsx` name. */
  readonly uncoveredFamilies: readonly UncoveredFamily[];
  /** Divergent cells among the broken rules' subjects and the patched cells. */
  readonly parityWarnings: readonly ParityWarning[];
  readonly seed: number;
  readonly numRuns: number;
  /** Rules fuzzed on the exported file. */
  readonly rulesChecked: number;
  /** Formula cells whose loaded value is the same in the exported file, out of `formulaCells`. */
  readonly preservedCells: number;
  readonly formulaCells: number;
  /** Cells whose loaded value changed because the fix changes an output that broke a rule as loaded. */
  readonly fixedCells: readonly CellKey[];
}

/** One proposal per failing subject cell, from `synthesizePatch`. */
export interface PatchCandidate {
  readonly subjectKey: CellKey;
  readonly ruleIds: readonly string[];
  /** Present when the synthesizer found a template. */
  readonly patch?: PatchProposal;
  /** Present when it did not. */
  readonly reason?: string;
  /** The subject's run of identical formulas; a patch on one member leaves the others unguarded. */
  readonly family?: FamilySpan;
  /** The job to verify with: same seed, runs, and inputs, and every fuzzed rule on this cell. */
  readonly verifyConfig: FuzzJobConfig;
}

// ---------------------------------------------------------------------------
// Requests (main thread -> worker)
// ---------------------------------------------------------------------------

export type WorkerRequestMessage =
  | {
      readonly type: "LOAD_WORKBOOK";
      readonly requestId: string;
      readonly fileName: string;
      /** Transferred, so the main thread keeps no copy. */
      readonly bytes: ArrayBuffer;
    }
  | {
      readonly type: "COMPILE_RULES";
      readonly requestId: string;
      readonly rules: readonly RuleSpec[];
    }
  | {
      readonly type: "RUN_FUZZ";
      readonly requestId: string;
      readonly seed: number;
      readonly numRuns: number;
      readonly rules: readonly RuleSpec[];
    }
  | {
      readonly type: "VERIFY_PATCH";
      readonly requestId: string;
      readonly patch: PatchProposal;
      readonly config: FuzzJobConfig;
    }
  | {
      readonly type: "EXPORT_XLSX";
      readonly requestId: string;
      readonly patchIds: readonly string[];
    }
  | {
      readonly type: "CANCEL_RUN";
      readonly requestId: string;
      /** The RUN_FUZZ request to stop. */
      readonly targetRequestId: string;
    };

// ---------------------------------------------------------------------------
// Responses (worker -> main thread)
// ---------------------------------------------------------------------------

export type WorkerResponseMessage =
  | {
      readonly type: "WORKBOOK_LOADED";
      readonly requestId: string;
      readonly model: WorkbookModel;
      readonly ledger: readonly CellTrustEntry[];
      readonly scan: InstantScanReport;
      readonly inputs: readonly DetectedInput[];
      /** Rules the worker inferred from the workbook, already compiled. */
      readonly rules: readonly CompiledRule[];
      readonly elapsedMs: number;
    }
  | {
      readonly type: "RULES_COMPILED";
      readonly requestId: string;
      readonly rules: readonly CompiledRule[];
    }
  | {
      readonly type: "FUZZ_PROGRESS";
      readonly requestId: string;
      readonly runsCompleted: number;
      /** Planned runs: `numRuns` times the number of rules that run. */
      readonly numRuns: number;
      /** Rules finished so far. */
      readonly rulesDone: number;
      readonly ruleCount: number;
      /** The rule that runs next; absent after the last one. */
      readonly nextRuleId?: string;
    }
  | {
      readonly type: "FUZZ_DONE";
      readonly requestId: string;
      /** Merged from one `runFuzzJob` call per rule. */
      readonly summary: FuzzJobSummary;
      readonly outcomes: readonly RuleOutcome[];
      readonly candidates: readonly PatchCandidate[];
      /** Rule subjects labeled Divergent: their results may not match Excel. */
      readonly parityWarnings: readonly ParityWarning[];
      /** Inputs per fuzzed subject; `fuzzed < reached` where the per-subject cap applied. */
      readonly scopes: readonly InputScope[];
      readonly numRuns: number;
      readonly timeLimitMs: number;
      readonly elapsedMs: number;
    }
  | {
      readonly type: "PATCH_VERIFIED";
      readonly requestId: string;
      readonly receipt: VerificationReceipt;
      /** Seeded assignments of the Preservation_Property, besides the workbook as loaded. */
      readonly preservationRuns: number;
      /** The patched cell's value under the audit's failing example (e.g. 0 where it showed #DIV/0!), when the fix holds. */
      readonly fixedValue?: CellScalar;
      readonly elapsedMs: number;
    }
  | {
      readonly type: "XLSX_EXPORTED";
      readonly requestId: string;
      /**
       * `<name>.verified.xlsx` when every broken rule has its own verified patch, every identical sibling
       * formula is patched too, and no patched or broken cell is Divergent; `<name>.patched.xlsx` when only
       * a parity warning stands in the way; else `<name>.partially-patched.xlsx`.
       */
      readonly fileName: string;
      /** True only for `.verified.xlsx`. */
      readonly fullyPatched: boolean;
      /** Transferred. */
      readonly bytes: ArrayBuffer;
      readonly receipts: readonly VerificationReceipt[];
      readonly coverage: ExportCoverage;
      readonly elapsedMs: number;
    }
  | {
      readonly type: "ERROR";
      readonly requestId: string;
      readonly code: WorkerErrorCode;
      /** The finer core code when there is one, e.g. INTERRUPTED or INVALID_PATCH. */
      readonly coreCode?: PatchVerifyErrorCode | FuzzPreErrorCode;
      readonly message: string;
    };

export type ResponseOf<T extends WorkerResponseMessage["type"]> = Extract<WorkerResponseMessage, { type: T }>;
