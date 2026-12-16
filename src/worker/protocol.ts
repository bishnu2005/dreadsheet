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
  EngineVersions,
  FuzzAssignment,
  FuzzFailureReport,
  FuzzInput,
  FuzzJobConfig,
  FuzzJobSummary,
  InstantScanReport,
  MonotonicPair,
  NamedRange,
  OmittedPart,
  PatchProposal,
  TrustLabel,
  VerificationReceipt,
  WorkbookWarning,
  WorkerErrorCode,
} from "../core/contracts";
import type { FuzzPreErrorCode } from "../core/fuzz-engine";
import type { LinkReport } from "../core/link-finder";
import type { WorkbookDiff } from "../core/workbook-diff";
import type { PatchVerifyErrorCode } from "../core/patch-verifier";

// ---------------------------------------------------------------------------
// Compact workbook snapshot (worker -> main thread)
// ---------------------------------------------------------------------------

/**
 * Value kinds of `SheetSnapshot.kinds`: what the grid shows in a cell. A
 * formula cell shows Excel's saved value, or DreadSheet's value when the file
 * saved none (`FLAG_ENGINE_VALUE`).
 */
export const KIND_EMPTY = 0;
export const KIND_NUMBER = 1;
export const KIND_STRING = 2;
export const KIND_BOOLEAN = 3;
export const KIND_ERROR = 4;
/** A formula cell with no value to show (no saved value, never evaluated). */
export const KIND_NONE = 5;

/** Bits of `SheetSnapshot.flags`. */
export const FLAG_FORMULA = 1;
export const FLAG_INPUT = 2;
export const FLAG_READ_ERROR = 4;
/** The value shown is DreadSheet's, because the file saved none. */
export const FLAG_ENGINE_VALUE = 8;
/** `(flags >> TRUST_SHIFT) & 7`: 0 none, then 1 + index into `TRUST_LABELS`. */
export const TRUST_SHIFT = 4;

/** Excel error codes by index, for `nums` of a `KIND_ERROR` cell. */
export const ERROR_CODES = ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#SPILL!", "#CALC!"] as const;

/**
 * One worksheet as parallel typed arrays, one slot per stored cell, sorted by
 * row then column. About 20 bytes per cell plus the shared string table,
 * instead of several objects per cell: a 500,000-cell workbook crosses to the
 * main thread as a few transferable buffers, and the grid decodes only the
 * cells on screen.
 */
export interface SheetSnapshot {
  readonly name: string;
  /** 0-based position in the workbook. */
  readonly index: number;
  readonly rowCount: number;
  readonly columnCount: number;
  readonly merges: readonly string[];
  /** Column widths saved in the file, in Excel character units, by 0-based column; 0 when unset. */
  readonly widths: Float32Array;
  readonly count: number;
  /** 1-based rows. */
  readonly rows: Uint32Array;
  /** 1-based columns. */
  readonly cols: Uint16Array;
  readonly kinds: Uint8Array;
  /** Number, boolean as 0/1, or index into ERROR_CODES. */
  readonly nums: Float64Array;
  /** Index into `WorkbookSnapshot.strings` for KIND_STRING, else -1. */
  readonly strs: Int32Array;
  /** Index into `WorkbookSnapshot.strings` of the formula (no leading `=`), else -1. */
  readonly formulas: Int32Array;
  /** Index into `WorkbookSnapshot.strings` of the number format, else -1. */
  readonly fmts: Int32Array;
  readonly flags: Uint8Array;
}

export interface WorkbookSnapshot {
  readonly fileName: string;
  readonly sha256: string;
  readonly byteLength: number;
  readonly nonEmptyCellCount: number;
  readonly formulaCount: number;
  readonly inputCount: number;
  readonly warnings: readonly WorkbookWarning[];
  /** What a copy downloaded from DreadSheet will not include (contracts 1.6.0); empty when nothing. */
  readonly omittedParts: readonly OmittedPart[];
  readonly namedRanges: readonly NamedRange[];
  /** Deduplicated text: string values, formulas, number formats. */
  readonly strings: readonly string[];
  readonly sheets: readonly SheetSnapshot[];
  readonly trustCounts: Readonly<Record<TrustLabel, number>>;
  /**
   * Ledger entries the flags cannot rebuild: every Divergent and Unsupported
   * entry, and Verified entries that match within tolerance. A Verified or
   * No oracle entry absent here has the standard reason and the shown value.
   */
  readonly trustDetails: readonly CellTrustEntry[];
}

/**
 * Cells whose value changed after an edit, as parallel arrays: the edited
 * cells and every formula HyperFormula recalculated.
 */
export interface CellChanges {
  readonly count: number;
  readonly sheets: Uint16Array;
  readonly rows: Uint32Array;
  readonly cols: Uint16Array;
  readonly kinds: Uint8Array;
  readonly nums: Float64Array;
  /** Text of KIND_STRING values, `null` elsewhere. */
  readonly texts: readonly (string | null)[];
}

/** What a cell holds after an edit: its formula (no leading `=`) or its value. */
export interface EditedCell {
  readonly key: CellKey;
  readonly formula?: string;
  readonly value: CellScalar;
}

/** One cell the analyst typed into: Excel's rules for what text means ("=" formula, number, TRUE). */
export interface CellInput {
  readonly key: CellKey;
  /** As typed. "" clears the cell. */
  readonly text: string;
}

/** How well the suggested rules cover the formulas that can fail. */
export interface RuleCoverage {
  /** Distinct formula shapes (same sheet, same relative formula) that divide or call an error-prone function. */
  readonly riskyTemplates: number;
  /** Of those, shapes a suggested rule tests. */
  readonly coveredTemplates: number;
  /** Up to five cells of shapes no suggested rule tests, for "add a rule". */
  readonly uncoveredExamples: readonly CellKey[];
}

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

/**
 * The failing example as the analyst reads it: the shrunk counterexample with
 * every input that does not matter put back to the analyst's own value, so
 * only the values that cause the failure differ from the file.
 */
export interface FailureExample {
  readonly assignment: FuzzAssignment;
  /** Inputs whose test value differs from the value in the file, in workbook order. */
  readonly changed: readonly CellKey[];
  /** The subject and its precedents under `assignment`. */
  readonly observed: Readonly<Record<CellKey, CellScalar>>;
  /** Both points of a "never decreases" failure under `assignment`. */
  readonly monotonicPair?: MonotonicPair;
}

/** Outcome of one rule in a fuzz run. */
export type RuleOutcome =
  | {
      readonly kind: "passed";
      readonly ruleId: string;
      readonly runsCompleted: number;
      /**
       * Set when the rule ran fewer tests than planned, but enough to count
       * (`runsCompleted` of `planned`): the time limit stopped it, or its
       * tests were so slow that its plan was sized to the time budget.
       */
      readonly planned?: number;
      /** Milliseconds one test took, when `planned` is set: why it ran fewer tests. */
      readonly costMs?: number;
    }
  | {
      readonly kind: "failed";
      readonly ruleId: string;
      readonly runsCompleted: number;
      /** The time limit cut shrinking short; the counterexample may not be minimal. */
      readonly shrinkInterrupted: boolean;
      readonly failure: FuzzFailureReport;
      readonly example?: FailureExample;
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

/** The copies of one formula (same relative form) in a column or row, e.g. `Ledger!J2:J26`. */
export interface FamilySpan {
  readonly range: string;
  readonly cells: number;
  /** Contiguous blocks the copies sit in (1 when there is no gap). */
  readonly blocks?: number;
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
  /** Cells the exported fixes write; every copy of a family fix counts. */
  readonly cellsPatched: number;
  /** Cells that show an error in the file as loaded and a value in the export (copies of the bug a family fix also fixes). */
  readonly loadedErrorsFixed: number;
  /** Cells the analyst edited, written into the export as well. */
  readonly editsWritten: number;
}

/**
 * One proposal per fix, from `synthesizePatch`: failing cells whose fix is
 * the same guard in the same formula family share one candidate.
 */
export interface PatchCandidate {
  /** The first failing cell this candidate fixes. */
  readonly subjectKey: CellKey;
  /** Every failing cell this candidate fixes, `subjectKey` first. */
  readonly subjects: readonly CellKey[];
  readonly ruleIds: readonly string[];
  /**
   * Present when the synthesizer found a template. For a family it writes
   * every copy of the formula (`siblings`).
   */
  readonly patch?: PatchProposal;
  /** The same guard on the target cell alone; offered when the family patch does not verify. */
  readonly singlePatch?: PatchProposal;
  /** Present when no template fits. */
  readonly reason?: string;
  /** The family of the patched cell. */
  readonly family?: FamilySpan;
  /**
   * Set when the guard goes into a cell the failing cell reads: the cell
   * where the error first appears (its own formula raises it).
   */
  readonly upstream?: CellKey;
  /**
   * Set on a proposal made after a verified fix left one of its failing cells broken: the id of that
   * fix. Its subjects were tested again with every verified fix in place, and this guard is for the
   * failure that remained (a DSCR's own zero debt service once the payment's #NUM! is guarded).
   */
  readonly followUpOf?: string;
  /**
   * Set on a guard DreadSheet added while verifying another fix (this id): that fix still broke on an
   * error that starts in a cell its formula reads (a lookup's #N/A under an LN guard). This guard goes
   * into that cell, is verified first, and the other fix is then verified again with it in place.
   */
  readonly prerequisiteOf?: string;
  /** The job to verify with: same seed, runs, and inputs, and every fuzzed rule on the first subject. */
  readonly verifyConfig: FuzzJobConfig;
}

/** A guard verified before the requested fix, in the same request (`PATCH_VERIFIED.prerequisites`). */
export interface VerifiedPrerequisite {
  readonly candidate: PatchCandidate;
  readonly receipt: VerificationReceipt;
  readonly preservationRuns: number;
  readonly fixedValues?: Readonly<Record<CellKey, CellScalar>>;
  readonly uncoveredSubjects?: readonly CellKey[];
  readonly waitingSubjects?: readonly CellKey[];
  readonly elapsedMs: number;
}

/** A verified fix whose waiting cells were tested after the fix they waited on failed (`PATCH_VERIFIED.rechecked`). */
export interface RecheckedFix {
  readonly patchId: string;
  /** The fix's receipt, with the rules that hold now added to `ruleIdsChecked`. */
  readonly receipt: VerificationReceipt;
  /** Failing cells of the fix that still break or have a follow-up fix (as `PATCH_VERIFIED.uncoveredSubjects`). */
  readonly uncoveredSubjects: readonly CellKey[];
  /** Failing cells still waiting on another fix not verified yet. */
  readonly waitingSubjects: readonly CellKey[];
}

/**
 * A failing cell that verified fixes may also fix, whose re-test stopped before enough tests held to count: the time
 * limit cut it off, or the analyst pressed Stop. KEEP_CHECKING goes on from there.
 */
export interface CutShort {
  readonly subject: CellKey;
  /** Tests that held so far, none failed. */
  readonly runsCompleted: number;
  /** Tests per rule the audit asked for. */
  readonly planned: number;
  /** Tests without a failure that count as proof. */
  readonly needed: number;
  /** The analyst stopped it, not the time limit. */
  readonly stopped: boolean;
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
      /** "Keep checking": rules the time limit stopped get the time to finish. */
      readonly patient?: boolean;
    }
  | {
      readonly type: "VERIFY_PATCH";
      readonly requestId: string;
      /** A proposal of the last audit (`PatchCandidate.patch` or `singlePatch`), found by id in the worker. */
      readonly patchId: string;
      /** "Keep checking": a verification the time limit stopped gets the time to finish. */
      readonly patient?: boolean;
    }
  | {
      /** "Keep checking": goes on with every re-test in `CutShort`, without the time limit, until enough tests held or one fails. */
      readonly type: "KEEP_CHECKING";
      readonly requestId: string;
    }
  | {
      readonly type: "EXPORT_XLSX";
      readonly requestId: string;
      readonly patchIds: readonly string[];
    }
  | {
      /** Writes the analyst's edits, and no fix, into a copy of the file. */
      readonly type: "EXPORT_EDITED";
      readonly requestId: string;
    }
  | {
      readonly type: "SET_CELLS";
      readonly requestId: string;
      readonly inputs: readonly CellInput[];
    }
  | {
      /** Rebuilds the Trust Ledger, scan, inputs, and suggested rules after edits. */
      readonly type: "REBASE";
      readonly requestId: string;
    }
  | {
      /** Compares the workbook in this tab, with the analyst's edits, with another file. Reads only. */
      readonly type: "COMPARE";
      readonly requestId: string;
      readonly fileName: string;
      /** Transferred, so the main thread keeps no copy. */
      readonly bytes: ArrayBuffer;
    }
  | {
      readonly type: "CANCEL_RUN";
      readonly requestId: string;
      /** The RUN_FUZZ, VERIFY_PATCH, KEEP_CHECKING, or EXPORT_XLSX request to stop at its next checkpoint. */
      readonly targetRequestId: string;
    };

// ---------------------------------------------------------------------------
// Responses (worker -> main thread)
// ---------------------------------------------------------------------------

export type WorkerResponseMessage =
  | {
      /** A stage of a long request began: load, verification, or export. */
      readonly type: "PROGRESS";
      readonly requestId: string;
      readonly stage: string;
      readonly done: number;
      readonly total: number;
    }
  | {
      readonly type: "WORKBOOK_LOADED";
      readonly requestId: string;
      readonly snapshot: WorkbookSnapshot;
      readonly scan: InstantScanReport;
      /** Rules the worker inferred from the workbook, already compiled. */
      readonly rules: readonly CompiledRule[];
      readonly coverage: RuleCoverage;
      /** Links to other workbooks and where the file uses them; absent when they could not be read. */
      readonly links?: LinkReport;
      readonly elapsedMs: number;
    }
  | {
      /** After REBASE: the workbook with the analyst's edits, as WORKBOOK_LOADED describes it. */
      readonly type: "WORKBOOK_REBASED";
      readonly requestId: string;
      readonly snapshot: WorkbookSnapshot;
      /** Cells the analyst changed since the file was loaded; the snapshot holds them already. */
      readonly editCount: number;
      readonly scan: InstantScanReport;
      readonly rules: readonly CompiledRule[];
      readonly coverage: RuleCoverage;
      readonly elapsedMs: number;
    }
  | {
      readonly type: "CELLS_SET";
      readonly requestId: string;
      /** What each typed-into cell holds now. */
      readonly edited: readonly EditedCell[];
      /** Every cell whose shown value changed, the edited ones included. */
      readonly changes: CellChanges;
      /** Cells the analyst changed since the file was loaded (0 after undoing every edit). */
      readonly editCount: number;
    }
  | {
      readonly type: "COMPARED";
      readonly requestId: string;
      /** The workbook in this tab is `before`, the other file `after`. */
      readonly diff: WorkbookDiff;
      /** Cells the analyst had edited in this tab when it was compared. */
      readonly editCount: number;
      readonly elapsedMs: number;
    }
  | {
      readonly type: "EDITED_EXPORTED";
      readonly requestId: string;
      readonly fileName: string;
      readonly bytes: ArrayBuffer;
      readonly editCount: number;
      /** What this copy does not include of the loaded workbook; empty when nothing. */
      readonly omittedParts: readonly OmittedPart[];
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
      /** What ran the audit, for the sign-off report (a clean audit has no receipt to read it from). */
      readonly engines: EngineVersions;
      /** Cells the analyst had changed when the audit ran: it tested the file with these edits in place. */
      readonly editCount: number;
      readonly elapsedMs: number;
    }
  | {
      readonly type: "PATCH_VERIFIED";
      readonly requestId: string;
      readonly patchId: string;
      readonly receipt: VerificationReceipt;
      /** Seeded assignments of the Preservation_Property, besides the workbook as loaded. */
      readonly preservationRuns: number;
      /** The patched cell's value under the audit's failing example (e.g. 0 where it showed #DIV/0!), when the fix holds. */
      readonly fixedValue?: CellScalar;
      /** Every failing cell the fix covers, under its own failing example, when the fix holds. */
      readonly fixedValues?: Readonly<Record<CellKey, CellScalar>>;
      /** Fixes verified earlier that write one of the same cells; this verification replaces them. */
      readonly replacedPatchIds?: readonly string[];
      /**
       * Failing cells of the candidate whose rules still break with this fix in place (their error has
       * another cause too); the receipt leaves their rules out, so they stay unfixed. Only on a passing fix.
       */
      readonly uncoveredSubjects?: readonly CellKey[];
      /** New proposals for cells still broken with every verified fix in place (see `PatchCandidate.followUpOf`). */
      readonly followUps?: readonly PatchCandidate[];
      /**
       * Failing cells of the candidate not tested yet: they also read cells that fixes not verified yet
       * rewrite, so they are tested once those verify. Only on a passing fix.
       */
      readonly waitingSubjects?: readonly CellKey[];
      /**
       * Set when verification found another cause in the same formula and verified a fix with a guard
       * for each cause instead: the id of the proposal asked for. `refined` replaces that candidate, and
       * `patchId` and `receipt` belong to its patch.
       */
      readonly refinedFrom?: string;
      readonly refined?: PatchCandidate;
      /**
       * Only on a failed fix: fixes verified earlier that left cells waiting on this one. Those cells
       * were tested now with the verified fixes in place; each entry is that fix's updated state.
       */
      readonly rechecked?: readonly RecheckedFix[];
      /**
       * Guards DreadSheet added and verified first because this fix also broke on an error that starts
       * in a cell its formula reads; `receipt` is this fix verified again with them in place.
       */
      readonly prerequisites?: readonly VerifiedPrerequisite[];
      /** Every failing cell whose re-test stopped early, so far in this audit. Absent when none did. */
      readonly cutShort?: readonly CutShort[];
      readonly elapsedMs: number;
    }
  | {
      /** Answers KEEP_CHECKING. */
      readonly type: "CHECKED_MORE";
      readonly requestId: string;
      /** Fixes whose receipts or cell lists changed. */
      readonly rechecked: readonly RecheckedFix[];
      /** New proposals for cells that broke after all. */
      readonly followUps: readonly PatchCandidate[];
      /** Re-tests still cut short; empty when none is. */
      readonly cutShort: readonly CutShort[];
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
      /** What this copy does not include of the loaded workbook (also on each receipt); empty when nothing. */
      readonly omittedParts: readonly OmittedPart[];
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
