/**
 * Worker session: one loaded workbook and the handlers behind each request.
 *
 * Every result comes from `src/core/`: `loadWorkbook`, `runInstantScan`,
 * `compileRules`, `runFuzzJob`, `synthesizePatch`, `verifyPatch`, and
 * `exportPatched`. This module adds orchestration: input detection, rule
 * inference, per-rule job configs, progress and cancellation, the analyst's
 * edits, family-wide fixes, and the export check (re-load the patched bytes
 * and fuzz every audited rule again).
 *
 * One session per open workbook tab, in that tab's own worker (see
 * docs/ARCHITECTURE.md). No worker or DOM globals here, so Vitest can drive
 * a session in Node. `dreadsheet.worker.ts` adapts it to `postMessage`.
 */
import JSZip from "jszip";
import { systemClock } from "../core/clock";
import {
  type CellKey,
  type CellRef,
  type CellScalar,
  type CellTrustEntry,
  DEMO_SEED,
  type EarsOperand,
  type EarsPredicate,
  type EarsRuleAst,
  type FuzzAssignment,
  type FuzzFailureReport,
  type FuzzInput,
  type FuzzJobConfig,
  type FuzzJobSummary,
  MAX_CELLS,
  type PatchProposal,
  type VerificationReceipt,
  type WorkbookCell,
  type WorkbookModel,
  type WorkerErrorCode,
} from "../core/contracts";
import * as fc from "fast-check";
import { type AssignmentChecker, assignmentChecker, type FuzzPreError, isFuzzPreError, runFuzzJob } from "../core/fuzz-engine";
import type { SimpleCellAddress, SimpleCellRange } from "hyperformula";
import { buildEvaluatedInstance, buildParityInstance, cannotEvaluate, engineFormula, type HfInstance, toScalar } from "../core/hf-parity";
import { runInstantScan } from "../core/instant-scan";
import { findExternalLinks, type LinkReport } from "../core/link-finder";
import { definedNamesOf } from "../core/package-xml";
import { diffWorkbooks } from "../core/workbook-diff";
import { FamilyIndex, familyPatch, relativeFormula } from "../core/patch-family";
import {
  checkFamilyPreservation,
  ENGINE_VERSIONS,
  isPatchVerifyError,
  type PatchVerifyError,
  type PatchVerifyErrorCode,
  synthesizePatch,
  VERIFY_NUM_RUNS,
  verifyPatch,
} from "../core/patch-verifier";
import { runBudget } from "../core/run-budget";
import { normalizeScalar, scalarEqual, withinTolerance } from "../core/scalar";
import { buildLedger } from "../core/trust-ledger";
import { isLoadError, LOAD_STAGES, type LoadResult, loadWorkbook, readWorkbookContent } from "../core/workbook-adapter";
import { type CellEdit, exportEdited, exportPatched, isExportError } from "../core/xlsx-exporter";
import { columnLetters, type Reach, ruleOperands, WorkbookGraph } from "./graph";
import { detectInputs, InputSet } from "./inputs";
import type {
  CellInput,
  CompiledRule,
  CutShort,
  DetectedInput,
  EditedCell,
  ExportCoverage,
  FailureExample,
  InputScope,
  ParityWarning,
  PatchCandidate,
  RecheckedFix,
  VerifiedPrerequisite,
  ResponseOf,
  RuleCoverage,
  RuleOutcome,
  RuleSpec,
  UncoveredFamily,
} from "./protocol";
import { cellOperandText, compileOne, inferRules, type Probe } from "./rules";
import { canScope, scopeModel, type ScopedWorkbook, scopeWorkbook } from "./scope";
import { buildChanges, buildSnapshot } from "./snapshot";

/** Largest run count a request may ask for. The UI asks for 10,000. */
export const MAX_NUM_RUNS = 100_000;

/**
 * Most inputs the rules of one subject cell fuzz together. A formula over a
 * large data range (`SUM(D2:D701)`) can reach thousands of value cells;
 * writing all of them on every run would make one rule take seconds. Inputs
 * the rules name come first, then the nearest ones, so `=SUM(D2:D701)/Units`
 * keeps `Units` (see `prioritize`).
 */
export const MAX_INPUTS_PER_SUBJECT = 24;

/** Time budget of one rule in an audit. */
export const AUDIT_RULE_TIME_LIMIT_MS = 4_000;

/**
 * Runs a rule must complete without a failure before the time limit for it to
 * count as holding ("held in 330 of 10,000 planned tests"): the same floor the
 * Patch_Verifier sets for fresh runs (VERIFY_NUM_RUNS). Below it the rule is
 * reported as timed out, never as a pass. A rule over a 260,000-cell scope
 * recalculates 20,000 formulas per test (about 12 ms), so its plan is what
 * fits the budget; the outcome says how many tests ran.
 */
export const MIN_HELD_RUNS = VERIFY_NUM_RUNS;

/** Time budget of each stage of a verification (fresh runs per rule, preservation). */
export const VERIFY_TIME_LIMIT_MS = 15_000;

/**
 * Time budget of a stage once the analyst pressed "Keep checking". The run
 * count ends it long before: MIN_HELD_RUNS tests, at up to 3 s each.
 */
export const KEEP_CHECKING_TIME_LIMIT_MS = 600_000;

/** How often a long re-test reports its progress and lets a Stop through. */
const RETEST_SLICE_MS = 400;

/** Copies of a family fix, besides the failing cells, tested with the fix's rules restated for them. */
export const SIBLING_SAMPLES = 4;

/** Runs per sampled copy. */
export const SIBLING_RUNS = 1_000;

/** Time budget of each rule the export check repeats. */
export const EXPORT_RULE_TIME_LIMIT_MS = 15_000;

/** Seeded assignments of the Preservation_Property over every copy of a family fix (besides the workbook as loaded). */
export const FAMILY_PRESERVATION_RUNS = 50;

/** Most cells one edit request may write (a paste). */
export const MAX_CELLS_PER_EDIT = 20_000;

/**
 * A job runs on the full workbook instead of a scoped copy when the formulas
 * outside its scope that its inputs reach cost at most this share of the
 * formulas inside it (see `Session.scopeFor`).
 */
export const OUTSIDE_WORK_SHARE = 0.1;

/** Re-tests whose scope holds at least this share of the cells share one instance with every verified fix written in. */
const SHARED_SCOPE_SHARE = 0.5;

/** Tests of an audited rule run first to measure what one test costs (see `Session.runRule`). */
export const PILOT_RUNS = 16;

/**
 * Under the run-count budget (tests and CI, see `core/run-budget.ts`) plans
 * are sized from a nominal cost instead of a stopwatch, so a busy machine
 * cannot change how many runs a rule gets: a fixed part per test plus this
 * many milliseconds per unit of `Session.dirtyWork`. Calibrated on a mid-range
 * laptop, rounded up so heavy rules get smaller plans: a consolidation total
 * that recalculates 20,000 formulas (about 680,000 units) costs about 20 ms
 * and gets MIN_HELD_RUNS; a rule over a few thousand cells keeps its full plan.
 */
export const NOMINAL_MS_PER_TEST = 0.05;
export const NOMINAL_MS_PER_WORK_UNIT = 3e-5;

/** What one test of a job whose inputs make `work` units of `Session.dirtyWork` costs under the run-count budget. */
export function nominalCostMs(work: number): number {
  return NOMINAL_MS_PER_TEST + Math.max(0, work) * NOMINAL_MS_PER_WORK_UNIT;
}

/** A failing cell of the audit that `retestOpen` tests again, with its rules not proven yet. */
interface RetestEntry {
  readonly subject: CellKey;
  readonly job: FuzzJobConfig;
  readonly failed: readonly string[];
}

/**
 * Every rule held, or some broke: then `held` lists the cell's rules that
 * completed their runs without a failure (a "never shows an error" rule the
 * fix proves while a cliff rule on the same cell still breaks), and `fix` is
 * the follow-up guard for the rest when one fits. `cut`: every test so far
 * held, but the time limit or the analyst stopped them before enough ran.
 */
type RetestOutcome =
  | { readonly kind: "held" }
  | ({ readonly kind: "cut" } & CutRun)
  | { readonly kind: "fix"; readonly fix: FoundFix; readonly held: readonly string[] }
  | { readonly kind: "broken"; readonly held: readonly string[] };

interface CutRun {
  readonly runsCompleted: number;
  readonly needed: number;
  readonly stopped: boolean;
  /** Names the sequence of tests it was in (the cells tested together, the fixes in place): only that one can go on. */
  readonly stream: string;
}

/** A "never decreases" rule compares two assignments, so it cannot be checked on one shared assignment. */
function isMonotonic(job: FuzzJobConfig): boolean {
  return job.rules.some((rule) => rule.assertion.kind === "monotonic");
}

/** How many changed cells an export report lists by name. */
const MAX_LISTED_CELLS = 20;

/** Stages `load` reports: the adapter's, then the session's own two. */
const LOAD_TOTAL = LOAD_STAGES.length + 2;

export class SessionError extends Error {
  constructor(
    readonly code: WorkerErrorCode,
    message: string,
    readonly coreCode?: PatchVerifyErrorCode,
  ) {
    super(message);
    this.name = "SessionError";
  }
}

type Payload<T> = Omit<T, "type" | "requestId">;

export type LoadedPayload = Payload<ResponseOf<"WORKBOOK_LOADED">>;
export type RebasedPayload = Payload<ResponseOf<"WORKBOOK_REBASED">>;
export type FuzzDonePayload = Payload<ResponseOf<"FUZZ_DONE">>;
export type FuzzProgressPayload = Payload<ResponseOf<"FUZZ_PROGRESS">>;
export type VerifiedPayload = Payload<ResponseOf<"PATCH_VERIFIED">>;
export type ExportedPayload = Payload<ResponseOf<"XLSX_EXPORTED">>;
export type CheckedMorePayload = Payload<ResponseOf<"CHECKED_MORE">>;
export type CellsSetPayload = Payload<ResponseOf<"CELLS_SET">>;
export type EditedExportPayload = Payload<ResponseOf<"EDITED_EXPORTED">>;
export type ComparedPayload = Payload<ResponseOf<"COMPARED">>;

/** `load` result: the posted payload plus the full model, for tests and Node tools. The worker posts only the payload. */
export interface SessionLoad extends LoadedPayload {
  readonly model: WorkbookModel;
  readonly ledger: readonly CellTrustEntry[];
  readonly inputs: readonly DetectedInput[];
}

export interface RunHooks {
  readonly onProgress?: (progress: FuzzProgressPayload) => void;
  /** Checked between rules. A `true` stops the run with CANCELLED. */
  readonly isCancelled?: () => boolean;
  /** Lets queued messages (CANCEL_RUN) through between rules. */
  readonly yieldControl?: () => Promise<void>;
  /** "Keep checking": a rule the time limit would stop runs until enough tests held (MIN_HELD_RUNS). */
  readonly patient?: boolean;
}

/** Progress and cancellation for load, verification, and export. */
export interface StageHooks {
  readonly onStage?: (stage: string, done: number, total: number) => void;
  readonly isCancelled?: () => boolean;
  readonly yieldControl?: () => Promise<void>;
  /** "Keep checking": stages the time limit would stop run until enough tests held (MIN_HELD_RUNS). */
  readonly patient?: boolean;
}

interface Loaded {
  readonly fileName: string;
  /** The uploaded bytes, kept for export. Core calls copy before reading. */
  readonly bytes: ArrayBuffer;
  readonly result: LoadResult;
  readonly graph: WorkbookGraph;
  readonly inputs: InputSet;
  /** Rules may run on scoped copies of the workbook (see scope.ts). */
  readonly scopable: boolean;
  readonly trust: ReadonlyMap<CellKey, CellTrustEntry>;
  readonly families: FamilyIndex;
  readonly scan: LoadedPayload["scan"];
  readonly rules: readonly CompiledRule[];
  readonly coverage: RuleCoverage;
}

interface Verified {
  readonly patch: PatchProposal;
  readonly receipt: VerificationReceipt;
  /** Failing cells the fix covers that read cells of proposals not verified yet; tested once those verify or fail. */
  readonly waiting?: readonly CellKey[];
  /** Failing cells the fix covers that still break, or have a follow-up fix, with every verified fix in place. */
  readonly uncovered?: readonly CellKey[];
}

/** A proposal of the last audit, with the jobs that prove it. */
interface Proposal {
  readonly patch: PatchProposal;
  /** The job the fix is proven against: the first failing cell's rules, or the guarded cell's own "no errors" rule. */
  readonly primary: FuzzJobConfig;
  /** The cell `primary`'s rules are about. */
  readonly primarySubject: CellKey;
  /** The other failing cells the same fix covers, each with its job; proven after the fix verifies (`retestOpen`). */
  readonly extras: readonly { readonly subject: CellKey; readonly config: FuzzJobConfig }[];
  /** Sampled copies of a family fix, with the fix's rules restated for each. */
  readonly siblings: readonly { readonly cell: CellKey; readonly config: FuzzJobConfig }[];
  /** Failing cells the fix covers, for the values shown once it verifies. */
  readonly subjects: readonly CellKey[];
  /** The failures of `primary`'s rules the fix was made from; a refinement adds the cause verification found next. */
  readonly failures: readonly FuzzFailureReport[];
  /** The failing example of each subject, for the value the fix gives there. */
  readonly examples: ReadonlyMap<CellKey, FuzzAssignment>;
}

/** A guard found for one failing subject, before fixes are grouped into candidates. */
interface FoundFix {
  readonly single: PatchProposal;
  readonly upstream?: CellKey;
  /** For a guard in a cell the subject reads: "THE <that cell> SHALL have no errors", what the guard is proven against. */
  readonly originRule?: EarsRuleAst;
  /** Failures of `originRule` (every cause found so far), when known; else the subject's first failure stands in. */
  readonly originFailures?: readonly FuzzFailureReport[];
  readonly subjectKey: CellKey;
  readonly ruleIds: readonly string[];
  readonly job: FuzzJobConfig;
  readonly failures: readonly FuzzFailureReport[];
  readonly example: FuzzAssignment;
}

/** A model with its Trust Ledger and an HF_Instance built from it. */
interface Workbook {
  readonly model: WorkbookModel;
  readonly ledger: readonly CellTrustEntry[];
  readonly hf: HfInstance;
}

/** Times a verification refines a fix with a guard for a cause it found, before it reports the fix as failing. */
export const MAX_REFINEMENTS = 2;



interface AuditedRule {
  readonly ast: EarsRuleAst;
  readonly subjectKey: CellKey;
}

/** Rule ids sorted by what the export check found for them. */
interface Tally {
  readonly failed: string[];
  readonly patchedRuleIds: string[];
  readonly unpatchedRuleIds: string[];
  readonly alsoPassingRuleIds: string[];
  readonly regressions: string[];
}

/** The last completed fuzz run: what the export check repeats on the patched file. */
interface Audit {
  readonly jobId: string;
  readonly base: Omit<FuzzJobConfig, "inputs" | "rules">;
  readonly ran: readonly AuditedRule[];
  readonly inputsBySubject: ReadonlyMap<CellKey, readonly FuzzInput[]>;
  readonly ruleKeys: ReadonlyMap<CellKey, ReadonlySet<CellKey>>;
  readonly outcomes: ReadonlyMap<string, RuleOutcome["kind"]>;
  /** Runs each rule completed; the export check repeats exactly these. */
  readonly runsByRule: ReadonlyMap<string, number>;
  /** The failing example of each failing subject, for the value a verified fix gives there. */
  readonly examples: ReadonlyMap<CellKey, FuzzAssignment>;
  readonly parityWarnings: readonly ParityWarning[];
  /** Milliseconds one test of each subject's rules took in the audit (the slowest rule), to size later runs. */
  readonly costs: ReadonlyMap<CellKey, number>;
  /** The failures of each failing subject, for refining its fix when verification finds another cause. */
  readonly failures: ReadonlyMap<CellKey, readonly FuzzFailureReport[]>;
  /** The job of each failing subject: its inputs, every audited rule on it, and runs sized to its cost. */
  readonly jobs: ReadonlyMap<CellKey, FuzzJobConfig>;
}

/**
 * Runs a verification stage or re-test makes for a subject whose tests cost
 * `costMs` each in the audit. The full plan when it fits one verification
 * stage (VERIFY_TIME_LIMIT_MS). Otherwise the runs that fit one audit rule's
 * budget, never fewer than VERIFY_NUM_RUNS: the most a re-audit can make
 * for that rule in its own budget, so the proof is never weaker than a
 * re-audit. A consolidation total that recalculates 20,000 formulas per test
 * (12 ms) gets 333 runs instead of a 120-second plan.
 */
export function sizedRuns(planned: number, costMs: number | undefined): number {
  if (costMs === undefined || !(costMs > 0) || planned * costMs <= VERIFY_TIME_LIMIT_MS) return planned;
  return Math.min(planned, Math.max(VERIFY_NUM_RUNS, Math.floor(AUDIT_RULE_TIME_LIMIT_MS / costMs)));
}

/** The time budget of one verification stage: VERIFY_TIME_LIMIT_MS, or much more after "Keep checking". */
function stageLimitMs(hooks: StageHooks): number {
  return hooks.patient === true ? KEEP_CHECKING_TIME_LIMIT_MS : VERIFY_TIME_LIMIT_MS;
}

/** After "Keep checking" the run count bounds a job instead of the clock: the fewest runs that count as proof. */
function patientJob(job: FuzzJobConfig, hooks: StageHooks): FuzzJobConfig {
  return hooks.patient === true ? { ...job, numRuns: Math.min(job.numRuns, MIN_HELD_RUNS) } : job;
}

/** What one edited cell holds now. */
interface EditRecord {
  readonly ref: CellRef;
  readonly formula?: string;
  readonly value: CellScalar;
  readonly numFmt?: string;
}

function now(): number {
  return globalThis.performance?.now() ?? 0;
}

function baseName(fileName: string): string {
  return fileName.replace(/\.xlsx$/i, "").replace(/\.(?:verified|partially-patched|patched|edited)$/i, "");
}

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  const copy = new ArrayBuffer(bytes.byteLength);
  new Uint8Array(copy).set(bytes);
  return copy;
}

function isSafeSeed(seed: unknown): seed is number {
  return typeof seed === "number" && Number.isSafeInteger(seed);
}

/** "rule I1", "rules I1 and I2", "rules I1, I2, and I3": the UI swaps each id for the rule's sentence. */
function listed(ruleIds: readonly string[]): string {
  return `${ruleIds.length === 1 ? "rule" : "rules"} ${joinList(ruleIds)}`;
}

function joinList(items: readonly string[]): string {
  if (items.length <= 1) return items.join("");
  if (items.length === 2) return `${items[0]} and ${items[1]}`;
  return `${items.slice(0, -1).join(", ")}, and ${items[items.length - 1]}`;
}

function plainValue(value: CellScalar | undefined): string {
  if (value === undefined) return "nothing";
  if (value === null) return "an empty value";
  if (typeof value === "string") return JSON.stringify(value);
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "number") return String(value);
  return value.code;
}

function keyOfRef(ref: { readonly sheet: string; readonly address: string }): CellKey {
  return `${ref.sheet}!${ref.address}`;
}

/** Every cell a patch writes: its target, then its siblings. */
function patchCells(patch: PatchProposal): CellKey[] {
  return [keyOfRef(patch.target), ...(patch.siblings ?? []).map((sibling) => keyOfRef(sibling.target))];
}

function samePatch(a: PatchProposal, b: PatchProposal): boolean {
  if (a.afterFormula !== b.afterFormula || keyOfRef(a.target) !== keyOfRef(b.target)) return false;
  const left = a.siblings ?? [];
  const right = b.siblings ?? [];
  return left.length === right.length && left.every((sibling, i) => sibling.afterFormula === right[i]?.afterFormula);
}

/** `model` with every listed patch's formulas written in. */
function applyPatches(model: WorkbookModel, patches: readonly PatchProposal[]): WorkbookModel {
  if (patches.length === 0) return model;
  const after = new Map<CellKey, string>();
  for (const patch of patches) {
    after.set(keyOfRef(patch.target), patch.afterFormula);
    for (const sibling of patch.siblings ?? []) after.set(keyOfRef(sibling.target), sibling.afterFormula);
  }
  return {
    ...model,
    sheets: model.sheets.map((sheet) => ({
      ...sheet,
      cells: sheet.cells.map((cell): WorkbookCell => {
        if (cell.formula === undefined) return cell; // a patch writes formula cells only
        const formula = after.get(keyOfRef(cell.ref));
        if (formula === undefined) return cell;
        return { ref: cell.ref, cached: cell.cached, formula, formulaKind: "single", ...(cell.numFmt === undefined ? {} : { numFmt: cell.numFmt }) };
      }),
    })),
  };
}

/** How many Unsupported root cells a skip reason names before summarizing. */
const MAX_NAMED_ROOTS = 3;

/**
 * Why a rule on `subjectKey` cannot run because its subject is Unsupported, naming the cells that are
 * never evaluated and what they use, e.g. "S!B2 depends on S!B1, which uses INDIRECT. ...".
 */
function unsupportedSubjectReason(subjectKey: CellKey, trust: ReadonlyMap<CellKey, CellTrustEntry>): string | undefined {
  const entry = trust.get(subjectKey);
  if (entry?.label !== "Unsupported") return undefined;
  const roots = entry.dependsOnUnsupported ?? [subjectKey];
  const functions = [...new Set(roots.flatMap((root) => trust.get(root)?.unsupportedFunctions ?? []))];
  const named = roots.slice(0, MAX_NAMED_ROOTS);
  const cells = joinList(roots.length > named.length ? [...named, `${roots.length - named.length} more cells`] : named);
  const subject = entry.dependsOnUnsupported === undefined ? `${subjectKey} itself` : subjectKey;
  const verb = roots.length === 1 ? "uses" : "use";
  if (functions.length === 0) {
    return `${subject} depends on ${cells}, which DreadSheet does not evaluate, so this rule cannot be tested.`;
  }
  const fns = joinList(functions);
  return entry.dependsOnUnsupported === undefined
    ? `${subjectKey} uses ${fns}. DreadSheet does not evaluate ${fns}, so this rule cannot be tested.`
    : `${subject} depends on ${cells}, which ${verb} ${fns}. DreadSheet does not evaluate ${fns}, so this rule cannot be tested.`;
}

/** Parity warnings for the Divergent subjects of `rules`, one per cell, in rule order. */
function parityWarningsFor(rules: readonly { readonly id: string; readonly subjectKey: CellKey }[], trust: ReadonlyMap<CellKey, CellTrustEntry>): ParityWarning[] {
  const byCell = new Map<CellKey, string[]>();
  for (const { id, subjectKey } of rules) {
    if (trust.get(subjectKey)?.label !== "Divergent") continue;
    byCell.set(subjectKey, [...(byCell.get(subjectKey) ?? []), id]);
  }
  return [...byCell].map(([cell, ruleIds]) => {
    const entry = trust.get(cell);
    return {
      cell,
      ruleIds,
      excelValue: entry?.excelValue,
      engineValue: entry?.engineValue,
      message:
        `Excel saved ${plainValue(entry?.excelValue)} in ${cell} but DreadSheet computes ${plainValue(entry?.engineValue)}, ` +
        "so results for this cell may not match Excel.",
    };
  });
}

/**
 * `wanted` distinct indexes below `count` (all of them when `count` is
 * smaller): the first, the last, and the rest from a 32-bit linear
 * congruential generator seeded by `seedText`, so the same patch always
 * tests the same copies. The multiply is `Math.imul`: a float multiply loses
 * the low bits, and the generator then cycles without reaching every index
 * (it never left 3 of 4, which hung the worker). The generator has full
 * period, and a bounded fallback takes the lowest unused indexes anyway.
 */
export function sampleIndexes(seedText: string, count: number, wanted: number): number[] {
  if (count <= 0) return [];
  const target = Math.min(wanted, count);
  const picks = new Set<number>([0, count - 1]);
  let state = 0;
  for (const ch of seedText) state = (Math.imul(state, 31) + ch.charCodeAt(0)) >>> 0;
  for (let tries = 0; picks.size < target && tries < 64 * target; tries++) {
    state = (Math.imul(state, 1103515245) + 12345) >>> 0;
    picks.add(state % count);
  }
  for (let index = 0; picks.size < target; index++) picks.add(index);
  return [...picks].sort((a, b) => a - b);
}

/** The guard verified first, as `PATCH_VERIFIED.prerequisites` lists it. */
function prerequisiteOf(candidate: PatchCandidate, verified: VerifiedPayload): VerifiedPrerequisite {
  return {
    candidate,
    receipt: verified.receipt,
    preservationRuns: verified.preservationRuns,
    ...(verified.fixedValues === undefined ? {} : { fixedValues: verified.fixedValues }),
    ...(verified.uncoveredSubjects === undefined ? {} : { uncoveredSubjects: verified.uncoveredSubjects }),
    ...(verified.waitingSubjects === undefined ? {} : { waitingSubjects: verified.waitingSubjects }),
    elapsedMs: verified.elapsedMs,
  };
}

/** Follow-ups and re-checked fixes of two verifications in one request; the later state of a fix wins. */
function mergedLists(
  earlier: { readonly followUps?: readonly PatchCandidate[]; readonly rechecked?: readonly RecheckedFix[] },
  later: { readonly followUps?: readonly PatchCandidate[]; readonly rechecked?: readonly RecheckedFix[] },
): { followUps?: PatchCandidate[]; rechecked?: RecheckedFix[] } {
  const followUps = new Map<string, PatchCandidate>();
  for (const candidate of [...(earlier.followUps ?? []), ...(later.followUps ?? [])]) {
    followUps.set(candidate.patch?.patchId ?? `${candidate.subjectKey}:${candidate.reason ?? ""}`, candidate);
  }
  const rechecked = new Map<string, RecheckedFix>();
  for (const fix of [...(earlier.rechecked ?? []), ...(later.rechecked ?? [])]) rechecked.set(fix.patchId, fix);
  return {
    ...(followUps.size > 0 ? { followUps: [...followUps.values()] } : {}),
    ...(rechecked.size > 0 ? { rechecked: [...rechecked.values()] } : {}),
  };
}

/** A synthesizer reason that says the error starts in a cell the formula reads. */
function isUpstreamReason(reason: string): boolean {
  return reason.includes("a cell this formula reads");
}

/**
 * The rule `ast` restated for another cell of the subject's formula family:
 * "THE N2000 SHALL have no errors" for "THE N5 SHALL have no errors". Only
 * rules without a trigger whose operands other than the subject are numbers.
 */
function restate(ast: EarsRuleAst, subjectKey: CellKey, member: CellRef, id: string): EarsRuleAst | undefined {
  if (ast.trigger !== undefined) return undefined;
  const subject: EarsOperand = { kind: "cell", ref: member };
  const isSubject = (operand: EarsOperand): boolean =>
    operand.kind === "cell" ? keyOfRef(operand.ref) === subjectKey : operand.kind === "name" && ast.subject.kind === "name" && operand.name === ast.subject.name;
  const assertion = ast.assertion;
  let restated: EarsPredicate | undefined;
  if (assertion.kind === "not" && assertion.clause.kind === "isError" && isSubject(assertion.clause.operand)) {
    restated = { kind: "not", clause: { kind: "isError", operand: subject } };
  } else if (assertion.kind === "compare" && isSubject(assertion.left) && assertion.right.kind === "number") {
    restated = { kind: "compare", op: assertion.op, left: subject, right: assertion.right };
  }
  if (restated === undefined) return undefined;
  return { id, source: `${ast.source} (restated for ${member.sheet}!${member.address})`, pattern: ast.pattern, subject, assertion: restated };
}

/**
 * Excel's reading of typed text: "=..." is a formula, a number (with
 * thousands separators, a leading currency sign, or a trailing %) is a
 * number, TRUE/FALSE are booleans, an error code is an error, a leading
 * apostrophe forces text, "" clears the cell; anything else is text.
 */
export function parseInput(text: string): { readonly formula?: string; readonly value: CellScalar } {
  if (text === "") return { value: null };
  if (text.startsWith("'")) return { value: text.slice(1) };
  if (text.startsWith("=") && text.length > 1) return { formula: text.slice(1).trim(), value: null };
  const trimmed = text.trim();
  const upper = trimmed.toUpperCase();
  if (upper === "TRUE" || upper === "FALSE") return { value: upper === "TRUE" };
  const error = normalizeScalar({ error: upper });
  if (typeof error === "object" && error !== null) return { value: error };
  const number = /^([+-])?[$€£]?((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)(?:[eE]([+-]?\d+))?(%)?$/.exec(trimmed);
  if (number !== null) {
    const digits = number[2].replace(/,/g, "");
    let value = Number(`${digits}${number[3] === undefined ? "" : `e${number[3]}`}`);
    if (number[4] === "%") value /= 100;
    if (number[1] === "-") value = -value;
    if (Number.isFinite(value)) return { value: value === 0 ? 0 : value };
  }
  return { value: text };
}

/** HyperFormula content of a typed value: strings stay text (leading apostrophe), errors load by code. */
function rawContent(edit: { readonly formula?: string; readonly value: CellScalar }): string | number | boolean | null {
  if (edit.formula !== undefined) return `=${engineFormula(edit.formula)}`;
  const value = edit.value;
  if (value === null) return null;
  if (typeof value === "string") return `'${value}`;
  if (typeof value === "object") return value.code;
  return value;
}

function parseAddress(address: string): { row: number; col: number } | undefined {
  const match = /^([A-Z]{1,3})(\d+)$/.exec(address);
  if (match === null) return undefined;
  let col = 0;
  for (const ch of match[1]) col = col * 26 + (ch.charCodeAt(0) - 64);
  return { row: Number(match[2]), col };
}

/** The file's links to other workbooks. A part this cannot read never stops a load: the report is left out. */
async function linksOf(bytes: ArrayBuffer): Promise<LinkReport | undefined> {
  try {
    return await findExternalLinks(new Uint8Array(bytes));
  } catch {
    return undefined;
  }
}

export class Session {
  private loaded: Loaded | undefined;
  /** The workbook as the file holds it; edits are applied on top of it. */
  private pristine: WorkbookModel | undefined;
  private readonly verified = new Map<string, Verified>();
  /** Every proposal of the last audit, by patch id (family and single-cell forms). */
  private readonly proposals = new Map<string, Proposal>();
  /** Proposals whose verification failed: no other cell waits on them any more (`pendingCells`). */
  private readonly failedPatchIds = new Set<string>();
  /** Failing cells whose re-test stopped early, with the verified fix it ran for (`keepChecking` goes on). */
  private readonly cut = new Map<CellKey, CutRun & { readonly patchId: string }>();
  private audit: Audit | undefined;
  private jobCounter = 0;
  private readonly edits = new Map<CellKey, EditRecord>();
  /** Formula cells whose value an edit changed: Excel never computed what they show now. */
  private readonly staleOracle = new Set<CellKey>();
  /** Edits are in the HF_Instance but not yet in the model, ledger, scan, and inputs (see `rebase`). */
  private dirty = false;

  /** Releases the HF_Instance. The session is empty afterward. */
  dispose(): void {
    this.loaded?.result.hf.destroy();
    this.loaded = undefined;
    this.pristine = undefined;
    this.verified.clear();
    this.proposals.clear();
    this.failedPatchIds.clear();
    this.cut.clear();
    this.audit = undefined;
    this.edits.clear();
    this.staleOracle.clear();
    this.dirty = false;
  }

  /** Cells the analyst changed since load. */
  get editCount(): number {
    return this.edits.size;
  }

  async load(fileName: string, bytes: ArrayBuffer, hooks: StageHooks = {}): Promise<SessionLoad> {
    const started = now();
    const result = await loadWorkbook(bytes, fileName, { onStage: (stage, index) => hooks.onStage?.(stage, index, LOAD_TOTAL) });
    if (isLoadError(result)) throw new SessionError(result.code, result.message);
    let loaded: Loaded;
    try {
      hooks.onStage?.("Scanning structure and suggesting rules", LOAD_STAGES.length, LOAD_TOTAL);
      loaded = this.derive(fileName, bytes, result);
    } catch (error) {
      result.hf.destroy();
      throw new SessionError("ENGINE_FAILED", error instanceof Error ? error.message : String(error));
    }
    // Only a successful load replaces the previous workbook.
    this.dispose();
    this.loaded = loaded;
    this.pristine = result.model;
    hooks.onStage?.("Preparing the grid", LOAD_STAGES.length + 1, LOAD_TOTAL);
    const links = await linksOf(bytes);
    return {
      ...this.describe(loaded),
      ...(links === undefined ? {} : { links }),
      elapsedMs: Math.round(now() - started),
      model: result.model,
      ledger: result.ledger,
      // Only tests and Node tools read the full list, so it is built when asked for.
      get inputs() {
        return detectInputs(loaded.result.model, loaded.graph);
      },
    };
  }

  /** Scan, graph, inputs, suggested rules, and families of a loaded workbook. */
  private derive(fileName: string, bytes: ArrayBuffer, result: LoadResult): Loaded {
    const scan = runInstantScan(result.model, result.hf);
    const graph = new WorkbookGraph(result.model, result.hf);
    const inputs = new InputSet(graph);
    const loopCells = new Set<CellKey>(scan.loops.flatMap((loop) => loop.cells.map((ref) => keyOfRef(ref))));
    const { rules, coverage } = inferRules(result.model, result.ledger, graph, inputs, loopCells, this.prober(result.hf, graph));
    return {
      fileName,
      bytes,
      result,
      graph,
      inputs,
      scopable: canScope(result.model, result.hf),
      trust: new Map(result.ledger.map((entry) => [keyOfRef(entry.ref), entry])),
      families: new FamilyIndex(result.model),
      scan,
      rules,
      coverage,
    };
  }

  /**
   * One audited rule. A pilot of PILOT_RUNS tests measures what one test
   * costs on this scope. A rule whose planned runs fit the audit budget then
   * runs them within it, as before. A rule whose tests are slow (a
   * consolidation total that recalculates 20,000 formulas per test) runs a
   * plan sized to its cost instead: the runs that fit the budget, never fewer
   * than MIN_HELD_RUNS, with the time to finish them (at most
   * VERIFY_TIME_LIMIT_MS), so it reports what it tested instead of timing
   * out. The pilot's runs are the plan's first runs (same seed), so a failure
   * it finds is the plan's own first failure, shrunk the same way. Under the
   * run-count budget the cost is `nominalCostMs(nominalWork())` instead of
   * the pilot's stopwatch, so the plan is the same on every machine.
   */
  private runRule(
    scoped: Workbook,
    job: FuzzJobConfig,
    nominalWork: () => number,
    patient = false,
  ): { readonly summary: FuzzJobSummary | FuzzPreError; readonly plan: number; readonly costMs?: number } {
    const config = patient ? { ...job, timeLimitMs: KEEP_CHECKING_TIME_LIMIT_MS } : job;
    const numRuns = config.numRuns;
    const pilotRuns = Math.min(PILOT_RUNS, numRuns);
    // Preparing a job walks the subject's precedents; it is timed on its own so it does not count as test cost.
    const t0 = now();
    const prepared = assignmentChecker(scoped.model, scoped.hf, scoped.ledger, config);
    const t1 = now();
    if (isFuzzPreError(prepared)) return { summary: prepared, plan: numRuns };
    const pilot = runFuzzJob(scoped.model, scoped.hf, scoped.ledger, { ...config, numRuns: pilotRuns }, systemClock);
    const t2 = now();
    if (isFuzzPreError(pilot)) return { summary: pilot, plan: numRuns };
    const tests = pilot.runsCompleted + (pilot.failures[0]?.shrinkTrace.length ?? 0);
    // Under the run-count budget (tests) the plan comes from the work a test makes the engine do, never a stopwatch.
    const costMs = runBudget() === "runCount" ? nominalCostMs(nominalWork()) : Math.max(1e-3, t2 - t1 - (t1 - t0)) / Math.max(1, tests);
    if (pilot.failures.length > 0 || pilotRuns >= numRuns) return { summary: pilot, plan: numRuns, costMs };
    if (numRuns * costMs <= AUDIT_RULE_TIME_LIMIT_MS) {
      return { summary: runFuzzJob(scoped.model, scoped.hf, scoped.ledger, config, systemClock), plan: numRuns, costMs };
    }
    // The pilot's early tests draw small values (fast-check's bias), which can be cheaper than later ones, so the
    // sized plan gets the verifier's stage budget to finish in; the plan itself bounds the work.
    const plan = Math.min(numRuns, Math.max(MIN_HELD_RUNS, Math.floor(AUDIT_RULE_TIME_LIMIT_MS / costMs)));
    return { summary: runFuzzJob(scoped.model, scoped.hf, scoped.ledger, { ...config, numRuns: plan, timeLimitMs: patient ? KEEP_CHECKING_TIME_LIMIT_MS : VERIFY_TIME_LIMIT_MS }, systemClock), plan, costMs };
  }

  /**
   * The workbook a job on `full` runs on. A scoped copy costs a build (about
   * 0.5 s for 260,000 cells) and pays off only by sparing formulas outside
   * the scope that the job's inputs would make HyperFormula recalculate on
   * every run (600 lookups over the same table). When that outside work is
   * small next to the work inside the scope (consolidation totals that read
   * every row anyway), the job runs on `full` itself; the fuzz engine writes
   * every input back afterward.
   */
  private scopeFor(full: Workbook, keys: Iterable<CellKey>, inputs: readonly FuzzInput[]): ScopedWorkbook {
    const loaded = this.require();
    const starts = [...keys];
    if (loaded.scopable && full.hf === loaded.result.hf) {
      const work = this.dirtyWork(inputs, loaded.graph.closure(starts));
      if (work.outside <= OUTSIDE_WORK_SHARE * work.inside) {
        return { model: full.model, ledger: full.ledger, cells: loaded.graph.cells.size, partial: false, hf: full.hf, release: () => undefined };
      }
    }
    return scopeWorkbook(full, loaded.graph, starts, loaded.scopable);
  }

  /** The `dirtyWork` of a job on `scoped`: the work inside its scope, plus the work outside when it runs on the full workbook. */
  private scopeWork(inputs: readonly FuzzInput[], keys: Iterable<CellKey>, scoped: ScopedWorkbook): number {
    const work = this.dirtyWork(inputs, this.require().graph.closure([...keys]));
    return scoped.partial ? work.inside : work.inside + work.outside;
  }

  /** The `dirtyWork` of a job on the session's full instance: everything its inputs reach. */
  private fullWork(inputs: readonly FuzzInput[]): number {
    const work = this.dirtyWork(inputs, new Set());
    return work.inside + work.outside;
  }

  /**
   * What writing `inputs` makes HyperFormula recalculate, inside and outside
   * `scope`: every formula cell their dependents reach, weighted by the cells
   * it reads (plus 20 for evaluating it). Read from the session's instance.
   */
  private dirtyWork(inputs: readonly FuzzInput[], scope: Pick<ReadonlySet<CellKey>, "has">): { inside: number; outside: number } {
    const loaded = this.require();
    const { hf } = loaded.result;
    const seen = new Set<string>();
    const queue: (SimpleCellAddress | SimpleCellRange)[] = [];
    for (const input of inputs) {
      const at = loaded.graph.hfAddress(keyOfRef(input.ref));
      if (at !== undefined) queue.push(at);
    }
    let inside = 0;
    let outside = 0;
    for (let head = 0; head < queue.length; head++) {
      let dependents: (SimpleCellAddress | SimpleCellRange)[];
      try {
        dependents = hf.getCellDependents(queue[head]);
      } catch {
        continue;
      }
      for (const dependent of dependents) {
        const range = "start" in dependent;
        const id = range
          ? `${dependent.start.sheet}:${dependent.start.row}:${dependent.start.col}:${dependent.end.row}:${dependent.end.col}`
          : `${dependent.sheet}:${dependent.row}:${dependent.col}`;
        if (seen.has(id)) continue;
        seen.add(id);
        queue.push(dependent);
        if (range || dependent.sheet < 0) continue;
        const sheet = hf.getSheetName(dependent.sheet);
        if (sheet === undefined) continue;
        const key: CellKey = `${sheet}!${columnLetters(dependent.col)}${dependent.row + 1}`;
        const weight = 20 + loaded.graph.directCount(key);
        if (scope.has(key)) inside += weight;
        else outside += weight;
      }
    }
    return { inside, outside };
  }

  /**
   * An HF_Instance of `model` (the loaded workbook with verified fixes written
   * in) scoped to what `keys` read, built the way `loadWorkbook` builds one.
   */
  private instanceFor(model: WorkbookModel, keys: Iterable<CellKey>): ScopedWorkbook {
    const loaded = this.require();
    const scoped = scopeModel({ model, ledger: loaded.result.ledger }, loaded.graph, keys, loaded.scopable);
    const cachedOnly = new Set<CellKey>(
      scoped.ledger.filter((entry) => entry.label === "Unsupported" && entry.dependsOnUnsupported === undefined).map((entry) => keyOfRef(entry.ref)),
    );
    const hf = buildParityInstance(scoped.model, { cachedOnly });
    return { ...scoped, hf, release: () => hf.destroy() };
  }

  /** Evaluates a subject with one input changed, restoring the input. Used by rule inference. */
  private prober(hf: HfInstance, graph: WorkbookGraph): Probe {
    return (subject, input, value) => {
      const at = graph.hfAddress(input);
      const out = graph.hfAddress(subject);
      if (at === undefined || out === undefined) return undefined;
      const original = hf.getCellSerialized(at);
      try {
        hf.setCellContents(at, value);
        return toScalar(hf.getCellValue(out));
      } catch {
        return undefined;
      } finally {
        hf.setCellContents(at, original);
      }
    };
  }

  private describe(loaded: Loaded): Omit<LoadedPayload, "elapsedMs" | "links"> {
    const { model, ledger } = loaded.result;
    const widths = new Map(model.sheets.map((sheet) => [sheet.name, sheet.columnWidths ?? []]));
    const snapshot = buildSnapshot(model, ledger, loaded.inputs, widths);
    return { snapshot, scan: loaded.scan, rules: loaded.rules, coverage: loaded.coverage };
  }

  compile(rules: readonly RuleSpec[]): CompiledRule[] {
    const loaded = this.require();
    return rules.map((spec) => compileOne(spec, loaded.result.model, loaded.result.ledger, loaded.graph));
  }

  // ---------------------------------------------------------------------------
  // Audit
  // ---------------------------------------------------------------------------

  /**
   * One `runFuzzJob` call per rule, so progress and cancellation happen
   * between rules. Rules on the same subject cell share one input set, so
   * each rule's result equals what a single job over that subject's rules
   * would give (every rule is its own seeded `fc.check`), and the subject's
   * `verifyConfig` reproduces the same counterexamples.
   *
   * A rule the time limit stops after MIN_HELD_RUNS runs without a failure
   * holds for the runs it made (`planned` says how many were planned); below
   * that it is "interrupted", never a pass.
   */
  async runFuzz(seed: number, numRuns: number, specs: readonly RuleSpec[], hooks: RunHooks = {}): Promise<FuzzDonePayload> {
    if (this.dirty) this.rebase();
    const loaded = this.require();
    const { model, ledger, hf } = loaded.result;
    if (!isSafeSeed(seed)) throw new SessionError("INTERNAL", `The seed must be an integer, got ${String(seed)}.`);
    if (!Number.isSafeInteger(numRuns) || numRuns < 1 || numRuns > MAX_NUM_RUNS) {
      throw new SessionError("INTERNAL", `numRuns must be an integer from 1 to ${MAX_NUM_RUNS}, got ${String(numRuns)}.`);
    }
    const started = now();
    const jobId = `job-${++this.jobCounter}`;
    const mode = seed === DEMO_SEED ? "demo" : "explore";
    const base = { jobId, mode, seed, numRuns, timeLimitMs: AUDIT_RULE_TIME_LIMIT_MS } as const;
    // A new audit makes earlier verifications stale: their candidates belong to the previous run.
    this.audit = undefined;
    this.verified.clear();
    this.proposals.clear();
    this.failedPatchIds.clear();
    this.cut.clear();

    const outcomes = new Map<string, RuleOutcome>();
    const runnable: AuditedRule[] = [];
    for (const compiled of this.compile(specs)) {
      const ruleId = compiled.spec.id;
      if (!compiled.ok) {
        outcomes.set(ruleId, { kind: "skipped", ruleId, message: `The rule does not compile: ${compiled.error.message}` });
      } else if (compiled.subjectKey === undefined) {
        outcomes.set(ruleId, { kind: "skipped", ruleId, message: "The rule subject does not name one cell of the workbook." });
      } else {
        runnable.push({ ast: compiled.ast, subjectKey: compiled.subjectKey });
      }
    }

    const { inputs: inputsBySubject, scopes, ruleKeys } = this.subjectInputs(runnable);
    const toRun = runnable.filter(({ ast, subjectKey }) => {
      // A subject fed by a cell that is never evaluated: name that cell, not a missing input.
      const unsupported = unsupportedSubjectReason(subjectKey, loaded.trust);
      if (unsupported !== undefined) {
        outcomes.set(ast.id, { kind: "rejected", ruleId: ast.id, code: "UNSUPPORTED_PRECEDENT", message: unsupported });
        return false;
      }
      if ((inputsBySubject.get(subjectKey) ?? []).length > 0) return true;
      outcomes.set(ast.id, {
        kind: "skipped",
        ruleId: ast.id,
        message: `No input reaches ${subjectKey}: none of the numbers it depends on can be varied, so there is nothing to test.`,
      });
      return false;
    });
    const parityWarnings = parityWarningsFor(
      runnable.map((rule) => ({ id: rule.ast.id, subjectKey: rule.subjectKey })),
      loaded.trust,
    );

    const plannedRuns = numRuns * toRun.length;
    let runsCompleted = 0;
    let interrupted = false;
    let resolvedSeed: number = mode === "demo" ? DEMO_SEED : seed;
    const passedRuleIds: string[] = [];
    const failures: FuzzFailureReport[] = [];
    const ran: AuditedRule[] = [];
    const runsByRule = new Map<string, number>();
    const costs = new Map<CellKey, number>();

    // Each subject's rules run on a workbook scoped to what they read; same values, cheaper runs.
    const lastUse = new Map<CellKey, number>(toRun.map((rule, i) => [rule.subjectKey, i]));
    const open = new Map<CellKey, ScopedWorkbook>();
    try {
      for (const [index, rule] of toRun.entries()) {
        hooks.onProgress?.({ runsCompleted, numRuns: plannedRuns, rulesDone: index, ruleCount: toRun.length, nextRuleId: rule.ast.id });
        await hooks.yieldControl?.();
        if (hooks.isCancelled?.() === true) throw new SessionError("CANCELLED", `The audit was stopped after ${index} of ${toRun.length} rules.`);

        const subjectInputs = inputsBySubject.get(rule.subjectKey) ?? [];
        let scoped = open.get(rule.subjectKey);
        if (scoped === undefined) {
          scoped = this.scopeFor({ model, ledger, hf }, ruleKeys.get(rule.subjectKey) ?? [], subjectInputs);
          open.set(rule.subjectKey, scoped);
        }
        const config: FuzzJobConfig = { ...base, inputs: subjectInputs, rules: [rule.ast] };
        const run = this.runRule(scoped, config, () => this.scopeWork(subjectInputs, ruleKeys.get(rule.subjectKey) ?? [], scoped), hooks.patient);
        const summary = run.summary;
        if (run.costMs !== undefined) costs.set(rule.subjectKey, Math.max(costs.get(rule.subjectKey) ?? 0, run.costMs));
        if (!isFuzzPreError(summary) && run.plan < numRuns && summary.passedRuleIds.includes(rule.ast.id)) {
          // A plan sized to the rule's cost that completed: it holds for exactly those runs.
          passedRuleIds.push(rule.ast.id);
          ran.push(rule);
          resolvedSeed = summary.seed;
          runsCompleted += summary.runsCompleted;
          runsByRule.set(rule.ast.id, summary.runsCompleted);
          outcomes.set(rule.ast.id, { kind: "passed", ruleId: rule.ast.id, runsCompleted: summary.runsCompleted, planned: numRuns, ...(run.costMs === undefined ? {} : { costMs: run.costMs }) });
          if (lastUse.get(rule.subjectKey) === index) {
            scoped.release();
            open.delete(rule.subjectKey);
          }
          continue;
        }
        if (lastUse.get(rule.subjectKey) === index) {
          scoped.release();
          open.delete(rule.subjectKey);
        }
        if (isFuzzPreError(summary)) {
          outcomes.set(rule.ast.id, { kind: "rejected", ruleId: rule.ast.id, code: summary.code, message: summary.message });
          continue;
        }
        ran.push(rule);
        resolvedSeed = summary.seed;
        runsCompleted += summary.runsCompleted;
        runsByRule.set(rule.ast.id, summary.runsCompleted);
        const failure = summary.failures[0];
        if (failure !== undefined) {
          if (summary.interrupted) interrupted = true;
          failures.push(failure);
          outcomes.set(rule.ast.id, {
            kind: "failed",
            ruleId: rule.ast.id,
            runsCompleted: summary.runsCompleted,
            shrinkInterrupted: summary.interrupted,
            failure,
          });
        } else if (summary.passedRuleIds.includes(rule.ast.id)) {
          passedRuleIds.push(rule.ast.id);
          outcomes.set(rule.ast.id, { kind: "passed", ruleId: rule.ast.id, runsCompleted: summary.runsCompleted });
        } else if (summary.runsCompleted >= MIN_HELD_RUNS) {
          // Stopped by the time limit after enough runs: it holds for exactly the runs it made.
          passedRuleIds.push(rule.ast.id);
          outcomes.set(rule.ast.id, {
            kind: "passed",
            ruleId: rule.ast.id,
            runsCompleted: summary.runsCompleted,
            planned: numRuns,
            ...(run.costMs === undefined ? {} : { costMs: run.costMs }),
          });
        } else {
          interrupted = true;
          outcomes.set(rule.ast.id, { kind: "interrupted", ruleId: rule.ast.id, runsCompleted: summary.runsCompleted });
        }
      }
    } finally {
      for (const scoped of open.values()) scoped.release();
    }
    hooks.onProgress?.({ runsCompleted, numRuns: plannedRuns, rulesDone: toRun.length, ruleCount: toRun.length });

    const summary: FuzzJobSummary = { jobId, seed: resolvedSeed, runsCompleted, interrupted, passedRuleIds, failures };
    const auditBase = { ...base, seed: resolvedSeed };

    // Failing examples the analyst can read: inputs that do not matter go back to the file's values.
    const examples = new Map<CellKey, FuzzAssignment>();
    for (const rule of ran) {
      const outcome = outcomes.get(rule.ast.id);
      if (outcome?.kind !== "failed") continue;
      const example = this.example(rule, outcome.failure, inputsBySubject.get(rule.subjectKey) ?? [], auditBase);
      if (example !== undefined) outcomes.set(rule.ast.id, { ...outcome, example });
      if (!examples.has(rule.subjectKey)) examples.set(rule.subjectKey, example?.assignment ?? outcome.failure.counterexample);
    }

    // One job per subject: its inputs, every audited rule on it, and as many runs as fit one rule's budget at the
    // cost the audit measured (never fewer than the runs that found its failures), for verification and re-checks.
    const jobs = new Map<CellKey, FuzzJobConfig>();
    for (const rule of ran) {
      if (jobs.has(rule.subjectKey)) continue;
      const own = ran.filter((candidate) => candidate.subjectKey === rule.subjectKey);
      const reached = Math.max(0, ...own.map((candidate) => (outcomes.get(candidate.ast.id)?.kind === "failed" ? (runsByRule.get(candidate.ast.id) ?? 0) : 0)));
      jobs.set(rule.subjectKey, {
        ...auditBase,
        numRuns: Math.min(numRuns, Math.max(reached, sizedRuns(numRuns, costs.get(rule.subjectKey)))),
        inputs: inputsBySubject.get(rule.subjectKey) ?? [],
        rules: own.map((candidate) => candidate.ast),
      });
    }
    const subjectOf = new Map(ran.map((rule) => [rule.ast.id, rule.subjectKey]));
    const failuresBySubject = new Map<CellKey, FuzzFailureReport[]>();
    for (const failure of failures) {
      const subjectKey = subjectOf.get(failure.ruleId);
      if (subjectKey !== undefined) failuresBySubject.set(subjectKey, [...(failuresBySubject.get(subjectKey) ?? []), failure]);
    }

    this.audit = {
      jobId,
      base: auditBase,
      ran,
      inputsBySubject,
      ruleKeys,
      outcomes: new Map([...outcomes].map(([ruleId, outcome]) => [ruleId, outcome.kind])),
      runsByRule,
      examples,
      parityWarnings,
      costs,
      failures: failuresBySubject,
      jobs,
    };
    const candidates = this.candidates(ran, failuresBySubject, jobs, auditBase, examples);
    const ranSubjects = new Set(toRun.map((rule) => rule.subjectKey));
    return {
      summary,
      outcomes: specs.map((spec) => outcomes.get(spec.id) ?? { kind: "skipped", ruleId: spec.id, message: "Not run." }),
      candidates,
      parityWarnings,
      scopes: scopes.filter((scope) => ranSubjects.has(scope.subjectKey)),
      numRuns,
      timeLimitMs: AUDIT_RULE_TIME_LIMIT_MS,
      engines: ENGINE_VERSIONS,
      editCount: this.edits.size,
      elapsedMs: Math.round(now() - started),
    };
  }

  /**
   * The failure as the analyst should read it. For "never decreases": with every
   * other input at the file's value, the largest drop across the input's range,
   * narrowed to the step where it happens (just below and just above a
   * threshold). Otherwise the counterexample with each input put back to the
   * file's value wherever the rule still fails without the test value.
   */
  private example(rule: AuditedRule, failure: FuzzFailureReport, inputs: readonly FuzzInput[], base: Omit<FuzzJobConfig, "inputs" | "rules">): FailureExample | undefined {
    const loaded = this.require();
    const { model, hf, ledger } = loaded.result;
    const checker = assignmentChecker(model, hf, ledger, { ...base, inputs, rules: [rule.ast] });
    if (isFuzzPreError(checker)) return undefined;
    const own = new Map<CellKey, number>();
    for (const input of inputs) {
      const cached = loaded.graph.cells.get(keyOfRef(input.ref))?.cached;
      if (typeof cached === "number") own.set(keyOfRef(input.ref), cached);
    }
    const read = (key: CellKey): CellScalar => {
      const address = loaded.graph.hfAddress(key);
      return address === undefined ? null : toScalar(hf.getCellValue(address));
    };
    const observe = (assignment: FuzzAssignment): Record<CellKey, CellScalar> => {
      checker.write(assignment);
      const observed: Record<CellKey, CellScalar> = {};
      for (const key of [...failure.precedents, rule.subjectKey]) observed[key] = read(key);
      return observed;
    };
    const changedOf = (assignment: FuzzAssignment): CellKey[] =>
      (Object.keys(assignment) as CellKey[]).filter((key) => own.get(key) !== assignment[key]);
    try {
      const assertion = rule.ast.assertion;
      if (assertion.kind === "monotonic") {
        const inputKey = loaded.graph.operandKey(assertion.input);
        const domain = inputs.find((input) => keyOfRef(input.ref) === inputKey)?.domain;
        if (inputKey === undefined || domain === undefined || rule.ast.trigger !== undefined) return undefined;
        const baseline: Record<CellKey, number> = {};
        for (const [key, value] of own) baseline[key] = value;
        const at = (x: number): number | undefined => {
          checker.write({ ...baseline, [inputKey]: x });
          const value = read(rule.subjectKey);
          return typeof value === "number" ? value : value === null ? 0 : undefined;
        };
        const lo = domain.kind === "cents" ? domain.minCents / 100 : domain.min;
        const hi = domain.kind === "cents" ? domain.maxCents / 100 : domain.max;
        const step = domain.kind === "integer" ? 1 : domain.kind === "cents" ? 0.01 : Math.max((hi - lo) / 1e6, 1e-9);
        const snap = (x: number): number => (domain.kind === "integer" ? Math.round(x) : domain.kind === "cents" ? Math.round(x * 100) / 100 : x);
        let best: { a: number; b: number; drop: number } | undefined;
        const points = 256;
        let previousX = snap(lo);
        let previousY = at(previousX);
        for (let i = 1; i <= points; i++) {
          const x = snap(lo + ((hi - lo) * i) / points);
          if (x === previousX) continue;
          const y = at(x);
          if (previousY !== undefined && y !== undefined && y < previousY && !withinTolerance(previousY, y)) {
            const drop = previousY - y;
            if (best === undefined || drop > best.drop) best = { a: previousX, b: x, drop };
          }
          previousX = x;
          previousY = y;
        }
        if (best !== undefined) {
          let { a, b } = best;
          let fa = at(a) ?? 0;
          for (let i = 0; i < 64 && b - a > step * 1.5; i++) {
            const mid = snap((a + b) / 2);
            if (mid <= a || mid >= b) break;
            const fm = at(mid) ?? fa;
            if (fm < fa && !withinTolerance(fa, fm)) b = mid;
            else {
              a = mid;
              fa = fm;
            }
          }
          const before = at(a) ?? 0;
          const after = at(b) ?? 0;
          const assignment: FuzzAssignment = { ...baseline, [inputKey]: a };
          return {
            assignment,
            changed: changedOf(assignment),
            observed: observe(assignment),
            monotonicPair: { input: inputKey, inputBefore: a, inputAfter: b, subject: rule.subjectKey, subjectBefore: before, subjectAfter: after },
          };
        }
        return undefined;
      }
      const fails = (assignment: FuzzAssignment): boolean => {
        checker.write(assignment);
        return !checker.allRulesPass();
      };
      let current: FuzzAssignment = { ...failure.counterexample };
      if (!fails(current)) return undefined;
      for (const key of Object.keys(current) as CellKey[]) {
        const value = own.get(key);
        if (value === undefined || current[key] === value) continue;
        const candidate = { ...current, [key]: value };
        if (fails(candidate)) current = candidate;
      }
      return { assignment: current, changed: changedOf(current), observed: observe(current) };
    } finally {
      checker.restore();
    }
  }

  // ---------------------------------------------------------------------------
  // Patch candidates
  // ---------------------------------------------------------------------------

  /**
   * One proposal per fix. Each failing subject gets a guard on its own
   * formula; when its error starts in a cell it reads, on that cell instead.
   * The guard is then written into every copy of the target's formula in its
   * family, and failing subjects whose fix is the same guard in the same
   * family share one candidate. Candidates come upstream first, so "Verify
   * all" proves a fix before the fixes that depend on it.
   */
  private candidates(
    ran: readonly AuditedRule[],
    failuresBySubject: ReadonlyMap<CellKey, readonly FuzzFailureReport[]>,
    jobs: ReadonlyMap<CellKey, FuzzJobConfig>,
    base: Omit<FuzzJobConfig, "inputs" | "rules">,
    examples: ReadonlyMap<CellKey, FuzzAssignment>,
  ): PatchCandidate[] {
    const loaded = this.require();
    const rules = ran.map((rule) => rule.ast);
    const found: FoundFix[] = [];
    const unfixed: PatchCandidate[] = [];
    for (const [subjectKey, group] of failuresBySubject) {
      const job = jobs.get(subjectKey);
      if (job === undefined || group.length === 0) continue;
      const ruleIds = group.map((failure) => failure.ruleId);
      const example = examples.get(subjectKey) ?? group[0].counterexample;
      // The session's own instance: no rebuild per candidate; the synthesizer restores every input it writes.
      const fix = this.fixFor(loaded.result, subjectKey, group, rules, job, example, base.jobId);
      if ("reason" in fix) {
        const { range, cells, runs } = loaded.families.familyOf(subjectKey);
        unfixed.push({ subjectKey, subjects: [subjectKey], ruleIds, reason: fix.reason, family: { range, cells, blocks: runs.length }, verifyConfig: job });
        continue;
      }
      found.push({ ...fix, subjectKey, ruleIds, job, failures: group, example });
    }
    const proposed = this.propose(found, new Set<CellKey>());
    return [...proposed.candidates, ...unfixed, ...proposed.unfixed];
  }

  /**
   * A guard for `failures` of `subjectKey` on `workbook` (the session's own,
   * or a scoped copy with verified fixes written in): on the subject's own
   * formula, or, when its error arrives from a cell it reads (an #N/A from a
   * lookup two cells up, a #DIV/0! in a subtotal), on the cell where the
   * error starts.
   */
  private fixFor(
    workbook: Workbook,
    subjectKey: CellKey,
    failures: readonly FuzzFailureReport[],
    rules: readonly EarsRuleAst[],
    job: FuzzJobConfig,
    example: FuzzAssignment,
    idPrefix: string,
  ): { readonly single: PatchProposal; readonly upstream?: CellKey; readonly originRule?: EarsRuleAst } | { readonly reason: string } {
    const ruleIds = [...new Set(failures.map((failure) => failure.ruleId))];
    const synthesis = synthesizePatch(workbook.model, workbook.ledger, failures, rules, undefined, { hf: workbook.hf });
    if ("patch" in synthesis) return { single: synthesis.patch };
    if (!isUpstreamReason(synthesis.reason) && !this.isErrorAt(subjectKey, example, job, workbook)) return { reason: synthesis.reason };
    const origin = this.originOf(subjectKey, example, job, workbook);
    if (origin === undefined || origin === subjectKey) return { reason: synthesis.reason };
    const moved = this.synthesizeAt(origin, failures[0], example, job, workbook);
    if (moved === undefined) return { reason: synthesis.reason };
    return {
      single: {
        ...moved.patch,
        patchId: `patch:${idPrefix}:${origin}:${ruleIds.join("+")}`,
        ruleId: ruleIds[0],
        rationale: `The error in ${subjectKey} starts in ${origin}, which it reads. ${moved.patch.rationale}`,
      },
      upstream: origin,
      originRule: moved.rule,
    };
  }

  /**
   * Registers proposals for `found` fixes and returns their candidates:
   * fixes with the same guard in the same formula family share one
   * candidate, each written into every copy of its target's formula, ordered
   * upstream first. A fix whose target `written` already holds (another
   * proposal or a verified fix rewrites it) is returned in `unfixed`.
   */
  private propose(
    found: readonly FoundFix[],
    written: Set<CellKey>,
    extra: { readonly followUpOf?: string; readonly prerequisiteOf?: string } = {},
  ): { candidates: PatchCandidate[]; unfixed: PatchCandidate[] } {
    const loaded = this.require();
    interface Group {
      readonly single: PatchProposal;
      readonly targetKey: CellKey;
      readonly upstream?: CellKey;
      readonly fixes: FoundFix[];
    }
    const groups = new Map<string, Group>();
    for (const fix of found) {
      const targetKey = keyOfRef(fix.single.target);
      const shape = relativeFormula(fix.single.afterFormula, fix.single.target.row, fix.single.target.col);
      const id = `${loaded.families.familyOf(targetKey).range}\u0000${shape}`;
      const existing = groups.get(id);
      if (existing === undefined) groups.set(id, { single: fix.single, targetKey, ...(fix.upstream === undefined ? {} : { upstream: fix.upstream }), fixes: [fix] });
      else existing.fixes.push(fix);
    }

    // Upstream first: a group whose target another group's target reads comes before it.
    const ordered = [...groups.values()];
    const closures = new Map(ordered.map((group) => [group, loaded.graph.closure([group.targetKey])]));
    ordered.sort((a, b) => {
      if (closures.get(b)?.has(a.targetKey) === true && a.targetKey !== b.targetKey) return -1;
      if (closures.get(a)?.has(b.targetKey) === true && a.targetKey !== b.targetKey) return 1;
      return 0;
    });

    const candidates: PatchCandidate[] = [];
    const unfixed: PatchCandidate[] = [];
    for (const group of ordered) {
      const family = loaded.families.familyOf(group.targetKey);
      const span = { range: family.range, cells: family.cells, blocks: family.runs.length };
      const subjects = group.fixes.map((fix) => fix.subjectKey);
      const ruleIds = [...new Set(group.fixes.flatMap((fix) => fix.ruleIds))];
      if (written.has(group.targetKey)) {
        unfixed.push({
          subjectKey: subjects[0],
          subjects,
          ruleIds,
          reason: `The cell this fix would change, ${group.targetKey}, is already rewritten by another fix in this list. Verify that fix first, then run the audit again.`,
          family: span,
          verifyConfig: group.fixes[0].job,
        });
        continue;
      }
      const patch = familyPatch(loaded.families, { ...group.single, patchId: `${group.single.patchId}${subjects.length > 1 ? `+${subjects.length - 1}` : ""}` }, written);
      for (const key of patchCells(patch)) written.add(key);
      const [first] = group.fixes;
      // A guard in a cell the failing cells read is proven against that cell's own "no errors" rule: a failing
      // cell may have another cause of its own (an average of ratios over the guarded payment), which the re-test
      // after this fix verifies turns into a follow-up fix instead of failing this one.
      const own = group.fixes.find((fix) => fix.subjectKey === group.targetKey);
      const originRule = own === undefined ? first.originRule : undefined;
      const lead = own ?? first;
      const primary = originRule === undefined ? lead.job : { ...first.job, rules: [originRule] };
      const primarySubject = originRule === undefined ? lead.subjectKey : group.targetKey;
      const failures =
        originRule === undefined
          ? lead.failures
          : (first.originFailures ?? first.failures.slice(0, 1).map((failure) => ({ ...failure, ruleId: originRule.id, counterexample: first.example })));
      const extras = (originRule === undefined ? group.fixes.filter((fix) => fix !== lead) : group.fixes).map((fix) => ({ subject: fix.subjectKey, config: fix.job }));
      const examples = new Map(group.fixes.map((fix) => [fix.subjectKey, fix.example]));
      if (originRule !== undefined) examples.set(primarySubject, first.example);
      const siblings = patch.siblings === undefined ? [] : this.siblingChecks(patch, { subjects: [primarySubject, ...subjects], targetKey: group.targetKey, primarySubject }, primary);
      this.proposals.set(patch.patchId, { patch, primary, primarySubject, extras, siblings, subjects, failures, examples });
      const hasFamily = patch.siblings !== undefined;
      if (hasFamily) {
        // The target alone, in case a copy elsewhere in the family cannot take the guard.
        this.proposals.set(group.single.patchId, { patch: group.single, primary, primarySubject, extras, siblings: [], subjects, failures, examples });
      }
      candidates.push({
        subjectKey: subjects[0],
        subjects,
        ruleIds,
        patch,
        ...(hasFamily ? { singlePatch: group.single } : {}),
        family: span,
        ...(group.upstream === undefined ? {} : { upstream: group.upstream }),
        ...(extra.followUpOf === undefined ? {} : { followUpOf: extra.followUpOf }),
        ...(extra.prerequisiteOf === undefined ? {} : { prerequisiteOf: extra.prerequisiteOf }),
        verifyConfig: primary,
      });
    }
    return { candidates, unfixed };
  }

  /**
   * Whether `key` shows an error under `assignment` on `workbook` (restored afterward). Scoped copies keep
   * every sheet in workbook order, so the graph's HF addresses hold in them too.
   */
  private isErrorAt(key: CellKey, assignment: FuzzAssignment, config: FuzzJobConfig, workbook: Workbook = this.require().result): boolean {
    const loaded = this.require();
    const { model, hf, ledger } = workbook;
    const address = loaded.graph.hfAddress(key);
    if (address === undefined) return false;
    const checker = assignmentChecker(model, hf, ledger, { ...config, rules: [] });
    if (isFuzzPreError(checker)) return false;
    try {
      checker.write(assignment);
      const value = toScalar(hf.getCellValue(address));
      return typeof value === "object" && value !== null;
    } finally {
      checker.restore();
    }
  }

  /**
   * The cell the failing subject's error starts in, under `assignment`: the
   * nearest formula cell among its precedents that is an error while no cell
   * it reads is one.
   */
  private originOf(subjectKey: CellKey, assignment: FuzzAssignment, config: FuzzJobConfig, workbook: Workbook = this.require().result): CellKey | undefined {
    const loaded = this.require();
    const { model, hf, ledger } = workbook;
    const checker = assignmentChecker(model, hf, ledger, { ...config, rules: [] });
    if (isFuzzPreError(checker)) return undefined;
    const isError = (key: CellKey): boolean => {
      const address = loaded.graph.hfAddress(key);
      if (address === undefined) return false;
      const value = toScalar(hf.getCellValue(address));
      return typeof value === "object" && value !== null;
    };
    try {
      checker.write(assignment);
      // Breadth-first order is nearest first.
      for (const key of loaded.graph.closure([subjectKey])) {
        const cell = loaded.graph.cells.get(key);
        if (cell?.formula === undefined || !isError(key)) continue;
        if (loaded.graph.direct(key).some((precedent) => isError(precedent))) continue;
        return key;
      }
      return undefined;
    } finally {
      checker.restore();
    }
  }

  /**
   * A guard on `origin` for the failure's example: the synthesizer run on a "no errors" rule there, which
   * is returned too: it is what the guard is proven against (the failing cell may have more causes).
   */
  private synthesizeAt(
    origin: CellKey,
    failure: FuzzFailureReport,
    assignment: FuzzAssignment,
    base: Pick<FuzzJobConfig, "jobId">,
    workbook: Workbook = this.require().result,
  ): { readonly patch: PatchProposal; readonly rule: EarsRuleAst } | undefined {
    const loaded = this.require();
    const { model, ledger, hf } = workbook;
    const cell = loaded.graph.cells.get(origin);
    if (cell === undefined) return undefined;
    const rule = compileOne({ id: `${failure.ruleId}~origin`, text: `THE ${cellOperandText(cell.ref.sheet, cell.ref.address)} SHALL have no errors`, origin: "analyst" }, model, ledger, loaded.graph);
    if (!rule.ok) return undefined;
    const synthetic: FuzzFailureReport = { ...failure, jobId: base.jobId, ruleId: rule.ast.id, counterexample: assignment };
    const result = synthesizePatch(model, ledger, [synthetic], [rule.ast], undefined, { hf });
    return "patch" in result ? { patch: result.patch, rule: rule.ast } : undefined;
  }

  /** Restated rules for the first and last copy of a family fix and a few seeded picks between. */
  private siblingChecks(
    patch: PatchProposal,
    group: { readonly subjects: readonly CellKey[]; readonly targetKey: CellKey; readonly primarySubject: CellKey },
    primary: FuzzJobConfig,
  ): { cell: CellKey; config: FuzzJobConfig }[] {
    const siblings = (patch.siblings ?? []).filter((sibling) => !group.subjects.includes(keyOfRef(sibling.target)));
    if (siblings.length === 0) return [];
    const checks: { cell: CellKey; config: FuzzJobConfig }[] = [];
    const subjectKey = group.primarySubject;
    for (const index of sampleIndexes(patch.patchId, siblings.length, SIBLING_SAMPLES)) {
      const sibling = siblings[index];
      const member = keyOfRef(sibling.target);
      const restated = primary.rules
        .map((ast, i) => restate(ast, subjectKey, sibling.target, `${ast.id}@${member}#${i}`))
        .filter((ast): ast is EarsRuleAst => ast !== undefined);
      if (restated.length === 0) continue;
      const inputs = this.inputsFor(new Set([member]));
      if (inputs.length === 0) continue;
      checks.push({ cell: member, config: { ...primary, jobId: `${primary.jobId}@${member}`, numRuns: Math.min(primary.numRuns, SIBLING_RUNS), inputs, rules: restated } });
    }
    return checks;
  }

  // ---------------------------------------------------------------------------
  // Verification
  // ---------------------------------------------------------------------------

  /**
   * Fix_Property and Preservation_Property for one patch. A proposal of the
   * last audit is verified with every failing cell it covers (each with its
   * own inputs), sampled copies of a family fix, and on the workbook scoped
   * to what those jobs and the patched cells read. Fixes verified earlier in
   * this audit are applied first, so a fix that depends on another is proven
   * with it in place. Any other patch is verified on the full workbook.
   *
   * A second cause in the same formula (`LN(A1/B1)` once `B1=0` is guarded:
   * `A1=0` still breaks it) refines the fix: the guards for every cause found
   * so far are synthesized together on the original formula and verified
   * again, at most MAX_REFINEMENTS times (`refinedFrom` in the result).
   *
   * Once a fix verifies, every failing cell of the audit it can change is
   * tested again with all verified fixes in place (`retestOpen`): rules that
   * hold now count as fixed, and a cell that still breaks gets a follow-up
   * proposal for the cause that remains (`followUps`), proven next.
   */
  async verify(patch: PatchProposal, config: FuzzJobConfig, hooks: StageHooks = {}, refinements = 0): Promise<VerifiedPayload> {
    const loaded = this.require();
    const started = now();
    const proposal = this.proposals.get(patch.patchId);
    const known = proposal !== undefined && samePatch(proposal.patch, patch) ? proposal : undefined;
    const cells = new Set(patchCells(patch));
    const overlapping = [...this.verified.values()].filter((entry) => patchCells(entry.patch).some((key) => cells.has(key)));
    const stacked = [...this.verified.values()].filter((entry) => !overlapping.includes(entry)).map((entry) => entry.patch);
    const stackedModel = applyPatches(loaded.result.model, stacked);
    const options = {
      timeLimitMs: stageLimitMs(hooks),
      minFreshRuns: VERIFY_NUM_RUNS,
      ...(hooks.isCancelled === undefined ? {} : { isCancelled: hooks.isCancelled }),
      ...(hooks.yieldControl === undefined ? {} : { yieldControl: hooks.yieldControl }),
      ...(hooks.onStage === undefined ? {} : { onStage: hooks.onStage }),
    };
    let receipt: VerificationReceipt | PatchVerifyError;
    let waiting: readonly CellKey[] = [];
    if (known !== undefined && (patch.siblings !== undefined || known.extras.length > 0)) {
      const outcome = await this.verifyParts(known, stackedModel, hooks);
      receipt = outcome.receipt;
      waiting = outcome.waiting;
    } else if (known !== undefined) {
      // Fixes verified earlier are already written into `stackedModel`; the scope keeps the ones its cells read.
      const keys: CellKey[] = [...cells, ...this.jobKeys(known.primary)];
      const model = scopeModel({ model: stackedModel, ledger: loaded.result.ledger }, loaded.graph, keys, loaded.scopable).model;
      receipt = await verifyPatch(model, patch, patientJob(known.primary, hooks), systemClock, options);
    } else {
      receipt = await verifyPatch(stackedModel, patch, patientJob(config, hooks), systemClock, options);
    }
    if (isPatchVerifyError(receipt)) {
      throw new SessionError(receipt.code === "ENGINE_FAILED" ? "ENGINE_FAILED" : "PATCH_NOT_VERIFIED", receipt.message, receipt.code);
    }

    let prerequisites: VerifiedPrerequisite[] = [];
    let carried: { followUps: PatchCandidate[]; rechecked: RecheckedFix[] } = { followUps: [], rechecked: [] };
    if (!receipt.passed && known !== undefined && refinements < MAX_REFINEMENTS) {
      // A second cause in the same formula: one fix with a guard for each cause.
      const refined = this.refine(known, receipt, stackedModel, new Set(stacked.flatMap(patchCells)));
      if (refined?.patch !== undefined) {
        hooks.onStage?.("Adding a guard for the second cause the tests found", 0, 1);
        const again = await this.verify(refined.patch, refined.verifyConfig, hooks, refinements + 1);
        if (!again.receipt.passed) this.failedPatchIds.add(patch.patchId);
        return { ...again, refinedFrom: again.refinedFrom ?? patch.patchId, refined: again.refined ?? refined, elapsedMs: Math.round(now() - started) };
      }
      // A second cause that starts in a cell the formula reads: guard that cell first, then verify this fix again.
      const first = this.prerequisiteFor(known, patch, receipt, stackedModel);
      if (first?.patch !== undefined) {
        hooks.onStage?.(`Guarding ${keyOfRef(first.patch.target)} first: the error also starts there`, 0, 1);
        const upstream = await this.verify(first.patch, first.verifyConfig, hooks, refinements + 1);
        prerequisites = [...(upstream.prerequisites ?? []), prerequisiteOf(first, upstream)];
        carried = { followUps: [...(upstream.followUps ?? [])], rechecked: [...(upstream.rechecked ?? [])] };
        if (upstream.receipt.passed) {
          hooks.onStage?.(`Verifying the fix for ${known.primarySubject} again with that guard in place`, 0, 1);
          const again = await this.verify(patch, config, hooks, refinements + 1);
          return {
            ...again,
            prerequisites: [...prerequisites, ...(again.prerequisites ?? [])],
            ...mergedLists(carried, again),
            elapsedMs: Math.round(now() - started),
          };
        }
      }
    }
    // A failed proposal no longer holds other cells back; one that verifies later (other fixes in place) counts again.
    if (known !== undefined) {
      if (receipt.passed) this.failedPatchIds.delete(patch.patchId);
      else this.failedPatchIds.add(patch.patchId);
    }

    let replaced: string[] = [];
    let followUps: PatchCandidate[] = [];
    let stillBroken: CellKey[] = [];
    let tested: CellKey[] = [];
    let cutShort: CellKey[] = [];
    let rechecked: RecheckedFix[] = [];
    if (receipt.passed) {
      replaced = overlapping.map((entry) => entry.patch.patchId);
      for (const id of replaced) this.verified.delete(id);
      this.verified.set(patch.patchId, { patch, receipt });
      const retest = await this.retestOpen(patch, hooks);
      if (retest.coveredRuleIds.length > 0) {
        receipt = { ...receipt, ruleIdsChecked: [...new Set([...receipt.ruleIdsChecked, ...retest.coveredRuleIds])] };
      }
      followUps = retest.followUps;
      // A cell with a follow-up fix still breaks with this fix alone.
      stillBroken = [...retest.stillBroken, ...followUps.flatMap((candidate) => candidate.subjects)];
      tested = retest.tested;
      cutShort = retest.cutShort;
    } else if (known !== undefined) {
      // Cells that verified fixes left waiting on this proposal are tested now, without it.
      const outcome = await this.recheckWaiting(hooks);
      rechecked = outcome.rechecked;
      followUps = outcome.followUps;
    }
    const brokenOrWaiting = new Set([...stillBroken, ...waiting]);
    const proven = new Set(receipt.ruleIdsChecked);
    const notFixed = new Set([...brokenOrWaiting, ...cutShort]);
    const subjects = (known?.subjects ?? [keyOfRef(patch.target)]).filter((subject) => !notFixed.has(subject) || this.ruleIdsOf(subject).every((id) => proven.has(id)));
    const fixedValues = receipt.passed ? this.fixedValues(patch, stacked, subjects, known?.examples) : {};
    const fixedValue = fixedValues[subjects[0]];
    const ownSubjects = new Set(known?.subjects ?? []);
    const uncovered = [...brokenOrWaiting].filter((subject) => ownSubjects.has(subject) && !this.ruleIdsOf(subject).every((id) => proven.has(id)));
    if (receipt.passed) {
      const waitingSet = new Set(waiting);
      const open = uncovered.filter((subject) => !waitingSet.has(subject));
      this.verified.set(patch.patchId, { patch, receipt, ...(waiting.length > 0 ? { waiting } : {}), ...(open.length > 0 ? { uncovered: open } : {}) });
      // Fixes verified earlier that were waiting on this one: their lists change with what was just tested.
      rechecked = this.settleWaiting(new Set(tested), new Set(stillBroken), patch.patchId);
    }
    return {
      patchId: patch.patchId,
      receipt,
      preservationRuns: VERIFY_NUM_RUNS,
      ...(fixedValue === undefined ? {} : { fixedValue }),
      ...(Object.keys(fixedValues).length === 0 ? {} : { fixedValues }),
      ...(replaced.length === 0 ? {} : { replacedPatchIds: replaced }),
      ...(receipt.passed && uncovered.length > 0 ? { uncoveredSubjects: uncovered } : {}),
      ...(receipt.passed && waiting.length > 0 ? { waitingSubjects: [...waiting] } : {}),
      ...mergedLists(carried, { followUps, rechecked }),
      ...(prerequisites.length > 0 ? { prerequisites } : {}),
      ...(this.cut.size === 0 ? {} : { cutShort: this.cutShort() }),
      elapsedMs: Math.round(now() - started),
    };
  }

  /** Every failing cell whose re-test stopped early and no verified fix proves meanwhile, as the UI lists them. */
  private cutShort(): CutShort[] {
    const planned = this.audit?.base.numRuns ?? MAX_NUM_RUNS;
    const proven = new Set([...this.verified.values()].flatMap((entry) => entry.receipt.ruleIdsChecked));
    return [...this.cut]
      .filter(([subject]) => !this.ruleIdsOf(subject).every((id) => proven.has(id)))
      .map(([subject, { runsCompleted, needed, stopped }]) => ({ subject, runsCompleted, planned, needed, stopped }));
  }

  /**
   * "Keep checking": every re-test that stopped early goes on where it
   * stopped, without the time limit, until MIN_HELD_RUNS tests held or one
   * fails. The fix it ran for takes the rules that hold now into its
   * receipt, as in `verify`; a cell that breaks after all gets its follow-up
   * proposal. Stop keeps the tests made so far.
   */
  async keepChecking(hooks: StageHooks = {}): Promise<CheckedMorePayload> {
    this.require();
    const started = now();
    const patient: StageHooks = { ...hooks, patient: true };
    const rechecked = new Map<string, RecheckedFix>();
    const followUps: PatchCandidate[] = [];
    const subjectsOf = new Map<string, Set<CellKey>>();
    for (const [subject, { patchId }] of this.cut) subjectsOf.set(patchId, (subjectsOf.get(patchId) ?? new Set()).add(subject));
    for (const [patchId, subjects] of subjectsOf) {
      const entry = this.verified.get(patchId);
      // Its fix was replaced: verifying the new one tested these cells again.
      if (entry === undefined) {
        for (const subject of subjects) this.cut.delete(subject);
        continue;
      }
      const retest = await this.retestOpen(entry.patch, patient, subjects);
      if (hooks.isCancelled?.() === true) break;
      // A cell that waits on another open fix now is tested again once that one verifies.
      const tested = new Set(retest.tested);
      for (const subject of subjects) if (!tested.has(subject)) this.cut.delete(subject);
      const receipt = { ...entry.receipt, ruleIdsChecked: [...new Set([...entry.receipt.ruleIdsChecked, ...retest.coveredRuleIds])] };
      const open = new Set([...retest.stillBroken, ...retest.followUps.flatMap((candidate) => candidate.subjects)]);
      const own = new Set(this.proposals.get(patchId)?.subjects ?? []);
      const proven = new Set(receipt.ruleIdsChecked);
      const uncovered = [...new Set([...(entry.uncovered ?? []), ...[...open].filter((subject) => own.has(subject))])].filter(
        (subject) => !this.ruleIdsOf(subject).every((id) => proven.has(id)),
      );
      const waiting = entry.waiting ?? [];
      this.verified.set(patchId, { patch: entry.patch, receipt, ...(waiting.length > 0 ? { waiting } : {}), ...(uncovered.length > 0 ? { uncovered } : {}) });
      rechecked.set(patchId, { patchId, receipt, uncoveredSubjects: [...uncovered, ...waiting], waitingSubjects: waiting });
      for (const fix of this.settleWaiting(tested, open, patchId)) rechecked.set(fix.patchId, fix);
      followUps.push(...retest.followUps);
    }
    return { rechecked: [...rechecked.values()], followUps, cutShort: this.cutShort(), elapsedMs: Math.round(now() - started) };
  }

  /**
   * When a fix fails because the error that remains starts in a cell the
   * fixed formula reads (a lookup's #N/A under an LN guard), the guard for
   * that cell, proven against its own "no errors" rule, with the failing
   * cell as an extra. `undefined` when the error starts in the fixed cell,
   * a verified fix or another open proposal already rewrites that cell, or
   * no guard fits it there.
   */
  private prerequisiteFor(known: Proposal, patch: PatchProposal, receipt: VerificationReceipt, stackedModel: WorkbookModel): PatchCandidate | undefined {
    const failure = receipt.remainingFailure;
    if (failure === undefined || !known.primary.rules.some((rule) => rule.id === failure.ruleId)) return undefined;
    const subjectKey = known.primarySubject;
    const own = new Set(patchCells(patch));
    const scoped = this.instanceFor(applyPatches(stackedModel, [patch]), [...this.jobKeys(known.primary), ...own]);
    try {
      const origin = this.originOf(subjectKey, failure.counterexample, known.primary, scoped);
      if (origin === undefined || own.has(origin)) return undefined;
      const taken = new Set([...[...this.verified.values()].flatMap((entry) => patchCells(entry.patch)), ...this.pendingCells(patch)]);
      if (taken.has(origin)) return undefined;
      const moved = this.synthesizeAt(origin, failure, failure.counterexample, known.primary, scoped);
      if (moved === undefined) return undefined;
      const single: PatchProposal = {
        ...moved.patch,
        patchId: `patch:${known.primary.jobId}~first:${origin}:${failure.ruleId}`,
        ruleId: failure.ruleId,
        rationale: `The error in ${subjectKey} also starts in ${origin}, which it reads. ${moved.patch.rationale}`,
      };
      const found: FoundFix = {
        single,
        upstream: origin,
        originRule: moved.rule,
        subjectKey,
        ruleIds: this.ruleIdsOf(subjectKey),
        job: known.primary,
        failures: [failure],
        example: failure.counterexample,
      };
      return this.propose([found], taken, { prerequisiteOf: patch.patchId }).candidates[0];
    } finally {
      scoped.release();
    }
  }

  /**
   * After a proposal fails: the cells that verified fixes left waiting (on it,
   * and on no other proposal still open) are tested with the verified fixes
   * in place, under the fix that covers them, as `retestOpen` does after a
   * fix verifies. That fix's receipt gains the rules that hold; a cause that
   * remains gets a follow-up proposal. Without this, a consolidation total
   * waiting on a regional fix that failed would stay "not tested" for good.
   */
  private async recheckWaiting(hooks: StageHooks): Promise<{ rechecked: RecheckedFix[]; followUps: PatchCandidate[] }> {
    const loaded = this.require();
    const audit = this.audit;
    const rechecked = new Map<string, RecheckedFix>();
    const followUps: PatchCandidate[] = [];
    if (audit === undefined) return { rechecked: [], followUps };
    for (const patchId of [...this.verified.keys()]) {
      const entry = this.verified.get(patchId);
      const waiting = entry?.waiting ?? [];
      if (entry === undefined || waiting.length === 0) continue;
      const pending = this.pendingCells();
      const due = new Set(
        waiting.filter((subject) => {
          const job = audit.jobs.get(subject);
          const closure = loaded.graph.closure(job === undefined ? [subject] : this.jobKeys(job));
          return ![...pending].some((key) => closure.has(key));
        }),
      );
      if (due.size === 0) continue;
      const retest = await this.retestOpen(entry.patch, hooks, due);
      if (retest.coveredRuleIds.length > 0) {
        const ruleIdsChecked = [...new Set([...entry.receipt.ruleIdsChecked, ...retest.coveredRuleIds])];
        this.verified.set(patchId, { ...entry, receipt: { ...entry.receipt, ruleIdsChecked } });
      }
      const open = new Set([...retest.stillBroken, ...retest.followUps.flatMap((candidate) => candidate.subjects)]);
      for (const fix of this.settleWaiting(new Set(retest.tested), open)) rechecked.set(fix.patchId, fix);
      followUps.push(...retest.followUps);
    }
    return { rechecked: [...rechecked.values()], followUps };
  }

  /**
   * Updates the waiting and uncovered cells of every verified fix but
   * `except`: cells in `tested` stop waiting (those in `open` still break and
   * become uncovered), and cells whose failing rules a verified receipt now
   * proves leave both lists. Returns the fixes whose lists changed.
   */
  private settleWaiting(tested: ReadonlySet<CellKey>, open: ReadonlySet<CellKey>, except?: string): RecheckedFix[] {
    const proven = new Set([...this.verified.values()].flatMap((entry) => entry.receipt.ruleIdsChecked));
    const isProven = (subject: CellKey): boolean => {
      const ids = this.ruleIdsOf(subject);
      return ids.length > 0 && ids.every((id) => proven.has(id));
    };
    const changed: RecheckedFix[] = [];
    for (const [patchId, entry] of [...this.verified]) {
      if (patchId === except) continue;
      const waiting = entry.waiting ?? [];
      const before = entry.uncovered ?? [];
      const stillWaiting = waiting.filter((subject) => !tested.has(subject) && !isProven(subject));
      const uncovered = [...new Set([...before, ...waiting.filter((subject) => tested.has(subject) && open.has(subject))])].filter((subject) => !isProven(subject));
      if (stillWaiting.length === waiting.length && uncovered.length === before.length && uncovered.every((subject, i) => subject === before[i])) continue;
      this.verified.set(patchId, {
        patch: entry.patch,
        receipt: entry.receipt,
        ...(stillWaiting.length > 0 ? { waiting: stillWaiting } : {}),
        ...(uncovered.length > 0 ? { uncovered } : {}),
      });
      changed.push({ patchId, receipt: entry.receipt, uncoveredSubjects: [...uncovered, ...stillWaiting], waitingSubjects: stillWaiting });
    }
    return changed;
  }

  /** The failing rule ids of the audit on `subject`. */
  private ruleIdsOf(subject: CellKey): string[] {
    const audit = this.audit;
    if (audit === undefined) return [];
    return audit.ran.filter((rule) => rule.subjectKey === subject && audit.outcomes.get(rule.ast.id) === "failed").map((rule) => rule.ast.id);
  }

  /**
   * Cells that proposals not verified yet would rewrite. A proposal whose
   * target a verified fix already writes (the single-cell form of a verified
   * family fix) no longer counts, nor does one whose verification failed.
   * `except` leaves one proposal out.
   */
  private pendingCells(except?: PatchProposal): Set<CellKey> {
    const verifiedCells = new Set([...this.verified.values()].flatMap((entry) => patchCells(entry.patch)));
    const exceptTarget = except === undefined ? undefined : keyOfRef(except.target);
    const pending = new Set<CellKey>();
    for (const [patchId, proposal] of this.proposals) {
      if (this.verified.has(patchId) || this.failedPatchIds.has(patchId)) continue;
      const target = keyOfRef(proposal.patch.target);
      if (verifiedCells.has(target) || target === exceptTarget) continue;
      for (const key of patchCells(proposal.patch)) pending.add(key);
    }
    return pending;
  }

  /**
   * A fix that adds a guard for the cause verification found next to the
   * causes of the audit, written on the subject's original formula and in
   * every copy of it; the same target only. `undefined` when the new cause
   * starts in another cell (the re-check after other fixes handles that) or
   * no guard fits it.
   */
  private refine(known: Proposal, receipt: VerificationReceipt, stackedModel: WorkbookModel, stackedCells: ReadonlySet<CellKey>): PatchCandidate | undefined {
    const failure = receipt.remainingFailure;
    if (failure === undefined || !known.primary.rules.some((rule) => rule.id === failure.ruleId)) return undefined;
    const subjectKey = known.primarySubject;
    const scoped = this.instanceFor(stackedModel, this.jobKeys(known.primary));
    try {
      // The audit's causes that still break the formula with the other fixes in place, then the new one.
      const checker = assignmentChecker(scoped.model, scoped.hf, scoped.ledger, known.primary);
      const still = isFuzzPreError(checker)
        ? []
        : known.failures.filter((earlier) => {
            try {
              checker.write(earlier.counterexample);
              return !checker.allRulesPass();
            } finally {
              checker.restore();
            }
          });
      const causes = [...still, failure];
      const fix = this.fixFor(scoped, subjectKey, causes, known.primary.rules, known.primary, failure.counterexample, `${known.primary.jobId}~refined`);
      if ("reason" in fix || keyOfRef(fix.single.target) !== keyOfRef(known.patch.target)) return undefined;
      const original = this.require().families.cell(keyOfRef(known.patch.target))?.formula;
      if (original === undefined || fix.single.afterFormula === known.patch.afterFormula) return undefined;
      const single: PatchProposal = { ...fix.single, beforeFormula: original, patchId: `${fix.single.patchId}#${causes.length}` };
      const target = keyOfRef(known.patch.target);
      const others = known.extras.map(
        (extra): FoundFix => ({
          single,
          subjectKey: extra.subject,
          ruleIds: this.ruleIdsOf(extra.subject),
          job: extra.config,
          failures: [],
          example: known.examples.get(extra.subject) ?? failure.counterexample,
        }),
      );
      // A fix proven against the guarded cell's own rule stays so: every failing cell it covers is an extra.
      const originRule = known.subjects.includes(subjectKey) ? undefined : known.primary.rules[0];
      const found: FoundFix[] =
        originRule === undefined
          ? [{ single, subjectKey, ruleIds: this.ruleIdsOf(subjectKey), job: known.primary, failures: causes, example: known.examples.get(subjectKey) ?? failure.counterexample }, ...others]
          : others.map((other, i) => ({ ...other, upstream: target, originRule, ...(i === 0 ? { originFailures: causes } : {}) }));
      if (found.length === 0) return undefined;
      return this.propose(found, new Set(stackedCells)).candidates[0];
    } finally {
      scoped.release();
    }
  }

  /**
   * After `fix` verifies: every failing cell of the audit whose rules are not
   * proven yet, that the fix can change, and that no unverified proposal is
   * still waiting on, is tested with all verified fixes in place. Rules that
   * hold count as fixed (`coveredRuleIds`, added to the fix's receipt); a
   * cell that still breaks gets a follow-up proposal for the remaining cause
   * when a guard fits one, else it is reported in `stillBroken`.
   */
  private async retestOpen(
    fix: PatchProposal,
    hooks: StageHooks,
    only?: ReadonlySet<CellKey>,
  ): Promise<{ coveredRuleIds: string[]; followUps: PatchCandidate[]; stillBroken: CellKey[]; tested: CellKey[]; cutShort: CellKey[] }> {
    const loaded = this.require();
    const audit = this.audit;
    const none = { coveredRuleIds: [], followUps: [], stillBroken: [], tested: [], cutShort: [] };
    if (audit === undefined) return none;
    const fixCells = new Set(patchCells(fix));
    const proven = new Set([...this.verified.values()].flatMap((entry) => entry.receipt.ruleIdsChecked));
    const pending = this.pendingCells();
    const due: { subject: CellKey; job: FuzzJobConfig; failed: string[] }[] = [];
    for (const [subject, job] of audit.jobs) {
      if (only !== undefined && !only.has(subject)) continue;
      const failed = this.ruleIdsOf(subject).filter((id) => !proven.has(id));
      if (failed.length === 0) continue;
      const closure = loaded.graph.closure([subject]);
      if (![...fixCells].some((key) => closure.has(key))) continue;
      if ([...pending].some((key) => closure.has(key))) continue;
      due.push({ subject, job, failed });
    }
    if (due.length === 0) return none;

    const stacked = [...this.verified.values()].map((entry) => entry.patch);
    const stackedModel = applyPatches(loaded.result.model, stacked);
    const written = new Set([...stacked.flatMap(patchCells), ...pending]);
    const coveredRuleIds: string[] = [];
    const stillBroken: CellKey[] = [];
    const tested: CellKey[] = [];
    const cutShort: CellKey[] = [];
    const found: FoundFix[] = [];
    const settle = (entry: RetestEntry, outcome: RetestOutcome): void => {
      tested.push(entry.subject);
      if (outcome.kind === "cut") {
        const { runsCompleted, needed, stopped, stream } = outcome;
        this.cut.set(entry.subject, { runsCompleted, needed, stopped, stream, patchId: fix.patchId });
        cutShort.push(entry.subject);
        return;
      }
      this.cut.delete(entry.subject);
      if (outcome.kind === "held") {
        coveredRuleIds.push(...entry.failed);
        return;
      }
      // A rule the fix proves counts although another rule on the same cell still breaks.
      coveredRuleIds.push(...outcome.held);
      if (outcome.kind === "fix") found.push(outcome.fix);
      else stillBroken.push(entry.subject);
    };

    // Cells that read most of the workbook (totals over every region) are tested together on the session's own
    // instance with every verified fix written into it: no 350,000-cell copy, and one recalculation per test for
    // all of them. The rest run one by one on scoped copies.
    const large = due.filter((entry) => !isMonotonic(entry.job) && loaded.graph.closure(this.jobKeys(entry.job)).size >= loaded.graph.cells.size * SHARED_SCOPE_SHARE);
    const small = due.filter((entry) => !large.includes(entry));
    for (const [index, entry] of small.entries()) {
      await hooks.yieldControl?.();
      if (hooks.isCancelled?.() === true) return { coveredRuleIds, followUps: [], stillBroken, tested, cutShort };
      hooks.onStage?.(`Testing ${entry.subject} again with the verified fixes in place`, index, due.length);
      const scoped = this.instanceFor(stackedModel, this.jobKeys(entry.job));
      try {
        settle(entry, this.retestOne(scoped, entry, written, fixCells.size, hooks.patient));
      } finally {
        scoped.release();
      }
    }
    if (large.length > 0) {
      await hooks.yieldControl?.();
      if (hooks.isCancelled?.() === true) return { coveredRuleIds, followUps: [], stillBroken, tested, cutShort };
      const what = `Testing ${large.length === 1 ? large[0].subject : `${large.length} cells that read most of the workbook`} again with the verified fixes in place`;
      hooks.onStage?.(what, small.length, due.length);
      const onTests = (tests: number, needed: number): void => hooks.onStage?.(`${what}: ${tests} of ${needed} inputs`, small.length, due.length);
      const outcomes = await this.withFixesWritten(stacked, () => this.retestTogether(loaded.result, large, written, fixCells.size, hooks, onTests));
      large.forEach((entry, i) => settle(entry, outcomes[i]));
    }
    const proposed = this.propose(found, written, { followUpOf: fix.patchId });
    stillBroken.push(...proposed.unfixed.flatMap((candidate) => candidate.subjects));
    return { coveredRuleIds, followUps: proposed.candidates, stillBroken, tested, cutShort };
  }

  /**
   * One cell of `retestOpen` on `workbook` (every verified fix written in): its
   * rules hold, or the guard for the failure that remains, or neither. Runs
   * the cell's own job with a plan sized to what one test costs there.
   */
  private retestOne(workbook: Workbook, entry: RetestEntry, written: ReadonlySet<CellKey>, salt: number, patient = false): RetestOutcome {
    const job = patient ? { ...entry.job, numRuns: Math.min(entry.job.numRuns, MIN_HELD_RUNS) } : entry.job;
    const run = this.runRule(workbook, { ...job, jobId: `${job.jobId}~recheck` }, () => this.fullWork(job.inputs), patient);
    const summary = run.summary;
    if (isFuzzPreError(summary)) return { kind: "broken", held: [] };
    if (summary.failures.length === 0) {
      const needed = Math.min(run.plan, MIN_HELD_RUNS);
      return summary.runsCompleted >= needed ? { kind: "held" } : { kind: "cut", runsCompleted: summary.runsCompleted, needed, stopped: false, stream: "" };
    }
    return this.followUpFix(workbook, entry, summary, written, salt);
  }

  /**
   * The rules of a re-tested cell that completed their runs without a
   * failure, and the guard for the ones that broke, unless it would rewrite
   * a cell another fix writes.
   */
  private followUpFix(workbook: Workbook, entry: RetestEntry, summary: FuzzJobSummary, written: ReadonlySet<CellKey>, salt: number): RetestOutcome {
    const { subject, job } = entry;
    const { failures } = summary;
    const passed = new Set(summary.passedRuleIds);
    const held = entry.failed.filter((id) => passed.has(id));
    const broke = new Set(failures.map((failure) => failure.ruleId));
    const failed = entry.failed.filter((id) => broke.has(id));
    const rules = job.rules.filter((rule) => broke.has(rule.id));
    const fixed = this.fixFor(workbook, subject, failures, rules, job, failures[0].counterexample, `${job.jobId}~after~${salt}`);
    if ("reason" in fixed || written.has(keyOfRef(fixed.single.target)) || failed.length === 0) return { kind: "broken", held };
    return { kind: "fix", fix: { ...fixed, subjectKey: subject, ruleIds: failed, job, failures, example: failures[0].counterexample }, held };
  }

  /**
   * Several cells re-tested on one instance at once: each test writes one
   * seeded assignment of the union of their inputs and checks every cell's
   * rules against it, so cells that share an expensive recalculation (four
   * consolidation totals over 20,000 rows) pay for it once per test. The
   * plan is sized to the measured cost of a test, as in `runRule`. A cell
   * that breaks is then fuzzed alone over the same inputs, for a shrunk
   * failure to synthesize its follow-up guard from.
   *
   * Cells the time limit or a Stop cut off go on from their next test when
   * the same cells are tested again with the same fixes in place.
   */
  private async retestTogether(
    workbook: Workbook,
    entries: readonly RetestEntry[],
    written: ReadonlySet<CellKey>,
    salt: number,
    hooks: StageHooks,
    onTests: (tests: number, needed: number) => void,
  ): Promise<RetestOutcome[]> {
    const { model, hf, ledger } = workbook;
    const inputs: FuzzInput[] = [];
    const seen = new Set<CellKey>();
    for (const entry of entries) {
      for (const input of entry.job.inputs) {
        const key = keyOfRef(input.ref);
        if (seen.has(key)) continue;
        seen.add(key);
        inputs.push(input);
      }
    }
    const jobs = entries.map((entry) => ({ ...entry.job, jobId: `${entry.job.jobId}~together`, inputs }));
    const checkers = jobs.map((job) => assignmentChecker(model, hf, ledger, job));
    const outcomes: (RetestOutcome | undefined)[] = checkers.map((checker) => (isFuzzPreError(checker) ? { kind: "broken", held: [] } : undefined));
    const writer = checkers.find((checker): checker is AssignmentChecker => !isFuzzPreError(checker));
    if (writer === undefined) return outcomes.map((outcome) => outcome ?? { kind: "broken", held: [] });
    const planned = Math.max(...jobs.map((job) => job.numRuns));
    const stream = [...entries.map((entry) => entry.subject), "", ...this.verified.keys()].join("\n");
    const earlier = entries.map((entry) => this.cut.get(entry.subject));
    const done = Math.min(...earlier.map((cut) => (cut?.stream === stream ? cut.runsCompleted : 0)));
    const failed = new Set<number>();
    let tests = done;
    let needed = MIN_HELD_RUNS;
    let stopped = false;
    try {
      const check = (assignment: FuzzAssignment): void => {
        writer.write(assignment);
        checkers.forEach((checker, i) => {
          if (outcomes[i] !== undefined || failed.has(i) || isFuzzPreError(checker)) return;
          if (!checker.allRulesPass()) failed.add(i);
        });
        tests++;
      };
      const open = (): number => entries.filter((_, i) => outcomes[i] === undefined && !failed.has(i)).length;
      // A pilot measures one test; the plan is what fits the audit budget, never fewer than MIN_HELD_RUNS.
      const samples = (to: number): FuzzAssignment[] => fc.sample(writer.assignments, { seed: writer.seed, numRuns: to }).slice(tests);
      const pilot = samples(Math.max(tests, Math.min(tests + PILOT_RUNS, planned)));
      const started = now();
      pilot.forEach(check);
      // Under the run-count budget (tests) the plan and the deadline come from the nominal cost of the shared work.
      const counted = runBudget() === "runCount";
      const costMs = counted ? nominalCostMs(this.fullWork(inputs)) : Math.max(1e-3, now() - started) / Math.max(1, pilot.length);
      const sized = planned * costMs <= AUDIT_RULE_TIME_LIMIT_MS ? planned : Math.min(planned, Math.max(MIN_HELD_RUNS, Math.floor(AUDIT_RULE_TIME_LIMIT_MS / costMs)));
      const plan = hooks.patient === true ? Math.min(planned, MIN_HELD_RUNS) : sized;
      needed = Math.min(plan, MIN_HELD_RUNS);
      const deadline = counted ? Number.POSITIVE_INFINITY : now() + stageLimitMs(hooks);
      const rest = plan > tests && open() > 0 ? samples(plan) : [];
      let slice = now();
      for (const assignment of rest) {
        if (now() > deadline || open() === 0) break;
        if (now() - slice > RETEST_SLICE_MS) {
          // The workbook holds a test's values meanwhile; other requests wait in the worker's queue, so none reads them.
          onTests(tests, plan);
          await hooks.yieldControl?.();
          stopped = hooks.isCancelled?.() === true;
          if (stopped) break;
          slice = now();
        }
        check(assignment);
      }
    } finally {
      writer.restore();
    }
    return entries.map((entry, i): RetestOutcome => {
      const settled = outcomes[i];
      if (settled !== undefined) return settled;
      if (!failed.has(i)) return tests >= needed ? { kind: "held" } : { kind: "cut", runsCompleted: tests, needed, stopped, stream };
      // Broken on a shared test: fuzz it alone over the same inputs for a shrunk failure. A rule that holds there
      // may be the one that broke on the shared test, so nothing counts as held without a failure to show for the rest.
      const summary = runFuzzJob(model, hf, ledger, { ...jobs[i], timeLimitMs: VERIFY_TIME_LIMIT_MS }, systemClock);
      if (isFuzzPreError(summary) || summary.failures.length === 0) return { kind: "broken", held: [] };
      return this.followUpFix(workbook, { ...entry, job: jobs[i] }, summary, written, salt);
    });
  }

  /**
   * Runs `body` with the formulas of every listed patch written into the
   * session's own instance, and writes the loaded formulas back afterward,
   * also when `body` throws. Requests run one at a time in the worker, so
   * nothing else reads the instance meanwhile. Guards read only cells their
   * formulas already read, so cached precedents stay valid.
   */
  private async withFixesWritten<T>(patches: readonly PatchProposal[], body: () => Promise<T>): Promise<T> {
    const loaded = this.require();
    const { hf } = loaded.result;
    const writes: { address: SimpleCellAddress; formula: string }[] = [];
    for (const patch of patches) {
      for (const part of [{ target: patch.target, afterFormula: patch.afterFormula }, ...(patch.siblings ?? [])]) {
        const address = loaded.graph.hfAddress(keyOfRef(part.target));
        if (address !== undefined) writes.push({ address, formula: part.afterFormula });
      }
    }
    const originals = writes.map((write) => hf.getCellSerialized(write.address));
    hf.suspendEvaluation();
    try {
      for (const write of writes) hf.setCellContents(write.address, `=${engineFormula(write.formula)}`);
    } finally {
      hf.resumeEvaluation();
    }
    try {
      return await body();
    } finally {
      hf.suspendEvaluation();
      try {
        writes.forEach((write, i) => hf.setCellContents(write.address, originals[i]));
      } finally {
        hf.resumeEvaluation();
      }
    }
  }

  /** Cells a job's rules name and its inputs: the start of its scope. */
  private jobKeys(job: FuzzJobConfig): CellKey[] {
    const { graph } = this.require();
    const keys: CellKey[] = [];
    for (const rule of job.rules) {
      for (const operand of ruleOperands(rule)) {
        const key = graph.operandKey(operand);
        if (key !== undefined) keys.push(key);
      }
    }
    for (const input of job.inputs) keys.push(keyOfRef(input.ref));
    return keys;
  }

  /**
   * A proposal proven in parts that each stay as small as the audit's own
   * runs: the failing cell it was made for and each sampled copy of a family
   * fix, each verified on a workbook scoped to what that cell's rules read,
   * with the copies of the guard that fall inside that scope written in (a
   * copy outside it cannot change the cell). Then, for a family, one
   * Preservation_Property check over every copy, on the workbook the copies
   * read, under the first cell's inputs and in the workbook as loaded. One
   * receipt for the whole fix; the first cell and every sampled copy must pass.
   *
   * The other failing cells the fix covers are proven after it verifies,
   * with every verified fix in place (`retestOpen`): a cell that still breaks
   * there gets a follow-up fix for its other cause. One that also reads
   * cells a proposal not verified yet rewrites (a consolidation total over
   * four regions while three regional fixes wait) is returned in `waiting`
   * and tested once those fixes verify.
   */
  private async verifyParts(
    known: Proposal,
    stackedModel: WorkbookModel,
    hooks: StageHooks,
  ): Promise<{ readonly receipt: VerificationReceipt | PatchVerifyError; readonly waiting: readonly CellKey[] }> {
    const loaded = this.require();
    const fix = known.patch;
    const pending = this.pendingCells(fix);
    const waiting = known.extras
      .filter((extra) => {
        const scope = loaded.graph.closure(this.jobKeys(extra.config));
        return [...pending].some((key) => scope.has(key));
      })
      .map((extra) => extra.subject);
    const done = (receipt: VerificationReceipt | PatchVerifyError) => ({ receipt, waiting });
    const stopped = (): PatchVerifyError => ({ code: "INTERRUPTED", patchId: fix.patchId, message: "Verification was stopped before it finished, so the fix is not verified." });
    const parts = [{ target: fix.target, beforeFormula: fix.beforeFormula, afterFormula: fix.afterFormula }, ...(fix.siblings ?? [])];
    type Role = "primary" | "sibling";
    const jobs: { readonly config: FuzzJobConfig; readonly subject: CellKey; readonly role: Role }[] = [
      { config: known.primary, subject: known.primarySubject, role: "primary" },
      ...known.siblings.map((check): { config: FuzzJobConfig; subject: CellKey; role: Role } => ({ config: check.config, subject: check.cell, role: "sibling" })),
    ];
    const family = fix.siblings !== undefined;
    const total = jobs.length + (family ? 1 : 0);
    const receipts: { readonly receipt: VerificationReceipt; readonly role: Role }[] = [];
    for (const [index, job] of jobs.entries()) {
      await hooks.yieldControl?.();
      if (hooks.isCancelled?.() === true) return done(stopped());
      // Earlier fixes are written into `stackedModel`; those this job's cells read fall inside its scope. A guard
      // reads only cells its formula already read, so the closure of the loaded workbook is the closure with them.
      const keys = this.jobKeys(job.config);
      const scope = loaded.graph.closure(keys);
      hooks.onStage?.(job.role === "sibling" ? `Testing the copy of the fix in ${job.subject}` : `Testing the fix for ${job.subject}`, index, total);
      const inScope = parts.filter((part) => scope.has(keyOfRef(part.target)));
      const own = inScope.find((part) => keyOfRef(part.target) === job.subject) ?? inScope[0];
      if (own === undefined) {
        return done({ code: "INVALID_PATCH", patchId: fix.patchId, message: `The fix does not reach ${job.subject}, so it cannot fix the failure there.` });
      }
      const rest = inScope.filter((part) => part !== own);
      const sub: PatchProposal = { ...fix, target: own.target, beforeFormula: own.beforeFormula, afterFormula: own.afterFormula, siblings: rest.length === 0 ? undefined : rest };
      const model = scopeModel({ model: stackedModel, ledger: loaded.result.ledger }, loaded.graph, [...keys, ...inScope.map((part) => keyOfRef(part.target))], loaded.scopable).model;
      const receipt = await verifyPatch(model, sub, patientJob(job.config, hooks), systemClock, {
        timeLimitMs: stageLimitMs(hooks),
        minFreshRuns: Math.min(VERIFY_NUM_RUNS, job.config.numRuns),
      });
      if (isPatchVerifyError(receipt)) return done({ ...receipt, patchId: fix.patchId });
      if (!receipt.passed) return done({ ...receipt, patchId: fix.patchId, ...(parts.length > 1 ? { cellsPatched: parts.length } : {}) });
      receipts.push({ receipt, role: job.role });
    }

    let loadedFixed: readonly CellKey[] = [];
    let remaining: FuzzFailureReport | undefined;
    if (family) {
      await hooks.yieldControl?.();
      if (hooks.isCancelled?.() === true) return done(stopped());
      hooks.onStage?.(`Checking that all ${parts.length.toLocaleString("en-US")} copies keep your current results`, jobs.length, total);
      const keys = [...parts.map((part) => keyOfRef(part.target)), ...this.jobKeys(known.primary)];
      const model = scopeModel({ model: stackedModel, ledger: loaded.result.ledger }, loaded.graph, keys, loaded.scopable).model;
      const preservation = checkFamilyPreservation(model, fix, { ...known.primary, timeLimitMs: stageLimitMs(hooks) }, FAMILY_PRESERVATION_RUNS);
      if (isPatchVerifyError(preservation)) return done({ ...preservation, patchId: fix.patchId });
      if (preservation.holds) loadedFixed = preservation.loadedFixed;
      else remaining = preservation.failure;
    }
    const proven = receipts.filter((entry) => entry.role !== "sibling").map((entry) => entry.receipt);
    const [first] = proven;
    if (first === undefined) return done({ code: "INVALID_PATCH", patchId: fix.patchId, message: "The fix was not tested for the cell it was made for." });
    const ledgerChanges = new Map<CellKey, CellTrustEntry>();
    for (const { receipt } of receipts) for (const entry of receipt.ledgerChanges) ledgerChanges.set(keyOfRef(entry.ref), entry);
    const loadedErrorsFixed = [...new Set([...proven.flatMap((receipt) => receipt.loadedErrorsFixed ?? []), ...loadedFixed])];
    const base: VerificationReceipt = {
      sourceSha256: first.sourceSha256,
      seed: first.seed,
      passed: first.passed,
      engines: first.engines,
      patchId: fix.patchId,
      numRuns: Math.min(...proven.map((receipt) => receipt.numRuns)),
      ruleIdsChecked: [...new Set(proven.flatMap((receipt) => receipt.ruleIdsChecked))],
      ledgerChanges: [...ledgerChanges.values()],
      ...(parts.length > 1 ? { cellsPatched: parts.length } : {}),
      ...(family ? { familyCellsChecked: jobs.filter((job) => job.role === "sibling").map((job) => job.subject) } : {}),
      createdAt: systemClock(),
    };
    if (remaining !== undefined) return done({ ...base, passed: false, remainingFailure: remaining });
    return done({ ...base, passed: true, ...(loadedErrorsFixed.length > 0 ? { loadedErrorsFixed } : {}) });
  }

  /** `verify` for a proposal of the last audit, found by its id (the worker's VERIFY_PATCH). */
  async verifyProposal(patchId: string, hooks: StageHooks = {}): Promise<VerifiedPayload> {
    const proposal = this.proposals.get(patchId);
    if (proposal === undefined) {
      throw new SessionError("PATCH_NOT_VERIFIED", "This fix belongs to an earlier audit or an edited workbook. Run the audit again to get a fresh fix.");
    }
    return this.verify(proposal.patch, proposal.primary, hooks);
  }

  /**
   * What each subject shows under its own failing example with the fix (and
   * the fixes verified before it) written in, on the session's instance; every
   * formula and input is restored afterward.
   */
  private fixedValues(
    patch: PatchProposal,
    stacked: readonly PatchProposal[],
    subjects: readonly CellKey[],
    examples?: ReadonlyMap<CellKey, FuzzAssignment>,
  ): Record<CellKey, CellScalar> {
    const loaded = this.require();
    const audit = this.audit;
    const { model, hf, ledger } = loaded.result;
    const values: Record<CellKey, CellScalar> = {};
    if (audit === undefined || subjects.length === 0) return values;
    // Only copies the subjects read: a regional fix writes 5,000 cells, and one of them decides each value.
    const reads = loaded.graph.closure(subjects);
    const writes: { address: NonNullable<ReturnType<WorkbookGraph["hfAddress"]>>; formula: string }[] = [];
    for (const one of [...stacked, patch]) {
      const parts = [{ target: one.target, afterFormula: one.afterFormula }, ...(one.siblings ?? [])];
      for (const part of parts) {
        const key = keyOfRef(part.target);
        const address = reads.has(key) ? loaded.graph.hfAddress(key) : undefined;
        if (address !== undefined) writes.push({ address, formula: part.afterFormula });
      }
    }
    const originals = writes.map((write) => hf.getCellSerialized(write.address));
    hf.suspendEvaluation();
    try {
      for (const write of writes) hf.setCellContents(write.address, `=${engineFormula(write.formula)}`);
    } finally {
      hf.resumeEvaluation();
    }
    try {
      for (const subject of subjects) {
        const assignment = examples?.get(subject) ?? audit.examples.get(subject);
        const address = loaded.graph.hfAddress(subject);
        if (assignment === undefined || address === undefined) continue;
        const checker = assignmentChecker(model, hf, ledger, { ...audit.base, inputs: audit.inputsBySubject.get(subject) ?? [], rules: [] });
        if (isFuzzPreError(checker)) continue;
        try {
          checker.write(assignment);
          values[subject] = toScalar(hf.getCellValue(address));
        } finally {
          checker.restore();
        }
      }
    } catch {
      // A value that cannot be read is simply not shown.
    } finally {
      hf.suspendEvaluation();
      try {
        writes.forEach((write, i) => hf.setCellContents(write.address, originals[i]));
      } finally {
        hf.resumeEvaluation();
      }
    }
    return values;
  }

  // ---------------------------------------------------------------------------
  // Export
  // ---------------------------------------------------------------------------

  /**
   * Writes the listed patches, all of which this session verified itself
   * (`exportPatched` refuses any without a passing receipt), and the analyst's
   * edits, then checks the file it is about to hand over: it re-loads the
   * bytes and fuzzes every audited rule again with the audit's seed, runs,
   * inputs, and domains, and compares every formula cell's loaded value with
   * the workbook the audit saw.
   *
   * - `<name>.verified.xlsx`: every rule that broke in the audit has its own verified patch and
   *   passes on the file, every copy of a patched formula is patched as well, and no broken or
   *   patched cell is Divergent.
   * - `<name>.patched.xlsx`: all of that except parity: a broken or patched cell is Divergent,
   *   so DreadSheet's proof used values Excel does not show.
   * - `<name>.partially-patched.xlsx`: a broken rule has no verified patch of its own, still
   *   breaks, or a patched cell has unpatched copies of its formula.
   * - refused (`PATCH_NOT_VERIFIED`): a rule that held in the audit breaks on the
   *   file, or a loaded value changed although every rule held as loaded.
   */
  async exportXlsx(patchIds: readonly string[], hooks: StageHooks = {}): Promise<ExportedPayload> {
    const loaded = this.require();
    const started = now();
    const audit = this.audit;
    if (audit === undefined) throw new SessionError("PATCH_NOT_VERIFIED", "Run an audit and verify a fix before exporting.");
    if (patchIds.length === 0) throw new SessionError("PATCH_NOT_VERIFIED", "No verified fix was selected for the download.");
    const patches = patchIds.map((patchId) => {
      const entry = this.verified.get(patchId);
      if (entry === undefined) {
        throw new SessionError("PATCH_NOT_VERIFIED", "A selected fix was not verified in this audit. Verify it again before downloading.");
      }
      return entry;
    });
    hooks.onStage?.("Writing the fixed workbook", 0, audit.ran.length + 2);
    const edits = this.editList();
    const written = await exportPatched(loaded.bytes, loaded.result.model, patches, edits);
    if (isExportError(written)) throw new SessionError(written.code, written.message);

    hooks.onStage?.("Opening the written file again", 1, audit.ran.length + 2);
    const reloaded = await loadWorkbook(written.bytes, loaded.fileName);
    if (isLoadError(reloaded)) {
      throw new SessionError("ENGINE_FAILED", `The patched workbook could not be opened again for the check: ${reloaded.message}`);
    }
    // A rule counts as patched only through a verified patch of its own (the receipt's checked rules).
    const ownPatched = new Set(patches.flatMap((entry) => entry.receipt.ruleIdsChecked));
    let coverage: ExportCoverage;
    try {
      coverage = await this.recheck(audit, reloaded, ownPatched, patches, hooks, edits.length);
    } finally {
      reloaded.hf.destroy();
    }
    const allRulesFixed = coverage.failures > 0 && coverage.unpatchedRuleIds.length === 0 && coverage.uncoveredFamilies.length === 0;
    const fullyPatched = allRulesFixed && coverage.parityWarnings.length === 0;
    const suffix = fullyPatched ? "verified" : allRulesFixed ? "patched" : "partially-patched";
    return {
      fileName: `${baseName(loaded.fileName)}.${suffix}.xlsx`,
      fullyPatched,
      bytes: toArrayBuffer(written.bytes),
      receipts: written.receipts,
      coverage,
      omittedParts: written.omittedParts,
      elapsedMs: Math.round(now() - started),
    };
  }

  private require(): Loaded {
    if (this.loaded === undefined) throw new SessionError("NO_WORKBOOK", "Load a workbook first.");
    return this.loaded;
  }

  /**
   * The export check: every audited rule on the re-loaded file (each on that
   * file scoped to what the rule reads, built from the re-loaded bytes) with
   * exactly the runs it made in the audit, then the loaded value of every
   * formula cell of the full file.
   */
  private async recheck(
    audit: Audit,
    reloaded: LoadResult,
    ownPatched: ReadonlySet<string>,
    patches: readonly Verified[],
    hooks: StageHooks,
    editsWritten: number,
  ): Promise<ExportCoverage> {
    const loaded = this.require();
    const failed: string[] = [];
    const patchedRuleIds: string[] = [];
    const unpatchedRuleIds: string[] = [];
    const alsoPassingRuleIds: string[] = [];
    const regressions: string[] = [];
    const graph = new WorkbookGraph(reloaded.model, reloaded.hf);
    const scopable = canScope(reloaded.model, reloaded.hf);
    const lastUse = new Map<CellKey, number>(audit.ran.map((rule, i) => [rule.subjectKey, i]));
    const open = new Map<CellKey, ScopedWorkbook>();
    try {
      for (const [index, rule] of audit.ran.entries()) {
        hooks.onStage?.(`Re-testing rule ${index + 1} of ${audit.ran.length} on the written file`, index + 2, audit.ran.length + 2);
        await hooks.yieldControl?.();
        if (hooks.isCancelled?.() === true) throw new SessionError("CANCELLED", "The download was stopped before the written file was checked.");
        let scoped = open.get(rule.subjectKey);
        if (scoped === undefined) {
          scoped = scopeWorkbook(reloaded, graph, audit.ruleKeys.get(rule.subjectKey) ?? [rule.subjectKey], scopable);
          open.set(rule.subjectKey, scoped);
        }
        const config: FuzzJobConfig = {
          ...audit.base,
          jobId: `${audit.jobId}-export`,
          numRuns: audit.runsByRule.get(rule.ast.id) ?? audit.base.numRuns,
          timeLimitMs: EXPORT_RULE_TIME_LIMIT_MS,
          inputs: audit.inputsBySubject.get(rule.subjectKey) ?? [],
          rules: [rule.ast],
        };
        const summary = runFuzzJob(scoped.model, scoped.hf, scoped.ledger, config, systemClock);
        if (lastUse.get(rule.subjectKey) === index) {
          scoped.release();
          open.delete(rule.subjectKey);
        }
        if (isFuzzPreError(summary)) {
          throw new SessionError("ENGINE_FAILED", `Rule ${rule.ast.id} could not be re-tested on the patched workbook: ${summary.message}`);
        }
        this.tally(audit, rule, summary, ownPatched, { failed, patchedRuleIds, unpatchedRuleIds, alsoPassingRuleIds, regressions });
      }
    } finally {
      for (const scoped of open.values()) scoped.release();
    }
    return this.coverage(audit, reloaded, loaded, patches, { failed, patchedRuleIds, unpatchedRuleIds, alsoPassingRuleIds, regressions }, editsWritten);
  }

  /** Files one rule's result on the exported workbook against its audit outcome. */
  private tally(audit: Audit, rule: AuditedRule, summary: FuzzJobSummary, ownPatched: ReadonlySet<string>, lists: Tally): void {
    const before = audit.outcomes.get(rule.ast.id);
    if (before === "failed") {
      lists.failed.push(rule.ast.id);
      // Interrupted before finishing counts as not fixed: only a completed pass is proof.
      const passes = summary.passedRuleIds.includes(rule.ast.id);
      if (passes && ownPatched.has(rule.ast.id)) {
        lists.patchedRuleIds.push(rule.ast.id);
      } else {
        lists.unpatchedRuleIds.push(rule.ast.id);
        if (passes) lists.alsoPassingRuleIds.push(rule.ast.id);
      }
    } else if (before === "passed" && summary.failures.length > 0) {
      lists.regressions.push(rule.ast.id);
    }
  }

  /**
   * The formula families of the patched cells: every member counts, so a
   * guard on one row of a 3,000-row column is 1 of 3,000 and blocks the
   * `.verified.xlsx` name, while a family fix covers all 3,000.
   */
  private familyCoverage(patches: readonly Verified[]): { familyCells: number; patchedFamilyCells: number; uncoveredFamilies: UncoveredFamily[]; cellsPatched: number } {
    const { families } = this.require();
    const written = new Set<CellKey>(patches.flatMap(({ patch }) => patchCells(patch)));
    const seen = new Map<string, { cells: number; patched: number }>();
    for (const { patch } of patches) {
      const family = families.familyOf(keyOfRef(patch.target));
      if (seen.has(family.range)) continue;
      seen.set(family.range, { cells: family.cells, patched: family.members.filter((member) => written.has(member)).length });
    }
    let familyCells = 0;
    let patchedFamilyCells = 0;
    const uncoveredFamilies: UncoveredFamily[] = [];
    for (const [range, { cells, patched }] of seen) {
      familyCells += cells;
      patchedFamilyCells += patched;
      if (patched < cells) uncoveredFamilies.push({ range, cells, patched });
    }
    return { familyCells, patchedFamilyCells, uncoveredFamilies, cellsPatched: written.size };
  }

  /** Refuses regressions and changed loaded values; otherwise the coverage of the exported file. */
  private coverage(audit: Audit, reloaded: LoadResult, loaded: Loaded, patches: readonly Verified[], lists: Tally, editsWritten: number): ExportCoverage {
    const { failed, patchedRuleIds, unpatchedRuleIds, alsoPassingRuleIds, regressions } = lists;
    if (regressions.length > 0) {
      throw new SessionError(
        "PATCH_NOT_VERIFIED",
        `Applied together, the verified fixes break ${listed(regressions)}, so the workbook was not exported.`,
      );
    }

    // Loaded values: every formula cell of the audited workbook against the same cell of the file.
    // Cells a fix verified as copies of the bug (an error in the file that the guard clears) may change.
    const allowed = new Set<CellKey>(patches.flatMap(({ receipt }) => receipt.loadedErrorsFixed ?? []));
    const { model, hf } = loaded.result;
    const changed: CellKey[] = [];
    let formulaCells = 0;
    for (const sheet of model.sheets) {
      const before = hf.getSheetId(sheet.name);
      const after = reloaded.hf.getSheetId(sheet.name);
      for (const cell of sheet.cells) {
        if (cell.formula === undefined || before === undefined || after === undefined) continue;
        formulaCells++;
        const at = { row: cell.ref.row - 1, col: cell.ref.col - 1 };
        const a: CellScalar = toScalar(hf.getCellValue({ sheet: before, ...at }));
        const b: CellScalar = toScalar(reloaded.hf.getCellValue({ sheet: after, ...at }));
        if (!scalarEqual(a, b)) changed.push(`${sheet.name}!${cell.ref.address}`);
      }
    }
    const unexpected = changed.filter((key) => !allowed.has(key) && !(typeof this.valueIn(hf, key) === "object" && this.valueIn(hf, key) !== null));
    if (unexpected.length > 0 && this.passesAsLoaded(audit)) {
      throw new SessionError(
        "PATCH_NOT_VERIFIED",
        `The patched workbook changes your current value of ${unexpected.slice(0, 3).join(", ")}` +
          `${unexpected.length > 3 ? ` and ${unexpected.length - 3} more cells` : ""}, so it was not exported.`,
      );
    }
    // Parity: Divergent broken subjects and patched cells; DreadSheet's proof uses its own values there.
    const failedSet = new Set(failed);
    const relevant = new Set<CellKey>(patches.map(({ patch }) => keyOfRef(patch.target)));
    for (const rule of audit.ran) if (failedSet.has(rule.ast.id)) relevant.add(rule.subjectKey);
    const parityWarnings = audit.parityWarnings.filter((warning) => relevant.has(warning.cell));
    const family = this.familyCoverage(patches);
    return {
      failures: failed.length,
      patched: patchedRuleIds.length,
      patchedRuleIds,
      unpatchedRuleIds,
      alsoPassingRuleIds,
      familyCells: family.familyCells,
      patchedFamilyCells: family.patchedFamilyCells,
      uncoveredFamilies: family.uncoveredFamilies,
      parityWarnings,
      seed: audit.base.seed,
      numRuns: audit.base.numRuns,
      rulesChecked: audit.ran.length,
      preservedCells: formulaCells - changed.length,
      formulaCells,
      fixedCells: changed.slice(0, MAX_LISTED_CELLS),
      cellsPatched: family.cellsPatched,
      loadedErrorsFixed: allowed.size,
      editsWritten,
    };
  }

  private valueIn(hf: HfInstance, key: CellKey): CellScalar | undefined {
    const address = this.require().graph.hfAddress(key);
    return address === undefined ? undefined : toScalar(hf.getCellValue(address));
  }

  /** Whether every audited rule holds on the workbook as loaded (no inputs written). */
  private passesAsLoaded(audit: Audit): boolean {
    const { model, hf, ledger } = this.require().result;
    for (const rule of audit.ran) {
      const checker = assignmentChecker(model, hf, ledger, {
        ...audit.base,
        inputs: audit.inputsBySubject.get(rule.subjectKey) ?? [],
        rules: [rule.ast],
      });
      if (isFuzzPreError(checker) || !checker.allRulesPass()) return false;
    }
    return true;
  }

  // ---------------------------------------------------------------------------
  // Inputs per subject
  // ---------------------------------------------------------------------------

  /**
   * Inputs per subject cell: detected inputs that reach any cell a rule on
   * that subject names, plus the varied input of a monotonic rule, at most
   * MAX_INPUTS_PER_SUBJECT of them (see `prioritize`), in workbook order so
   * the arbitrary (and every counterexample) is stable.
   */
  private subjectInputs(rules: readonly AuditedRule[]): {
    inputs: Map<CellKey, FuzzInput[]>;
    scopes: InputScope[];
    /** Every cell the rules of each subject name, the subject included. */
    ruleKeys: Map<CellKey, Set<CellKey>>;
  } {
    const loaded = this.require();
    const named = new Map<CellKey, Set<CellKey>>();
    for (const { ast, subjectKey } of rules) {
      const set = named.get(subjectKey) ?? new Set<CellKey>();
      for (const operand of ruleOperands(ast)) {
        const key = loaded.graph.operandKey(operand);
        if (key !== undefined) set.add(key);
      }
      named.set(subjectKey, set);
    }
    const inputs = new Map<CellKey, FuzzInput[]>();
    const scopes: InputScope[] = [];
    for (const [subjectKey, keys] of named) {
      const { chosen, reached } = this.pick(keys);
      inputs.set(subjectKey, chosen);
      scopes.push({ subjectKey, reached, fuzzed: chosen.length });
    }
    return { inputs, scopes, ruleKeys: named };
  }

  /** The inputs one set of rule cells would fuzz, as `subjectInputs` picks them. */
  private inputsFor(keys: ReadonlySet<CellKey>): FuzzInput[] {
    return this.pick(keys).chosen;
  }

  private pick(keys: ReadonlySet<CellKey>): { chosen: FuzzInput[]; reached: number } {
    const loaded = this.require();
    const reach = loaded.graph.closure(keys);
    const reached: number[] = [];
    for (const id of loaded.inputs.ids) if (reach.hasId(id)) reached.push(id);
    const chosen = reached.length <= MAX_INPUTS_PER_SUBJECT ? reached : this.prioritize(reached, keys, reach);
    return { chosen: chosen.map((id) => loaded.inputs.inputOf(id)), reached: reached.length };
  }

  /**
   * The MAX_INPUTS_PER_SUBJECT inputs most likely to move the subject:
   * inputs a rule names, then inputs the rule cells' own formulas name as a
   * cell (the key of `VLOOKUP(A2, Data!A4:G2050, 6)`, the `Units` of
   * `=SUM(D2:D701)/Units`), then fewer precedent steps from the rule's
   * cells, then inputs some formula names as a cell (a driver) before ones
   * reached only through a range (a row of a data table), then defined
   * names, then workbook order. Cell ids (which are in workbook order) in and
   * out, in workbook order; only the best ones so far are held, since a
   * consolidation total reaches 260,000 of them.
   */
  private prioritize(reached: readonly number[], ruleKeys: ReadonlySet<CellKey>, reach: Reach): number[] {
    const { graph } = this.require();
    const single = new Uint8Array(graph.cells.size);
    for (const id of reach.ids()) for (const precedent of graph.singleIds(id)) single[precedent] = 1;
    const named = new Set<number>();
    const own = new Set<number>();
    for (const key of ruleKeys) {
      const id = graph.cells.idOf(key);
      named.add(id);
      for (const precedent of graph.singleIds(id)) own.add(precedent);
    }
    const best: { readonly id: number; readonly rank: readonly number[] }[] = [];
    const before = (rank: readonly number[], other: readonly number[]): boolean => {
      for (let i = 0; i < rank.length; i++) if (rank[i] !== other[i]) return rank[i] < other[i];
      return false; // a tie keeps workbook order: `other` came first
    };
    for (const id of reached) {
      const rank = [named.has(id) ? 0 : 1, own.has(id) ? 0 : 1, reach.depthOf(id), single[id] === 1 ? 0 : 1, graph.isNamed(id) ? 0 : 1];
      if (best.length === MAX_INPUTS_PER_SUBJECT) {
        if (!before(rank, best[best.length - 1].rank)) continue;
        best.pop();
      }
      let at = best.length;
      while (at > 0 && before(rank, best[at - 1].rank)) at--;
      best.splice(at, 0, { id, rank });
    }
    return best.map((entry) => entry.id).sort((a, b) => a - b);
  }

  // ---------------------------------------------------------------------------
  // Editing
  // ---------------------------------------------------------------------------

  /**
   * Writes what the analyst typed into the HF_Instance at once and returns
   * every value that changed, so the grid recalculates live. The audit, its
   * proposals, and every verification go stale: they describe the workbook
   * before the edit. The model, Trust Ledger, scan, inputs, and suggested
   * rules catch up in `rebase` (before the next audit or export). An edit
   * that puts a cell back exactly as the file holds it is no longer an edit.
   */
  setCells(inputs: readonly CellInput[]): CellsSetPayload {
    const loaded = this.require();
    const pristine = this.pristine;
    if (pristine === undefined) throw new SessionError("NO_WORKBOOK", "Load a workbook first.");
    if (inputs.length === 0) throw new SessionError("INTERNAL", "No cells were given to change.");
    if (inputs.length > MAX_CELLS_PER_EDIT) {
      throw new SessionError("INTERNAL", `One change may write at most ${MAX_CELLS_PER_EDIT.toLocaleString("en-US")} cells; this one writes ${inputs.length.toLocaleString("en-US")}.`);
    }
    const { hf } = loaded.result;
    const sheetIndex = new Map(loaded.result.model.sheets.map((sheet, i) => [sheet.name, i]));
    const pristineCells = new Map<CellKey, WorkbookCell>();
    const wanted = new Set(inputs.map((input) => input.key));
    for (const sheet of pristine.sheets) for (const cell of sheet.cells) if (wanted.has(keyOfRef(cell.ref))) pristineCells.set(keyOfRef(cell.ref), cell);

    const writes: { key: CellKey; ref: CellRef; address: { sheet: number; row: number; col: number }; parsed: ReturnType<typeof parseInput> }[] = [];
    for (const input of inputs) {
      const bang = input.key.lastIndexOf("!");
      const sheetName = input.key.slice(0, bang);
      const address = input.key.slice(bang + 1).replace(/\$/g, "").toUpperCase();
      const at = parseAddress(address);
      const sheet = hf.getSheetId(sheetName);
      if (at === undefined || sheet === undefined || typeof input.text !== "string") {
        throw new SessionError("INTERNAL", `${input.key} is not a cell of this workbook.`);
      }
      writes.push({ key: `${sheetName}!${address}`, ref: { sheet: sheetName, address, row: at.row, col: at.col }, address: { sheet, row: at.row - 1, col: at.col - 1 }, parsed: parseInput(input.text) });
    }
    const growth = writes.filter((write) => !loaded.graph.cells.has(write.key) && !this.edits.has(write.key) && (write.parsed.formula !== undefined || write.parsed.value !== null)).length;
    if (loaded.result.model.nonEmptyCellCount + this.edits.size + growth > MAX_CELLS + MAX_CELLS_PER_EDIT) {
      throw new SessionError("TOO_MANY_CELLS", `The workbook would hold more than ${MAX_CELLS.toLocaleString("en-US")} filled cells.`);
    }

    let exported: ReturnType<HfInstance["resumeEvaluation"]> = [];
    hf.suspendEvaluation();
    try {
      for (const write of writes) {
        // A formula DreadSheet cannot evaluate (INDIRECT, an add-in) is stored but not run: no value to show.
        const cannot = write.parsed.formula !== undefined && cannotEvaluate(write.parsed.formula);
        hf.setCellContents(write.address, cannot ? null : rawContent(write.parsed));
      }
    } finally {
      exported = hf.resumeEvaluation();
    }

    // What every typed-into cell holds now, and the edit log against the file.
    const edited: EditedCell[] = [];
    for (const write of writes) {
      const value = write.parsed.formula !== undefined ? toScalar(hf.getCellValue(write.address)) : write.parsed.value;
      edited.push({ key: write.key, ...(write.parsed.formula === undefined ? {} : { formula: write.parsed.formula }), value });
      const original = pristineCells.get(write.key);
      const same =
        original !== undefined
          ? write.parsed.formula !== undefined
            ? original.formula === write.parsed.formula
            : original.formula === undefined && original.cached !== undefined && scalarEqual(original.cached, write.parsed.value)
          : write.parsed.formula === undefined && write.parsed.value === null;
      if (same) this.edits.delete(write.key);
      else this.edits.set(write.key, { ref: write.ref, ...(write.parsed.formula === undefined ? {} : { formula: write.parsed.formula }), value: write.parsed.value, ...(original?.numFmt === undefined ? {} : { numFmt: original.numFmt }) });
    }

    // Every changed value, the typed-into cells first.
    const changes: { sheet: string; row: number; col: number; value: CellScalar }[] = [];
    const seen = new Set<string>();
    for (const write of writes) {
      const value = edited.find((cell) => cell.key === write.key)?.value ?? null;
      changes.push({ sheet: write.ref.sheet, row: write.ref.row, col: write.ref.col, value });
      seen.add(write.key);
    }
    const sheetNames = loaded.result.model.sheets.map((sheet) => sheet.name);
    for (const change of exported) {
      if (!("address" in change) || change.address === undefined) continue;
      const address = change.address as { sheet: number; row: number; col: number };
      const sheet = sheetNames[address.sheet];
      if (sheet === undefined) continue;
      const key: CellKey = `${sheet}!${columnLetters(address.col)}${address.row + 1}`;
      if (seen.has(key)) continue;
      seen.add(key);
      if (loaded.graph.cells.get(key)?.formula !== undefined) this.staleOracle.add(key);
      changes.push({ sheet, row: address.row + 1, col: address.col + 1, value: toScalar(hf.getCellValue(address)) });
    }
    if (this.edits.size === 0) this.staleOracle.clear();

    this.dirty = true;
    this.audit = undefined;
    this.verified.clear();
    this.proposals.clear();
    this.failedPatchIds.clear();
    this.cut.clear();
    return { edited, changes: buildChanges(changes, sheetIndex), editCount: this.edits.size };
  }

  private editList(): CellEdit[] {
    return [...this.edits.values()].map((edit) => ({ ref: edit.ref, ...(edit.formula === undefined ? { value: edit.value } : { formula: edit.formula }) }));
  }

  /**
   * Rebuilds the workbook from the file plus the analyst's edits: model, HF_Instance, Trust Ledger
   * (cells an edit changed have no Excel value to compare with any more: "No oracle"), scan, inputs,
   * families, and suggested rules.
   */
  rebase(): RebasedPayload {
    const started = now();
    const loaded = this.require();
    const pristine = this.pristine;
    if (pristine === undefined) throw new SessionError("NO_WORKBOOK", "Load a workbook first.");
    const model = this.editedModel(pristine);
    let result: LoadResult;
    try {
      const { hf, findings } = buildEvaluatedInstance(model);
      result = { model, hf, ledger: buildLedger(model, hf, findings) };
    } catch (error) {
      throw new SessionError("ENGINE_FAILED", `The edited workbook could not be rebuilt: ${error instanceof Error ? error.message : String(error)}`);
    }
    let next: Loaded;
    try {
      next = this.derive(loaded.fileName, loaded.bytes, result);
    } catch (error) {
      result.hf.destroy();
      throw new SessionError("ENGINE_FAILED", error instanceof Error ? error.message : String(error));
    }
    loaded.result.hf.destroy();
    this.loaded = next;
    this.dirty = false;
    this.audit = undefined;
    this.verified.clear();
    this.proposals.clear();
    this.failedPatchIds.clear();
    this.cut.clear();
    return { ...this.describe(next), editCount: this.edits.size, elapsedMs: Math.round(now() - started) };
  }

  /** `pristine` with every edit applied; formula cells an edit recalculated lose Excel's cached value. */
  private editedModel(pristine: WorkbookModel): WorkbookModel {
    if (this.edits.size === 0 && this.staleOracle.size === 0) return pristine;
    const bySheet = new Map<string, EditRecord[]>();
    for (const edit of this.edits.values()) bySheet.set(edit.ref.sheet, [...(bySheet.get(edit.ref.sheet) ?? []), edit]);
    let formulaCount = 0;
    let nonEmptyCellCount = 0;
    const sheets = pristine.sheets.map((sheet) => {
      const pending = new Map((bySheet.get(sheet.name) ?? []).map((edit) => [edit.ref.address, edit]));
      const cells: WorkbookCell[] = [];
      for (const cell of sheet.cells) {
        const edit = pending.get(cell.ref.address);
        if (edit !== undefined) {
          pending.delete(cell.ref.address);
          if (edit.formula === undefined && edit.value === null) continue;
          cells.push(this.editedCell(edit, cell.numFmt));
          continue;
        }
        cells.push(this.staleOracle.has(keyOfRef(cell.ref)) && cell.formula !== undefined ? { ...cell, cached: undefined } : cell);
      }
      let added = false;
      for (const edit of pending.values()) {
        if (edit.formula === undefined && edit.value === null) continue;
        cells.push(this.editedCell(edit, edit.numFmt));
        added = true;
      }
      if (added) cells.sort((a, b) => a.ref.row - b.ref.row || a.ref.col - b.ref.col);
      for (const cell of cells) {
        nonEmptyCellCount++;
        if (cell.formula !== undefined) formulaCount++;
      }
      return { ...sheet, cells };
    });
    return { ...pristine, sheets, formulaCount, nonEmptyCellCount };
  }

  private editedCell(edit: EditRecord, numFmt: string | undefined): WorkbookCell {
    const format = numFmt === undefined ? {} : { numFmt };
    if (edit.formula !== undefined) return { ref: edit.ref, cached: undefined, formula: edit.formula, formulaKind: "single", ...format };
    return { ref: edit.ref, cached: edit.value, ...format };
  }

  /**
   * Diff MVP: the workbook in this tab, with the analyst's edits, against another file read with every load check
   * but no formula engine. Nothing in this tab changes; the other file's bytes are dropped once it is read.
   */
  async compare(fileName: string, bytes: ArrayBuffer, hooks: StageHooks = {}): Promise<ComparedPayload> {
    const started = now();
    const loaded = this.require();
    const pristine = this.pristine;
    if (pristine === undefined) throw new SessionError("NO_WORKBOOK", "Load a workbook first.");
    hooks.onStage?.(`Reading ${fileName}`, 0, 2);
    const other = await readWorkbookContent(bytes, fileName);
    if ("code" in other) throw new SessionError(other.code, other.message);
    hooks.onStage?.("Comparing the two workbooks", 1, 2);
    const names = await definedNamesOf(await JSZip.loadAsync(new Uint8Array(loaded.bytes)));
    const diff = diffWorkbooks({ fileName: loaded.fileName, sheets: this.editedModel(pristine).sheets, names }, other);
    return { diff, editCount: this.edits.size, elapsedMs: Math.round(now() - started) };
  }

  /** The file with the analyst's edits and no fix: "Download edited copy". */
  async exportEdits(): Promise<EditedExportPayload> {
    if (this.dirty) this.rebase();
    const loaded = this.require();
    const edits = this.editList();
    if (edits.length === 0) throw new SessionError("INTERNAL", "There are no edits to save.");
    const written = await exportEdited(loaded.bytes, loaded.result.model, edits);
    if (isExportError(written)) throw new SessionError(written.code === "PATCH_NOT_VERIFIED" ? "INTERNAL" : written.code, written.message);
    return { fileName: `${baseName(loaded.fileName)}.edited.xlsx`, bytes: toArrayBuffer(written.bytes), editCount: edits.length, omittedParts: written.omittedParts };
  }
}
