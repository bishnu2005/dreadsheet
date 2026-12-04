/**
 * Pure UI logic over worker results: the audit verdict, patch coverage, the
 * display state of a grid cell, staleness of results, and the one-line
 * narrator. No React, so Vitest can check every state.
 *
 * Only type imports from `@/`: Vitest runs these files without the alias.
 */
import type { CellKey, FuzzFailureReport, TrustLabel, VerificationReceipt, WorkbookWarning } from "@/core/contracts";
import type { FamilySpan, ParityWarning, PatchCandidate, RuleOutcome, UncoveredFamily } from "@/worker/protocol";
import { formatCount, formatMonotonicDrop } from "./format";
import type { InspectorTab, RuleRow, VerifyState } from "./types";

function plural(count: number, one: string, many = `${one}s`): string {
  return count === 1 ? one : many;
}

/** "A", "A and B", "A, B, and C". */
function joinWords(items: readonly string[]): string {
  if (items.length <= 2) return items.join(" and ");
  return `${items.slice(0, -1).join(", ")}, and ${items[items.length - 1]}`;
}

// ---------------------------------------------------------------------------
// Audit verdict
// ---------------------------------------------------------------------------

export interface AuditVerdict {
  /** `clean` only when at least one rule ran and every rule passed. */
  readonly kind: "nothing" | "clean" | "unchecked" | "breaks";
  readonly total: number;
  readonly passed: number;
  readonly failed: number;
  /** Rules that did not finish: skipped, timed out, or rejected (an unsupported precedent). */
  readonly unchecked: number;
  readonly text: string;
}

export function auditVerdict(outcomes: readonly RuleOutcome[]): AuditVerdict {
  const total = outcomes.length;
  const passed = outcomes.filter((outcome) => outcome.kind === "passed").length;
  const failed = outcomes.filter((outcome) => outcome.kind === "failed").length;
  const unchecked = total - passed - failed;
  const counts = { total, passed, failed, unchecked };
  if (total === 0) return { kind: "nothing", ...counts, text: "Nothing to test" };
  if (failed > 0) {
    const tail = unchecked > 0 ? ` · couldn't check ${formatCount(unchecked)}` : "";
    return {
      kind: "breaks",
      ...counts,
      text: `${formatCount(failed)} of ${formatCount(total)} ${plural(total, "rule")} ${failed === 1 ? "breaks" : "break"}${tail}`,
    };
  }
  if (passed === total) return { kind: "clean", ...counts, text: "No break found" };
  return { kind: "unchecked", ...counts, text: `Couldn't check ${formatCount(unchecked)} of ${formatCount(total)} ${plural(total, "rule")}` };
}

// ---------------------------------------------------------------------------
// Patch coverage
// ---------------------------------------------------------------------------

export interface PatchCoverage {
  /** Rules that broke in the audit. */
  readonly failures: number;
  /** Broken rules with their own verified patch: the same count the export report uses. */
  readonly patched: number;
  /** Patch ids with a passing receipt, in candidate order: what an export writes. */
  readonly verifiedPatchIds: readonly string[];
  readonly unpatchedRuleIds: readonly string[];
  /** Proposals not verified yet. */
  readonly ready: number;
  readonly verifying: number;
  /** Proposals whose verification failed or errored. */
  readonly notVerified: number;
  /** Cells in the formula families of the verified patches, and how many of them carry a patch. */
  readonly familyCells: number;
  readonly patchedFamilyCells: number;
  readonly uncoveredFamilies: readonly UncoveredFamily[];
  /** Divergent broken cells: a fix there is checked with DreadSheet's values, not Excel's. */
  readonly parityWarnings: readonly ParityWarning[];
  /**
   * `verified`: every broken rule fixed, every identical sibling formula covered, no parity warning.
   * `patched`: the same with a parity warning. `partial`: some fixed. `none`: nothing verified yet.
   */
  readonly verdict: "none" | "partial" | "patched" | "verified";
}

interface CoverageInput {
  readonly outcomes: readonly RuleOutcome[];
  readonly candidates: readonly PatchCandidate[];
  readonly parityWarnings: readonly ParityWarning[];
}

export function isVerified(state: VerifyState | undefined): boolean {
  return state?.status === "done" && state.receipt.passed;
}

export function patchCoverage(result: CoverageInput, verifications: ReadonlyMap<string, VerifyState>): PatchCoverage {
  const failedIds = result.outcomes.filter((outcome) => outcome.kind === "failed").map((outcome) => outcome.ruleId);
  const verifiedPatchIds: string[] = [];
  const covered = new Set<string>();
  const families = new Map<string, { cells: number; patched: number }>();
  let ready = 0;
  let verifying = 0;
  let notVerified = 0;
  for (const candidate of result.candidates) {
    const patch = candidate.patch;
    if (patch === undefined) continue;
    const state = verifications.get(patch.patchId);
    if (state === undefined) ready++;
    else if (state.status === "running") verifying++;
    else if (!isVerified(state)) notVerified++;
    if (!isVerified(state)) continue;
    verifiedPatchIds.push(patch.patchId);
    for (const ruleId of candidate.ruleIds) covered.add(ruleId);
    const span: FamilySpan = candidate.family ?? { range: candidate.subjectKey, cells: 1 };
    const family = families.get(span.range) ?? { cells: span.cells, patched: 0 };
    families.set(span.range, { cells: family.cells, patched: family.patched + 1 });
  }
  const patched = failedIds.filter((ruleId) => covered.has(ruleId)).length;
  let familyCells = 0;
  let patchedFamilyCells = 0;
  const uncoveredFamilies: UncoveredFamily[] = [];
  for (const [range, family] of families) {
    familyCells += family.cells;
    patchedFamilyCells += family.patched;
    if (family.patched < family.cells) uncoveredFamilies.push({ range, cells: family.cells, patched: family.patched });
  }
  const broken = new Set(result.candidates.map((candidate) => candidate.subjectKey));
  const parityWarnings = result.parityWarnings.filter((warning) => broken.has(warning.cell));
  const complete = failedIds.length > 0 && patched === failedIds.length && uncoveredFamilies.length === 0;
  const verdict = patched === 0 ? "none" : !complete ? "partial" : parityWarnings.length > 0 ? "patched" : "verified";
  return {
    failures: failedIds.length,
    patched,
    verifiedPatchIds,
    unpatchedRuleIds: failedIds.filter((ruleId) => !covered.has(ruleId)),
    ready,
    verifying,
    notVerified,
    familyCells,
    patchedFamilyCells,
    uncoveredFamilies,
    parityWarnings,
    verdict,
  };
}

/** "Patched 1 of 25 matching formula cells". */
export function familyCoverageText(coverage: { readonly familyCells: number; readonly patchedFamilyCells: number }): string {
  return `Patched ${formatCount(coverage.patchedFamilyCells)} of ${formatCount(coverage.familyCells)} matching formula cells`;
}

// ---------------------------------------------------------------------------
// Grid cell display state
// ---------------------------------------------------------------------------

/**
 * - `real`: the user's own value.
 * - `whatIf`: a test value DreadSheet wrote for the failing example.
 * - `chain`: a cell between the test inputs and the broken output.
 * - `broken`: the output that breaks the rule.
 * - `fixed`: that output once its patch is verified.
 */
export type CellDisplayState = "real" | "whatIf" | "chain" | "broken" | "fixed";

export interface ActiveFailure {
  readonly failure: FuzzFailureReport;
  readonly subjectKey: CellKey | undefined;
  /** The proposal for the subject, when the synthesizer found one. */
  readonly patchId?: string;
}

export function cellDisplayState(key: CellKey, active: ActiveFailure | undefined, verifications: ReadonlyMap<string, VerifyState>): CellDisplayState {
  if (active === undefined) return "real";
  if (key === active.subjectKey) {
    return active.patchId !== undefined && isVerified(verifications.get(active.patchId)) ? "fixed" : "broken";
  }
  if (key in active.failure.counterexample) return "whatIf";
  if (active.failure.precedents.includes(key)) return "chain";
  return "real";
}

// ---------------------------------------------------------------------------
// Staleness
// ---------------------------------------------------------------------------

/** What an audit ran with: the enabled rules (id and text) and the seed. */
export interface AuditSnapshot {
  readonly rules: string;
  readonly seed: number;
}

/** `undefined` when the seed is not a valid integer (no audit can start). */
export function auditSnapshot(rules: readonly RuleRow[], seed: number | undefined): AuditSnapshot | undefined {
  if (seed === undefined) return undefined;
  const enabled = rules.filter((row) => row.enabled && row.compiled.ok).map((row) => `${row.spec.id}\u0001${row.spec.text}`);
  return { rules: enabled.join("\u0002"), seed };
}

/** Results are stale once the rules or the seed differ from the ones the audit ran with. */
export function isStale(audited: AuditSnapshot | undefined, current: AuditSnapshot | undefined): boolean {
  if (audited === undefined) return false;
  return current === undefined || current.rules !== audited.rules || current.seed !== audited.seed;
}

export type ExportReadiness = { readonly ready: true } | { readonly ready: false; readonly reason: string };

export function exportReadiness(coverage: { readonly verifiedPatchIds: readonly string[] } | undefined, stale: boolean): ExportReadiness {
  if (stale) return { ready: false, reason: "The rules or the test ID changed after this audit. Start audit again before downloading." };
  if (coverage === undefined || coverage.verifiedPatchIds.length === 0) return { ready: false, reason: "Verify at least one fix first." };
  return { ready: true };
}

// ---------------------------------------------------------------------------
// Narrator: the one status line, with at most one action
// ---------------------------------------------------------------------------

export type NarratorState =
  | { readonly phase: "idle" }
  | { readonly phase: "loading"; readonly fileName: string }
  | { readonly phase: "ready"; readonly fileName: string; readonly formulaCount: number; readonly inputCount: number; readonly ruleCount: number }
  | { readonly phase: "running"; readonly rulesDone: number; readonly ruleCount: number; readonly cancelling: boolean }
  | { readonly phase: "audited"; readonly verdict: AuditVerdict; readonly coverage?: PatchCoverage; readonly stale: boolean }
  | { readonly phase: "busy"; readonly text: string }
  | { readonly phase: "error"; readonly message: string };

export interface Narration {
  readonly text: string;
  /** A button next to the text; the narrator never switches anything by itself. */
  readonly action?: { readonly label: string; readonly tab: InspectorTab };
}

function problems(count: number): string {
  return `${formatCount(count)} ${plural(count, "problem")}`;
}

function narrateAudit(verdict: AuditVerdict, coverage: PatchCoverage | undefined): Narration {
  switch (verdict.kind) {
    case "nothing":
      return { text: "Nothing to test: no rule was run." };
    case "clean":
      return { text: `No break found in ${formatCount(verdict.total)} ${plural(verdict.total, "rule")}.` };
    case "unchecked":
      return { text: verdict.text, action: { label: "See why", tab: "rules" } };
    case "breaks":
      break;
  }
  const unchecked = verdict.unchecked > 0 ? ` · couldn't check ${formatCount(verdict.unchecked)} ${plural(verdict.unchecked, "rule")}` : "";
  if (coverage === undefined || coverage.failures === 0) {
    return { text: `${problems(verdict.failed)} found${unchecked}`, action: { label: "View", tab: "trigger" } };
  }
  if (coverage.verdict === "verified") {
    return {
      text: `${formatCount(coverage.patched)} of ${problems(coverage.failures)} fixed. The verified file is ready to download.`,
      action: { label: "Download", tab: "patch" },
    };
  }
  if (coverage.verdict === "patched") {
    return {
      text: `${formatCount(coverage.patched)} of ${problems(coverage.failures)} fixed, with a parity warning. Review it before downloading.`,
      action: { label: "Review", tab: "patch" },
    };
  }
  const fixed = coverage.patched > 0 ? `${formatCount(coverage.patched)} of ${problems(coverage.failures)} fixed` : `${problems(coverage.failures)} found`;
  if (coverage.ready > 0) {
    return {
      text: `${fixed}${unchecked} · ${formatCount(coverage.ready)} ${plural(coverage.ready, "fix", "fixes")} ready to verify`,
      action: { label: "Review fixes", tab: "patch" },
    };
  }
  return { text: `${fixed}${unchecked}`, action: { label: "View", tab: coverage.patched > 0 ? "patch" : "trigger" } };
}

export function narrateState(state: NarratorState): Narration {
  switch (state.phase) {
    case "idle":
      return { text: "Open an .xlsx workbook to start." };
    case "loading":
      return { text: `Reading ${state.fileName}…` };
    case "ready": {
      if (state.formulaCount === 0) return { text: `Nothing to test: ${state.fileName} has no formulas.` };
      const opened = `Opened ${state.fileName} · ${formatCount(state.formulaCount)} ${plural(state.formulaCount, "formula")} · ${formatCount(state.inputCount)} ${plural(state.inputCount, "input")}`;
      if (state.ruleCount === 0) return { text: `${opened}. No rule was suggested; add one in Logic Rules.`, action: { label: "Add a rule", tab: "rules" } };
      return { text: `${opened} · ${formatCount(state.ruleCount)} suggested ${plural(state.ruleCount, "rule")}. Start audit to stress-test them.` };
    }
    case "running":
      if (state.cancelling) return { text: "Stopping after the current rule…" };
      return { text: `Auditing rule ${formatCount(Math.min(state.rulesDone + 1, Math.max(1, state.ruleCount)))} of ${formatCount(state.ruleCount)}…` };
    case "audited":
      if (state.stale) return { text: "Results are out of date: the rules or the test ID changed. Start audit again." };
      return narrateAudit(state.verdict, state.coverage);
    case "busy":
      return { text: state.text };
    case "error":
      return { text: state.message };
  }
}

// ---------------------------------------------------------------------------
// Small rules
// ---------------------------------------------------------------------------

/** Longest step of the shrink replay, and the most the whole replay may take. */
const REPLAY_STEP_MS = 650;
const REPLAY_TOTAL_MS = 2_500;

/** Delay between replay steps for a trace of `steps` steps, so the whole replay stays within about 2.5 s. */
export function replayStepMs(steps: number): number {
  if (steps <= 1) return 0;
  return Math.min(REPLAY_STEP_MS, Math.floor(REPLAY_TOTAL_MS / (steps - 1)));
}

export interface BusyInput {
  readonly workerDown: boolean;
  /** File name being read, if any. */
  readonly loading: string | undefined;
  readonly running: boolean;
  readonly cancelling: boolean;
  readonly verifying: boolean;
  readonly exporting: boolean;
}

/** What every control disabled "while busy" is waiting for, in plain words; `undefined` when nothing runs. */
export function busyReason(input: BusyInput): string | undefined {
  if (input.workerDown) return "DreadSheet's background worker stopped. Reload the page to continue.";
  if (input.loading !== undefined) return `Wait for ${input.loading} to finish opening.`;
  if (input.running) return input.cancelling ? "Wait: the audit stops after the current rule." : "Wait for the audit to finish, or press Stop.";
  if (input.verifying) return "Wait for the fix being verified to finish.";
  if (input.exporting) return "Wait for the patched file to finish writing.";
  return undefined;
}

export interface AuditBlockInput {
  readonly hasWorkbook: boolean;
  readonly formulaCount: number;
  readonly enabledRules: number;
  readonly seedValid: boolean;
  /** `busyReason(...)`: set while another task runs. */
  readonly busyReason: string | undefined;
}

/** Why Start audit is disabled, in plain words; `undefined` when it is enabled. */
export function auditBlockedReason(input: AuditBlockInput): string | undefined {
  if (!input.hasWorkbook) return "Open a workbook first";
  if (input.formulaCount === 0) return "No formulas in this workbook to test";
  if (input.enabledRules === 0) return "No rules selected. Add or tick a rule in Logic Rules";
  if (!input.seedValid) return "The test ID must be a whole number (Technical details)";
  return input.busyReason;
}

// ---------------------------------------------------------------------------
// Plain language for engine text
// ---------------------------------------------------------------------------

/** "rule I2", "rules I1 and I2", "Rule R1", "rules I1, I2, and I3": ids only right after the word "rule". */
const RULE_LIST = /\b[Rr]ules? ((?:[IR]\d+)(?:(?:, and |, | and )(?:[IR]\d+))*)\b/g;

/**
 * Engine and worker messages name rules by id (`rule I2`); on screen each id
 * becomes the rule's plain sentence in quotes. A cell address that looks like
 * an id (`S!R2`) is never touched, nor is a list with an unknown id.
 */
export function nameRules(text: string, sentenceOf: (ruleId: string) => string | undefined): string {
  return text.replace(RULE_LIST, (match: string, list: string) => {
    const parts = list.split(/(, and |, | and )/);
    const named = parts.map((part, i) => {
      if (i % 2 === 1) return part;
      const sentence = sentenceOf(part);
      return sentence === undefined ? undefined : `“${sentence}”`;
    });
    return named.some((part) => part === undefined) ? match : named.join("");
  });
}

const TRUST_DISPLAY: Readonly<Record<TrustLabel, string>> = {
  Verified: "Verified",
  Divergent: "Divergent",
  Unsupported: "Unsupported",
  "No oracle": "No Excel value",
};

/** The Trust Ledger label as the grid and the toolbar show it. */
export function trustDisplay(label: TrustLabel): string {
  return TRUST_DISPLAY[label];
}

/** How many changed cells a sentence lists before summarizing. */
const MAX_LISTED = 3;

/**
 * Why a verification did not pass, in plain words: the rule the fixed formula
 * still breaks (with both points of a "never drops" rule), or the cells whose
 * current values the fix would change. `undefined` when the receipt passed.
 */
export function verifyFailureText(receipt: VerificationReceipt, sentenceOf: (ruleId: string) => string | undefined): string | undefined {
  const failure = receipt.remainingFailure;
  if (failure === undefined) return undefined;
  // The Preservation_Property report starts with "Patch <id> changes" (patch-verifier.ts).
  if (failure.errorMessage?.startsWith(`Patch ${receipt.patchId} changes`) === true) {
    const cells = Object.keys(failure.observed);
    const shown = cells.slice(0, MAX_LISTED);
    const more = cells.length - shown.length;
    return `The fixed formula changes your current results in ${joinWords(more > 0 ? [...shown, `${formatCount(more)} more cells`] : shown)}.`;
  }
  const rule = sentenceOf(failure.ruleId);
  const name = rule === undefined ? `rule ${failure.ruleId}` : `“${rule}”`;
  const drop = failure.monotonicPair === undefined ? "" : `: ${formatMonotonicDrop(failure.monotonicPair)}`;
  return `The fixed formula still breaks ${name}${drop}.`;
}

const PROMINENT_CODES: ReadonlySet<WorkbookWarning["code"]> = new Set(["VBA_PRESENT", "DATE_1904", "PIVOT_PRESENT"]);

/** Load warnings shown as a banner, not only in the collapsed list: macros, 1904 dates, pivot tables. */
export function prominentNotices(warnings: readonly WorkbookWarning[]): string[] {
  return warnings.filter((warning) => PROMINENT_CODES.has(warning.code)).map((warning) => warning.message);
}
