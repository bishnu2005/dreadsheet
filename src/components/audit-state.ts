/**
 * Pure UI logic over worker results: the audit verdict, patch coverage, the
 * display state of a grid cell, staleness of results, and the one-line
 * narrator. No React, so Vitest can check every state.
 *
 * Only type imports from `@/`: Vitest runs these files without the alias.
 */
import type { CellKey, FuzzFailureReport, TrustLabel, VerificationReceipt, WorkbookWarning } from "@/core/contracts";
import type { CutShort, FamilySpan, ParityWarning, PatchCandidate, RecheckedFix, ResponseOf, RuleOutcome, UncoveredFamily } from "@/worker/protocol";
import { formatCount, formatMonotonicDrop } from "./format";
import type { InspectorTab, RuleRow, VerifyState } from "./types";

/** A PATCH_VERIFIED response without its envelope (what `Session.verify` returns too). */
export type VerifiedResult = Omit<ResponseOf<"PATCH_VERIFIED">, "type" | "requestId">;

/** The "done" state of a fix from what its verification returned. */
function doneState(verified: {
  readonly receipt: VerificationReceipt;
  readonly preservationRuns: number;
  readonly fixedValue?: VerifiedResult["fixedValue"];
  readonly fixedValues?: VerifiedResult["fixedValues"];
  readonly uncoveredSubjects?: readonly CellKey[];
  readonly waitingSubjects?: readonly CellKey[];
  readonly elapsedMs: number;
}): VerifyState {
  return {
    status: "done",
    receipt: verified.receipt,
    preservationRuns: verified.preservationRuns,
    ...(verified.fixedValue === undefined ? {} : { fixedValue: verified.fixedValue }),
    ...(verified.fixedValues === undefined ? {} : { fixedValues: verified.fixedValues }),
    ...(verified.uncoveredSubjects === undefined || verified.uncoveredSubjects.length === 0 ? {} : { uncoveredSubjects: verified.uncoveredSubjects }),
    ...(verified.waitingSubjects === undefined || verified.waitingSubjects.length === 0 ? {} : { waitingSubjects: verified.waitingSubjects }),
    elapsedMs: verified.elapsedMs,
  };
}

/**
 * The candidate list after verifying `patchId`: a refined fix replaces the
 * candidate asked for, guards verified first (`prerequisites`) go right
 * before it, and follow-up fixes join at the end, each once.
 */
export function candidatesAfterVerify(candidates: readonly PatchCandidate[], patchId: string, verified: VerifiedResult): PatchCandidate[] {
  const refined = verified.refined;
  const replaced = refined === undefined ? [...candidates] : candidates.map((candidate) => (candidate.patch?.patchId === patchId ? refined : candidate));
  const known = new Set(replaced.flatMap((candidate) => (candidate.patch === undefined ? [] : [candidate.patch.patchId])));
  const fresh = (candidate: PatchCandidate): boolean => {
    const id = candidate.patch?.patchId;
    if (id === undefined || known.has(id)) return false;
    known.add(id);
    return true;
  };
  const firsts = (verified.prerequisites ?? []).map((entry) => entry.candidate).filter(fresh);
  const at = replaced.findIndex((candidate) => candidate.patch?.patchId === (refined?.patch?.patchId ?? patchId));
  const ordered = at < 0 ? [...replaced, ...firsts] : [...replaced.slice(0, at), ...firsts, ...replaced.slice(at)];
  return [...ordered, ...(verified.followUps ?? []).filter(fresh)];
}

/**
 * The verification states after verifying `patchId`: replaced fixes leave,
 * guards verified first get their states, fixes verified earlier take the
 * receipts and waiting lists the worker re-checked (`rechecked`), and the
 * verified fix (or its refined form) gets its own.
 */
export function verificationsAfterVerify(states: ReadonlyMap<string, VerifyState>, patchId: string, verified: VerifiedResult): Map<string, VerifyState> {
  const next = new Map(states);
  for (const replaced of verified.replacedPatchIds ?? []) next.delete(replaced);
  if (verified.refinedFrom !== undefined) next.delete(patchId);
  for (const first of verified.prerequisites ?? []) {
    const id = first.candidate.patch?.patchId;
    if (id !== undefined) next.set(id, doneState(first));
  }
  const rechecked = verificationsAfterRecheck(next, verified.rechecked ?? []);
  rechecked.set(verified.patchId, doneState(verified));
  return rechecked;
}

/** The verification states after the worker tested cells of fixes verified earlier again ("Keep checking"). */
export function verificationsAfterRecheck(states: ReadonlyMap<string, VerifyState>, rechecked: readonly RecheckedFix[]): Map<string, VerifyState> {
  const next = new Map(states);
  for (const fix of rechecked) {
    const state = next.get(fix.patchId);
    if (state?.status !== "done") continue;
    next.set(
      fix.patchId,
      doneState({
        receipt: fix.receipt,
        preservationRuns: state.preservationRuns,
        fixedValue: state.fixedValue,
        fixedValues: state.fixedValues,
        uncoveredSubjects: fix.uncoveredSubjects,
        waitingSubjects: fix.waitingSubjects,
        elapsedMs: state.elapsedMs,
      }),
    );
  }
  return next;
}

/** The candidate list after "Keep checking": follow-up fixes for cells that broke after all join at the end, each once. */
export function candidatesAfterRecheck(candidates: readonly PatchCandidate[], followUps: readonly PatchCandidate[]): PatchCandidate[] {
  const known = new Set(candidates.map((candidate) => candidate.patch?.patchId));
  return [...candidates, ...followUps.filter((candidate) => !known.has(candidate.patch?.patchId))];
}

/** Work that is in no downloaded file yet: edits, or verified fixes. Closing the tab or the page asks first. */
export function hasUnsavedWork(work: {
  readonly editCount: number;
  /** A download since the last edit holds the edits. */
  readonly editsSaved: boolean;
  readonly verifiedFixes: number;
  readonly fixesSaved: boolean;
}): boolean {
  return (work.editCount > 0 && !work.editsSaved) || (work.verifiedFixes > 0 && !work.fixesSaved);
}

/**
 * One line per group of cells whose re-test stopped after the same number
 * of tests: "Checked 92 of 10,000 inputs before the time limit: …".
 */
export function cutShortText(cutShort: readonly CutShort[], nameOf: (key: CellKey) => string): string[] {
  const groups = new Map<string, { readonly first: CutShort; readonly names: string[] }>();
  for (const cut of cutShort) {
    const id = `${cut.runsCompleted}:${cut.planned}:${cut.needed}:${cut.stopped}`;
    const group = groups.get(id);
    if (group === undefined) groups.set(id, { first: cut, names: [nameOf(cut.subject)] });
    else group.names.push(nameOf(cut.subject));
  }
  return [...groups.values()].map(
    ({ first, names }) =>
      `Checked ${formatCount(first.runsCompleted)} of ${formatCount(first.planned)} inputs before ${first.stopped ? "you stopped it" : "the time limit"}: ` +
      `${joinWords(names)}. None broke, but a fix counts only after ${formatCount(first.needed)}.`,
  );
}

/** A rule the audit's time limit stopped: "Checked 40 of 10,000 inputs before the time limit". */
export function interruptedRuleText(runsCompleted: number, planned: number): string {
  return `Checked ${formatCount(runsCompleted)} of ${formatCount(planned)} inputs before the time limit`;
}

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
  /** Passed rules the time limit stopped early, after enough tests to count. */
  readonly reduced: number;
  readonly text: string;
}

export function auditVerdict(outcomes: readonly RuleOutcome[]): AuditVerdict {
  const total = outcomes.length;
  const passed = outcomes.filter((outcome) => outcome.kind === "passed").length;
  const failed = outcomes.filter((outcome) => outcome.kind === "failed").length;
  const reduced = outcomes.filter((outcome) => outcome.kind === "passed" && outcome.planned !== undefined).length;
  const unchecked = total - passed - failed;
  const counts = { total, passed, failed, unchecked, reduced };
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
    // The family fix, or its single-cell form when the analyst chose that one.
    const verified = [patch, candidate.singlePatch].find((option) => option !== undefined && isVerified(verifications.get(option.patchId)));
    const state = verifications.get(verified?.patchId ?? patch.patchId) ?? (candidate.singlePatch === undefined ? undefined : verifications.get(candidate.singlePatch.patchId));
    if (state === undefined) ready++;
    else if (state.status === "running") verifying++;
    else if (!isVerified(state)) notVerified++;
    if (verified === undefined) continue;
    verifiedPatchIds.push(verified.patchId);
    // The rules the receipt proved, as the export report counts them: a cell the fix does not fully cover stays
    // open, and a rule of another candidate's cell counts once a re-test with this fix in place proved it.
    const proven = verifications.get(verified.patchId);
    for (const ruleId of proven?.status === "done" ? proven.receipt.ruleIdsChecked : []) covered.add(ruleId);
    const span: FamilySpan = candidate.family ?? { range: candidate.subjectKey, cells: 1 };
    const family = families.get(span.range) ?? { cells: span.cells, patched: 0 };
    const written = 1 + (verified.siblings?.length ?? 0);
    families.set(span.range, { cells: family.cells, patched: Math.min(family.cells, family.patched + written) });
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

/**
 * Why a rule that held ran fewer tests than planned: each test was slow
 * ("about 50 ms each"), so DreadSheet ran the tests that fit its time budget.
 */
export function heldReducedText(runs: number, planned: number, costMs: number | undefined): string {
  const each = costMs === undefined ? "" : costMs >= 1 ? ` (about ${formatCount(Math.round(costMs))} ms each)` : " (under 1 ms each)";
  return (
    `Held in ${formatCount(runs)} of ${formatCount(planned)} planned tests. Each test recalculates every formula this rule reads${each}, ` +
    "so DreadSheet ran the tests that fit its time budget."
  );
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

/**
 * Rule ids proven fixed by a passing receipt: every rule a verification
 * checked, including rules of other cells it re-tested with the fix in place.
 */
export function provenRuleIds(verifications: ReadonlyMap<string, VerifyState>): ReadonlySet<string> {
  const proven = new Set<string>();
  for (const state of verifications.values()) if (isVerified(state) && state.status === "done") for (const ruleId of state.receipt.ruleIdsChecked) proven.add(ruleId);
  return proven;
}

/**
 * - `real`, `whatIf`, `chain`: as for `CellDisplayState`.
 * - The subject is `fixed` once every failing rule on it is proven by a
 *   verified fix (`fixedRules` lists its failing rule ids), else `broken`.
 *   A fix that left the subject waiting for another fix, or still broken,
 *   does not make it `fixed`.
 */
export function cellDisplayState(
  key: CellKey,
  active: ActiveFailure | undefined,
  verifications: ReadonlyMap<string, VerifyState>,
  subjectRules?: readonly string[],
): CellDisplayState {
  if (active === undefined) return "real";
  if (key === active.subjectKey) {
    if (subjectRules !== undefined && subjectRules.length > 0) {
      const proven = provenRuleIds(verifications);
      return subjectRules.every((ruleId) => proven.has(ruleId)) ? "fixed" : "broken";
    }
    return active.patchId !== undefined && isVerified(verifications.get(active.patchId)) ? "fixed" : "broken";
  }
  if (key in active.failure.counterexample) return "whatIf";
  if (active.failure.precedents.includes(key)) return "chain";
  return "real";
}

// ---------------------------------------------------------------------------
// Staleness
// ---------------------------------------------------------------------------

/** What an audit ran with: the enabled rules (id and text), the seed, and the workbook's edit version. */
export interface AuditSnapshot {
  readonly rules: string;
  readonly seed: number;
  /** `WorkbookView.version` when the audit started; every edit increases it. */
  readonly edits: number;
}

/** `undefined` when the seed is not a valid integer (no audit can start). */
export function auditSnapshot(rules: readonly RuleRow[], seed: number | undefined, edits = 0): AuditSnapshot | undefined {
  if (seed === undefined) return undefined;
  const enabled = rules.filter((row) => row.enabled && row.compiled.ok).map((row) => `${row.spec.id}\u0001${row.spec.text}`);
  return { rules: enabled.join("\u0002"), seed, edits };
}

/** Why results no longer describe the workbook, or `undefined` while they still do. */
export type StaleReason = "rules" | "edits";

export function staleReason(audited: AuditSnapshot | undefined, current: AuditSnapshot | undefined): StaleReason | undefined {
  if (audited === undefined) return undefined;
  if (current !== undefined && current.edits !== audited.edits) return "edits";
  if (current === undefined || current.rules !== audited.rules || current.seed !== audited.seed) return "rules";
  return undefined;
}

/** Results are stale once the rules, the seed, or the cells differ from the ones the audit ran with. */
export function isStale(audited: AuditSnapshot | undefined, current: AuditSnapshot | undefined): boolean {
  return staleReason(audited, current) !== undefined;
}

/** The sentence that says why results are out of date. */
export function staleText(reason: StaleReason | undefined): string {
  return reason === "edits"
    ? "You edited the workbook after this audit, so these results describe the old values. Start audit again."
    : "The rules or the test ID changed after this audit. Start audit again.";
}

export type ExportReadiness = { readonly ready: true } | { readonly ready: false; readonly reason: string };

export function exportReadiness(coverage: { readonly verifiedPatchIds: readonly string[] } | undefined, stale: boolean | StaleReason | undefined): ExportReadiness {
  if (stale === "edits") return { ready: false, reason: "You edited the workbook after this audit. Start audit again, then verify the fixes before downloading." };
  if (stale !== false && stale !== undefined) {
    return { ready: false, reason: "The rules or the test ID changed after this audit. Start audit again before downloading." };
  }
  if (coverage === undefined || coverage.verifiedPatchIds.length === 0) return { ready: false, reason: "Verify at least one fix first." };
  return { ready: true };
}

// ---------------------------------------------------------------------------
// Narrator: the one status line, with at most one action
// ---------------------------------------------------------------------------

export type NarratorState =
  | { readonly phase: "idle" }
  | { readonly phase: "loading"; readonly fileName: string; readonly stage?: string }
  | {
      readonly phase: "ready";
      readonly fileName: string;
      readonly formulaCount: number;
      readonly inputCount: number;
      readonly ruleCount: number;
      /** Cells the analyst edited. */
      readonly edits?: number;
    }
  | { readonly phase: "running"; readonly rulesDone: number; readonly ruleCount: number; readonly cancelling: boolean }
  | {
      readonly phase: "audited";
      readonly verdict: AuditVerdict;
      readonly coverage?: PatchCoverage;
      readonly stale: boolean | StaleReason;
    }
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
      return {
        text: `No break found in ${formatCount(verdict.total)} ${plural(verdict.total, "rule")}${
          verdict.reduced > 0 ? ` (${formatCount(verdict.reduced)} ran fewer tests than planned: each test is slow here)` : ""
        }.`,
      };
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
      return { text: state.stage === undefined ? `Reading ${state.fileName}…` : `Opening ${state.fileName}: ${state.stage}…` };
    case "ready": {
      if ((state.edits ?? 0) > 0) {
        return {
          text: `You edited ${formatCount(state.edits ?? 0)} ${plural(state.edits ?? 0, "cell")}. Values recalculate as you type; Start audit to re-test the rules on your changes.`,
        };
      }
      if (state.formulaCount === 0) return { text: `Nothing to test: ${state.fileName} has no formulas.` };
      const opened = `Opened ${state.fileName} · ${formatCount(state.formulaCount)} ${plural(state.formulaCount, "formula")} · ${formatCount(state.inputCount)} ${plural(state.inputCount, "input")}`;
      if (state.ruleCount === 0) return { text: `${opened}. No rule was suggested; add one in Logic Rules.`, action: { label: "Add a rule", tab: "rules" } };
      return { text: `${opened} · ${formatCount(state.ruleCount)} suggested ${plural(state.ruleCount, "rule")}. Start audit to stress-test them.` };
    }
    case "running":
      if (state.cancelling) return { text: "Stopping after the current rule…" };
      return { text: `Auditing rule ${formatCount(Math.min(state.rulesDone + 1, Math.max(1, state.ruleCount)))} of ${formatCount(state.ruleCount)}…` };
    case "audited":
      if (state.stale !== false && state.stale !== undefined) {
        return { text: state.stale === "edits" ? "Results are out of date: you edited the workbook. Start audit again." : "Results are out of date: the rules or the test ID changed. Start audit again." };
      }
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

/**
 * "rule I2", "rules I1 and I2", "Rule R1", "rules I1, I2, and I3": ids only right after the word "rule".
 * An id may carry the worker's "~origin" suffix (see `isOriginRuleId`).
 */
const RULE_LIST = /\b[Rr]ules? ((?:[IR]\d+(?:~origin)?)(?:(?:, and |, | and )(?:[IR]\d+(?:~origin)?))*)(?![\w~])/g;

/**
 * The worker proves a guard written into a cell the failing cell reads against that cell's own
 * "no errors" rule, with the id of the failing rule plus "~origin" (session.ts `originRule`).
 * The UI never lists such a rule, so it is named after the guarded cell instead.
 */
export function isOriginRuleId(ruleId: string): boolean {
  return ruleId.endsWith("~origin");
}

/** `sentenceOf` that also names "~origin" rules: "<guarded cell> never shows an error". */
export function withOriginRules(sentenceOf: (ruleId: string) => string | undefined, guardedCell: string): (ruleId: string) => string | undefined {
  return (ruleId) => (isOriginRuleId(ruleId) ? `${guardedCell} never shows an error` : sentenceOf(ruleId));
}

/** Rule ids as "Technical details" lists them: "~origin" rules as "<cell> no-error check". */
export function ruleIdsText(ruleIds: readonly string[], guardedKey: string): string {
  return ruleIds.map((ruleId) => (isOriginRuleId(ruleId) ? `${guardedKey} no-error check` : ruleId)).join(", ");
}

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

const PROMINENT_CODES: ReadonlySet<WorkbookWarning["code"]> = new Set(["VBA_PRESENT", "DATE_1904", "PIVOT_PRESENT", "EXPORT_OMITS_PARTS"]);

/** Load warnings shown as a banner, not only in the collapsed list: macros, 1904 dates, pivot tables, parts a download leaves out. */
export function prominentNotices(warnings: readonly WorkbookWarning[]): string[] {
  return warnings.filter((warning) => PROMINENT_CODES.has(warning.code)).map((warning) => warning.message);
}
