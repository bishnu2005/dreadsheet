/**
 * Worker session: one loaded workbook and the handlers behind each request.
 *
 * Every result comes from `src/core/`: `loadWorkbook`, `runInstantScan`,
 * `compileRules`, `runFuzzJob`, `synthesizePatch`, `verifyPatch`, and
 * `exportPatched`. This module adds only orchestration: input detection,
 * rule inference, per-rule job configs, progress, cancellation, and the
 * export check (re-load the patched bytes and fuzz every audited rule again).
 *
 * No worker or DOM globals here, so Vitest can drive a session in Node.
 * `dreadsheet.worker.ts` adapts it to `postMessage`.
 */
import { systemClock } from "../core/clock";
import {
  type CellKey,
  type CellScalar,
  type CellTrustEntry,
  DEMO_SEED,
  type EarsRuleAst,
  type FuzzFailureReport,
  type FuzzInput,
  type FuzzJobConfig,
  type FuzzJobSummary,
  type PatchProposal,
  type VerificationReceipt,
  type WorkerErrorCode,
} from "../core/contracts";
import { assignmentChecker, INTERACTIVE_TIME_LIMIT_MS, isFuzzPreError, runFuzzJob } from "../core/fuzz-engine";
import { engineFormula, toScalar } from "../core/hf-parity";
import { runInstantScan } from "../core/instant-scan";
import { FamilyIndex } from "../core/patch-family";
import {
  isPatchVerifyError,
  type PatchVerifyErrorCode,
  synthesizePatch,
  VERIFY_NUM_RUNS,
  verifyPatch,
} from "../core/patch-verifier";
import { scalarEqual } from "../core/scalar";
import { isLoadError, type LoadResult, loadWorkbook } from "../core/workbook-adapter";
import { exportPatched, isExportError } from "../core/xlsx-exporter";
import { ruleOperands, WorkbookGraph } from "./graph";
import { detectInputs } from "./inputs";
import { canScope, scopeModel, scopeWorkbook, type ScopedWorkbook } from "./scope";
import type {
  CompiledRule,
  DetectedInput,
  ExportCoverage,
  InputScope,
  ParityWarning,
  PatchCandidate,
  ResponseOf,
  RuleOutcome,
  RuleSpec,
  UncoveredFamily,
} from "./protocol";
import { compileOne, inferRules } from "./rules";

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

/** How many changed cells an export report lists by name. */
const MAX_LISTED_CELLS = 20;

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
export type FuzzDonePayload = Payload<ResponseOf<"FUZZ_DONE">>;
export type FuzzProgressPayload = Payload<ResponseOf<"FUZZ_PROGRESS">>;
export type VerifiedPayload = Payload<ResponseOf<"PATCH_VERIFIED">>;
export type ExportedPayload = Payload<ResponseOf<"XLSX_EXPORTED">>;

export interface RunHooks {
  readonly onProgress?: (progress: FuzzProgressPayload) => void;
  /** Checked between rules. A `true` stops the run with CANCELLED. */
  readonly isCancelled?: () => boolean;
  /** Lets queued messages (CANCEL_RUN) through between rules. */
  readonly yieldControl?: () => Promise<void>;
}

interface Loaded {
  readonly fileName: string;
  /** The uploaded bytes, kept for export. Core calls copy before reading. */
  readonly bytes: ArrayBuffer;
  readonly result: LoadResult;
  readonly graph: WorkbookGraph;
  readonly inputs: readonly DetectedInput[];
  /** Rules may run on scoped copies of the workbook (see scope.ts). */
  readonly scopable: boolean;
  readonly trust: ReadonlyMap<CellKey, CellTrustEntry>;
  readonly families: FamilyIndex;
}

interface Verified {
  readonly patch: PatchProposal;
  readonly receipt: VerificationReceipt;
}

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
  /** Failures of the audit by subject cell, for the value a verified fix gives under the failing example. */
  readonly failuresBySubject: ReadonlyMap<CellKey, readonly FuzzFailureReport[]>;
  readonly parityWarnings: readonly ParityWarning[];
}

function now(): number {
  return globalThis.performance?.now() ?? 0;
}

function baseName(fileName: string): string {
  return fileName.replace(/\.xlsx$/i, "").replace(/\.(?:verified|partially-patched|patched)$/i, "");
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

export class Session {
  private loaded: Loaded | undefined;
  private readonly verified = new Map<string, Verified>();
  /** Patch id -> afterFormula of every proposal the last audit synthesized. */
  private readonly synthesized = new Map<string, string>();
  private audit: Audit | undefined;
  private jobCounter = 0;

  /** Releases the HF_Instance. The session is empty afterward. */
  dispose(): void {
    this.loaded?.result.hf.destroy();
    this.loaded = undefined;
    this.verified.clear();
    this.synthesized.clear();
    this.audit = undefined;
  }

  async load(fileName: string, bytes: ArrayBuffer): Promise<LoadedPayload> {
    const started = now();
    const result = await loadWorkbook(bytes, fileName);
    if (isLoadError(result)) throw new SessionError(result.code, result.message);
    let payload: LoadedPayload;
    let loaded: Loaded;
    try {
      const scan = runInstantScan(result.model, result.hf);
      const graph = new WorkbookGraph(result.model, result.hf);
      const inputs = detectInputs(result.model, graph);
      const loopCells = new Set<CellKey>(scan.loops.flatMap((loop) => loop.cells.map((ref) => `${ref.sheet}!${ref.address}` as const)));
      const rules = inferRules(result.model, result.ledger, graph, inputs, loopCells);
      loaded = {
        fileName,
        bytes,
        result,
        graph,
        inputs,
        scopable: canScope(result.model, result.hf),
        trust: new Map(result.ledger.map((entry) => [`${entry.ref.sheet}!${entry.ref.address}` as CellKey, entry])),
        families: new FamilyIndex(result.model),
      };
      payload = {
        model: result.model,
        ledger: result.ledger,
        scan,
        inputs,
        rules,
        elapsedMs: Math.round(now() - started),
      };
    } catch (error) {
      result.hf.destroy();
      throw new SessionError("ENGINE_FAILED", error instanceof Error ? error.message : String(error));
    }
    // Only a successful load replaces the previous workbook.
    this.dispose();
    this.loaded = loaded;
    return payload;
  }

  compile(rules: readonly RuleSpec[]): CompiledRule[] {
    const loaded = this.require();
    return rules.map((spec) => compileOne(spec, loaded.result.model, loaded.result.ledger, loaded.graph));
  }

  /**
   * One `runFuzzJob` call per rule, so progress and cancellation happen
   * between rules. Rules on the same subject cell share one input set, so
   * each rule's result equals what a single job over that subject's rules
   * would give (every rule is its own seeded `fc.check`), and the subject's
   * `verifyConfig` reproduces the same counterexamples.
   */
  async runFuzz(seed: number, numRuns: number, specs: readonly RuleSpec[], hooks: RunHooks = {}): Promise<FuzzDonePayload> {
    const loaded = this.require();
    const { model, ledger, hf } = loaded.result;
    if (!isSafeSeed(seed)) throw new SessionError("INTERNAL", `The seed must be an integer, got ${String(seed)}.`);
    if (!Number.isSafeInteger(numRuns) || numRuns < 1 || numRuns > MAX_NUM_RUNS) {
      throw new SessionError("INTERNAL", `numRuns must be an integer from 1 to ${MAX_NUM_RUNS}, got ${String(numRuns)}.`);
    }
    const started = now();
    const jobId = `job-${++this.jobCounter}`;
    const mode = seed === DEMO_SEED ? "demo" : "explore";
    const base = { jobId, mode, seed, numRuns, timeLimitMs: INTERACTIVE_TIME_LIMIT_MS } as const;
    // A new audit makes earlier verifications stale: their candidates belong to the previous run.
    this.audit = undefined;
    this.verified.clear();
    this.synthesized.clear();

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

    // Each subject's rules run on a workbook scoped to what they read; same values, cheaper runs.
    const lastUse = new Map<CellKey, number>(toRun.map((rule, i) => [rule.subjectKey, i]));
    const open = new Map<CellKey, ScopedWorkbook>();
    try {
      for (const [index, rule] of toRun.entries()) {
        hooks.onProgress?.({ runsCompleted, numRuns: plannedRuns, rulesDone: index, ruleCount: toRun.length, nextRuleId: rule.ast.id });
        await hooks.yieldControl?.();
        if (hooks.isCancelled?.() === true) throw new SessionError("CANCELLED", `The audit was stopped after ${index} of ${toRun.length} rules.`);

        let scoped = open.get(rule.subjectKey);
        if (scoped === undefined) {
          scoped = scopeWorkbook({ model, ledger, hf }, loaded.graph, ruleKeys.get(rule.subjectKey) ?? [], loaded.scopable);
          open.set(rule.subjectKey, scoped);
        }
        const config: FuzzJobConfig = { ...base, inputs: inputsBySubject.get(rule.subjectKey) ?? [], rules: [rule.ast] };
        const summary = runFuzzJob(scoped.model, scoped.hf, scoped.ledger, config, systemClock);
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
        if (summary.interrupted) interrupted = true;
        const failure = summary.failures[0];
        if (failure !== undefined) {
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
        } else {
          outcomes.set(rule.ast.id, { kind: "interrupted", ruleId: rule.ast.id, runsCompleted: summary.runsCompleted });
        }
      }
    } finally {
      for (const scoped of open.values()) scoped.release();
    }
    hooks.onProgress?.({ runsCompleted, numRuns: plannedRuns, rulesDone: toRun.length, ruleCount: toRun.length });

    const summary: FuzzJobSummary = { jobId, seed: resolvedSeed, runsCompleted, interrupted, passedRuleIds, failures };
    const auditBase = { ...base, seed: resolvedSeed };
    const candidates = this.candidates(ran, failures, inputsBySubject, auditBase);
    const subjectOf = new Map(ran.map((rule) => [rule.ast.id, rule.subjectKey]));
    const failuresBySubject = new Map<CellKey, FuzzFailureReport[]>();
    for (const failure of failures) {
      const subject = subjectOf.get(failure.ruleId);
      if (subject !== undefined) failuresBySubject.set(subject, [...(failuresBySubject.get(subject) ?? []), failure]);
    }
    this.audit = {
      jobId,
      base: auditBase,
      ran,
      inputsBySubject,
      ruleKeys,
      outcomes: new Map([...outcomes].map(([ruleId, outcome]) => [ruleId, outcome.kind])),
      failuresBySubject,
      parityWarnings,
    };
    const ranSubjects = new Set(toRun.map((rule) => rule.subjectKey));
    return {
      summary,
      outcomes: specs.map((spec) => outcomes.get(spec.id) ?? { kind: "skipped", ruleId: spec.id, message: "Not run." }),
      candidates,
      parityWarnings,
      scopes: scopes.filter((scope) => ranSubjects.has(scope.subjectKey)),
      numRuns,
      timeLimitMs: INTERACTIVE_TIME_LIMIT_MS,
      elapsedMs: Math.round(now() - started),
    };
  }

  /**
   * Fix_Property and Preservation_Property for one patch. A proposal this
   * session synthesized reads only cells its original formula reads (guard
   * operands are slices of it), so it is verified on the workbook scoped to
   * what `config.rules` and the patched cell read. Any other patch could read
   * cells outside that scope, so it is verified on the full workbook. The
   * export check later repeats every rule on the full file either way.
   */
  async verify(patch: PatchProposal, config: FuzzJobConfig): Promise<VerifiedPayload> {
    const loaded = this.require();
    const started = now();
    let model = loaded.result.model;
    if (this.synthesized.get(patch.patchId) === patch.afterFormula) {
      const keys: CellKey[] = [`${patch.target.sheet}!${patch.target.address}`];
      for (const rule of Array.isArray(config.rules) ? config.rules : []) {
        for (const operand of ruleOperands(rule)) {
          const key = loaded.graph.operandKey(operand);
          if (key !== undefined) keys.push(key);
        }
      }
      model = scopeModel(loaded.result, loaded.graph, keys, loaded.scopable).model;
    }
    const receipt = await verifyPatch(model, patch, config, systemClock);
    if (isPatchVerifyError(receipt)) {
      throw new SessionError(receipt.code === "ENGINE_FAILED" ? "ENGINE_FAILED" : "PATCH_NOT_VERIFIED", receipt.message, receipt.code);
    }
    this.verified.set(patch.patchId, { patch, receipt });
    const fixedValue = receipt.passed ? this.fixedValue(patch, config) : undefined;
    return {
      receipt,
      preservationRuns: VERIFY_NUM_RUNS,
      ...(fixedValue === undefined ? {} : { fixedValue }),
      elapsedMs: Math.round(now() - started),
    };
  }

  /**
   * What the patched formula returns under the audit's first failing example for its cell, on the
   * session's instance (the failing inputs are written, the formula is evaluated without being stored,
   * and the inputs are restored). `undefined` when there is no failure for the cell or it cannot be evaluated.
   */
  private fixedValue(patch: PatchProposal, config: FuzzJobConfig): CellScalar | undefined {
    const { model, hf, ledger } = this.require().result;
    const failure = this.audit?.failuresBySubject.get(`${patch.target.sheet}!${patch.target.address}`)?.[0];
    const sheet = hf.getSheetId(patch.target.sheet);
    if (failure === undefined || sheet === undefined) return undefined;
    const checker = assignmentChecker(model, hf, ledger, { ...config, rules: [] });
    if (isFuzzPreError(checker)) return undefined;
    try {
      checker.write(failure.counterexample);
      const raw = hf.calculateFormula(`=${engineFormula(patch.afterFormula)}`, sheet);
      return Array.isArray(raw) ? undefined : toScalar(raw);
    } catch {
      return undefined;
    } finally {
      checker.restore();
    }
  }

  /**
   * Writes the listed patches, all of which this session verified itself
   * (`exportPatched` refuses any without a passing receipt), then checks the
   * file it is about to hand over: it re-loads the bytes and fuzzes every
   * audited rule again with the audit's seed, runs, inputs, and domains, and
   * compares every formula cell's loaded value with the original.
   *
   * - `<name>.verified.xlsx`: every rule that broke in the audit has its own verified patch and
   *   passes on the file, every identical sibling formula of a patched cell is patched as well,
   *   and no broken or patched cell is Divergent.
   * - `<name>.patched.xlsx`: all of that except parity: a broken or patched cell is Divergent,
   *   so DreadSheet's proof used values Excel does not show.
   * - `<name>.partially-patched.xlsx`: a broken rule has no verified patch of its own, still
   *   breaks, or a patched cell has unpatched identical siblings.
   * - refused (`PATCH_NOT_VERIFIED`): a rule that held in the audit breaks on the
   *   file, or a loaded value changed although every rule held as loaded.
   */
  async exportXlsx(patchIds: readonly string[]): Promise<ExportedPayload> {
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
    const written = await exportPatched(loaded.bytes, loaded.result.model, patches);
    if (isExportError(written)) throw new SessionError(written.code, written.message);

    const reloaded = await loadWorkbook(written.bytes, loaded.fileName);
    if (isLoadError(reloaded)) {
      throw new SessionError("ENGINE_FAILED", `The patched workbook could not be opened again for the check: ${reloaded.message}`);
    }
    // A rule counts as patched only through a verified patch of its own (the receipt's checked rules).
    const ownPatched = new Set(patches.flatMap((entry) => entry.receipt.ruleIdsChecked));
    let coverage: ExportCoverage;
    try {
      coverage = this.recheck(audit, reloaded, ownPatched, patches);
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
      elapsedMs: Math.round(now() - started),
    };
  }

  private require(): Loaded {
    if (this.loaded === undefined) throw new SessionError("NO_WORKBOOK", "Load a workbook first.");
    return this.loaded;
  }

  /**
   * The export check: every audited rule on the re-loaded file (each on that
   * file scoped to what the rule reads, built from the re-loaded bytes), then
   * the loaded value of every formula cell of the full file.
   */
  private recheck(audit: Audit, reloaded: LoadResult, ownPatched: ReadonlySet<string>, patches: readonly Verified[]): ExportCoverage {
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
        let scoped = open.get(rule.subjectKey);
        if (scoped === undefined) {
          scoped = scopeWorkbook(reloaded, graph, audit.ruleKeys.get(rule.subjectKey) ?? [rule.subjectKey], scopable);
          open.set(rule.subjectKey, scoped);
        }
        const config: FuzzJobConfig = {
          ...audit.base,
          jobId: `${audit.jobId}-export`,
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
    return this.coverage(audit, reloaded, loaded, patches, { failed, patchedRuleIds, unpatchedRuleIds, alsoPassingRuleIds, regressions });
  }

  /** Files one rule's result on the exported workbook against its audit outcome. */
  private tally(
    audit: Audit,
    rule: AuditedRule,
    summary: FuzzJobSummary,
    ownPatched: ReadonlySet<string>,
    lists: Tally,
  ): void {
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
   * The formula families of the patched cells: every member counts, so a guard on one row of a
   * 3,000-row column is reported as 1 of 3,000 and blocks the `.verified.xlsx` name.
   */
  private familyCoverage(patches: readonly Verified[]): { familyCells: number; patchedFamilyCells: number; uncoveredFamilies: UncoveredFamily[] } {
    const { families } = this.require();
    const targets = new Set<CellKey>(patches.map(({ patch }): CellKey => `${patch.target.sheet}!${patch.target.address}`));
    const seen = new Map<string, { cells: number; patched: number }>();
    for (const target of targets) {
      const family = families.familyOf(target);
      if (seen.has(family.range)) continue;
      seen.set(family.range, { cells: family.cells, patched: family.members.filter((member) => targets.has(member)).length });
    }
    let familyCells = 0;
    let patchedFamilyCells = 0;
    const uncoveredFamilies: UncoveredFamily[] = [];
    for (const [range, { cells, patched }] of seen) {
      familyCells += cells;
      patchedFamilyCells += patched;
      if (patched < cells) uncoveredFamilies.push({ range, cells, patched });
    }
    return { familyCells, patchedFamilyCells, uncoveredFamilies };
  }

  /** Refuses regressions and changed loaded values; otherwise the coverage of the exported file. */
  private coverage(audit: Audit, reloaded: LoadResult, loaded: Loaded, patches: readonly Verified[], lists: Tally): ExportCoverage {
    const { failed, patchedRuleIds, unpatchedRuleIds, alsoPassingRuleIds, regressions } = lists;
    if (regressions.length > 0) {
      throw new SessionError(
        "PATCH_NOT_VERIFIED",
        `Applied together, the verified fixes break ${listed(regressions)}, so the workbook was not exported.`,
      );
    }

    // Loaded values: every formula cell of the original against the same cell of the file.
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
    if (changed.length > 0 && this.passesAsLoaded(audit)) {
      throw new SessionError(
        "PATCH_NOT_VERIFIED",
        `The patched workbook changes your current value of ${changed.slice(0, 3).join(", ")}` +
          `${changed.length > 3 ? ` and ${changed.length - 3} more cells` : ""}, so it was not exported.`,
      );
    }
    // Parity: Divergent broken subjects and patched cells; DreadSheet's proof uses its own values there.
    const failedSet = new Set(failed);
    const relevant = new Set<CellKey>(patches.map(({ patch }): CellKey => `${patch.target.sheet}!${patch.target.address}`));
    for (const rule of audit.ran) if (failedSet.has(rule.ast.id)) relevant.add(rule.subjectKey);
    const parityWarnings = audit.parityWarnings.filter((warning) => relevant.has(warning.cell));
    return {
      failures: failed.length,
      patched: patchedRuleIds.length,
      patchedRuleIds,
      unpatchedRuleIds,
      alsoPassingRuleIds,
      ...this.familyCoverage(patches),
      parityWarnings,
      seed: audit.base.seed,
      numRuns: audit.base.numRuns,
      rulesChecked: audit.ran.length,
      preservedCells: formulaCells - changed.length,
      formulaCells,
      fixedCells: changed.slice(0, MAX_LISTED_CELLS),
    };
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
      const depth = loaded.graph.distances(keys);
      const reached = loaded.inputs.filter((input) => depth.has(input.key));
      const chosen = reached.length <= MAX_INPUTS_PER_SUBJECT ? reached : this.prioritize(reached, keys, depth);
      inputs.set(subjectKey, chosen.map((input) => input.input));
      scopes.push({ subjectKey, reached: reached.length, fuzzed: chosen.length });
    }
    return { inputs, scopes, ruleKeys: named };
  }

  /**
   * The MAX_INPUTS_PER_SUBJECT inputs most likely to move the subject:
   * inputs a rule names, then fewer precedent steps from the rule's cells,
   * then inputs a formula names as a cell (a driver such as `Units`) before
   * ones reached only through a range (a row of a data table), then defined
   * names, then workbook order. Returned in workbook order.
   */
  private prioritize(reached: readonly DetectedInput[], ruleKeys: ReadonlySet<CellKey>, depth: ReadonlyMap<CellKey, number>): DetectedInput[] {
    const { graph } = this.require();
    const single = new Set<CellKey>();
    for (const key of depth.keys()) for (const precedent of graph.directSingles(key)) single.add(precedent);
    const rank = (input: DetectedInput): readonly number[] => [
      ruleKeys.has(input.key) ? 0 : 1,
      depth.get(input.key) ?? Number.MAX_SAFE_INTEGER,
      single.has(input.key) ? 0 : 1,
      graph.nameOf(input.key) === undefined ? 1 : 0,
    ];
    const order = new Map(reached.map((input, i) => [input.key, i]));
    const ranked = reached
      .map((input) => ({ input, rank: rank(input), order: order.get(input.key) ?? 0 }))
      .sort((a, b) => {
        for (let i = 0; i < a.rank.length; i++) if (a.rank[i] !== b.rank[i]) return a.rank[i] - b.rank[i];
        return a.order - b.order;
      })
      .slice(0, MAX_INPUTS_PER_SUBJECT);
    return ranked.sort((a, b) => a.order - b.order).map((entry) => entry.input);
  }

  private candidates(
    ran: readonly AuditedRule[],
    failures: readonly FuzzFailureReport[],
    inputsBySubject: ReadonlyMap<CellKey, readonly FuzzInput[]>,
    base: Omit<FuzzJobConfig, "inputs" | "rules">,
  ): PatchCandidate[] {
    const loaded = this.require();
    const { model, ledger, hf } = loaded.result;
    const subjectOf = new Map(ran.map((rule) => [rule.ast.id, rule.subjectKey]));
    const rules = ran.map((rule) => rule.ast);
    const bySubject = new Map<CellKey, FuzzFailureReport[]>();
    for (const failure of failures) {
      const key = subjectOf.get(failure.ruleId);
      if (key === undefined) continue;
      bySubject.set(key, [...(bySubject.get(key) ?? []), failure]);
    }
    const candidates: PatchCandidate[] = [];
    for (const [subjectKey, group] of bySubject) {
      const verifyConfig: FuzzJobConfig = {
        ...base,
        inputs: inputsBySubject.get(subjectKey) ?? [],
        rules: ran.filter((rule) => rule.subjectKey === subjectKey).map((rule) => rule.ast),
      };
      const ruleIds = group.map((failure) => failure.ruleId);
      // The session's own instance: no rebuild per candidate; the synthesizer restores every input it writes.
      const synthesis = synthesizePatch(model, ledger, group, rules, undefined, { hf });
      if ("patch" in synthesis) this.synthesized.set(synthesis.patch.patchId, synthesis.patch.afterFormula);
      const { range, cells } = loaded.families.familyOf(subjectKey);
      const family = { range, cells };
      candidates.push(
        "patch" in synthesis
          ? { subjectKey, ruleIds, patch: synthesis.patch, family, verifyConfig }
          : { subjectKey, ruleIds, reason: synthesis.reason, family, verifyConfig },
      );
    }
    return candidates;
  }
}
