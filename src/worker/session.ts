/**
 * Worker session: one loaded workbook and the handlers behind each request.
 *
 * Every result comes from `src/core/`: `loadWorkbook`, `runInstantScan`,
 * `compileRules`, `runFuzzJob`, `synthesizePatch`, `verifyPatch`, and
 * `exportPatched`. This module adds only orchestration: input detection,
 * rule inference, per-rule job configs, progress, and cancellation.
 *
 * No worker or DOM globals here, so Vitest can drive a session in Node.
 * `dreadsheet.worker.ts` adapts it to `postMessage`.
 */
import { systemClock } from "../core/clock";
import {
  type CellKey,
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
import { INTERACTIVE_TIME_LIMIT_MS, isFuzzPreError, runFuzzJob } from "../core/fuzz-engine";
import { runInstantScan } from "../core/instant-scan";
import { isPatchVerifyError, type PatchVerifyErrorCode, synthesizePatch, verifyPatch } from "../core/patch-verifier";
import { isLoadError, type LoadResult, loadWorkbook } from "../core/workbook-adapter";
import { exportPatched, isExportError } from "../core/xlsx-exporter";
import { ruleOperands, WorkbookGraph } from "./graph";
import { detectInputs } from "./inputs";
import type { CompiledRule, DetectedInput, PatchCandidate, ResponseOf, RuleOutcome, RuleSpec } from "./protocol";
import { compileOne, inferRules } from "./rules";

/** Largest run count a request may ask for. The UI asks for 10,000. */
export const MAX_NUM_RUNS = 100_000;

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
}

interface Verified {
  readonly patch: PatchProposal;
  readonly receipt: VerificationReceipt;
}

function now(): number {
  return globalThis.performance?.now() ?? 0;
}

function patchedFileName(fileName: string): string {
  const base = fileName.replace(/\.xlsx$/i, "");
  return `${base}.patched.xlsx`;
}

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  const copy = new ArrayBuffer(bytes.byteLength);
  new Uint8Array(copy).set(bytes);
  return copy;
}

function isSafeSeed(seed: unknown): seed is number {
  return typeof seed === "number" && Number.isSafeInteger(seed);
}

export class Session {
  private loaded: Loaded | undefined;
  private readonly verified = new Map<string, Verified>();
  private jobCounter = 0;

  /** Releases the HF_Instance. The session is empty afterward. */
  dispose(): void {
    this.loaded?.result.hf.destroy();
    this.loaded = undefined;
    this.verified.clear();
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
      loaded = { fileName, bytes, result, graph, inputs };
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

    const outcomes = new Map<string, RuleOutcome>();
    const runnable: { ast: EarsRuleAst; subjectKey: CellKey }[] = [];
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

    const inputsBySubject = this.subjectInputs(runnable);
    const toRun = runnable.filter(({ ast, subjectKey }) => {
      if ((inputsBySubject.get(subjectKey) ?? []).length > 0) return true;
      outcomes.set(ast.id, { kind: "skipped", ruleId: ast.id, message: `No detected input reaches ${subjectKey}.` });
      return false;
    });

    const plannedRuns = numRuns * toRun.length;
    let runsCompleted = 0;
    let interrupted = false;
    let resolvedSeed: number = mode === "demo" ? DEMO_SEED : seed;
    const passedRuleIds: string[] = [];
    const failures: FuzzFailureReport[] = [];
    const ran: { ast: EarsRuleAst; subjectKey: CellKey }[] = [];

    for (const [index, rule] of toRun.entries()) {
      hooks.onProgress?.({ runsCompleted, numRuns: plannedRuns, rulesDone: index, ruleCount: toRun.length, nextRuleId: rule.ast.id });
      await hooks.yieldControl?.();
      if (hooks.isCancelled?.() === true) throw new SessionError("CANCELLED", `Fuzz ${jobId} was cancelled after ${index} of ${toRun.length} rules.`);

      const config: FuzzJobConfig = { ...base, inputs: inputsBySubject.get(rule.subjectKey) ?? [], rules: [rule.ast] };
      const summary = runFuzzJob(model, hf, ledger, config, systemClock);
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
    hooks.onProgress?.({ runsCompleted, numRuns: plannedRuns, rulesDone: toRun.length, ruleCount: toRun.length });

    const summary: FuzzJobSummary = { jobId, seed: resolvedSeed, runsCompleted, interrupted, passedRuleIds, failures };
    const candidates = this.candidates(ran, failures, inputsBySubject, { ...base, seed: resolvedSeed });
    return {
      summary,
      outcomes: specs.map((spec) => outcomes.get(spec.id) ?? { kind: "skipped", ruleId: spec.id, message: "Not run." }),
      candidates,
      numRuns,
      timeLimitMs: INTERACTIVE_TIME_LIMIT_MS,
      elapsedMs: Math.round(now() - started),
    };
  }

  async verify(patch: PatchProposal, config: FuzzJobConfig): Promise<VerifiedPayload> {
    const loaded = this.require();
    const started = now();
    const receipt = await verifyPatch(loaded.result.model, patch, config, systemClock);
    if (isPatchVerifyError(receipt)) {
      throw new SessionError(receipt.code === "ENGINE_FAILED" ? "ENGINE_FAILED" : "PATCH_NOT_VERIFIED", receipt.message, receipt.code);
    }
    this.verified.set(patch.patchId, { patch, receipt });
    return { receipt, elapsedMs: Math.round(now() - started) };
  }

  /** Exports only patches this session verified itself; `exportPatched` refuses any without a passing receipt. */
  async exportXlsx(patchIds: readonly string[]): Promise<ExportedPayload> {
    const loaded = this.require();
    const patches = patchIds.map((patchId) => {
      const entry = this.verified.get(patchId);
      if (entry === undefined) throw new SessionError("PATCH_NOT_VERIFIED", `Patch ${patchId} has no verification receipt in this session.`);
      return entry;
    });
    const result = await exportPatched(loaded.bytes, loaded.result.model, patches);
    if (isExportError(result)) throw new SessionError(result.code, result.message);
    return { fileName: patchedFileName(loaded.fileName), bytes: toArrayBuffer(result.bytes), receipts: result.receipts };
  }

  private require(): Loaded {
    if (this.loaded === undefined) throw new SessionError("NO_WORKBOOK", "Load a workbook first.");
    return this.loaded;
  }

  /**
   * Inputs per subject cell: detected inputs that reach any cell a rule on
   * that subject names, plus the varied input of a monotonic rule. Workbook
   * order, so the arbitrary (and every counterexample) is stable.
   */
  private subjectInputs(rules: readonly { ast: EarsRuleAst; subjectKey: CellKey }[]): Map<CellKey, FuzzInput[]> {
    const loaded = this.require();
    const reached = new Map<CellKey, Set<CellKey>>();
    for (const { ast, subjectKey } of rules) {
      const keys = ruleOperands(ast)
        .map((operand) => loaded.graph.operandKey(operand))
        .filter((key): key is CellKey => key !== undefined);
      const set = reached.get(subjectKey) ?? new Set<CellKey>();
      for (const key of loaded.graph.closure(keys)) set.add(key);
      reached.set(subjectKey, set);
    }
    const result = new Map<CellKey, FuzzInput[]>();
    for (const [subjectKey, keys] of reached) {
      result.set(
        subjectKey,
        loaded.inputs.filter((input) => keys.has(input.key)).map((input) => input.input),
      );
    }
    return result;
  }

  private candidates(
    ran: readonly { ast: EarsRuleAst; subjectKey: CellKey }[],
    failures: readonly FuzzFailureReport[],
    inputsBySubject: ReadonlyMap<CellKey, FuzzInput[]>,
    base: Omit<FuzzJobConfig, "inputs" | "rules">,
  ): PatchCandidate[] {
    const loaded = this.require();
    const { model, ledger } = loaded.result;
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
      const synthesis = synthesizePatch(model, ledger, group, rules);
      candidates.push(
        "patch" in synthesis
          ? { subjectKey, ruleIds, patch: synthesis.patch, verifyConfig }
          : { subjectKey, ruleIds, reason: synthesis.reason, verifyConfig },
      );
    }
    return candidates;
  }
}
