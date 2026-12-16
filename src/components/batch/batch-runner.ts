/**
 * Batch mode's engine (Phase 2 item 2): up to 20 workbooks, two at a time,
 * each opened, audited with its suggested rules, and its fixes verified, as
 * one workbook's tab does it. No React here, so Node tests drive it with the
 * same worker session the browser uses (tests/unit/batch-runner.test.ts).
 *
 * Memory is what could take the tab down, so:
 *   - at most `BATCH_LANES` workbooks are open at once;
 *   - every file gets a worker of its own, ended as soon as the file is done.
 *     That hands back all of its memory, and a worker that crashes takes only
 *     its own file with it;
 *   - a file's bytes are read when its turn comes;
 *   - a finished file leaves its report data behind, never its cells.
 */
import { DEMO_SEED } from "@/core/contracts";
import { type AuditReport, buildReport } from "@/report/report-model";
import type { CutShort, PatchCandidate, ResponseOf, RuleSpec } from "@/worker/protocol";
import type { Progress, Running, StageProgress } from "@/worker/client";
import { candidatesAfterVerify, isVerified, verificationsAfterVerify } from "../audit-state";
import type { VerifyState } from "../types";
import { WorkbookView } from "../workbook-view";

export const MAX_BATCH_FILES = 20;
export const BATCH_LANES = 2;
/** The same audit a workbook tab runs: its default test ID and runs per rule. */
export const BATCH_SEED = DEMO_SEED;
export const BATCH_RUNS = 10_000;

/** The part of `DreadsheetWorkerClient` a batch uses. */
export interface BatchClient {
  load(fileName: string, bytes: ArrayBuffer, onStage?: (progress: StageProgress) => void): Running<ResponseOf<"WORKBOOK_LOADED">>;
  fuzz(seed: number, numRuns: number, rules: readonly RuleSpec[], onProgress: (progress: Progress) => void): Running<ResponseOf<"FUZZ_DONE">>;
  verify(patchId: string): Running<ResponseOf<"PATCH_VERIFIED">>;
  terminate(): void;
}

export interface BatchFile {
  readonly id: string;
  readonly fileName: string;
  readonly byteLength: number;
  /** Reads the file; called once, when its turn comes. */
  readonly read: () => Promise<ArrayBuffer>;
}

export type BatchRowState =
  | { readonly status: "waiting" }
  | { readonly status: "running"; readonly step: string }
  | { readonly status: "done"; readonly report: AuditReport; readonly elapsedMs: number }
  | { readonly status: "failed"; readonly message: string }
  | { readonly status: "stopped" };

export interface BatchOptions {
  /** A new worker for one file; it calls `onCrash` if the worker dies. */
  readonly createClient: (onCrash: (message: string) => void) => BatchClient;
  readonly onRow: (id: string, state: BatchRowState) => void;
  /** Aborting it ends the workers at once; unfinished files become "stopped". */
  readonly signal: AbortSignal;
  readonly lanes?: number;
  readonly numRuns?: number;
  /** When each report was made; the current time unless a test fixes it. */
  readonly now?: () => Date;
}

/** Opens, audits, and verifies one workbook, and returns what its report prints. */
async function auditOne(client: BatchClient, file: BatchFile, options: BatchOptions, step: (text: string) => void): Promise<AuditReport> {
  step("Opening");
  const bytes = await file.read();
  const loaded = await client.load(file.fileName, bytes, (progress) => step(progress.stage)).promise;
  const view = new WorkbookView(loaded.snapshot);
  const specs = loaded.rules.filter((rule) => rule.ok).map((rule) => rule.spec);

  step(`Testing ${specs.length} ${specs.length === 1 ? "rule" : "rules"}`);
  const result = await client.fuzz(BATCH_SEED, options.numRuns ?? BATCH_RUNS, specs, (progress) => step(`Testing rules, ${progress.rulesDone} of ${progress.ruleCount} done`)).promise;

  // "Verify all" of the Patch & Export panel: every fix once, then those a verification adds.
  let candidates: PatchCandidate[] = [...result.candidates];
  let verifications = new Map<string, VerifyState>();
  let cutShort: readonly CutShort[] = [];
  const tried = new Set<string>();
  const nextPatch = () =>
    candidates.find(({ patch, singlePatch }) => {
      if (patch === undefined || tried.has(patch.patchId)) return false;
      return !isVerified(verifications.get(patch.patchId)) && !(singlePatch !== undefined && isVerified(verifications.get(singlePatch.patchId)));
    })?.patch;
  for (let patch = nextPatch(); patch !== undefined; patch = nextPatch()) {
    tried.add(patch.patchId);
    step(`Verifying fix ${tried.size} of ${Math.max(tried.size, candidates.filter((candidate) => candidate.patch !== undefined).length)}`);
    try {
      const verified = await client.verify(patch.patchId).promise;
      candidates = candidatesAfterVerify(candidates, patch.patchId, verified);
      verifications = verificationsAfterVerify(verifications, patch.patchId, verified);
      cutShort = verified.cutShort ?? [];
    } catch (error) {
      if (options.signal.aborted) throw error;
      // One fix that could not be verified is a line in the report, not the end of the file's audit.
      verifications = new Map(verifications).set(patch.patchId, { status: "error", code: "INTERNAL", message: messageOf(error) });
    }
  }

  return buildReport({
    view,
    scan: loaded.scan,
    ...(loaded.links === undefined ? {} : { links: loaded.links }),
    rules: loaded.rules.map((compiled) => ({ spec: compiled.spec, compiled, enabled: true })),
    result: { ...result, candidates },
    verifications,
    cutShort,
    generatedAt: (options.now?.() ?? new Date()).toISOString(),
  });
}

function messageOf(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

/**
 * Audits `files` in order, `BATCH_LANES` at a time, and reports each change of
 * a file's state. Resolves when every file is done, failed, or stopped; a file
 * that fails never stops the others.
 */
export async function runBatch(files: readonly BatchFile[], options: BatchOptions): Promise<void> {
  const queue = [...files];
  const open = new Set<BatchClient>();
  const stop = () => {
    for (const client of open) client.terminate();
  };
  options.signal.addEventListener("abort", stop);
  const lane = async () => {
    for (let file = queue.shift(); file !== undefined; file = queue.shift()) {
      if (options.signal.aborted) {
        options.onRow(file.id, { status: "stopped" });
        continue;
      }
      const { id } = file;
      const started = performance.now();
      // Nothing is shown for a file after its result: a crashed worker's leftovers stay silent.
      let live = true;
      const step = (text: string) => {
        if (live && !options.signal.aborted) options.onRow(id, { status: "running", step: text });
      };
      let client: BatchClient | undefined;
      let end: BatchRowState;
      try {
        // A dead worker answers no request, so its crash ends the file rather than the request in flight.
        let crashed: (error: Error) => void = () => undefined;
        const crash = new Promise<never>((_, reject) => {
          crashed = reject;
        });
        client = options.createClient((message) => crashed(new Error(message)));
        open.add(client);
        const report = await Promise.race([auditOne(client, file, options, step), crash]);
        end = { status: "done", report, elapsedMs: Math.round(performance.now() - started) };
      } catch (error) {
        end = { status: "failed", message: messageOf(error) };
      }
      live = false;
      if (client !== undefined) {
        open.delete(client);
        client.terminate();
      }
      options.onRow(id, options.signal.aborted && end.status !== "done" ? { status: "stopped" } : end);
    }
  };
  try {
    await Promise.all(Array.from({ length: Math.min(options.lanes ?? BATCH_LANES, Math.max(1, files.length)) }, lane));
  } finally {
    options.signal.removeEventListener("abort", stop);
  }
}
