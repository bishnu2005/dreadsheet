/**
 * Main-thread client for `dreadsheet.worker.ts`: one client, one worker, one
 * workbook tab. Imports protocol types only, so ExcelJS, HyperFormula, and
 * fast-check stay in the worker chunk. `terminate` ends the worker and
 * releases all of its memory at once, which is how a tab closes and how a
 * load is cancelled.
 */
import type { WorkerErrorCode } from "../core/contracts";
import type { CellInput, ResponseOf, RuleSpec, WorkerRequestMessage, WorkerResponseMessage } from "./protocol";

export class WorkerRequestError extends Error {
  constructor(
    readonly code: WorkerErrorCode,
    message: string,
    readonly coreCode?: string,
  ) {
    super(message);
    this.name = "WorkerRequestError";
  }
}

export type Progress = ResponseOf<"FUZZ_PROGRESS">;
/** A stage of a load, verification, or export. */
export type StageProgress = ResponseOf<"PROGRESS">;

interface Pending {
  readonly expect: WorkerResponseMessage["type"];
  readonly resolve: (message: WorkerResponseMessage) => void;
  readonly reject: (error: Error) => void;
  readonly onProgress?: (progress: Progress) => void;
  readonly onStage?: (progress: StageProgress) => void;
}

type RequestBody<T extends WorkerRequestMessage["type"]> = Omit<Extract<WorkerRequestMessage, { type: T }>, "requestId">;

/** A request in flight: its id (for cancelling) and its answer. */
export interface Running<T> {
  readonly requestId: string;
  readonly promise: Promise<T>;
}

function createWorker(): Worker {
  // Webpack 5 bundles this module-worker form into its own chunk. Next.js does not set
  // `output.module`, so webpack emits it as a classic dedicated worker (`type: undefined`)
  // that loads its ExcelJS / HyperFormula chunks with importScripts from the same origin.
  return new Worker(new URL("./dreadsheet.worker.ts", import.meta.url), { type: "module", name: "dreadsheet" });
}

/** At most one worker started ahead of the next tab (see `prewarmWorker`). */
let spare: { readonly worker: Worker; failed: boolean } | undefined;

/**
 * Starts a worker ahead of the next workbook, when the pointer or focus reaches Try Demo or Browse
 * files. A worker spends about 0.2 s loading its ExcelJS and HyperFormula chunks before it reads
 * anything; started on intent, that time passes while the pointer travels to the click, and the
 * next `DreadsheetWorkerClient` takes this worker instead of starting its own. Idempotent.
 */
export function prewarmWorker(): void {
  if (spare !== undefined || typeof Worker === "undefined") return;
  const entry = { worker: createWorker(), failed: false };
  // A spare that failed to start is not handed out: its error event has already fired.
  entry.worker.addEventListener(
    "error",
    () => {
      entry.failed = true;
    },
    { once: true },
  );
  spare = entry;
}

function takeWorker(): Worker {
  const entry = spare;
  spare = undefined;
  if (entry !== undefined && !entry.failed) return entry.worker;
  entry?.worker.terminate();
  return createWorker();
}

export class DreadsheetWorkerClient {
  private readonly worker: Worker;
  private readonly pending = new Map<string, Pending>();
  private counter = 0;
  private closed = false;

  constructor(onCrash: (message: string) => void) {
    this.worker = takeWorker();
    this.worker.addEventListener("message", (event: MessageEvent<WorkerResponseMessage>) => this.receive(event.data));
    this.worker.addEventListener("error", (event: ErrorEvent) => {
      const message = event.message || "The DreadSheet worker stopped unexpectedly.";
      this.failAll(new WorkerRequestError("INTERNAL", message));
      onCrash(message);
    });
    this.worker.addEventListener("messageerror", () => {
      this.failAll(new WorkerRequestError("INTERNAL", "A worker message could not be read."));
    });
  }

  /** Whether `terminate` ran. */
  get terminated(): boolean {
    return this.closed;
  }

  /** Ends the worker: every request in flight fails with CANCELLED and the workbook's memory is released. */
  terminate(): void {
    if (this.closed) return;
    this.closed = true;
    this.failAll(new WorkerRequestError("CANCELLED", "The workbook was closed."));
    this.worker.terminate();
  }

  load(fileName: string, bytes: ArrayBuffer, onStage?: (progress: StageProgress) => void): Running<ResponseOf<"WORKBOOK_LOADED">> {
    return this.send({ type: "LOAD_WORKBOOK", fileName, bytes }, "WORKBOOK_LOADED", [bytes], undefined, onStage);
  }

  compile(rules: readonly RuleSpec[]): Promise<ResponseOf<"RULES_COMPILED">> {
    return this.send({ type: "COMPILE_RULES", rules }, "RULES_COMPILED").promise;
  }

  fuzz(
    seed: number,
    numRuns: number,
    rules: readonly RuleSpec[],
    onProgress: (progress: Progress) => void,
    options: { readonly patient?: boolean } = {},
  ): Running<ResponseOf<"FUZZ_DONE">> {
    return this.send({ type: "RUN_FUZZ", seed, numRuns, rules, ...options }, "FUZZ_DONE", [], onProgress);
  }

  /** Asks the worker to stop a running audit, verification, or export at its next checkpoint. */
  cancel(targetRequestId: string): void {
    if (this.closed) return;
    const requestId = this.nextId();
    this.worker.postMessage({ type: "CANCEL_RUN", requestId, targetRequestId } satisfies WorkerRequestMessage);
  }

  verify(
    patchId: string,
    onStage?: (progress: StageProgress) => void,
    options: { readonly patient?: boolean } = {},
  ): Running<ResponseOf<"PATCH_VERIFIED">> {
    return this.send({ type: "VERIFY_PATCH", patchId, ...options }, "PATCH_VERIFIED", [], undefined, onStage);
  }

  /** Goes on with every re-test the time limit cut short. */
  keepChecking(onStage?: (progress: StageProgress) => void): Running<ResponseOf<"CHECKED_MORE">> {
    return this.send({ type: "KEEP_CHECKING" }, "CHECKED_MORE", [], undefined, onStage);
  }

  exportXlsx(patchIds: readonly string[], onStage?: (progress: StageProgress) => void): Running<ResponseOf<"XLSX_EXPORTED">> {
    return this.send({ type: "EXPORT_XLSX", patchIds }, "XLSX_EXPORTED", [], undefined, onStage);
  }

  exportEdited(): Promise<ResponseOf<"EDITED_EXPORTED">> {
    return this.send({ type: "EXPORT_EDITED" }, "EDITED_EXPORTED").promise;
  }

  setCells(inputs: readonly CellInput[]): Promise<ResponseOf<"CELLS_SET">> {
    return this.send({ type: "SET_CELLS", inputs }, "CELLS_SET").promise;
  }

  /** Compares this tab's workbook with another file; `bytes` is transferred. */
  compare(fileName: string, bytes: ArrayBuffer, onStage?: (progress: StageProgress) => void): Running<ResponseOf<"COMPARED">> {
    return this.send({ type: "COMPARE", fileName, bytes }, "COMPARED", [bytes], undefined, onStage);
  }

  rebase(): Promise<ResponseOf<"WORKBOOK_REBASED">> {
    return this.send({ type: "REBASE" }, "WORKBOOK_REBASED").promise;
  }

  private nextId(): string {
    this.counter += 1;
    return `req-${this.counter}`;
  }

  private send<T extends WorkerRequestMessage["type"], R extends WorkerResponseMessage["type"]>(
    body: RequestBody<T> & { readonly type: T },
    expect: R,
    transfer: Transferable[] = [],
    onProgress?: (progress: Progress) => void,
    onStage?: (progress: StageProgress) => void,
  ): Running<ResponseOf<R>> {
    const requestId = this.nextId();
    if (this.closed) {
      return { requestId, promise: Promise.reject(new WorkerRequestError("CANCELLED", "The workbook was closed.")) };
    }
    const promise = new Promise<ResponseOf<R>>((resolve, reject) => {
      this.pending.set(requestId, {
        expect,
        resolve: (message) => resolve(message as ResponseOf<R>),
        reject,
        ...(onProgress === undefined ? {} : { onProgress }),
        ...(onStage === undefined ? {} : { onStage }),
      });
    });
    this.worker.postMessage({ ...body, requestId }, transfer);
    return { requestId, promise };
  }

  private receive(message: WorkerResponseMessage): void {
    const pending = this.pending.get(message.requestId);
    if (pending === undefined) return;
    if (message.type === "FUZZ_PROGRESS") {
      pending.onProgress?.(message);
      return;
    }
    if (message.type === "PROGRESS") {
      pending.onStage?.(message);
      return;
    }
    this.pending.delete(message.requestId);
    if (message.type === "ERROR") {
      pending.reject(new WorkerRequestError(message.code, message.message, message.coreCode));
    } else if (message.type !== pending.expect) {
      pending.reject(new WorkerRequestError("INTERNAL", `Expected ${pending.expect}, got ${message.type}.`));
    } else {
      pending.resolve(message);
    }
  }

  private failAll(error: Error): void {
    for (const pending of this.pending.values()) pending.reject(error);
    this.pending.clear();
  }
}
