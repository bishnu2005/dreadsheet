/**
 * Main-thread client for `dreadsheet.worker.ts`. Imports protocol types only,
 * so ExcelJS, HyperFormula, and fast-check stay in the worker chunk.
 */
import type { FuzzJobConfig, PatchProposal, WorkerErrorCode } from "../core/contracts";
import type { ResponseOf, RuleSpec, WorkerRequestMessage, WorkerResponseMessage } from "./protocol";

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

type Progress = ResponseOf<"FUZZ_PROGRESS">;

interface Pending {
  readonly expect: WorkerResponseMessage["type"];
  readonly resolve: (message: WorkerResponseMessage) => void;
  readonly reject: (error: Error) => void;
  readonly onProgress?: (progress: Progress) => void;
}

type RequestBody<T extends WorkerRequestMessage["type"]> = Omit<Extract<WorkerRequestMessage, { type: T }>, "requestId">;

export class DreadsheetWorkerClient {
  private readonly worker: Worker;
  private readonly pending = new Map<string, Pending>();
  private counter = 0;

  constructor(onCrash: (message: string) => void) {
    // Webpack 5 bundles this module-worker form into its own chunk. Next.js does not set
    // `output.module`, so webpack emits it as a classic dedicated worker (`type: undefined`)
    // that loads its ExcelJS / HyperFormula chunks with importScripts from the same origin.
    this.worker = new Worker(new URL("./dreadsheet.worker.ts", import.meta.url), { type: "module", name: "dreadsheet" });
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

  terminate(): void {
    this.failAll(new WorkerRequestError("CANCELLED", "The worker was shut down."));
    this.worker.terminate();
  }

  load(fileName: string, bytes: ArrayBuffer): Promise<ResponseOf<"WORKBOOK_LOADED">> {
    return this.send({ type: "LOAD_WORKBOOK", fileName, bytes }, "WORKBOOK_LOADED", [bytes]).promise;
  }

  compile(rules: readonly RuleSpec[]): Promise<ResponseOf<"RULES_COMPILED">> {
    return this.send({ type: "COMPILE_RULES", rules }, "RULES_COMPILED").promise;
  }

  fuzz(
    seed: number,
    numRuns: number,
    rules: readonly RuleSpec[],
    onProgress: (progress: Progress) => void,
  ): { readonly requestId: string; readonly promise: Promise<ResponseOf<"FUZZ_DONE">> } {
    return this.send({ type: "RUN_FUZZ", seed, numRuns, rules }, "FUZZ_DONE", [], onProgress);
  }

  cancel(targetRequestId: string): void {
    const requestId = this.nextId();
    this.worker.postMessage({ type: "CANCEL_RUN", requestId, targetRequestId } satisfies WorkerRequestMessage);
  }

  verify(patch: PatchProposal, config: FuzzJobConfig): Promise<ResponseOf<"PATCH_VERIFIED">> {
    return this.send({ type: "VERIFY_PATCH", patch, config }, "PATCH_VERIFIED").promise;
  }

  exportXlsx(patchIds: readonly string[]): Promise<ResponseOf<"XLSX_EXPORTED">> {
    return this.send({ type: "EXPORT_XLSX", patchIds }, "XLSX_EXPORTED").promise;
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
  ): { readonly requestId: string; readonly promise: Promise<ResponseOf<R>> } {
    const requestId = this.nextId();
    const promise = new Promise<ResponseOf<R>>((resolve, reject) => {
      this.pending.set(requestId, {
        expect,
        resolve: (message) => resolve(message as ResponseOf<R>),
        reject,
        ...(onProgress === undefined ? {} : { onProgress }),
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
