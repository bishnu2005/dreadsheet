/**
 * DreadSheet Web Worker entry. Owns the ExcelJS + HyperFormula session and
 * answers `WorkerRequestMessage`s with `WorkerResponseMessage`s.
 *
 * Requests run one at a time in arrival order, so a load never swaps the
 * HF_Instance under a running fuzz job. CANCEL_RUN skips the queue: the
 * fuzz loop yields between rules and stops at the next rule boundary.
 * Nothing here performs network I/O.
 */
import type { WorkerRequestMessage, WorkerResponseMessage } from "./protocol";
import { Session, SessionError } from "./session";

/** The part of DedicatedWorkerGlobalScope this file uses (the project compiles against the DOM lib). */
interface WorkerScope {
  postMessage(message: WorkerResponseMessage, transfer: Transferable[]): void;
  addEventListener(type: "message", listener: (event: MessageEvent<unknown>) => void): void;
}

const scope = globalThis as unknown as WorkerScope;
const session = new Session();
const cancelled = new Set<string>();
let queue: Promise<void> = Promise.resolve();

const REQUEST_TYPES: ReadonlySet<string> = new Set([
  "LOAD_WORKBOOK",
  "COMPILE_RULES",
  "RUN_FUZZ",
  "VERIFY_PATCH",
  "EXPORT_XLSX",
  "CANCEL_RUN",
]);

function post(message: WorkerResponseMessage, transfer: Transferable[] = []): void {
  scope.postMessage(message, transfer);
}

/** Shape check at the boundary; payload fields are validated again by the core. */
function asRequest(data: unknown): WorkerRequestMessage | undefined {
  if (typeof data !== "object" || data === null) return undefined;
  const record = data as Record<string, unknown>;
  if (typeof record.type !== "string" || !REQUEST_TYPES.has(record.type)) return undefined;
  if (typeof record.requestId !== "string") return undefined;
  if (record.type === "LOAD_WORKBOOK" && !(record.bytes instanceof ArrayBuffer)) return undefined;
  return data as WorkerRequestMessage;
}

function yieldControl(): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, 0));
}

async function handle(request: WorkerRequestMessage): Promise<void> {
  const { requestId } = request;
  try {
    switch (request.type) {
      case "LOAD_WORKBOOK": {
        const payload = await session.load(request.fileName, request.bytes);
        post({ type: "WORKBOOK_LOADED", requestId, ...payload });
        return;
      }
      case "COMPILE_RULES":
        post({ type: "RULES_COMPILED", requestId, rules: session.compile(request.rules) });
        return;
      case "RUN_FUZZ": {
        const payload = await session.runFuzz(request.seed, request.numRuns, request.rules, {
          onProgress: (progress) => post({ type: "FUZZ_PROGRESS", requestId, ...progress }),
          isCancelled: () => cancelled.has(requestId),
          yieldControl,
        });
        post({ type: "FUZZ_DONE", requestId, ...payload });
        return;
      }
      case "VERIFY_PATCH": {
        const payload = await session.verify(request.patch, request.config);
        post({ type: "PATCH_VERIFIED", requestId, ...payload });
        return;
      }
      case "EXPORT_XLSX": {
        const payload = await session.exportXlsx(request.patchIds);
        post({ type: "XLSX_EXPORTED", requestId, ...payload }, [payload.bytes]);
        return;
      }
      case "CANCEL_RUN":
        return; // handled before queueing
    }
  } catch (error) {
    if (error instanceof SessionError) {
      post({
        type: "ERROR",
        requestId,
        code: error.code,
        message: error.message,
        ...(error.coreCode === undefined ? {} : { coreCode: error.coreCode }),
      });
    } else {
      post({ type: "ERROR", requestId, code: "INTERNAL", message: error instanceof Error ? error.message : String(error) });
    }
  } finally {
    cancelled.delete(requestId);
  }
}

scope.addEventListener("message", (event) => {
  const request = asRequest(event.data);
  if (request === undefined) {
    const data = event.data as { requestId?: unknown } | null;
    const requestId = typeof data?.requestId === "string" ? data.requestId : "";
    post({ type: "ERROR", requestId, code: "INTERNAL", message: "The worker received a malformed request." });
    return;
  }
  if (request.type === "CANCEL_RUN") {
    cancelled.add(request.targetRequestId);
    return;
  }
  queue = queue.then(() => handle(request));
});
