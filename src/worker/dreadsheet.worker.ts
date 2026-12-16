/**
 * DreadSheet Web Worker entry. Owns the ExcelJS + HyperFormula session of one
 * workbook tab and answers `WorkerRequestMessage`s with
 * `WorkerResponseMessage`s. Every open workbook gets its own worker; closing
 * the tab terminates it, which frees every byte the session held.
 *
 * Requests run one at a time in arrival order, so a load or an edit never
 * swaps engine state under a running job. CANCEL_RUN skips the queue: audits,
 * verifications, and exports check it between rules and stages.
 * Nothing here performs network I/O.
 */
import type { WorkerRequestMessage, WorkerResponseMessage } from "./protocol";
import { Session, SessionError } from "./session";
import { changesTransfer, snapshotTransfer } from "./snapshot";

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
  "KEEP_CHECKING",
  "EXPORT_XLSX",
  "EXPORT_EDITED",
  "SET_CELLS",
  "REBASE",
  "COMPARE",
  "CANCEL_RUN",
]);

function post(message: WorkerResponseMessage, transfer: Transferable[] = []): void {
  scope.postMessage(message, transfer);
}

/** Shape check at the boundary; payload fields are validated again by the session and the core. */
function asRequest(data: unknown): WorkerRequestMessage | undefined {
  if (typeof data !== "object" || data === null) return undefined;
  const record = data as Record<string, unknown>;
  if (typeof record.type !== "string" || !REQUEST_TYPES.has(record.type)) return undefined;
  if (typeof record.requestId !== "string") return undefined;
  if ((record.type === "LOAD_WORKBOOK" || record.type === "COMPARE") && !(record.bytes instanceof ArrayBuffer)) return undefined;
  if (record.type === "COMPARE" && typeof record.fileName !== "string") return undefined;
  if (record.type === "SET_CELLS" && !Array.isArray(record.inputs)) return undefined;
  if (record.type === "VERIFY_PATCH" && typeof record.patchId !== "string") return undefined;
  return data as WorkerRequestMessage;
}

function yieldControl(): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, 0));
}

function stageHooks(requestId: string) {
  return {
    onStage: (stage: string, done: number, total: number) => post({ type: "PROGRESS", requestId, stage, done, total }),
    isCancelled: () => cancelled.has(requestId),
    yieldControl,
  };
}

async function handle(request: WorkerRequestMessage): Promise<void> {
  const { requestId } = request;
  try {
    switch (request.type) {
      case "LOAD_WORKBOOK": {
        const { snapshot, scan, rules, coverage, links, elapsedMs } = await session.load(request.fileName, request.bytes, stageHooks(requestId));
        post({ type: "WORKBOOK_LOADED", requestId, snapshot, scan, rules, coverage, ...(links === undefined ? {} : { links }), elapsedMs }, snapshotTransfer(snapshot));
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
          patient: request.patient === true,
        });
        post({ type: "FUZZ_DONE", requestId, ...payload });
        return;
      }
      case "VERIFY_PATCH": {
        const payload = await session.verifyProposal(request.patchId, { ...stageHooks(requestId), patient: request.patient === true });
        post({ type: "PATCH_VERIFIED", requestId, ...payload });
        return;
      }
      case "KEEP_CHECKING": {
        const payload = await session.keepChecking(stageHooks(requestId));
        post({ type: "CHECKED_MORE", requestId, ...payload });
        return;
      }
      case "EXPORT_XLSX": {
        const payload = await session.exportXlsx(request.patchIds, stageHooks(requestId));
        post({ type: "XLSX_EXPORTED", requestId, ...payload }, [payload.bytes]);
        return;
      }
      case "EXPORT_EDITED": {
        const payload = await session.exportEdits();
        post({ type: "EDITED_EXPORTED", requestId, ...payload }, [payload.bytes]);
        return;
      }
      case "SET_CELLS": {
        const payload = session.setCells(request.inputs);
        post({ type: "CELLS_SET", requestId, ...payload }, changesTransfer(payload.changes));
        return;
      }
      case "REBASE": {
        const payload = session.rebase();
        post({ type: "WORKBOOK_REBASED", requestId, ...payload }, snapshotTransfer(payload.snapshot));
        return;
      }
      case "COMPARE": {
        const payload = await session.compare(request.fileName, request.bytes, stageHooks(requestId));
        post({ type: "COMPARED", requestId, ...payload });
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
