/**
 * The UI's audit flow driven through the worker `Session` in Node: "Verify
 * all" exactly as WorkbookWorkspace runs it (the same pure list and state
 * updates from audit-state.ts), the download, and the re-audit of the
 * downloaded file in a new session. Not a test file itself.
 */
import { readFile } from "node:fs/promises";
import { candidatesAfterVerify, type VerifiedResult, verificationsAfterVerify } from "../../../src/components/audit-state";
import type { VerifyState } from "../../../src/components/types";
import { DEMO_SEED } from "../../../src/core/contracts";
import type { PatchCandidate, RuleOutcome } from "../../../src/worker/protocol";
import { Session, type SessionLoad } from "../../../src/worker/session";

/** The UI's run count for an audit. */
export const NUM_RUNS = 10_000;

/** A file's bytes in an ArrayBuffer of their own (the session transfers and slices it). */
export async function bytesOf(file: string): Promise<ArrayBuffer> {
  const data = await readFile(file);
  const bytes = new ArrayBuffer(data.byteLength);
  new Uint8Array(bytes).set(data);
  return bytes;
}

export interface VerifyAllResult {
  readonly list: PatchCandidate[];
  readonly states: Map<string, VerifyState>;
  readonly responses: { readonly patchId: string; readonly verified: VerifiedResult; readonly ms: number }[];
  /** Every fix with a passing receipt: what "Download" exports. */
  readonly verifiedIds: string[];
}

/**
 * Every candidate in order, each once, then every guard added first or
 * follow-up a verification brings, until none is left to try.
 */
export async function verifyAll(session: Session, candidates: readonly PatchCandidate[]): Promise<VerifyAllResult> {
  let list = [...candidates];
  let states = new Map<string, VerifyState>();
  const responses: { patchId: string; verified: VerifiedResult; ms: number }[] = [];
  const attempted = new Set<string>();
  for (;;) {
    const next = list.find((candidate) => {
      const patch = candidate.patch;
      if (patch === undefined || attempted.has(patch.patchId)) return false;
      return ![patch, candidate.singlePatch].some((option) => {
        const state = option === undefined ? undefined : states.get(option.patchId);
        return state?.status === "done" && state.receipt.passed;
      });
    });
    if (next?.patch === undefined) break;
    attempted.add(next.patch.patchId);
    const started = performance.now();
    const verified = await session.verifyProposal(next.patch.patchId);
    responses.push({ patchId: next.patch.patchId, verified, ms: performance.now() - started });
    list = candidatesAfterVerify(list, next.patch.patchId, verified);
    states = verificationsAfterVerify(states, next.patch.patchId, verified);
  }
  const verifiedIds = [...states.entries()].filter(([, state]) => state.status === "done" && state.receipt.passed).map(([id]) => id);
  return { list, states, responses, verifiedIds };
}

/** The downloaded file opened in a new session (a new tab) and audited with its own suggested rules. */
export async function reaudit(fileName: string, bytes: ArrayBuffer): Promise<{ loaded: SessionLoad; outcomes: readonly RuleOutcome[] }> {
  const session = new Session();
  try {
    const loaded = await session.load(fileName, bytes.slice(0));
    const specs = loaded.rules.filter((rule) => rule.ok).map((rule) => rule.spec);
    const done = specs.length === 0 ? undefined : await session.runFuzz(DEMO_SEED, NUM_RUNS, specs);
    return { loaded, outcomes: done?.outcomes ?? [] };
  } finally {
    session.dispose();
  }
}
