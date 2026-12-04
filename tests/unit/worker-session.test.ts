/**
 * Worker session (src/worker/session.ts) driven in Node against the golden
 * fixtures: the same code the Web Worker runs, with the real core.
 */
import { readFile } from "node:fs/promises";
import path from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEMO_SEED } from "../../src/core/contracts";
import { isLoadError, loadWorkbook } from "../../src/core/workbook-adapter";
import { inferDomain, isDateFormat } from "../../src/worker/inputs";
import type { RuleSpec } from "../../src/worker/protocol";
import { Session, SessionError } from "../../src/worker/session";

const FIXTURES_DIR = path.resolve(process.cwd(), "fixtures");
const NUM_RUNS = 10_000;

async function fixtureBytes(fileName: string): Promise<ArrayBuffer> {
  const file = await readFile(path.join(FIXTURES_DIR, fileName));
  const bytes = new ArrayBuffer(file.byteLength);
  new Uint8Array(bytes).set(file);
  return bytes;
}

const sessions: Session[] = [];

async function loaded(fileName: string) {
  const session = new Session();
  sessions.push(session);
  const payload = await session.load(fileName, await fixtureBytes(fileName));
  return { session, payload, specs: payload.rules.map((rule) => rule.spec) };
}

async function rejection(promise: Promise<unknown>): Promise<SessionError> {
  try {
    await promise;
  } catch (error) {
    if (error instanceof SessionError) return error;
    throw error;
  }
  throw new Error("expected a SessionError");
}

afterEach(() => {
  for (const session of sessions.splice(0)) session.dispose();
});

describe("load", () => {
  it("returns the model, ledger, instant scan, detected inputs, and compiled inferred rules", async () => {
    const { payload } = await loaded("saas-runway.xlsx");
    expect(payload.model.fileName).toBe("saas-runway.xlsx");
    expect(payload.ledger.map((entry) => `${entry.ref.address} ${entry.label}`)).toEqual(["B4 Verified", "B5 Verified"]);
    expect(payload.scan.counts).toEqual({ loops: 0, mergedTraps: 0, lostLeadingZeros: 0 });
    expect(payload.inputs.map((input) => `${input.key} ${input.label}`)).toEqual([
      "Runway!B1 Cash",
      "Runway!B2 Revenue",
      "Runway!B3 OpEx",
    ]);
    expect(payload.rules).toHaveLength(1);
    const [rule] = payload.rules;
    expect(rule.ok).toBe(true);
    if (!rule.ok) return;
    expect(rule.canonical).toBe("THE RunwayMonths SHALL have no errors");
    expect(rule.subjectKey).toBe("Runway!B5");
    expect(rule.ast.id).toBe("I1");
  });

  it("does not offer formula cells or Unsupported cells as inputs or rule subjects", async () => {
    const { payload } = await loaded("ugly-edge-cases.xlsx");
    const inputKeys = payload.inputs.map((input) => input.key);
    expect(inputKeys).toEqual(["Edge!B3", "Edge!B4", "Edge!B5", "Edge!B6", "Side Sheet!A1"]);
    const subjects = payload.rules.map((rule) => (rule.ok ? rule.subjectKey : undefined));
    expect(subjects).not.toContain("Edge!D2");
  });

  it("returns the core LoadError code for bytes that are not a workbook", async () => {
    const session = new Session();
    sessions.push(session);
    const error = await rejection(session.load("broken.xlsx", new TextEncoder().encode("not a zip").buffer));
    expect(error.code).toBe("PARSE_FAILED");
  });

  it("keeps the previous workbook when a later load fails", async () => {
    const { session } = await loaded("saas-runway.xlsx");
    await rejection(session.load("broken.xlsx", new TextEncoder().encode("not a zip").buffer));
    expect(session.compile([{ id: "R1", text: "THE RunwayMonths SHALL be >= 0", origin: "analyst" }])[0].ok).toBe(true);
  });
});

describe("compile", () => {
  it("compiles analyst rules with the core compiler and keeps the UI id", async () => {
    const { session } = await loaded("saas-runway.xlsx");
    const [good, bad] = session.compile([
      { id: "R7", text: "WHEN MonthlyBurn > 0 THE RunwayMonths SHALL be >= 0", origin: "analyst" },
      { id: "R8", text: "THE RunwayMonths SHALL sparkle", origin: "analyst" },
    ]);
    expect(good.ok && good.ast.id).toBe("R7");
    expect(good.ok && good.canonical).toBe("WHEN MonthlyBurn > 0 THE RunwayMonths SHALL be >= 0");
    expect(bad.ok).toBe(false);
    if (!bad.ok) expect(bad.error.offset).toBeGreaterThan(0);
  });

  it("refuses work before a workbook is loaded", async () => {
    const session = new Session();
    expect(() => session.compile([])).toThrow(SessionError);
    expect((await rejection(session.runFuzz(DEMO_SEED, 10, []))).code).toBe("NO_WORKBOOK");
  });
});

describe("fuzz, verify, export", () => {
  it("finds the planted divide-by-zero in saas-runway, verifies the guard, and exports it", async () => {
    const { session, specs } = await loaded("saas-runway.xlsx");
    const progress: number[] = [];
    const done = await session.runFuzz(DEMO_SEED, NUM_RUNS, specs, {
      onProgress: (update) => progress.push(update.rulesDone),
    });
    expect(progress).toEqual([0, 1]);
    expect(done.summary.seed).toBe(DEMO_SEED);
    const [outcome] = done.outcomes;
    expect(outcome.kind).toBe("failed");
    if (outcome.kind !== "failed") return;
    const { counterexample, observed, shrinkTrace, precedents } = outcome.failure;
    expect(counterexample["Runway!B2"]).toBe(counterexample["Runway!B3"]);
    expect(observed["Runway!B5"]).toEqual({ kind: "error", code: "#DIV/0!" });
    expect(shrinkTrace.length).toBeGreaterThan(0);
    expect(shrinkTrace.at(-1)?.assignment).toEqual(counterexample);
    expect(precedents).toContain("Runway!B4");

    const [candidate] = done.candidates;
    expect(candidate.subjectKey).toBe("Runway!B5");
    expect(candidate.patch?.afterFormula).toBe("IF(MonthlyBurn=0,0,Cash/MonthlyBurn)");
    expect(candidate.verifyConfig.seed).toBe(DEMO_SEED);
    expect(candidate.verifyConfig.numRuns).toBe(NUM_RUNS);
    expect(candidate.verifyConfig.rules.map((rule) => rule.id)).toEqual(["I1"]);
    if (candidate.patch === undefined) return;

    const unverified = await rejection(session.exportXlsx([candidate.patch.patchId]));
    expect(unverified.code).toBe("PATCH_NOT_VERIFIED");

    const verified = await session.verify(candidate.patch, candidate.verifyConfig);
    expect(verified.receipt.passed).toBe(true);
    expect(verified.receipt.seed).toBe(DEMO_SEED);

    const exported = await session.exportXlsx([candidate.patch.patchId]);
    expect(exported.fileName).toBe("saas-runway.patched.xlsx");
    expect(exported.receipts[0].patchedSha256).toMatch(/^[0-9a-f]{64}$/);
    const reloaded = await loadWorkbook(exported.bytes, exported.fileName);
    expect(isLoadError(reloaded)).toBe(false);
    if (isLoadError(reloaded)) return;
    try {
      const patched = reloaded.model.sheets[0].cells.find((cell) => cell.ref.address === "B5");
      expect(patched?.formula).toBe("IF(MonthlyBurn=0,0,Cash/MonthlyBurn)");
    } finally {
      reloaded.hf.destroy();
    }
  });

  it("finds TermMonths = 0 in loan-irr and reports IRR without a patch template", async () => {
    const { session, specs } = await loaded("loan-irr.xlsx");
    const done = await session.runFuzz(DEMO_SEED, NUM_RUNS, specs);
    const failed = done.outcomes.filter((outcome) => outcome.kind === "failed").map((outcome) => outcome.ruleId);
    expect(failed).toEqual(["I1", "I2"]);
    const payment = done.candidates.find((candidate) => candidate.subjectKey === "Loan!B4");
    expect(payment?.patch?.afterFormula).toBe("IF(TermMonths<=0,0,PMT(AnnualRate/12,TermMonths,-Principal))");
    const irr = done.candidates.find((candidate) => candidate.subjectKey === "Cashflows!E2");
    expect(irr?.patch).toBeUndefined();
    expect(irr?.reason).toMatch(/IRR returns #NUM!/);
    if (payment?.patch === undefined) return;
    const verified = await session.verify(payment.patch, payment.verifyConfig);
    expect(verified.receipt.passed).toBe(true);
  });

  it("passes the inferred SUM rules on ugly-edge-cases", async () => {
    const { session, specs } = await loaded("ugly-edge-cases.xlsx");
    const done = await session.runFuzz(DEMO_SEED, NUM_RUNS, specs);
    expect(done.outcomes.map((outcome) => outcome.kind)).toEqual(["passed", "passed"]);
    expect(done.summary.runsCompleted).toBe(2 * NUM_RUNS);
    expect(done.candidates).toEqual([]);
  });

  it("uses an explore-mode seed when the seed is not 4242, deterministically", async () => {
    const { session, specs } = await loaded("unit-margin.xlsx");
    const first = await session.runFuzz(7, 500, specs);
    const second = await session.runFuzz(7, 500, specs);
    expect(first.summary.seed).toBe(7);
    const counterexample = (done: typeof first) => (done.outcomes[0].kind === "failed" ? done.outcomes[0].failure.counterexample : undefined);
    expect(counterexample(first)).toBeDefined();
    expect(counterexample(second)).toEqual(counterexample(first));
  });

  it("skips rules that no detected input reaches and rules that do not compile", async () => {
    const { session } = await loaded("ugly-edge-cases.xlsx");
    const specs: RuleSpec[] = [
      { id: "R1", text: "THE Edge!D6 SHALL have no errors", origin: "analyst" },
      { id: "R2", text: "THE Edge!D1 SHALL glow", origin: "analyst" },
    ];
    const done = await session.runFuzz(DEMO_SEED, 100, specs);
    expect(done.outcomes.map((outcome) => outcome.kind)).toEqual(["skipped", "skipped"]);
    expect(done.summary.runsCompleted).toBe(0);
  });

  it("stops with CANCELLED between rules and leaves the workbook as loaded", async () => {
    const { session, specs } = await loaded("ugly-edge-cases.xlsx");
    let checks = 0;
    const error = await rejection(
      session.runFuzz(DEMO_SEED, 200, specs, {
        isCancelled: () => ++checks > 1,
        yieldControl: () => Promise.resolve(),
      }),
    );
    expect(error.code).toBe("CANCELLED");
    // Inputs were restored by the core after the first rule, so the next full run matches a fresh session.
    const after = await session.runFuzz(DEMO_SEED, 200, specs);
    const fresh = await (await loaded("ugly-edge-cases.xlsx")).session.runFuzz(DEMO_SEED, 200, specs);
    expect(after.outcomes).toEqual(fresh.outcomes);
  });
});

describe("domain inference", () => {
  it("bounds each domain from the loaded value and always reaches 0", () => {
    expect(inferDomain(85_000, undefined)).toEqual({ kind: "integer", min: 0, max: 170_000 });
    expect(inferDomain(0.065, "0.0%")).toEqual({ kind: "cents", minCents: 0, maxCents: 25 });
    expect(inferDomain(20.5, undefined)).toEqual({ kind: "cents", minCents: 0, maxCents: 4_100 });
    expect(inferDomain(-100_000, undefined)).toEqual({ kind: "integer", min: -200_000, max: 200_000 });
    expect(inferDomain(3, undefined)).toEqual({ kind: "integer", min: 0, max: 10 });
  });

  it("treats date and time formats as non-inputs", () => {
    expect(isDateFormat("yyyy-mm-dd")).toBe(true);
    expect(isDateFormat("h:mm AM/PM")).toBe(true);
    expect(isDateFormat('#,##0.00 "days"')).toBe(false);
    expect(isDateFormat("[$€-407] #,##0")).toBe(false);
    expect(isDateFormat("General")).toBe(false);
  });
});
