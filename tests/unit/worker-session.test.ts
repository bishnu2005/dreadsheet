/**
 * Worker session (src/worker/session.ts) driven in Node against the golden
 * fixtures: the same code the Web Worker runs, with the real core.
 */
import { readFile } from "node:fs/promises";
import path from "node:path";
import * as ExcelJS from "exceljs";
import { afterEach, describe, expect, it } from "vitest";
import { DEMO_SEED } from "../../src/core/contracts";
import { isLoadError, loadWorkbook } from "../../src/core/workbook-adapter";
import { inferDomain, isDateFormat } from "../../src/worker/inputs";
import type { RuleSpec } from "../../src/worker/protocol";
import { MAX_INFERRED_RULES } from "../../src/worker/rules";
import { MAX_INPUTS_PER_SUBJECT, Session, SessionError } from "../../src/worker/session";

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
    expect(exported.fileName).toBe("saas-runway.verified.xlsx");
    expect(exported.fullyPatched).toBe(true);
    expect(exported.coverage).toMatchObject({ failures: 1, patched: 1, patchedRuleIds: ["I1"], unpatchedRuleIds: [] });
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

  it("guards PMT and IRR(range) in loan-irr, and a re-audit of the verified export finds no break", async () => {
    const { session, specs } = await loaded("loan-irr.xlsx");
    const done = await session.runFuzz(DEMO_SEED, NUM_RUNS, specs);
    const failed = done.outcomes.filter((outcome) => outcome.kind === "failed").map((outcome) => outcome.ruleId);
    expect(failed).toEqual(["I1", "I2"]);
    const payment = done.candidates.find((candidate) => candidate.subjectKey === "Loan!B4");
    expect(payment?.patch?.afterFormula).toBe("IF(TermMonths<=0,0,PMT(AnnualRate/12,TermMonths,-Principal))");
    const irr = done.candidates.find((candidate) => candidate.subjectKey === "Cashflows!E2");
    expect(irr?.patch?.afterFormula).toBe("IF(AND(MIN(B2:B7)<0,MAX(B2:B7)>0),IFERROR(IRR(B2:B7),0),0)");
    if (payment?.patch === undefined || irr?.patch === undefined) return;

    for (const candidate of [payment, irr]) {
      if (candidate.patch === undefined) continue;
      const verified = await session.verify(candidate.patch, candidate.verifyConfig);
      expect(verified.receipt.passed, candidate.subjectKey).toBe(true);
      // The Fix_Property re-fuzzes with every run of the audit, so a re-audit cannot find more.
      expect(verified.receipt.numRuns).toBe(NUM_RUNS);
      expect(verified.receipt.seed).toBe(DEMO_SEED);
      expect(verified.preservationRuns).toBe(200);
    }

    const exported = await session.exportXlsx([payment.patch.patchId, irr.patch.patchId]);
    expect(exported.fileName).toBe("loan-irr.verified.xlsx");
    expect(exported.fullyPatched).toBe(true);
    expect(exported.coverage).toMatchObject({ failures: 2, patched: 2, unpatchedRuleIds: [], seed: DEMO_SEED, numRuns: NUM_RUNS, rulesChecked: 3 });
    expect(exported.coverage.preservedCells).toBe(exported.coverage.formulaCells);

    const again = new Session();
    sessions.push(again);
    const reloaded = await again.load(exported.fileName, exported.bytes.slice(0));
    expect(reloaded.ledger.every((entry) => entry.label === "Verified")).toBe(true);
    const reaudit = await again.runFuzz(DEMO_SEED, NUM_RUNS, reloaded.rules.map((rule) => rule.spec));
    // The guard's own threshold (TermMonths<=0) adds a "never drops" suggestion for the total; it holds too.
    const resubjects = reloaded.rules.map((rule) => rule.ok && rule.subjectKey);
    expect(resubjects).toEqual(expect.arrayContaining(["Loan!B4", "Cashflows!E2", "Cashflows!E3"]));
    expect(reaudit.outcomes).toHaveLength(reloaded.rules.length);
    expect(reaudit.outcomes.every((outcome) => outcome.kind === "passed")).toBe(true);
  });

  it("names the export .partially-patched.xlsx while a broken rule has no verified patch", async () => {
    const { session, specs } = await loaded("loan-irr.xlsx");
    const done = await session.runFuzz(DEMO_SEED, NUM_RUNS, specs);
    const payment = done.candidates.find((candidate) => candidate.subjectKey === "Loan!B4");
    if (payment?.patch === undefined) throw new Error("no Payment patch");
    await session.verify(payment.patch, payment.verifyConfig);
    const exported = await session.exportXlsx([payment.patch.patchId]);
    expect(exported.fileName).toBe("loan-irr.partially-patched.xlsx");
    expect(exported.fullyPatched).toBe(false);
    expect(exported.coverage).toMatchObject({ failures: 2, patched: 1, patchedRuleIds: ["I1"], unpatchedRuleIds: ["I2"] });
  });

  it("refuses to export before an audit, without a patch, and with a patch from an earlier audit", async () => {
    const { session, specs } = await loaded("saas-runway.xlsx");
    expect((await rejection(session.exportXlsx(["patch:none"]))).code).toBe("PATCH_NOT_VERIFIED");
    const first = await session.runFuzz(DEMO_SEED, NUM_RUNS, specs);
    const patch = first.candidates[0]?.patch;
    if (patch === undefined) throw new Error("no patch");
    await session.verify(patch, first.candidates[0].verifyConfig);
    expect((await rejection(session.exportXlsx([]))).code).toBe("PATCH_NOT_VERIFIED");
    // A new audit makes the earlier receipt stale.
    await session.runFuzz(DEMO_SEED, NUM_RUNS, specs);
    expect((await rejection(session.exportXlsx([patch.patchId]))).code).toBe("PATCH_NOT_VERIFIED");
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

describe("large workbooks", () => {
  /** A summary sheet over a 1,248-row table: 12,500 non-empty cells, above the old 10,000-cell limit. */
  async function largeBytes(): Promise<ArrayBuffer> {
    const workbook = new ExcelJS.Workbook();
    const last = 1_249;
    const summary = workbook.addWorksheet("Summary");
    const totals: [string, string][] = [
      ["Total revenue", `SUM(Ledger!G2:G${last})`],
      ["Total cost", `SUM(Ledger!H2:H${last})`],
      ["Total profit", "B1-B2"],
      ["Margin", "B3/B1"],
      ["Average row margin", `AVERAGE(Ledger!J2:J${last})`],
    ];
    totals.forEach(([label, formula], i) => {
      summary.getCell(i + 1, 1).value = label;
      summary.getCell(i + 1, 2).value = { formula };
    });
    const ledger = workbook.addWorksheet("Ledger");
    ["Region", "Product", "Units", "Price", "Unit Cost", "Discount", "Revenue", "Cost", "Profit", "Margin"].forEach(
      (header, i) => (ledger.getCell(1, i + 1).value = header),
    );
    for (let r = 2; r <= last; r++) {
      ledger.getRow(r).values = ["North", "Alpha", 10 + ((r * 37) % 900), 5 + (r % 40), 2 + (r % 17), (r % 10) / 100];
      ledger.getCell(r, 7).value = { formula: `C${r}*D${r}*(1-F${r})` };
      ledger.getCell(r, 8).value = { formula: `C${r}*E${r}` };
      ledger.getCell(r, 9).value = { formula: `G${r}-H${r}` };
      ledger.getCell(r, 10).value = { formula: `I${r}/G${r}` };
    }
    const bytes = new Uint8Array(await workbook.xlsx.writeBuffer());
    const buffer = new ArrayBuffer(bytes.byteLength);
    new Uint8Array(buffer).set(bytes);
    return buffer;
  }

  it("loads 12,500 cells and audits every rule without a time-limit interruption, capping inputs per subject", async () => {
    const session = new Session();
    sessions.push(session);
    const payload = await session.load("large.xlsx", await largeBytes());
    expect(payload.model.nonEmptyCellCount).toBe(12_500);
    // Only numbers some formula reads are inputs: the 4,992 Units, Price, Unit Cost, and Discount cells.
    expect(payload.inputs).toHaveLength(4_992);
    // One rule per distinct risky formula and a second row of the 1,248-row margin column; well under the cap.
    expect(payload.rules.map((rule) => rule.ok && rule.subjectKey)).toEqual(["Summary!B4", "Summary!B5", "Ledger!J2", "Ledger!J3"]);
    expect(payload.rules.length).toBeLessThanOrEqual(MAX_INFERRED_RULES);
    const done = await session.runFuzz(DEMO_SEED, NUM_RUNS, payload.rules.map((rule) => rule.spec));
    expect(done.outcomes).toHaveLength(payload.rules.length);
    expect(done.summary.interrupted).toBe(false);
    expect(done.outcomes.some((outcome) => outcome.kind === "interrupted" || outcome.kind === "rejected")).toBe(false);
    const margin = done.outcomes.find((outcome) => outcome.ruleId === "I1");
    expect(margin).toMatchObject({ kind: "passed", runsCompleted: NUM_RUNS });
    expect(done.scopes.find((scope) => scope.subjectKey === "Summary!B4")).toEqual({ subjectKey: "Summary!B4", reached: 4_992, fuzzed: MAX_INPUTS_PER_SUBJECT });
    const rowMargin = done.outcomes.find((outcome) => outcome.ruleId === "I3");
    expect(rowMargin?.kind).toBe("failed");
  }, 120_000);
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
