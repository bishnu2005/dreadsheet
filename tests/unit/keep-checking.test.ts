/**
 * P1-2: a re-test the time limit cuts off says how far it got, never counts
 * as a fix, is never called broken, and "Keep checking" finishes it from
 * where it stopped.
 *
 * The time limit is made to strike by moving `performance.now` forward by a
 * second on every reading while the re-test runs, so no test waits for it.
 */
import * as ExcelJS from "exceljs";
import { afterEach, describe, expect, it, vi } from "vitest";
import { candidatesAfterVerify, cutShortText, provenRuleIds, verificationsAfterRecheck, verificationsAfterVerify } from "../../src/components/audit-state";
import { DEMO_SEED } from "../../src/core/contracts";
import { setRunBudget } from "../../src/core/run-budget";
import type { RuleSpec } from "../../src/worker/protocol";
import { MIN_HELD_RUNS, Session, type StageHooks } from "../../src/worker/session";

const sessions: Session[] = [];
afterEach(() => {
  vi.restoreAllMocks();
  setRunBudget("runCount");
  for (const session of sessions.splice(0)) session.dispose();
});

const RULES: readonly RuleSpec[] = ["THE Data!C2 SHALL have no errors", "THE Summary!B3 SHALL have no errors"].map((text, i) => ({
  id: `R${i + 1}`,
  text,
  origin: "analyst",
}));

/** Six rows of `=A/B` and a total over all of them: the total reads most of the workbook. */
async function audited() {
  const workbook = new ExcelJS.Workbook();
  const data = workbook.addWorksheet("Data");
  ["Revenue", "Units", "Price"].forEach((header, i) => (data.getCell(1, i + 1).value = header));
  for (let r = 2; r <= 7; r++) {
    data.getCell(r, 1).value = 1000 * r;
    data.getCell(r, 2).value = 10 * r;
    data.getCell(r, 3).value = { formula: `A${r}/B${r}`, result: 100 };
  }
  const summary = workbook.addWorksheet("Summary");
  summary.getCell("A3").value = "Total";
  summary.getCell("B3").value = { formula: "SUM(Data!C2:C7)", result: 600 };
  const bytes = new Uint8Array(await workbook.xlsx.writeBuffer());
  const buffer = new ArrayBuffer(bytes.byteLength);
  new Uint8Array(buffer).set(bytes);
  const session = new Session();
  sessions.push(session);
  await session.load("keep-checking.xlsx", buffer);
  const done = await session.runFuzz(DEMO_SEED, 10_000, RULES);
  const [candidate] = done.candidates;
  if (candidate?.patch === undefined) throw new Error("expected a fix for Data!C2");
  expect(candidate.subjects).toEqual(["Data!C2", "Summary!B3"]);
  return { session, done, candidate, patchId: candidate.patch.patchId };
}

/** Hooks under which the clock runs away as soon as the total is tested again. */
function slowRetest(more: Partial<StageHooks> = {}): StageHooks {
  let clock = 1e6;
  return {
    ...more,
    onStage: (stage) => {
      if (!/^Testing Summary!B3 again/.test(stage)) return;
      setRunBudget("wallClock");
      vi.spyOn(performance, "now").mockImplementation(() => (clock += 1_000));
    },
  };
}

function endSlowRetest(): void {
  vi.restoreAllMocks();
  setRunBudget("runCount");
}

describe("keep checking", () => {
  it("finishes a re-test the time limit cut off, and the fix then covers the cell", async () => {
    const { session, done, candidate, patchId } = await audited();
    const first = await session.verifyProposal(patchId, slowRetest());
    endSlowRetest();
    expect(first.receipt.passed).toBe(true);
    // Not proven, and not called broken either.
    expect(first.receipt.ruleIdsChecked).toEqual(["R1"]);
    expect(first.uncoveredSubjects).toBeUndefined();
    expect(Object.keys(first.fixedValues ?? {})).not.toContain("Summary!B3");
    expect(first.cutShort).toHaveLength(1);
    const [cut] = first.cutShort ?? [];
    expect(cut).toMatchObject({ subject: "Summary!B3", planned: 10_000, needed: MIN_HELD_RUNS, stopped: false });
    expect(cut.runsCompleted).toBeGreaterThan(0);
    expect(cut.runsCompleted).toBeLessThan(MIN_HELD_RUNS);

    let states = verificationsAfterVerify(new Map(), patchId, first);
    expect([...provenRuleIds(states)]).toEqual(["R1"]);

    const stages: string[] = [];
    const more = await session.keepChecking({ onStage: (stage) => stages.push(stage) });
    expect(stages.some((stage) => /^Testing Summary!B3 again/.test(stage))).toBe(true);
    expect(more.cutShort).toEqual([]);
    expect(more.followUps).toEqual([]);
    expect(more.rechecked.map((fix) => [fix.patchId, [...fix.receipt.ruleIdsChecked]])).toEqual([[patchId, ["R1", "R2"]]]);

    states = verificationsAfterRecheck(states, more.rechecked);
    expect([...provenRuleIds(states)].sort()).toEqual(["R1", "R2"]);
    expect(candidatesAfterVerify(done.candidates, patchId, first)).toEqual([candidate]);
    const exported = await session.exportXlsx([patchId]);
    expect(exported.fileName).toBe("keep-checking.verified.xlsx");
    expect(exported.coverage.patched).toBe(2);
  });

  it("keeps the tests made so far when stopped, and goes on from there", async () => {
    const { session, patchId } = await audited();
    const first = await session.verifyProposal(patchId, slowRetest());
    endSlowRetest();
    const before = first.cutShort?.[0]?.runsCompleted ?? 0;
    // Stop after a few more tests.
    let slices = 0;
    const second = await session.keepChecking(slowRetest({ isCancelled: () => vi.isMockFunction(performance.now) && ++slices > 3 }));
    endSlowRetest();
    expect(second.cutShort).toHaveLength(1);
    expect(second.cutShort[0]).toMatchObject({ subject: "Summary!B3", stopped: true });
    expect(second.cutShort[0].runsCompleted).toBeGreaterThan(before);
    const third = await session.keepChecking();
    expect(third.cutShort).toEqual([]);
    expect(third.rechecked[0]?.receipt.ruleIdsChecked).toEqual(["R1", "R2"]);
  });

  it("does nothing when no re-test was cut off", async () => {
    const { session, patchId } = await audited();
    const verified = await session.verifyProposal(patchId);
    expect(verified.cutShort).toBeUndefined();
    expect(await session.keepChecking()).toMatchObject({ rechecked: [], followUps: [], cutShort: [] });
  });

  it("forgets cut-off re-tests when a new audit starts", async () => {
    const { session, patchId } = await audited();
    await session.verifyProposal(patchId, slowRetest());
    endSlowRetest();
    await session.runFuzz(DEMO_SEED, 10_000, RULES);
    expect(await session.keepChecking()).toMatchObject({ rechecked: [], cutShort: [] });
  });

  it("verifies a fix again without the time limit when asked to", async () => {
    const { session, patchId } = await audited();
    const verified = await session.verifyProposal(patchId, { patient: true });
    expect(verified.receipt.passed).toBe(true);
    expect(verified.receipt.numRuns).toBeGreaterThanOrEqual(MIN_HELD_RUNS);
    expect(verified.receipt.ruleIdsChecked).toEqual(["R1", "R2"]);
  });
});

describe("what the panel says", () => {
  const cut = (subject: `${string}!${string}`, runsCompleted: number, stopped = false) => ({ subject, runsCompleted, planned: 10_000, needed: 200, stopped });

  it("names the tests that ran, the time limit, and the cells once", () => {
    expect(cutShortText([cut("S!B6", 92), cut("S!B9", 92)], (key) => key)).toEqual([
      "Checked 92 of 10,000 inputs before the time limit: S!B6 and S!B9. None broke, but a fix counts only after 200.",
    ]);
  });

  it("says when the analyst stopped it, and keeps different counts apart", () => {
    expect(cutShortText([cut("S!B6", 1), cut("S!B9", 40, true)], (key) => key)).toEqual([
      "Checked 1 of 10,000 inputs before the time limit: S!B6. None broke, but a fix counts only after 200.",
      "Checked 40 of 10,000 inputs before you stopped it: S!B9. None broke, but a fix counts only after 200.",
    ]);
  });
});
