/**
 * Cells with more than one cause of failure. Verification finds the next
 * cause and the session answers with a targeted guard for it, never a
 * blanket IFERROR, and proves the result in the same session:
 *
 * - same formula, second cause: the fix is refined with a guard per cause
 *   (`LN(A/B)`: B=0, then A/B<=0);
 * - second cause upstream (an LN over a lookup that can miss): the lookup is
 *   guarded first, then the LN fix is verified again with it in place;
 * - a cell another fix leaves broken (a consolidation share whose group
 *   total can be 0): a follow-up fix, proven with the first one in place.
 *
 * Also the bookkeeping around it: a rule a fix proves counts although a cliff
 * rule on the same cell still breaks, and a cell that waited for a fix that
 * then failed is tested without it instead of waiting for good.
 */
import * as ExcelJS from "exceljs";
import { afterEach, describe, expect, it } from "vitest";
import {
  candidatesAfterVerify,
  isOriginRuleId,
  nameRules,
  provenRuleIds,
  ruleIdsText,
  verificationsAfterVerify,
  withOriginRules,
} from "../../src/components/audit-state";
import { DEMO_SEED } from "../../src/core/contracts";
import type { RuleSpec } from "../../src/worker/protocol";
import { SIBLING_SAMPLES, sampleIndexes, Session } from "../../src/worker/session";
import { verifyAll } from "./support/flow";

type Fill = (sheet: ExcelJS.Worksheet) => void;

async function bufferOf(sheets: Readonly<Record<string, Fill>>): Promise<ArrayBuffer> {
  const workbook = new ExcelJS.Workbook();
  for (const [name, fill] of Object.entries(sheets)) fill(workbook.addWorksheet(name));
  const bytes = new Uint8Array(await workbook.xlsx.writeBuffer());
  const buffer = new ArrayBuffer(bytes.byteLength);
  new Uint8Array(buffer).set(bytes);
  return buffer;
}

const sessions: Session[] = [];
afterEach(() => {
  for (const session of sessions.splice(0)) session.dispose();
});

async function open(name: string, sheets: Readonly<Record<string, Fill>>) {
  const session = new Session();
  sessions.push(session);
  const loaded = await session.load(name, await bufferOf(sheets));
  return { session, loaded };
}

const analyst = (texts: readonly string[]): RuleSpec[] => texts.map((text, i) => ({ id: `R${i + 1}`, text, origin: "analyst" }));

describe("a second cause in the same formula refines the fix", () => {
  it("LN(A/B): guards B=0 first, then A/B<=0, in one fix that verifies", async () => {
    const { session, loaded } = await open("ln.xlsx", {
      Model: (s) => {
        s.getCell("A1").value = "Revenue";
        s.getCell("B1").value = 1200;
        s.getCell("A2").value = "Units";
        s.getCell("B2").value = 40;
        s.getCell("A3").value = "Log ratio";
        s.getCell("B3").value = { formula: "LN(B1/B2)", result: Math.log(30) };
      },
    });
    const done = await session.runFuzz(DEMO_SEED, 10_000, loaded.rules.map((rule) => rule.spec));
    const [candidate] = done.candidates;
    expect(candidate.patch?.afterFormula).toBe("IF(B2=0,0,LN(B1/B2))");
    if (candidate.patch === undefined) return;
    const verified = await session.verifyProposal(candidate.patch.patchId);
    expect(verified.receipt.passed).toBe(true);
    expect(verified.refinedFrom).toBe(candidate.patch.patchId);
    expect(verified.refined?.patch?.afterFormula).toBe("IF(B2=0,0,IF(B1/B2<=0,0,LN(B1/B2)))");
    expect(verified.refined?.patch?.afterFormula).not.toMatch(/IFERROR/);
    // The UI swaps the refined candidate in.
    const list = candidatesAfterVerify(done.candidates, candidate.patch.patchId, verified);
    expect(list.map((entry) => entry.patch?.afterFormula)).toEqual(["IF(B2=0,0,IF(B1/B2<=0,0,LN(B1/B2)))"]);
    const exported = await session.exportXlsx([verified.patchId]);
    expect(exported.fileName).toBe("ln.verified.xlsx");
  });

  it("SQRT(A/B-C): guards the division and the negative root", async () => {
    const { session, loaded } = await open("sqrt.xlsx", {
      Model: (s) => {
        s.getCell("A1").value = "Variance";
        s.getCell("B1").value = 900;
        s.getCell("A2").value = "Periods";
        s.getCell("B2").value = 4;
        s.getCell("A3").value = "Floor";
        s.getCell("B3").value = 25;
        s.getCell("A4").value = "Spread";
        s.getCell("B4").value = { formula: "SQRT(B1/B2-B3)", result: Math.sqrt(200) };
      },
    });
    const done = await session.runFuzz(DEMO_SEED, 10_000, loaded.rules.map((rule) => rule.spec));
    const { verifiedIds, responses } = await verifyAll(session, done.candidates);
    expect(responses[0].verified.refined?.patch?.afterFormula).toBe("IF(B2=0,0,IF(B1/B2-B3<=0,0,SQRT(B1/B2-B3)))");
    expect((await session.exportXlsx(verifiedIds)).fileName).toBe("sqrt.verified.xlsx");
  });
});

describe("a second cause upstream is guarded where it starts, then the fix is verified again", () => {
  const sheets: Readonly<Record<string, Fill>> = {
    Rates: (s) => {
      s.getCell("A1").value = "Code";
      s.getCell("B1").value = "Growth factor";
      [1, 2, 3, 4].forEach((code, i) => {
        s.getCell(i + 2, 1).value = code;
        s.getCell(i + 2, 2).value = 1.05 + i / 100;
      });
    },
    Model: (s) => {
      s.getCell("A1").value = "Scenario";
      s.getCell("B1").value = 2;
      s.getCell("A2").value = "Factor";
      s.getCell("B2").value = { formula: "VLOOKUP(B1,Rates!A2:B5,2,FALSE)", result: 1.06 };
      s.getCell("A3").value = "Log growth";
      s.getCell("B3").value = { formula: "LN(B2)", result: Math.log(1.06) };
    },
  };

  it("LN over a lookup: the domain guard fails on #N/A, so the lookup gets its miss guard first", async () => {
    const { session } = await open("lookup-ln.xlsx", sheets);
    const done = await session.runFuzz(DEMO_SEED, 10_000, analyst(["THE Model!B3 SHALL have no errors"]));
    const [candidate] = done.candidates;
    expect(candidate.patch?.afterFormula).toBe("IF(B2<=0,0,LN(B2))");
    if (candidate.patch === undefined) return;
    const verified = await session.verifyProposal(candidate.patch.patchId);
    expect(verified.receipt.passed).toBe(true);
    expect(verified.patchId).toBe(candidate.patch.patchId);
    const [first] = verified.prerequisites ?? [];
    expect(first.receipt.passed).toBe(true);
    expect(first.candidate.prerequisiteOf).toBe(candidate.patch.patchId);
    expect(first.candidate.upstream).toBe("Model!B2");
    expect(first.candidate.patch?.afterFormula).toBe("IF(ISNA(MATCH(B1,Rates!A2:A5,0)),0,VLOOKUP(B1,Rates!A2:B5,2,FALSE))");
    // The UI lists the lookup guard before the LN fix, and both as verified.
    const list = candidatesAfterVerify(done.candidates, candidate.patch.patchId, verified);
    expect(list.map((entry) => entry.patch?.target.address)).toEqual(["B2", "B3"]);
    const states = verificationsAfterVerify(new Map(), candidate.patch.patchId, verified);
    expect(provenRuleIds(states).has("R1")).toBe(true);
    const ids = [...states.entries()].filter(([, state]) => state.status === "done" && state.receipt.passed).map(([id]) => id);
    expect(ids).toHaveLength(2);
    const exported = await session.exportXlsx(ids);
    expect(exported.fileName).toBe("lookup-ln.verified.xlsx");
    expect(exported.coverage.patchedRuleIds).toEqual(["R1"]);
  });

  it("with a rule on the lookup too, Verify all fixes the lookup and the LN separately", async () => {
    const { session, loaded } = await open("lookup-ln-both.xlsx", sheets);
    const done = await session.runFuzz(DEMO_SEED, 10_000, loaded.rules.map((rule) => rule.spec));
    expect(done.candidates.map((entry) => entry.patch?.target.address)).toEqual(["B2", "B3"]);
    const { verifiedIds } = await verifyAll(session, done.candidates);
    expect(verifiedIds).toHaveLength(2);
    const exported = await session.exportXlsx(verifiedIds);
    expect(exported.fileName).toBe("lookup-ln-both.verified.xlsx");
    expect(exported.coverage.patched).toBe(2);
  });
});

/** Two regions converted with their own FX rate, and a consolidation of totals and shares. */
function consolidation(): Readonly<Record<string, Fill>> {
  const rows = [2, 3, 4, 5, 6, 7];
  const total = (base: number, rate: number): number => rows.reduce((sum, r) => sum + (3 * base * r + 9) / rate, 0);
  const region = (prefix: string, base: number, rate: number, cell: string): Fill => (s) => {
    ["Account", "Q1", "Q2", "Q3", "Total USD"].forEach((header, i) => (s.getCell(1, i + 1).value = header));
    for (const r of rows) {
      s.getCell(r, 1).value = `${prefix}-${r}`;
      for (let c = 2; c <= 4; c++) s.getCell(r, c).value = base * r + c;
      s.getCell(r, 5).value = { formula: `SUM(B${r}:D${r})/FX!$B$${cell}`, result: (3 * base * r + 9) / rate };
    }
  };
  const apac = total(100, 1.5);
  const emea = total(50, 0.9);
  return {
    FX: (s) => {
      s.getCell("A1").value = "APAC rate";
      s.getCell("B1").value = 1.5;
      s.getCell("A2").value = "EMEA rate";
      s.getCell("B2").value = 0.9;
    },
    APAC: region("A", 100, 1.5, "1"),
    EMEA: region("E", 50, 0.9, "2"),
    Consolidation: (s) => {
      s.getCell("A1").value = "APAC total";
      s.getCell("B1").value = { formula: "SUM(APAC!E2:E7)", result: apac };
      s.getCell("A2").value = "EMEA total";
      s.getCell("B2").value = { formula: "SUM(EMEA!E2:E7)", result: emea };
      s.getCell("A3").value = "Group total";
      s.getCell("B3").value = { formula: "B1+B2", result: apac + emea };
      s.getCell("A4").value = "APAC share";
      s.getCell("B4").value = { formula: "B1/B3", result: apac / (apac + emea) };
      s.getCell("A5").value = "EMEA share";
      s.getCell("B5").value = { formula: "B2/B3", result: emea / (apac + emea) };
    },
  };
}

describe("a cell another fix leaves broken gets a follow-up fix", () => {
  it("consolidation shares: regional FX guards over every row, then a group-total guard per share", async () => {
    const { session, loaded } = await open("consolidation.xlsx", consolidation());
    expect(loaded.rules.map((rule) => (rule.ok ? rule.subjectKey : undefined))).toEqual([
      "APAC!E2",
      "APAC!E3",
      "EMEA!E2",
      "EMEA!E3",
      "Consolidation!B4",
      "Consolidation!B5",
    ]);
    const done = await session.runFuzz(DEMO_SEED, 10_000, loaded.rules.map((rule) => rule.spec));
    expect(done.outcomes.every((outcome) => outcome.kind === "failed")).toBe(true);
    // The two regions: one family fix each, written into all 6 rows (4 copies besides the failing rows are sampled).
    expect(done.candidates.map((entry) => `${entry.patch?.target.sheet}!${entry.patch?.afterFormula} ×${(entry.patch?.siblings?.length ?? 0) + 1}`)).toEqual([
      "APAC!IF(FX!$B$1=0,0,SUM(B2:D2)/FX!$B$1) ×6",
      "EMEA!IF(FX!$B$2=0,0,SUM(B2:D2)/FX!$B$2) ×6",
    ]);
    const { list, responses, verifiedIds, states } = await verifyAll(session, done.candidates);
    const followUps = list.filter((entry) => entry.followUpOf !== undefined);
    expect(followUps.map((entry) => `${entry.subjectKey} ${entry.patch?.afterFormula}`)).toEqual([
      "Consolidation!B4 IF(B3=0,0,B1/B3)",
      "Consolidation!B5 IF(B3=0,0,B2/B3)",
    ]);
    expect(responses.every((response) => response.verified.receipt.passed)).toBe(true);
    // The regional fix that left the shares broken lists them, until the follow-ups prove them.
    const emea = responses[1].verified;
    expect(emea.uncoveredSubjects).toEqual(["Consolidation!B4", "Consolidation!B5"]);
    const emeaState = states.get(responses[1].patchId);
    expect(emeaState?.status === "done" ? emeaState.uncoveredSubjects : "missing").toBeUndefined();
    expect([...provenRuleIds(states)].sort()).toEqual(["I1", "I2", "I3", "I4", "I5", "I6"]);
    const exported = await session.exportXlsx(verifiedIds);
    expect(exported.fileName).toBe("consolidation.verified.xlsx");
    expect(exported.coverage).toMatchObject({ failures: 6, patched: 6, unpatchedRuleIds: [], familyCells: 14, patchedFamilyCells: 14 });
  });

  it("samples copies of a family fix without hanging, for any family size", () => {
    for (let count = 0; count <= 40; count++) {
      for (const seed of ["patch:job-1:APAC!E2:I1+1@APAC!E2:E7", "x", "", "patch:job-3:Ledger!J5:I1+2@Ledger!J5:J3014"]) {
        const picks = sampleIndexes(seed, count, SIBLING_SAMPLES);
        expect(picks.length).toBe(Math.min(count, Math.max(SIBLING_SAMPLES, Math.min(count, 2))));
        expect(new Set(picks).size).toBe(picks.length);
        expect([...picks].sort((a, b) => a - b)).toEqual(picks);
        if (count > 0) expect(picks[0]).toBe(0);
        if (count > 1) expect(picks.at(-1)).toBe(count - 1);
        expect(picks.every((index) => index >= 0 && index < count)).toBe(true);
        expect(sampleIndexes(seed, count, SIBLING_SAMPLES)).toEqual(picks);
      }
    }
  });
});

describe("rules proven while another cause remains", () => {
  const data: Fill = (s) => {
    ["Revenue", "Units", "Price"].forEach((header, i) => (s.getCell(1, i + 1).value = header));
    for (let r = 2; r <= 7; r++) {
      s.getCell(r, 1).value = 1000 * r;
      s.getCell(r, 2).value = 10 * r;
      s.getCell(r, 3).value = { formula: `A${r}/B${r}`, result: 100 };
    }
  };

  it("a guard proves the cell's no-error rule although a cliff rule on the same cell still breaks", async () => {
    const { session } = await open("cliff-and-error.xlsx", {
      Data: data,
      Summary: (s) => {
        s.getCell("A1").value = "Discount threshold";
        s.getCell("B1").value = 100;
        s.getCell("A2").value = "Order units";
        s.getCell("B2").value = 120;
        s.getCell("A3").value = "Order total per pack";
        s.getCell("B3").value = { formula: "IF(B2>=B1,B2*0.9,B2)/B4", result: (120 * 0.9) / 6 };
        s.getCell("A4").value = "Pack size";
        s.getCell("B4").value = 6;
        s.getCell("A5").value = "Check total";
        s.getCell("B5").value = { formula: "SUM(Data!C2:C7)+B3", result: 600 + (120 * 0.9) / 6 };
      },
    });
    const specs = analyst([
      "THE Data!C2 SHALL have no errors",
      "THE Summary!B3 SHALL have no errors",
      "THE Summary!B3 SHALL be non-decreasing in Summary!B2",
      "THE Summary!B5 SHALL have no errors",
    ]);
    const done = await session.runFuzz(DEMO_SEED, 10_000, specs);
    expect(done.outcomes.map((outcome) => outcome.kind)).toEqual(["failed", "failed", "failed", "failed"]);
    const { list, verifiedIds, states } = await verifyAll(session, done.candidates);
    // The cliff has no automatic fix, and says so.
    expect(list.find((entry) => entry.patch === undefined)?.reason).toMatch(/no automatic fix for rule R3/);
    const proven = provenRuleIds(states);
    expect([...proven].filter((id) => !isOriginRuleId(id)).sort()).toEqual(["R1", "R2", "R4"]);
    const exported = await session.exportXlsx(verifiedIds);
    expect(exported.fileName).toBe("cliff-and-error.partially-patched.xlsx");
    expect(exported.coverage.patched).toBe(3);
    expect(exported.coverage.unpatchedRuleIds).toEqual(["R3"]);
  });

  it("a cell that waited for a fix which then failed is tested without it, under the fix it was waiting with", async () => {
    const { session } = await open("failed-blocker.xlsx", {
      Data: data,
      Summary: (s) => {
        s.getCell("A1").value = "Scale";
        s.getCell("B1").value = 50;
        s.getCell("A2").value = "Scaled";
        s.getCell("B2").value = { formula: "B1/10", result: 5 };
        s.getCell("A3").value = "Check total";
        s.getCell("B3").value = { formula: "SUM(Data!C2:C7)+B2", result: 605 };
      },
    });
    // No formula meets both bounds, so the fix for Summary!B2 cannot verify.
    const specs = analyst([
      "THE Data!C2 SHALL have no errors",
      "THE Summary!B2 SHALL be >= 10",
      "THE Summary!B2 SHALL be <= 5",
      "THE Summary!B3 SHALL have no errors",
    ]);
    const done = await session.runFuzz(DEMO_SEED, 10_000, specs);
    const [dataFix, boundsFix] = done.candidates;
    expect(dataFix.subjects).toEqual(["Data!C2", "Summary!B3"]);
    if (dataFix.patch === undefined || boundsFix.patch === undefined) throw new Error("expected two fixes");
    const first = await session.verifyProposal(dataFix.patch.patchId);
    expect(first.receipt.passed).toBe(true);
    expect(first.receipt.ruleIdsChecked).toEqual(["R1"]);
    expect(first.waitingSubjects).toEqual(["Summary!B3"]);
    const second = await session.verifyProposal(boundsFix.patch.patchId);
    expect(second.receipt.passed).toBe(false);
    // Summary!B3 was tested with the Data fix alone and holds: that fix's receipt now proves R4.
    expect(second.rechecked).toEqual([
      expect.objectContaining({ patchId: first.patchId, waitingSubjects: [], uncoveredSubjects: [], receipt: expect.objectContaining({ ruleIdsChecked: ["R1", "R4"] }) }),
    ]);
    let states = verificationsAfterVerify(new Map(), dataFix.patch.patchId, first);
    states = verificationsAfterVerify(states, boundsFix.patch.patchId, second);
    const dataState = states.get(first.patchId);
    expect(dataState?.status === "done" && dataState.waitingSubjects).toBeUndefined();
    expect([...provenRuleIds(states)].sort()).toEqual(["R1", "R4"]);
    const exported = await session.exportXlsx([first.patchId]);
    expect([...exported.coverage.patchedRuleIds].sort()).toEqual(["R1", "R4"]);
    expect(exported.fileName).toBe("failed-blocker.partially-patched.xlsx");
  });
});

describe("rule ids the worker makes for a guard in a cell the failing cell reads", () => {
  it("are named after the guarded cell, never shown raw", () => {
    const sentenceOf = withOriginRules((id) => (id === "I3" ? "Payment never shows an error" : undefined), "Payment B4 (Loan!B4)");
    expect(isOriginRuleId("I3~origin")).toBe(true);
    expect(isOriginRuleId("I3")).toBe(false);
    expect(sentenceOf("I3~origin")).toBe("Payment B4 (Loan!B4) never shows an error");
    expect(nameRules("Return 0 when B3<=0 (rule I3~origin).", sentenceOf)).toBe("Return 0 when B3<=0 (“Payment B4 (Loan!B4) never shows an error”).");
    expect(nameRules("Fixes rules I3~origin and I3.", sentenceOf)).toBe(
      "Fixes “Payment B4 (Loan!B4) never shows an error” and “Payment never shows an error”.",
    );
    // An unknown suffix is left alone rather than named after the wrong rule.
    expect(nameRules("See rule I3~copy.", sentenceOf)).toBe("See rule I3~copy.");
    expect(ruleIdsText(["I3~origin", "I3", "I4"], "Loan!B4")).toBe("Loan!B4 no-error check, I3, I4");
  });
});
