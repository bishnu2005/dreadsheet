/**
 * Suggested-rule prioritization, formula families, and honest export names:
 * a `.verified.xlsx` only when every broken rule has its own verified patch
 * and every identical sibling formula is covered.
 */
import * as ExcelJS from "exceljs";
import { afterEach, describe, expect, it } from "vitest";
import { type CellKey, CONTRACTS_VERSION, DEMO_SEED, type WorkbookCell, type WorkbookModel } from "../../src/core/contracts";
import { familyOf, relativeFormula } from "../../src/core/patch-family";
import { familyCoverageText } from "../../src/components/audit-state";
import type { RuleSpec } from "../../src/worker/protocol";
import { MAX_INFERRED_RULES } from "../../src/worker/rules";
import { Session } from "../../src/worker/session";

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
  const payload = await session.load(name, await bufferOf(sheets));
  const subjects = payload.rules.map((rule) => (rule.ok ? rule.subjectKey : undefined));
  return { session, payload, subjects };
}

/** `count` rows of a table whose column J is `=I/G`, starting at row 2. */
function marginTable(count: number): Fill {
  return (sheet) => {
    ["Region", "", "", "", "", "", "Revenue", "", "Profit", "Margin"].forEach((header, i) => {
      if (header !== "") sheet.getCell(1, i + 1).value = header;
    });
    for (let r = 2; r < 2 + count; r++) {
      sheet.getCell(r, 1).value = `Region ${r}`;
      sheet.getCell(r, 7).value = 1_000 + r;
      sheet.getCell(r, 9).value = 100 + r;
      sheet.getCell(r, 10).value = { formula: `I${r}/G${r}`, result: (100 + r) / (1_000 + r) };
    }
  };
}

describe("suggested rules", () => {
  it("skips divisions by a non-zero constant and keeps the risky divisions", async () => {
    const { subjects } = await open("plan.xlsx", {
      Plan: (sheet) => {
        sheet.getCell("E1").value = "Month";
        sheet.getCell("E2").value = 7;
        for (let r = 2; r <= 13; r++) {
          sheet.getCell(r, 11).value = 1_200 * r;
          sheet.getCell(r, 12).value = { formula: `K${r}/12` };
        }
        sheet.getCell("M2").value = { formula: "INT((E$2-1)/12)" };
        sheet.getCell("M3").value = { formula: "K2/100*3" };
      },
      Dashboard: (sheet) => {
        sheet.getCell("A1").value = "Cash";
        sheet.getCell("B1").value = 500_000;
        sheet.getCell("A2").value = "Burn";
        sheet.getCell("B2").value = 40_000;
        sheet.getCell("A3").value = "Runway";
        sheet.getCell("B3").value = { formula: "B1/B2" };
        sheet.getCell("A4").value = "LTV";
        sheet.getCell("B4").value = 3_000;
        sheet.getCell("A5").value = "CAC";
        sheet.getCell("B5").value = 900;
        sheet.getCell("A6").value = "LTV/CAC";
        sheet.getCell("B6").value = { formula: "B4/B5" };
      },
    });
    expect(subjects).toContain("Dashboard!B3");
    expect(subjects).toContain("Dashboard!B6");
    expect(subjects.filter((key) => key?.startsWith("Plan!"))).toEqual([]);
  });

  it("covers every distinct risky formula and takes at most two rows of one table", async () => {
    const { payload, subjects } = await open("mixed.xlsx", {
      Ledger: marginTable(20),
      Loan: (sheet) => {
        sheet.getCell("A1").value = "Rate";
        sheet.getCell("B1").value = 0.06;
        sheet.getCell("A2").value = "Term";
        sheet.getCell("B2").value = 60;
        sheet.getCell("A3").value = "Principal";
        sheet.getCell("B3").value = 25_000;
        sheet.getCell("A4").value = "Payment";
        sheet.getCell("B4").value = { formula: "PMT(B1/12,B2,-B3)" };
      },
      Summary: (sheet) => {
        sheet.getCell("A1").value = "Blended margin";
        sheet.getCell("B1").value = { formula: "SUM(Ledger!I2:I21)/SUM(Ledger!G2:G21)" };
      },
    });
    // The 20 copies of =I/G are one formula: a fix is written into all of them, so two rows are enough to test it.
    expect(subjects).toEqual(["Ledger!J2", "Ledger!J3", "Loan!B4", "Summary!B1"]);
    expect(payload.rules.length).toBeLessThanOrEqual(MAX_INFERRED_RULES);
    expect(payload.coverage).toEqual({ riskyTemplates: 3, coveredTemplates: 3, uncoveredExamples: [] });
  });

  it("stops at the cap and reports the risky formulas it had no room for, outputs first", async () => {
    const { payload, subjects } = await open("wide.xlsx", {
      Model: (sheet) => {
        // 20 distinct divisions, each its own formula: B1/A1, B2/(A2+1), B3/(A3+2), ...
        for (let r = 1; r <= 20; r++) {
          sheet.getCell(r, 1).value = 10 + r;
          sheet.getCell(r, 2).value = 100 * r;
          sheet.getCell(r, 3).value = { formula: r === 1 ? "B1/A1" : `B${r}/(A${r}+${r - 1})` };
        }
      },
    });
    expect(payload.rules).toHaveLength(MAX_INFERRED_RULES);
    expect(new Set(subjects).size).toBe(MAX_INFERRED_RULES);
    expect(payload.coverage.riskyTemplates).toBe(20);
    expect(payload.coverage.coveredTemplates).toBe(MAX_INFERRED_RULES);
    expect(payload.coverage.uncoveredExamples).toHaveLength(20 - MAX_INFERRED_RULES);
    for (const key of payload.coverage.uncoveredExamples) expect(subjects).not.toContain(key);
  });
});

describe("formula families", () => {
  it("compares formulas in relative form", () => {
    expect(relativeFormula("I2/G2", 2, 10)).toBe(relativeFormula("I3/G3", 3, 10));
    expect(relativeFormula("I2/G3", 2, 10)).not.toBe(relativeFormula("I3/G3", 3, 10));
    expect(relativeFormula("$B$1*C2", 2, 4)).toBe(relativeFormula("$B$1*C3", 3, 4));
    expect(relativeFormula("B$1*C2", 2, 4)).toBe(relativeFormula("B$1*C3", 3, 4));
    expect(relativeFormula("Ledger!G2+LOG10(A2)", 2, 2)).toBe(relativeFormula("Ledger!G3+LOG10(A3)", 3, 2));
    expect(relativeFormula('IF(A2="B2",1,0)', 2, 3)).not.toBe(relativeFormula('IF(A3="B3",1,0)', 3, 3));
    expect(relativeFormula("SUM(A:A)/COUNT(2:2)", 2, 3)).toBe(relativeFormula("SUM(A:A)/COUNT(2:2)", 2, 3));
  });

  function model(cells: readonly [string, string][]): WorkbookModel {
    const parsed: WorkbookCell[] = cells.map(([address, formula]) => {
      const match = /^([A-Z]+)(\d+)$/.exec(address);
      if (match === null) throw new Error(address);
      const col = [...match[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
      return { ref: { sheet: "T", address, row: Number(match[2]), col }, cached: 0, formula, formulaKind: "single" };
    });
    return {
      contractsVersion: CONTRACTS_VERSION,
      fileName: "t.xlsx",
      byteLength: 0,
      sha256: "",
      sheets: [{ name: "T", index: 0, rowCount: 30, columnCount: 20, cells: parsed, merges: [] }],
      namedRanges: [],
      nonEmptyCellCount: parsed.length,
      formulaCount: parsed.length,
      warnings: [],
    };
  }

  it("finds every copy in a column across a row with another formula, and lists the blocks", () => {
    const rows: [string, string][] = [];
    for (let r = 2; r <= 26; r++) rows.push([`J${r}`, r === 14 ? `I${r}/H${r}` : `I${r}/G${r}`]);
    const m = model(rows);
    expect(familyOf(m, "T!J5")).toMatchObject({ range: "T!J2:J26", cells: 24, runs: ["T!J2:J13", "T!J15:J26"] });
    expect(familyOf(m, "T!J20")).toMatchObject({ range: "T!J2:J26", cells: 24 });
    expect(familyOf(m, "T!J5").members).not.toContain("T!J14");
    expect(familyOf(m, "T!J14")).toEqual({ range: "T!J14", cells: 1, members: ["T!J14"], runs: ["T!J14"] });
  });

  it("spans blank spacer rows and subheader rows between the blocks of one table", () => {
    const rows: [string, string][] = [];
    for (let r = 5; r <= 40; r++) {
      if (r === 15 || r === 16 || r === 30) continue; // spacer rows and a subheader: no formula
      rows.push([`N${r}`, r === 28 ? "SUM(N5:N27)" : `IF(M${r}>0,L${r}/M${r},0)`]);
    }
    const family = familyOf(model(rows), "T!N33");
    expect(family).toMatchObject({ range: "T!N5:N40", runs: ["T!N5:N14", "T!N17:N27", "T!N29", "T!N31:N40"] });
    expect(family.cells).toBe(10 + 11 + 1 + 10);
  });

  it("finds a run along a row", () => {
    const cols = "EFGHIJKLMNOP".split("");
    const m = model(cols.map((c) => [`${c}4`, `${c}3*(1+$B$1)^INT((${c}$2-1)/12)`]));
    expect(familyOf(m, "T!H4" as CellKey)).toMatchObject({ range: "T!E4:P4", cells: 12 });
  });
});

describe("honest export names", () => {
  it("writes the fix into every copy of the formula and names the export verified", async () => {
    const { session } = await open("ledger.xlsx", { Ledger: marginTable(25) });
    const specs: RuleSpec[] = [{ id: "R1", text: "THE Ledger!J2 SHALL have no errors", origin: "analyst" }];
    const done = await session.runFuzz(DEMO_SEED, 10_000, specs);
    const [candidate] = done.candidates;
    expect(candidate.family).toEqual({ range: "Ledger!J2:J26", cells: 25, blocks: 1 });
    if (candidate.patch === undefined) throw new Error(candidate.reason);
    expect(candidate.patch.afterFormula).toBe("IF(G2=0,0,I2/G2)");
    expect(candidate.patch.siblings).toHaveLength(24);
    expect(candidate.patch.siblings?.at(-1)).toMatchObject({ target: { address: "J26" }, beforeFormula: "I26/G26", afterFormula: "IF(G26=0,0,I26/G26)" });
    const verified = await session.verify(candidate.patch, candidate.verifyConfig);
    // What the grid shows in place of #DIV/0! once the fix verifies: the guard's value under the failing example.
    expect(verified.receipt.passed).toBe(true);
    expect(verified.receipt.cellsPatched).toBe(25);
    expect(verified.receipt.familyCellsChecked?.length).toBeGreaterThan(0);
    expect(verified.fixedValue).toBe(0);
    const exported = await session.exportXlsx([candidate.patch.patchId]);
    expect(exported.fullyPatched).toBe(true);
    expect(exported.fileName).toBe("ledger.verified.xlsx");
    expect(exported.coverage).toMatchObject({ failures: 1, patched: 1, familyCells: 25, patchedFamilyCells: 25, cellsPatched: 25 });
    expect(exported.coverage.uncoveredFamilies).toEqual([]);
    expect(familyCoverageText(exported.coverage)).toBe("Patched 25 of 25 matching formula cells");

    // The written file: the last row holds its own copy of the guard and returns 0 when its revenue is 0.
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(exported.bytes);
    const sheet = workbook.getWorksheet("Ledger");
    expect((sheet?.getCell("J26").value as ExcelJS.CellFormulaValue).formula).toBe("IF(G26=0,0,I26/G26)");
  }, 60_000);

  it("a fix for the failing row alone leaves its copies unguarded and blocks the verified name", async () => {
    const { session } = await open("ledger.xlsx", { Ledger: marginTable(25) });
    const specs: RuleSpec[] = [{ id: "R1", text: "THE Ledger!J2 SHALL have no errors", origin: "analyst" }];
    const done = await session.runFuzz(DEMO_SEED, 10_000, specs);
    const single = done.candidates[0].singlePatch;
    if (single === undefined) throw new Error("no single-cell form of the family fix");
    expect(single.siblings).toBeUndefined();
    const verified = await session.verify(single, done.candidates[0].verifyConfig);
    expect(verified.receipt.passed).toBe(true);
    const exported = await session.exportXlsx([single.patchId]);
    expect(exported.fullyPatched).toBe(false);
    expect(exported.fileName).toBe("ledger.partially-patched.xlsx");
    expect(exported.coverage).toMatchObject({ failures: 1, patched: 1, familyCells: 25, patchedFamilyCells: 1, cellsPatched: 1 });
    expect(exported.coverage.uncoveredFamilies).toEqual([{ range: "Ledger!J2:J26", cells: 25, patched: 1 }]);
    expect(familyCoverageText(exported.coverage)).toBe("Patched 1 of 25 matching formula cells");
  }, 60_000);

  const CHAIN: Fill = (sheet) => {
    sheet.getCell("A1").value = "Cash";
    sheet.getCell("B1").value = 1_000;
    sheet.getCell("A2").value = "Burn";
    sheet.getCell("B2").value = 100;
    sheet.getCell("A3").value = "Runway";
    sheet.getCell("B3").value = { formula: "B1/B2", result: 10 };
    sheet.getCell("A4").value = "Runway in weeks";
    sheet.getCell("B4").value = { formula: "B3*4", result: 40 };
  };
  const CHAIN_RULES: RuleSpec[] = [
    { id: "R1", text: "THE S!B3 SHALL have no errors", origin: "analyst" },
    { id: "R2", text: "THE S!B4 SHALL have no errors", origin: "analyst" },
  ];

  it("proposes one upstream fix for every failing cell whose error starts in the same cell", async () => {
    const { session } = await open("chain.xlsx", { S: CHAIN });
    const done = await session.runFuzz(DEMO_SEED, 10_000, CHAIN_RULES);
    expect(done.outcomes.map((outcome) => outcome.kind)).toEqual(["failed", "failed"]);
    expect(done.candidates).toHaveLength(1);
    const [candidate] = done.candidates;
    expect(candidate).toMatchObject({ subjects: ["S!B3", "S!B4"], ruleIds: ["R1", "R2"] });
    if (candidate.patch === undefined) throw new Error(candidate.reason);
    expect(candidate.patch.target.address).toBe("B3");
    const verified = await session.verify(candidate.patch, candidate.verifyConfig);
    expect(verified.receipt.passed).toBe(true);
    expect(verified.receipt.ruleIdsChecked).toEqual(["R1", "R2"]);
    expect(verified.fixedValues).toEqual({ "S!B3": 0, "S!B4": 0 });
    const exported = await session.exportXlsx([candidate.patch.patchId]);
    expect(exported.coverage).toMatchObject({ failures: 2, patched: 2, patchedRuleIds: ["R1", "R2"], unpatchedRuleIds: [], alsoPassingRuleIds: [] });
    expect(exported.fileName).toBe("chain.verified.xlsx");
  }, 60_000);

  it("counts another broken rule as fixed only after re-testing it with the verified fix in place", async () => {
    const { session } = await open("chain.xlsx", { S: CHAIN });
    const done = await session.runFuzz(DEMO_SEED, 10_000, CHAIN_RULES);
    const [candidate] = done.candidates;
    if (candidate.patch === undefined) throw new Error(candidate.reason);
    // The same guard, proven against R1 only (not a proposal of the audit, so it runs on the full workbook).
    const own = { ...candidate.patch, patchId: "manual:S!B3", ruleId: "R1" };
    const r1Only = { ...candidate.verifyConfig, rules: candidate.verifyConfig.rules.filter((rule) => rule.id === "R1") };
    const verified = await session.verify(own, r1Only);
    // R2 (S!B4 reads B3) was fuzzed again with the guard in place and held, so the receipt proves it too.
    expect(verified.receipt.ruleIdsChecked).toEqual(["R1", "R2"]);
    expect(verified.followUps).toBeUndefined();
    const exported = await session.exportXlsx([own.patchId]);
    expect(exported.coverage).toMatchObject({ failures: 2, patched: 2, patchedRuleIds: ["R1", "R2"], unpatchedRuleIds: [], alsoPassingRuleIds: [] });
    expect(exported.fileName).toBe("chain.verified.xlsx");
  }, 60_000);

  it("leaves a broken rule unpatched when no verified fix covers it", async () => {
    const { session } = await open("two.xlsx", {
      S: (sheet) => {
        sheet.getCell("A1").value = "Cash";
        sheet.getCell("B1").value = 1_000;
        sheet.getCell("A2").value = "Burn";
        sheet.getCell("B2").value = 100;
        sheet.getCell("A3").value = "Runway";
        sheet.getCell("B3").value = { formula: "B1/B2", result: 10 };
        sheet.getCell("A4").value = "Headcount";
        sheet.getCell("B4").value = 4;
        sheet.getCell("A5").value = "Cash per head";
        sheet.getCell("B5").value = { formula: "B1/B4", result: 250 };
      },
    });
    const specs: RuleSpec[] = [
      { id: "R1", text: "THE S!B3 SHALL have no errors", origin: "analyst" },
      { id: "R2", text: "THE S!B5 SHALL have no errors", origin: "analyst" },
    ];
    const done = await session.runFuzz(DEMO_SEED, 10_000, specs);
    const runway = done.candidates.find((c) => c.subjectKey === "S!B3");
    if (runway?.patch === undefined) throw new Error("no fix for S!B3");
    const verified = await session.verify(runway.patch, runway.verifyConfig);
    // B5 does not read B3, so the runway fix cannot change it: it is not re-tested and stays broken.
    expect(verified.receipt.ruleIdsChecked).toEqual(["R1"]);
    const exported = await session.exportXlsx([runway.patch.patchId]);
    expect(exported.coverage).toMatchObject({ failures: 2, patched: 1, patchedRuleIds: ["R1"], unpatchedRuleIds: ["R2"], alsoPassingRuleIds: [] });
    expect(exported.fileName).toBe("two.partially-patched.xlsx");
  }, 60_000);
});
