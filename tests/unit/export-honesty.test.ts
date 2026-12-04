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

  it("covers every distinct risky formula before repeating sibling rows", async () => {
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
    expect(payload.rules).toHaveLength(MAX_INFERRED_RULES);
    expect(subjects).toContain("Loan!B4");
    expect(subjects).toContain("Summary!B1");
    const ledger = subjects.filter((key) => key?.startsWith("Ledger!J"));
    expect(ledger.length).toBe(MAX_INFERRED_RULES - 2);
    // Ids follow workbook order, so the table's first row is still the first rule.
    expect(payload.rules[0].ok && payload.rules[0].subjectKey).toBe("Ledger!J2");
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

  it("finds the contiguous run in a column, stopping at a different formula", () => {
    const rows: [string, string][] = [];
    for (let r = 2; r <= 26; r++) rows.push([`J${r}`, r === 14 ? `I${r}/H${r}` : `I${r}/G${r}`]);
    const m = model(rows);
    expect(familyOf(m, "T!J5")).toMatchObject({ range: "T!J2:J13", cells: 12 });
    expect(familyOf(m, "T!J20")).toMatchObject({ range: "T!J15:J26", cells: 12 });
    expect(familyOf(m, "T!J14")).toMatchObject({ range: "T!J14", cells: 1 });
  });

  it("finds a run along a row", () => {
    const cols = "EFGHIJKLMNOP".split("");
    const m = model(cols.map((c) => [`${c}4`, `${c}3*(1+$B$1)^INT((${c}$2-1)/12)`]));
    expect(familyOf(m, "T!H4" as CellKey)).toMatchObject({ range: "T!E4:P4", cells: 12 });
  });
});

describe("honest export names", () => {
  it("counts uncovered identical sibling rows and blocks the verified name", async () => {
    const { session } = await open("ledger.xlsx", { Ledger: marginTable(25) });
    const specs: RuleSpec[] = [{ id: "R1", text: "THE Ledger!J2 SHALL have no errors", origin: "analyst" }];
    const done = await session.runFuzz(DEMO_SEED, 10_000, specs);
    const [candidate] = done.candidates;
    expect(candidate.family).toEqual({ range: "Ledger!J2:J26", cells: 25 });
    if (candidate.patch === undefined) throw new Error(candidate.reason);
    const verified = await session.verify(candidate.patch, candidate.verifyConfig);
    // What the grid shows in place of #DIV/0! once the fix verifies: the guard's value under the failing example.
    expect(verified.receipt.passed).toBe(true);
    expect(verified.fixedValue).toBe(0);
    const exported = await session.exportXlsx([candidate.patch.patchId]);
    expect(exported.fullyPatched).toBe(false);
    expect(exported.fileName).toBe("ledger.partially-patched.xlsx");
    expect(exported.coverage).toMatchObject({ failures: 1, patched: 1, familyCells: 25, patchedFamilyCells: 1 });
    expect(exported.coverage.uncoveredFamilies).toEqual([{ range: "Ledger!J2:J26", cells: 25, patched: 1 }]);
    expect(familyCoverageText(exported.coverage)).toBe("Patched 1 of 25 matching formula cells");
  }, 60_000);

  it("counts a rule as patched only when it has its own verified patch", async () => {
    const { session } = await open("chain.xlsx", {
      S: (sheet) => {
        sheet.getCell("A1").value = "Cash";
        sheet.getCell("B1").value = 1_000;
        sheet.getCell("A2").value = "Burn";
        sheet.getCell("B2").value = 100;
        sheet.getCell("A3").value = "Runway";
        sheet.getCell("B3").value = { formula: "B1/B2", result: 10 };
        sheet.getCell("A4").value = "Runway in weeks";
        sheet.getCell("B4").value = { formula: "B3*4", result: 40 };
      },
    });
    const specs: RuleSpec[] = [
      { id: "R1", text: "THE S!B3 SHALL have no errors", origin: "analyst" },
      { id: "R2", text: "THE S!B4 SHALL have no errors", origin: "analyst" },
    ];
    const done = await session.runFuzz(DEMO_SEED, 10_000, specs);
    expect(done.outcomes.map((outcome) => outcome.kind)).toEqual(["failed", "failed"]);
    const upstream = done.candidates.find((c) => c.subjectKey === "S!B3");
    if (upstream?.patch === undefined) throw new Error("no patch for S!B3");
    await session.verify(upstream.patch, upstream.verifyConfig);
    const exported = await session.exportXlsx([upstream.patch.patchId]);
    // R2 passes on the exported file because B3 is guarded, but it has no fix of its own.
    expect(exported.coverage).toMatchObject({ failures: 2, patched: 1, patchedRuleIds: ["R1"], unpatchedRuleIds: ["R2"], alsoPassingRuleIds: ["R2"] });
    expect(exported.fileName).toBe("chain.partially-patched.xlsx");
  }, 60_000);
});
