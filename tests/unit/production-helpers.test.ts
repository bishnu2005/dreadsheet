/**
 * Small pieces the production pass added, each checked on its own: cliff
 * detection (`thresholdConditions`, `isIndexCell`), run sizing for slow
 * rules (`sizedRuns`, `heldReducedText`), DreadSheet's IRR
 * (`internalRateOfReturn`), relative formula translation, the compact
 * snapshot the grid reads (`buildSnapshot` -> `WorkbookView`), and the cell
 * search behind the rule editor's cell pickers (`searchCells`).
 */
import * as ExcelJS from "exceljs";
import { afterEach, describe, expect, it } from "vitest";
import { heldReducedText } from "../../src/components/audit-state";
import { searchCells } from "../../src/components/inspector/CellPicker";
import { WorkbookView } from "../../src/components/workbook-view";
import type { CellKey } from "../../src/core/contracts";
import { internalRateOfReturn } from "../../src/core/hf-functions";
import { translateFormula } from "../../src/core/patch-family";
import { isLoadError, type LoadResult, loadWorkbook } from "../../src/core/workbook-adapter";
import { WorkbookGraph } from "../../src/worker/graph";
import { isIndexCell, thresholdConditions } from "../../src/worker/rules";
import { AUDIT_RULE_TIME_LIMIT_MS, MIN_HELD_RUNS, sizedRuns, VERIFY_TIME_LIMIT_MS } from "../../src/worker/session";
import { buildSnapshot } from "../../src/worker/snapshot";

type Fill = (sheet: ExcelJS.Worksheet) => void;

const loaded: LoadResult[] = [];
afterEach(() => {
  for (const result of loaded.splice(0)) result.hf.destroy();
});

async function load(sheets: Readonly<Record<string, Fill>>): Promise<LoadResult> {
  const workbook = new ExcelJS.Workbook();
  for (const [name, fill] of Object.entries(sheets)) fill(workbook.addWorksheet(name));
  workbook.definedNames.add("Model!$B$1", "Cash");
  const bytes = new Uint8Array(await workbook.xlsx.writeBuffer());
  const buffer = new ArrayBuffer(bytes.byteLength);
  new Uint8Array(buffer).set(bytes);
  const result = await loadWorkbook(buffer, "helpers.xlsx");
  if (isLoadError(result)) throw new Error(result.message);
  loaded.push(result);
  return result;
}

describe("thresholdConditions: where a value can drop at a cut-off", () => {
  it.each([
    ["IF(B1>$E$4,B1*$F$4,B1*$F$3)", ["B1>$E$4"]],
    ["IF(Units>=100,Units*Price*0.85,Units*Price)", ["Units>=100"]],
    ['_xlfn.IFS(B1>50,"High",B1>10,"Mid",TRUE,"Low")', ["B1>50", "B1>10"]],
    ["IF(I5>Tax_Brackets!$B$5,I5*0.3,I5*0.2)", ["I5>Tax_Brackets!$B$5"]],
    // Guards and sign tests compare with 0: not thresholds.
    ["IF(TermMonths<=0,0,Cash/TermMonths)", []],
    ["IF(Profit>0,Profit*0.25,0)", []],
    ["IF(B4<>0,B3/B4,0)", []],
    ["IF(B1>0.0%,B1,0)", []],
    // A comparison inside text is not a condition.
    ['IF(A1="x>5",1,2)', []],
    ["SUM(A1:A9)", []],
  ])("%s", (formula, expected) => {
    expect(thresholdConditions(formula)).toEqual(expected);
  });
});

describe("isIndexCell: positions on an axis are never the amount a rule varies", () => {
  it("knows month numbers, years across a header, and cohort months down a column from real amounts", async () => {
    const result = await load({
      Model: (s) => {
        s.getCell("B1").value = 500_000;
        ["Year", 2025, 2026, 2027].forEach((value, i) => (s.getCell(3, i + 1).value = value));
        [1, 2, 3, 4].forEach((value, i) => (s.getCell(5 + i, 1).value = value));
        [120, 121, 400].forEach((value, i) => (s.getCell(5 + i, 2).value = value));
        s.getCell("D10").value = 7;
        s.getCell("E10").value = 8;
      },
    });
    const graph = new WorkbookGraph(result.model, result.hf);
    expect(isIndexCell(graph, "Model!C3")).toBe(true);
    expect(isIndexCell(graph, "Model!B3")).toBe(true);
    expect(isIndexCell(graph, "Model!A6")).toBe(true);
    expect(isIndexCell(graph, "Model!A8")).toBe(true);
    // Two in a row is not an axis; nor is a run that breaks; nor the cash amount.
    expect(isIndexCell(graph, "Model!D10")).toBe(false);
    expect(isIndexCell(graph, "Model!B6")).toBe(false);
    expect(isIndexCell(graph, "Model!B1")).toBe(false);
    expect(isIndexCell(graph, "Model!Z99")).toBe(false);
  });
});

describe("run sizing for slow rules", () => {
  it("keeps the plan when it fits, and sizes it to the budget with a floor otherwise", () => {
    expect(sizedRuns(10_000, undefined)).toBe(10_000);
    expect(sizedRuns(10_000, 0.5)).toBe(10_000);
    expect(sizedRuns(10_000, VERIFY_TIME_LIMIT_MS / 10_000)).toBe(10_000);
    // 20 ms per test: 4 s of budget is 200 tests, the floor.
    expect(sizedRuns(10_000, 20)).toBe(Math.max(MIN_HELD_RUNS, Math.floor(AUDIT_RULE_TIME_LIMIT_MS / 20)));
    expect(sizedRuns(10_000, 5)).toBe(800);
    expect(sizedRuns(10_000, 1_000)).toBe(MIN_HELD_RUNS);
    expect(sizedRuns(150, 1_000)).toBe(150);
  });

  it("says plainly how many tests ran and why fewer than planned", () => {
    expect(heldReducedText(418, 10_000, 9.6)).toBe(
      "Held in 418 of 10,000 planned tests. Each test recalculates every formula this rule reads (about 10 ms each), so DreadSheet ran the tests that fit its time budget.",
    );
    expect(heldReducedText(200, 10_000, 0.4)).toContain("(under 1 ms each)");
    expect(heldReducedText(200, 10_000, undefined)).toContain("reads, so DreadSheet");
  });
});

describe("internalRateOfReturn", () => {
  /** -P now, then `n` equal payments that repay P at `rate` per period. */
  function annuity(rate: number, n: number, payment = 100): number[] {
    const principal = (payment * (1 - (1 + rate) ** -n)) / rate;
    return [-principal, ...Array.from({ length: n }, () => payment)];
  }
  const npv = (rate: number, values: readonly number[]) => values.reduce((sum, value, t) => sum + value / (1 + rate) ** t, 0);

  it("finds the root of 60 and 361 monthly flows", () => {
    for (const [rate, n] of [
      [0.024, 60],
      [0.005, 360],
      [0.1, 5],
    ] as const) {
      const flows = annuity(rate, n);
      const found = internalRateOfReturn(flows);
      expect(found).toBeDefined();
      expect(Math.abs((found ?? 0) - rate)).toBeLessThan(1e-9);
      expect(Math.abs(npv(found ?? 0, flows)) / Math.abs(flows[0])).toBeLessThan(1e-7);
    }
    expect(internalRateOfReturn([-100, 110])).toBeCloseTo(0.1, 12);
  });

  it("returns nothing where Excel shows #NUM!: no sign change, or no real root", () => {
    expect(internalRateOfReturn([100, 200, 300])).toBeUndefined();
    expect(internalRateOfReturn([-100, -200])).toBeUndefined();
    expect(internalRateOfReturn([0, 0, 0])).toBeUndefined();
    expect(internalRateOfReturn([1, -1, 1])).toBeUndefined();
  });
});

describe("translateFormula: a formula copied to another cell", () => {
  it("moves relative parts and keeps $-anchored ones, as Excel's fill does", () => {
    expect(translateFormula("A1+$B$1+B$2+$C3", 2, 1)).toBe("B3+$B$1+C$2+$C5");
    expect(translateFormula("IF(G5=0,0,I5/G5)", 1_995, 0)).toBe("IF(G2000=0,0,I2000/G2000)");
    expect(translateFormula("SUM(B2:M2)/FX_Rates!$B$2", 4_999, 0)).toBe("SUM(B5001:M5001)/FX_Rates!$B$2");
    expect(translateFormula("'Tax Bands'!B5*2", 1, 0)).toBe("'Tax Bands'!B6*2");
    expect(translateFormula('A1&"B2"', 1, 0)).toBe('A2&"B2"');
    expect(translateFormula("A1", 0, 0)).toBe("A1");
    // Off the sheet: Excel would write #REF!, so there is no translation.
    expect(translateFormula("A1", -1, 0)).toBeUndefined();
  });
});

describe("the compact snapshot the grid reads", () => {
  it("round-trips values, formulas, formats, inputs, labels, names, and the Trust Ledger", async () => {
    const result = await load({
      Model: (s) => {
        s.getCell("A1").value = "Cash";
        s.getCell("B1").value = 1_200_000;
        s.getCell("B1").numFmt = "#,##0";
        s.getCell("A2").value = "Burn";
        s.getCell("B2").value = 150_000;
        s.getCell("A3").value = "Runway";
        s.getCell("B3").value = { formula: "B1/B2", result: 8 };
        s.getCell("A4").value = "Stale";
        s.getCell("B4").value = { formula: "B1-B2", result: 1 };
        s.getCell("A5").value = "Flag";
        s.getCell("B5").value = true;
        s.getCell("A6").value = "Error";
        s.getCell("B6").value = { formula: "1/0", result: { error: "#DIV/0!" } };
        s.getCell("C1").value = "Notes";
        s.getCell("C2").value = "<b>bold?</b>";
      },
    });
    const snapshot = buildSnapshot(result.model, result.ledger, new Set<CellKey>(["Model!B1", "Model!B2"]));
    const view = new WorkbookView(snapshot);
    expect(view.nonEmptyCellCount).toBe(result.model.nonEmptyCellCount);
    expect(view.formulaCount).toBe(3);
    expect(view.cell("Model!B1")).toMatchObject({ value: 1_200_000, numFmt: "#,##0", input: true, edited: false });
    expect(view.cell("Model!B3")).toMatchObject({ value: 8, formula: "B1/B2", label: "Verified", input: false });
    expect(view.cell("Model!B4")).toMatchObject({ value: 1, formula: "B1-B2", label: "Divergent" });
    expect(view.trust("Model!B4")?.reason).toMatch(/1050000|1,050,000/);
    expect(view.cell("Model!B5")?.value).toBe(true);
    expect(view.cell("Model!B6")?.value).toEqual({ kind: "error", code: "#DIV/0!" });
    expect(view.cell("Model!C2")?.value).toBe("<b>bold?</b>");
    expect(view.cell("Model!Z50")).toBeUndefined();
    expect(view.labelOf("Model!B3")).toBe("Runway");
    expect(view.labelOf("Model!B1")).toBe("Cash");
    expect(view.names.get("Model!B1")).toBe("Cash");
    expect([...view.formulaKeys()]).toEqual(["Model!B3", "Model!B4", "Model!B6"]);
    expect([...view.inputKeys()]).toEqual(["Model!B1", "Model!B2"]);
    expect(view.counts.Verified + view.counts.Divergent).toBe(3);
    // The snapshot is typed arrays and strings: it crosses postMessage without copying cell objects.
    for (const sheet of snapshot.sheets) {
      expect(sheet.rows).toBeInstanceOf(Uint32Array);
      expect(sheet.nums).toBeInstanceOf(Float64Array);
    }
  });

  it("finds cells by address, formula, or label for the rule editor's pickers", async () => {
    const result = await load({
      Model: (s) => {
        s.getCell("A1").value = "Cash";
        s.getCell("B1").value = 1_200_000;
        s.getCell("A2").value = "Burn";
        s.getCell("B2").value = 150_000;
        s.getCell("A3").value = "Runway months";
        s.getCell("B3").value = { formula: "B1/B2", result: 8 };
      },
    });
    const view = new WorkbookView(buildSnapshot(result.model, result.ledger, new Set()));
    const all: CellKey[] = ["Model!B1", "Model!B2", "Model!B3"];
    expect(searchCells(view, all, "")).toEqual(all);
    // The address match comes first, then formulas that read it.
    expect(searchCells(view, all, "b2")).toEqual(["Model!B2", "Model!B3"]);
    expect(searchCells(view, all, "/b2")).toEqual(["Model!B3"]);
    expect(searchCells(view, all, "runway")).toEqual(["Model!B3"]);
    expect(searchCells(view, all, "model!", 2)).toEqual(["Model!B1", "Model!B2"]);
    expect(searchCells(view, all, "nothing like this")).toEqual([]);
  });
});
