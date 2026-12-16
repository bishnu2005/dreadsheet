/**
 * Scoped workbooks (src/worker/scope.ts): a fuzz job on the scope of a rule
 * gives exactly what the same job gives on the full workbook.
 */
import { readFile } from "node:fs/promises";
import path from "node:path";
import * as ExcelJS from "exceljs";
import { describe, expect, it } from "vitest";
import { DEMO_SEED, type FuzzJobConfig } from "../../src/core/contracts";
import { DETERMINISTIC_TIME_LIMIT_MS, isFuzzPreError, runFuzzJob } from "../../src/core/fuzz-engine";
import { isLoadError, type LoadResult, loadWorkbook } from "../../src/core/workbook-adapter";
import { ruleOperands, WorkbookGraph } from "../../src/worker/graph";
import { detectInputs } from "../../src/worker/inputs";
import { inferRules } from "../../src/worker/rules";
import { canScope, scopeModel, scopeWorkbook } from "../../src/worker/scope";

const clock = () => "1970-01-01T00:00:00.000Z";

async function load(bytes: Uint8Array, name: string): Promise<LoadResult> {
  const result = await loadWorkbook(bytes, name);
  if (isLoadError(result)) throw new Error(`${name}: ${result.message}`);
  return result;
}

/** Two sheets, a defined name, ranges, and a total row; rules read across sheets. */
async function crossSheetBytes(): Promise<Uint8Array> {
  const workbook = new ExcelJS.Workbook();
  const inputs = workbook.addWorksheet("Inputs");
  inputs.getCell("A1").value = "Rate";
  inputs.getCell("B1").value = 0.2;
  const data = workbook.addWorksheet("Data Rows");
  for (let r = 1; r <= 60; r++) {
    data.getCell(r, 1).value = r * 3;
    data.getCell(r, 2).value = (r % 7) + 1;
    data.getCell(r, 3).value = { formula: `A${r}/B${r}` };
    data.getCell(r, 4).value = { formula: `C${r}*Rate` };
  }
  data.getCell("F1").value = { formula: "SUM(D1:D60)/COUNT(B1:B60)" };
  data.getCell("F2").value = { formula: "F1/(Inputs!B1-0.2)" };
  workbook.definedNames.add("Inputs!$B$1", "Rate");
  return new Uint8Array(await workbook.xlsx.writeBuffer());
}

async function cases(): Promise<{ name: string; loaded: LoadResult }[]> {
  const fixtures = ["saas-runway.xlsx", "unit-margin.xlsx", "loan-irr.xlsx", "ugly-edge-cases.xlsx"];
  const loaded: { name: string; loaded: LoadResult }[] = [];
  for (const name of fixtures) {
    loaded.push({ name, loaded: await load(new Uint8Array(await readFile(path.resolve("fixtures", name))), name) });
  }
  loaded.push({ name: "cross-sheet.xlsx", loaded: await load(await crossSheetBytes(), "cross-sheet.xlsx") });
  return loaded;
}

describe("scoped workbooks", () => {
  it("give every inferred rule the same summary, counterexample, and shrink trace as the full workbook", async () => {
    let compared = 0;
    let partial = 0;
    for (const { name, loaded } of await cases()) {
      const graph = new WorkbookGraph(loaded.model, loaded.hf);
      const inputs = detectInputs(loaded.model, graph);
      const { rules } = inferRules(loaded.model, loaded.ledger, graph, new Set(inputs.map((input) => input.key)), new Set());
      for (const rule of rules) {
        if (!rule.ok || rule.subjectKey === undefined) continue;
        const keys = ruleOperands(rule.ast).flatMap((operand) => graph.operandKey(operand) ?? []);
        const reached = graph.closure(keys);
        const config: FuzzJobConfig = {
          jobId: `scope-${name}`,
          mode: "demo",
          seed: DEMO_SEED,
          numRuns: 300,
          timeLimitMs: DETERMINISTIC_TIME_LIMIT_MS,
          inputs: inputs.filter((input) => reached.has(input.key)).map((input) => input.input),
          rules: [rule.ast],
        };
        if (config.inputs.length === 0) continue;
        const full = runFuzzJob(loaded.model, loaded.hf, loaded.ledger, config, clock);
        const scoped = scopeWorkbook(loaded, graph, keys, canScope(loaded.model, loaded.hf));
        try {
          const inScope = runFuzzJob(scoped.model, scoped.hf, scoped.ledger, config, clock);
          if (isFuzzPreError(full) || isFuzzPreError(inScope)) throw new Error(`${name} ${rule.spec.id} was rejected`);
          expect(inScope, `${name} ${rule.canonical}`).toStrictEqual(full);
          compared++;
          if (scoped.partial) partial++;
        } finally {
          scoped.release();
        }
      }
      loaded.hf.destroy();
    }
    expect(compared).toBeGreaterThanOrEqual(8);
    expect(partial).toBeGreaterThan(0);
  }, 120_000);

  it("keeps every sheet and name, and falls back to the full workbook for array formulas", async () => {
    const loaded = await load(await crossSheetBytes(), "cross-sheet.xlsx");
    const graph = new WorkbookGraph(loaded.model, loaded.hf);
    const scoped = scopeModel(loaded, graph, ["Data Rows!C5"], true);
    expect(scoped.partial).toBe(true);
    expect(scoped.model.sheets.map((sheet) => sheet.name)).toEqual(["Inputs", "Data Rows"]);
    expect(scoped.model.namedRanges).toEqual(loaded.model.namedRanges);
    expect(scoped.model.sheets[1].cells.map((cell) => cell.ref.address).sort()).toEqual(["A5", "B5", "C5"]);
    expect(scopeModel(loaded, graph, ["Data Rows!C5"], false).partial).toBe(false);
    loaded.hf.destroy();

    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("S");
    sheet.getCell("A1").value = 1;
    sheet.getCell("A2").value = 2;
    // An array (CSE) formula over B1:B2; ExcelJS 4.4 typings omit shareType, the runtime takes it.
    sheet.getCell("B1").value = { formula: "A1:A2*2", result: 2, shareType: "array", ref: "B1:B2" } as ExcelJS.CellFormulaValue;
    const withArray = await load(new Uint8Array(await workbook.xlsx.writeBuffer()), "array.xlsx");
    expect(withArray.model.sheets[0].cells.find((cell) => cell.ref.address === "B1")?.formulaKind).toBe("array");
    expect(canScope(withArray.model, withArray.hf)).toBe(false);
    withArray.hf.destroy();
  });
});
