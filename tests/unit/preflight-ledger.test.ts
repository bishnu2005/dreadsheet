import { readFile } from "node:fs/promises";
import path from "node:path";
import * as ExcelJS from "exceljs";
import { CellError, DetailedCellError, ErrorType } from "hyperformula";
import { describe, expect, it } from "vitest";
import type { CellTrustEntry, ExcelErrorCode } from "../../src/core/contracts";
import { toCellError, toScalar } from "../../src/core/hf-parity";
import { scanFormula } from "../../src/core/preflight-scanner";
import { isLoadError, type LoadResult, loadWorkbook } from "../../src/core/workbook-adapter";
import { FIXTURE_SPECS } from "../../tools/fixtures-spec";

const FIXTURES_DIR = path.resolve(process.cwd(), "fixtures");

async function loadFixture(fileName: string): Promise<LoadResult> {
  const bytes = await readFile(path.join(FIXTURES_DIR, fileName));
  const result = await loadWorkbook(bytes, fileName);
  if (isLoadError(result)) throw new Error(`${fileName}: ${result.code} ${result.message}`);
  return result;
}

type CellSpec = { address: string; value?: number | string; formula?: string; result?: number | string };

async function loadBuilt(
  sheets: Record<string, readonly CellSpec[]>,
  names: readonly { name: string; range: string }[] = [],
): Promise<LoadResult> {
  const workbook = new ExcelJS.Workbook();
  for (const [name, cells] of Object.entries(sheets)) {
    const sheet = workbook.addWorksheet(name);
    for (const cell of cells) {
      if (cell.formula !== undefined) {
        sheet.getCell(cell.address).value =
          cell.result === undefined ? { formula: cell.formula } : { formula: cell.formula, result: cell.result };
      } else if (cell.value !== undefined) {
        sheet.getCell(cell.address).value = cell.value;
      }
    }
  }
  for (const named of names) workbook.definedNames.add(named.range, named.name);
  const bytes = new Uint8Array(await workbook.xlsx.writeBuffer());
  const result = await loadWorkbook(bytes, "built.xlsx");
  if (isLoadError(result)) throw new Error(`${result.code} ${result.message}`);
  return result;
}

function entry(result: LoadResult, key: string): CellTrustEntry {
  const found = result.ledger.find((e) => `${e.ref.sheet}!${e.ref.address}` === key);
  if (found === undefined) throw new Error(`no ledger entry for ${key}`);
  return found;
}

describe("scanFormula", () => {
  it.each([
    ['IF(A1="INDIRECT",1,0)', "unsupported name inside a string literal"],
    ['"INDIRECT(""A1"")"&B2', "call text inside a string with escaped quotes"],
    ["OFFSET_RATE*2", "longer identifier"],
    ["MY_OFFSET(A1)", "longer identifier ending in a call"],
    ["'Side Sheet'!A1*2", "quoted sheet name"],
    ["Sheet1!A1:B2", "plain sheet range"],
    ['"[x]"&A1', "brackets inside a string literal"],
    ["SUM( B3:B6 )", "supported call"],
  ])("leaves %s unflagged (%s)", (formula) => {
    expect(scanFormula(formula)).toBeNull();
  });

  it("flags OFFSET with all-constant arguments through the OFFSET entry", () => {
    const finding = scanFormula("OFFSET(A1,1,1)");
    expect(finding?.unsupportedFunctions).toEqual(["OFFSET"]);
    expect(finding?.constructs).toEqual([{ kind: "func", text: "OFFSET" }]);
  });

  it("matches function names case-insensitively, as calls only, with future-function prefixes", () => {
    expect(scanFormula("offset(A1,0,0)+indirect(B1)")?.unsupportedFunctions).toEqual(["OFFSET", "INDIRECT"]);
    expect(scanFormula('_xlfn.WEBSERVICE("https://example.com")')?.unsupportedFunctions).toEqual(["WEBSERVICE"]);
    expect(scanFormula("Offset (A1,1,1)")?.unsupportedFunctions).toEqual(["OFFSET"]);
    expect(scanFormula("INDIRECT(A1)+INDIRECT(A2)")?.unsupportedFunctions).toEqual(["INDIRECT"]);
  });

  it.each([
    ["SUM(Sheet1:Sheet3!A1)", "ref3d", "Sheet1:Sheet3!A1"],
    ["SUM('Q1 Data:Q4 Data'!B2:B5)", "ref3d", "'Q1 Data:Q4 Data'!B2:B5"],
    ["SUM(Table1[Amount])", "tableRef", "Table1[Amount]"],
    ["[@Qty]*2", "tableRef", "[@Qty]"],
    ["ROWS(Table1[#All])", "tableRef", "Table1[#All]"],
    ["Table1[[#This Row],[Qty]]*2", "tableRef", "Table1[[#This Row],[Qty]]"],
    ["[1]Sheet1!A1*2", "externalRef", "[1]Sheet1!A1"],
    ["'[Book.xlsx]Sheet1'!A1+1", "externalRef", "'[Book.xlsx]Sheet1'!A1"],
    ["[Book.xlsx]Rates!$B$2*3", "externalRef", "[Book.xlsx]Rates!$B$2"],
  ] as const)("detects %s as %s with exact text", (formula, kind, text) => {
    const finding = scanFormula(formula);
    expect(finding?.constructs).toEqual([{ kind, text }]);
    expect(finding?.unsupportedFunctions).toEqual([]);
  });
});

describe("Trust_Ledger on the Fixture_Set", () => {
  it.each(FIXTURE_SPECS.map((spec) => [spec.fileName, spec] as const))(
    "%s labels every cell as expectedLabel",
    async (fileName, spec) => {
      const result = await loadFixture(fileName);
      const formulaCells = result.model.sheets.flatMap((s) => s.cells.filter((c) => c.formula !== undefined));
      expect(result.ledger).toHaveLength(formulaCells.length);
      for (const sheetSpec of spec.sheets) {
        for (const cell of sheetSpec.cells) {
          if (cell.expectedLabel === undefined) continue;
          const found = entry(result, `${sheetSpec.name}!${cell.address}`);
          expect(found.label, `${sheetSpec.name}!${cell.address}`).toBe(cell.expectedLabel);
        }
      }
    },
  );

  it("labels 0.1+0.2 Verified and Edge!D10 No oracle", async () => {
    const result = await loadFixture("ugly-edge-cases.xlsx");
    const d12 = entry(result, "Edge!D12");
    expect(d12.label).toBe("Verified");
    expect(d12.absDelta).toBeLessThan(1e-15);
    const d10 = entry(result, "Edge!D10");
    expect(d10.label).toBe("No oracle");
    expect(d10.excelValue).toBeUndefined();
    expect(d10.engineValue).toBe(30.5);
  });

  it("labels INDIRECT Unsupported, never evaluates it, and warns", async () => {
    const result = await loadFixture("ugly-edge-cases.xlsx");
    const d2 = entry(result, "Edge!D2");
    expect(d2.label).toBe("Unsupported");
    expect(d2.engineValue).toBeUndefined();
    expect(d2.unsupportedFunctions).toEqual(["INDIRECT"]);
    expect(d2.reason).toContain("INDIRECT");
    // The HF_Instance holds the cached value, not the formula.
    expect(result.hf.doesCellHaveFormula({ sheet: 0, row: 1, col: 3 })).toBe(false);
    expect(result.hf.getCellValue({ sheet: 0, row: 1, col: 3 })).toBe("  Padded Label  ");
    const warning = result.model.warnings.find((w) => w.code === "UNSUPPORTED_FUNCTION");
    expect(warning?.cell?.address).toBe("D2");
    expect(warning?.message).toContain("Edge!D2");
    expect(warning?.message).toContain("INDIRECT");
  });

  it("evaluates the ugly-edge-cases parity checks", async () => {
    const { hf } = await loadFixture("ugly-edge-cases.xlsx");
    const at = (address: string) => {
      const parsed = hf.simpleCellAddressFromString(address, 0);
      if (parsed === undefined) throw new Error(address);
      return toScalar(hf.getCellValue(parsed));
    };
    expect(at("D6")).toBe(60); // DATE(1900,2,29)
    expect(at("D7")).toBe(true); // "abc"="ABC"
    expect(at("D8")).toBe(2); // COUNTIF(A10:A12,"inv*")
    expect(at("D5")).toBe(1); // B20+1
    expect(at("D4")).toBe(true); // IF(B3>0,TRUE,FALSE)
  });
});

describe("Trust_Ledger reasons", () => {
  it("names the construct type and quotes the exact reference text", async () => {
    const result = await loadBuilt({
      Sheet1: [
        { address: "A1", value: 1 },
        { address: "B1", formula: "SUM(Sheet1:Sheet3!A1)", result: 3 },
        { address: "B2", formula: "SUM(Table1[Amount])", result: 10 },
        { address: "B3", formula: "[1]Sheet1!A1*2", result: 4 },
        { address: "B4", formula: "OFFSET(A1,0,0)", result: 1 },
      ],
      Sheet2: [{ address: "A1", value: 1 }],
      Sheet3: [{ address: "A1", value: 1 }],
    });

    const b1 = entry(result, "Sheet1!B1");
    expect(b1.label).toBe("Unsupported");
    expect(b1.reason).toContain('3D reference "Sheet1:Sheet3!A1"');
    expect(b1.unsupportedFunctions ?? []).toEqual([]);

    const b2 = entry(result, "Sheet1!B2");
    expect(b2.reason).toContain('structured table reference "Table1[Amount]"');
    expect(b2.unsupportedFunctions ?? []).toEqual([]);

    const b3 = entry(result, "Sheet1!B3");
    expect(b3.reason).toContain('external workbook reference "[1]Sheet1!A1"');
    expect(b3.unsupportedFunctions ?? []).toEqual([]);

    const b4 = entry(result, "Sheet1!B4");
    expect(b4.label).toBe("Unsupported");
    expect(b4.unsupportedFunctions).toEqual(["OFFSET"]);

    for (const e of [b1, b2, b3, b4]) {
      expect(e.engineValue).toBeUndefined();
      expect(e.reason.split(". ").length, e.reason).toBe(1);
    }

    const codes = result.model.warnings.map((w) => `${w.code} ${w.cell?.address ?? ""}`);
    expect(codes).toEqual([
      "UNSUPPORTED_FUNCTION B1",
      "UNSUPPORTED_FUNCTION B2",
      "UNSUPPORTED_FUNCTION B3",
      "EXTERNAL_LINK B3",
      "UNSUPPORTED_FUNCTION B4",
    ]);
  });

  it("names a transitive Unsupported precedent, including one reached through a defined name", async () => {
    const result = await loadBuilt(
      {
        S: [
          { address: "A1", value: 5 },
          { address: "B1", formula: 'INDIRECT("A1")', result: 5 },
          { address: "C1", formula: "B1+1", result: 6 },
          { address: "D1", formula: "C1*2", result: 12 },
          { address: "E1", formula: "Feed*3", result: 15 },
          { address: "F1", formula: "A1*2", result: 10 },
        ],
      },
      [{ name: "Feed", range: "S!$B$1" }],
    );
    for (const key of ["S!C1", "S!D1", "S!E1"]) {
      const e = entry(result, key);
      expect(e.label, key).toBe("Verified");
      expect(e.reason, key).toContain("Unsupported cell S!B1");
    }
    expect(entry(result, "S!F1").reason).not.toContain("Unsupported");
  });

  it("labels a mismatch Divergent with absDelta, and loads an Unsupported cell without a cache as empty", async () => {
    const result = await loadBuilt({
      S: [
        { address: "A1", formula: "1+1", result: 3 },
        { address: "A2", formula: 'INDIRECT("B9")' },
        { address: "A3", formula: "A2+1", result: 1 },
      ],
    });
    const a1 = entry(result, "S!A1");
    expect(a1.label).toBe("Divergent");
    expect(a1.absDelta).toBe(1);
    expect(a1.reason).toBe("HyperFormula returns 2 but Excel cached 3.");

    const a2 = entry(result, "S!A2");
    expect(a2.label).toBe("Unsupported");
    expect(a2.excelValue).toBeUndefined();
    expect(result.hf.getCellValue({ sheet: 0, row: 1, col: 0 })).toBeNull();
    expect(entry(result, "S!A3").label).toBe("Verified");
  });
});

describe("toCellError", () => {
  const cases: readonly [ErrorType, ExcelErrorCode][] = [
    [ErrorType.DIV_BY_ZERO, "#DIV/0!"],
    [ErrorType.NUM, "#NUM!"],
    [ErrorType.NA, "#N/A"],
    [ErrorType.NAME, "#NAME?"],
    [ErrorType.REF, "#REF!"],
    [ErrorType.VALUE, "#VALUE!"],
    [ErrorType.SPILL, "#SPILL!"],
    // Unconfirmed assumption (open decision 2): CYCLE, ERROR, LIC -> #CALC!.
    [ErrorType.CYCLE, "#CALC!"],
    [ErrorType.ERROR, "#CALC!"],
    [ErrorType.LIC, "#CALC!"],
  ];

  it.each(cases)("maps %s to %s", (type, code) => {
    const error = new DetailedCellError(new CellError(type), `#${type}`);
    expect(toCellError(error)).toEqual({ kind: "error", code });
    expect(toScalar(error)).toEqual({ kind: "error", code });
  });

  it("normalizes -0 from the engine to 0", () => {
    expect(Object.is(toScalar(-0), 0)).toBe(true);
  });
});
