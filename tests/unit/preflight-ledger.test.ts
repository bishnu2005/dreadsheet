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

/** `Sheet!A1` of the cell in `tools/fixtures-spec.ts` with this formula, so tests never hand-copy addresses. */
function specCell(fileName: string, formula: string): { sheet: string; address: string; key: string } {
  const spec = FIXTURE_SPECS.find((s) => s.fileName === fileName);
  for (const sheet of spec?.sheets ?? []) {
    const cell = sheet.cells.find((c) => c.formula === formula);
    if (cell !== undefined) return { sheet: sheet.name, address: cell.address, key: `${sheet.name}!${cell.address}` };
  }
  throw new Error(`${fileName} has no cell with formula ${formula}`);
}

describe("scanFormula", () => {
  it.each([
    ['IF(A1="INDIRECT",1,0)', "unsupported name inside a string literal"],
    ['"INDIRECT(""A1"")"&B2', "call text inside a string with escaped quotes"],
    ["OFFSET_RATE*2", "longer identifier"],
    ["MY_OFFSET(A1)", "longer identifier ending in a call"],
    ["INDIRECT+1", "name not followed by ("],
    ["SUM(Offset)", "name used as an argument, not a call"],
    ["Sheet1!OFFSET*2", "sheet-qualified name, not a call"],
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
    expect(scanFormula("indirect\t(A1)")?.unsupportedFunctions).toEqual(["INDIRECT"]);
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
      let checked = 0;
      for (const sheetSpec of spec.sheets) {
        for (const cell of sheetSpec.cells) {
          if (cell.expectedLabel === undefined) continue;
          const found = entry(result, `${sheetSpec.name}!${cell.address}`);
          expect(found.label, `${sheetSpec.name}!${cell.address}`).toBe(cell.expectedLabel);
          checked++;
        }
      }
      // Every fixture declares at least one expectedLabel, so this loop never passes vacuously.
      expect(checked).toBeGreaterThan(0);
    },
  );

  it("labels 0.1+0.2 Verified and Edge!D10 No oracle", async () => {
    const result = await loadFixture("ugly-edge-cases.xlsx");
    const sum = entry(result, specCell("ugly-edge-cases.xlsx", "0.1+0.2").key);
    expect(sum.label).toBe("Verified");
    expect(sum.absDelta).toBeLessThan(1e-15);
    const d10 = entry(result, "Edge!D10");
    expect(d10.formula).toBe("B3+B4");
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

  describe("ugly-edge-cases.xlsx HF_Instance evaluations", () => {
    let loading: Promise<LoadResult> | undefined;
    const loaded = (): Promise<LoadResult> => (loading ??= loadFixture("ugly-edge-cases.xlsx"));

    it.each([
      ["DATE(1900,2,29)", 60],
      ['"abc"="ABC"', true],
      ['COUNTIF(A10:A12,"inv*")', 2],
      ["B20+1", 1],
      ["IF(B3>0,TRUE,FALSE)", true],
    ] as const)("evaluates %s to %s from the formula, not the cached value", async (formula, expected) => {
      const { hf } = await loaded();
      const cell = specCell("ugly-edge-cases.xlsx", formula);
      const sheet = hf.getSheetId(cell.sheet);
      if (sheet === undefined) throw new Error(cell.sheet);
      const address = hf.simpleCellAddressFromString(cell.address, sheet);
      if (address === undefined) throw new Error(cell.address);
      // The cell holds the formula itself, so the value is HyperFormula's recomputation.
      expect(hf.getCellFormula(address)).toBe(`=${formula}`);
      expect(toScalar(hf.getCellValue(address))).toBe(expected);
    });
  });
});

describe("Trust_Ledger reasons", () => {
  /** One workbook holding every example form from the Unsupported_Construct glossary entry. */
  const REFERENCE_FORMS = [
    ["B1", "SUM(Sheet1:Sheet3!A1)", "3D reference", "Sheet1:Sheet3!A1"],
    ["B2", "SUM('Q1 Data:Q4 Data'!B2:B5)", "3D reference", "'Q1 Data:Q4 Data'!B2:B5"],
    ["B3", "SUM(Table1[Column])", "structured table reference", "Table1[Column]"],
    ["B4", "[@Column]*2", "structured table reference", "[@Column]"],
    ["B5", "ROWS(Table1[#All])", "structured table reference", "Table1[#All]"],
    ["B6", "[1]Sheet1!A1*2", "external workbook reference", "[1]Sheet1!A1"],
    ["B7", "'[Book.xlsx]Sheet1'!A1+1", "external workbook reference", "'[Book.xlsx]Sheet1'!A1"],
  ] as const;

  let building: Promise<LoadResult> | undefined;
  const built = (): Promise<LoadResult> =>
    (building ??= loadBuilt({
      Sheet1: [
        { address: "A1", value: 1 },
        ...REFERENCE_FORMS.map(([address, formula]) => ({ address, formula, result: 2 })),
        { address: "B8", formula: "OFFSET(A1,0,0)", result: 1 },
        { address: "B9", formula: "OFFSET(A1,0,0)+SUM(Table1[Column])", result: 3 },
      ],
      Sheet2: [{ address: "A1", value: 1 }],
      Sheet3: [{ address: "A1", value: 1 }],
    }));

  it.each(REFERENCE_FORMS)(
    "%s %s: reason states %s and quotes %s; unsupportedFunctions absent or empty",
    async (address, formula, phrase, text) => {
      const result = await built();
      const e = entry(result, `Sheet1!${address}`);
      expect(e.formula).toBe(formula);
      expect(e.label).toBe("Unsupported");
      expect(e.engineValue).toBeUndefined();
      expect(e.reason).toContain(`${phrase} "${text}"`);
      expect(e.reason.endsWith("."), e.reason).toBe(true);
      expect(e.reason.split(". ").length, e.reason).toBe(1);
      expect(e.unsupportedFunctions ?? []).toEqual([]);
      const warning = result.model.warnings.find(
        (w) => w.code === "UNSUPPORTED_FUNCTION" && w.cell?.address === address,
      );
      expect(warning?.message).toContain(`Sheet1!${address}`);
      expect(warning?.message).toContain(`"${text}"`);
    },
  );

  it("lists OFFSET in unsupportedFunctions for an OFFSET call, alone or next to a reference construct", async () => {
    const result = await built();
    const offsetOnly = entry(result, "Sheet1!B8");
    expect(offsetOnly.label).toBe("Unsupported");
    expect(offsetOnly.engineValue).toBeUndefined();
    expect(offsetOnly.unsupportedFunctions).toEqual(["OFFSET"]);
    expect(offsetOnly.reason).toContain("function OFFSET");

    const mixed = entry(result, "Sheet1!B9");
    expect(mixed.unsupportedFunctions).toEqual(["OFFSET"]);
    expect(mixed.reason).toContain("function OFFSET");
    expect(mixed.reason).toContain('structured table reference "Table1[Column]"');
    expect(mixed.reason.split(". ").length, mixed.reason).toBe(1);
  });

  it("adds one UNSUPPORTED_FUNCTION warning per flagged cell and EXTERNAL_LINK only for external references", async () => {
    const result = await built();
    const codes = result.model.warnings.map((w) => `${w.code} ${w.cell?.address ?? ""}`);
    expect(codes).toEqual([
      "UNSUPPORTED_FUNCTION B1",
      "UNSUPPORTED_FUNCTION B2",
      "UNSUPPORTED_FUNCTION B3",
      "UNSUPPORTED_FUNCTION B4",
      "UNSUPPORTED_FUNCTION B5",
      "UNSUPPORTED_FUNCTION B6",
      "EXTERNAL_LINK B6",
      "UNSUPPORTED_FUNCTION B7",
      "EXTERNAL_LINK B7",
      "UNSUPPORTED_FUNCTION B8",
      "UNSUPPORTED_FUNCTION B9",
    ]);
  });

  it("leaves cells unflagged when an unsupported name is only in a string literal or a longer identifier", async () => {
    const result = await loadBuilt(
      {
        S: [
          { address: "A1", value: "x" },
          { address: "A2", value: 0.05 },
          { address: "B1", formula: 'IF(A1="INDIRECT",1,0)', result: 0 },
          { address: "B2", formula: "OFFSET_RATE*2", result: 0.1 },
        ],
      },
      [{ name: "OFFSET_RATE", range: "S!$A$2" }],
    );
    const literal = entry(result, "S!B1");
    expect(literal.label).toBe("Verified");
    expect(literal.unsupportedFunctions).toBeUndefined();

    // Unflagged by the scanner. HyperFormula 3.5 lexes any identifier starting with
    // OFFSET as its OFFSET token, so it fails to parse OFFSET_RATE and this cell is
    // not Verified; that is an engine gap, not a preflight finding.
    const longer = entry(result, "S!B2");
    expect(longer.label).not.toBe("Unsupported");
    expect(longer.unsupportedFunctions).toBeUndefined();
    expect(longer.engineValue).toBeDefined();

    expect(result.model.warnings.filter((w) => w.code === "UNSUPPORTED_FUNCTION")).toEqual([]);
  });

  it("labels cells fed by an Unsupported cell Unsupported, naming it, including through a defined name", async () => {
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
    // Never plain Verified: the INDIRECT cell's value is Excel's cache, so these cells cannot be checked.
    for (const key of ["S!C1", "S!D1", "S!E1"]) {
      const e = entry(result, key);
      expect(e.label, key).toBe("Unsupported");
      expect(e.dependsOnUnsupported, key).toEqual(["S!B1"]);
      expect(e.reason, key).toContain("Unsupported cell S!B1");
    }
    expect(entry(result, "S!F1").label).toBe("Verified");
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
    expect(entry(result, "S!A3")).toMatchObject({ label: "Unsupported", dependsOnUnsupported: ["S!A2"] });
  });
});

describe("toCellError", () => {
  const excelCases: readonly [ErrorType, ExcelErrorCode][] = [
    [ErrorType.DIV_BY_ZERO, "#DIV/0!"],
    [ErrorType.NUM, "#NUM!"],
    [ErrorType.NA, "#N/A"],
    [ErrorType.NAME, "#NAME?"],
    [ErrorType.REF, "#REF!"],
    [ErrorType.VALUE, "#VALUE!"],
    [ErrorType.SPILL, "#SPILL!"],
  ];
  // Open decision 2: these have no Excel equivalent; #CALC! is not yet confirmed by the user.
  const calcCases: readonly ErrorType[] = [ErrorType.CYCLE, ErrorType.ERROR, ErrorType.LIC];

  const mapped = (type: ErrorType) => {
    const error = new DetailedCellError(new CellError(type), `#${type}`);
    return { direct: toCellError(error), viaScalar: toScalar(error) };
  };

  it.each(excelCases)("maps %s to %s", (type, code) => {
    expect(mapped(type)).toEqual({ direct: { kind: "error", code }, viaScalar: { kind: "error", code } });
  });

  it.each(calcCases)("[unconfirmed assumption: open decision 2] maps %s to #CALC!", (type) => {
    const code: ExcelErrorCode = "#CALC!";
    expect(mapped(type)).toEqual({ direct: { kind: "error", code }, viaScalar: { kind: "error", code } });
  });

  it("covers every ErrorType member HyperFormula exports (3.5 has no NULL member)", () => {
    const tested = [...excelCases.map(([type]) => type), ...calcCases].sort();
    expect(tested).toEqual([...Object.values(ErrorType)].sort());
    expect(Object.keys(ErrorType)).not.toContain("NULL");
  });

  it("maps errors HyperFormula produces while evaluating loaded formulas", async () => {
    const result = await loadBuilt({
      S: [
        { address: "A1", formula: "1/0", result: 0 },
        // No saved value: with one, Excel knew the function and the cell is Unsupported (engine-parity.test.ts).
        { address: "A2", formula: "NOSUCHFN(1)" },
        { address: "A3", formula: '"a"+1', result: 0 },
        { address: "A4", formula: "SQRT(-1)", result: 0 },
        { address: "A5", formula: "NA()", result: 0 },
      ],
    });
    const codes = ["A1", "A2", "A3", "A4", "A5"].map((a) => entry(result, `S!${a}`).engineValue);
    expect(codes).toEqual(
      (["#DIV/0!", "#NAME?", "#VALUE!", "#NUM!", "#N/A"] as const).map((code) => ({ kind: "error", code })),
    );
  });

  it("[unconfirmed assumption: open decision 2] maps a real circular reference (CYCLE) to #CALC!", async () => {
    const result = await loadBuilt({
      S: [
        { address: "A1", formula: "A2+1", result: 0 },
        { address: "A2", formula: "A1+1", result: 0 },
      ],
    });
    for (const key of ["S!A1", "S!A2"]) {
      expect(entry(result, key).engineValue, key).toEqual({ kind: "error", code: "#CALC!" });
      expect(entry(result, key).label, key).toBe("Divergent");
    }
  });

  it("normalizes -0 from the engine to 0", () => {
    expect(Object.is(toScalar(-0), 0)).toBe(true);
  });
});
