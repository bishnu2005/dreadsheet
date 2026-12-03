import { readFile } from "node:fs/promises";
import path from "node:path";
import * as ExcelJS from "exceljs";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { CONTRACTS_VERSION, UPLOAD_LIMITS } from "../../src/core/contracts";
import { sha256Hex } from "../../src/core/sha256";
import {
  type ExcelCellLike,
  isLoadError,
  type LoadError,
  type LoadResult,
  loadWorkbook,
  readCell,
} from "../../src/core/workbook-adapter";

const FIXTURES_DIR = path.resolve(process.cwd(), "fixtures");
const SLOW = 120_000;

async function fixtureBytes(fileName: string): Promise<Uint8Array> {
  return new Uint8Array(await readFile(path.join(FIXTURES_DIR, fileName)));
}

function expectLoaded(result: LoadResult | LoadError): LoadResult {
  if (isLoadError(result)) throw new Error(`unexpected ${result.code}: ${result.message}`);
  return result;
}

function expectError(result: LoadResult | LoadError): LoadError {
  if (!isLoadError(result)) throw new Error("expected a LoadError");
  return result;
}

/** Workbook with `sheetCount` sheets and exactly `cellCount` numeric cells spread over them. */
async function workbookBytes(sheetCount: number, cellCount: number): Promise<Uint8Array> {
  const workbook = new ExcelJS.Workbook();
  const sheets = Array.from({ length: sheetCount }, (_, i) => workbook.addWorksheet(`S${i + 1}`));
  for (let i = 0; i < cellCount; i++) {
    const sheet = sheets[i % sheetCount];
    const slot = Math.floor(i / sheetCount);
    sheet.getCell(Math.floor(slot / 50) + 1, (slot % 50) + 1).value = 1;
  }
  return new Uint8Array(await workbook.xlsx.writeBuffer());
}

/** Adds an uncompressed padding part so the package is exactly `target` bytes. */
async function padTo(bytes: Uint8Array, target: number): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  const generate = (size: number) => {
    zip.file("customXml/padding.bin", new Uint8Array(size), { compression: "STORE" });
    return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
  };
  const base = await generate(0);
  const padded = await generate(target - base.byteLength);
  expect(padded.byteLength).toBe(target);
  return padded;
}

async function withParts(bytes: Uint8Array, parts: Record<string, string>): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  for (const [name, content] of Object.entries(parts)) zip.file(name, content);
  return zip.generateAsync({ type: "uint8array" });
}

describe("upload limits", () => {
  const { maxBytes, maxSheets, maxNonEmptyCells } = UPLOAD_LIMITS;

  it("returns FILE_TOO_LARGE one byte over the limit, before ExcelJS sees the bytes", async () => {
    const error = expectError(await loadWorkbook(new Uint8Array(maxBytes + 1), "big.xlsx"));
    expect(error.code).toBe("FILE_TOO_LARGE");
  });

  it("passes the byte check exactly at the limit (then fails to parse zeros)", async () => {
    const error = expectError(await loadWorkbook(new Uint8Array(maxBytes), "zeros.xlsx"));
    expect(error.code).toBe("PARSE_FAILED");
  });

  it(
    "accepts a workbook exactly at every limit",
    async () => {
      const bytes = await padTo(await workbookBytes(maxSheets, maxNonEmptyCells), maxBytes);
      const result = expectLoaded(await loadWorkbook(bytes, "limits.xlsx"));
      expect(result.model.byteLength).toBe(maxBytes);
      expect(result.model.sheets).toHaveLength(maxSheets);
      expect(result.model.nonEmptyCellCount).toBe(maxNonEmptyCells);
    },
    SLOW,
  );

  it(
    "returns TOO_MANY_SHEETS when only the sheet count is over and the others are at their limits",
    async () => {
      const bytes = await padTo(await workbookBytes(maxSheets + 1, maxNonEmptyCells), maxBytes);
      expect(expectError(await loadWorkbook(bytes, "sheets.xlsx")).code).toBe("TOO_MANY_SHEETS");
    },
    SLOW,
  );

  it(
    "returns TOO_MANY_CELLS when only the cell count is over and the others are at their limits",
    async () => {
      const bytes = await padTo(await workbookBytes(maxSheets, maxNonEmptyCells + 1), maxBytes);
      expect(expectError(await loadWorkbook(bytes, "cells.xlsx")).code).toBe("TOO_MANY_CELLS");
    },
    SLOW,
  );

  it(
    "[unconfirmed assumption: sheets before cells] returns TOO_MANY_SHEETS when sheets and cells are both over",
    async () => {
      const bytes = await workbookBytes(maxSheets + 1, maxNonEmptyCells + 1);
      expect(expectError(await loadWorkbook(bytes, "both.xlsx")).code).toBe("TOO_MANY_SHEETS");
    },
    SLOW,
  );

  it("returns PARSE_FAILED with the ExcelJS message for non-xlsx bytes", async () => {
    const bytes = new TextEncoder().encode("this is not a zip package");
    const error = expectError(await loadWorkbook(bytes, "text.xlsx"));
    expect(error.code).toBe("PARSE_FAILED");
    expect(error.message.length).toBeGreaterThan(0);
  });
});

describe("defensive parsing", () => {
  it("builds the WorkbookModel fields", async () => {
    const bytes = await fixtureBytes("loan-irr.xlsx");
    const { model } = expectLoaded(await loadWorkbook(bytes, "loan-irr.xlsx"));
    expect(model.contractsVersion).toBe(CONTRACTS_VERSION);
    expect(model.fileName).toBe("loan-irr.xlsx");
    expect(model.byteLength).toBe(bytes.byteLength);
    expect(model.sha256).toBe(await sha256Hex(bytes));
    expect(model.sheets.map((s) => [s.name, s.index])).toEqual([
      ["Loan", 0],
      ["Cashflows", 1],
    ]);
    expect(model.namedRanges.map((n) => n.name)).toEqual([
      "Principal",
      "AnnualRate",
      "TermMonths",
      "Payment",
      "DiscountRate",
    ]);
    expect(model.formulaCount).toBe(4);
    expect(model.nonEmptyCellCount).toBe(30);
    const payment = model.sheets[0].cells.find((c) => c.ref.address === "B4");
    expect(payment).toMatchObject({
      ref: { sheet: "Loan", address: "B4", row: 4, col: 2 },
      formula: "PMT(AnnualRate/12,TermMonths,-Principal)",
      formulaKind: "single",
    });
    expect(model.warnings).toEqual([]);
  });

  it("translates shared-formula children from the master", async () => {
    const { model } = expectLoaded(await loadWorkbook(await fixtureBytes("ugly-edge-cases.xlsx"), "ugly.xlsx"));
    const cells = model.sheets[0].cells.filter((c) => c.ref.col === 3 && c.formula !== undefined);
    expect(cells.map((c) => [c.ref.address, c.formula, c.formulaKind, c.sharedMaster, c.cached])).toEqual([
      ["C3", "B3*2", "sharedMaster", undefined, 20],
      ["C4", "B4*2", "sharedChild", "C3", 41],
      ["C5", "B5*2", "sharedChild", "C3", 60],
      ["C6", "B6*2", "sharedChild", "C3", 80],
    ]);
    for (const cell of model.sheets.flatMap((s) => s.cells)) {
      if (cell.formula !== undefined) expect(cell.formula.startsWith("=")).toBe(false);
    }
  });

  it("normalizes cached values and leaves no-cache formulas undefined", async () => {
    const { model } = expectLoaded(await loadWorkbook(await fixtureBytes("ugly-edge-cases.xlsx"), "ugly.xlsx"));
    const byAddress = new Map(model.sheets[0].cells.map((c) => [c.ref.address, c]));
    expect(byAddress.get("D3")?.cached).toEqual({ kind: "error", code: "#DIV/0!" });
    expect(byAddress.get("D4")?.cached).toBe(true);
    expect(byAddress.get("D10")?.cached).toBeUndefined();
    expect(byAddress.get("A1")?.cached).toBe("  Padded Label  ");
    // Merged-range slave B15 holds no value in the file.
    expect(byAddress.has("B15")).toBe(false);
  });

  it("records readError and CELL_READ_FAILED for a cell whose getter throws", () => {
    const throwing: ExcelCellLike = {
      address: "B7",
      row: 7,
      col: 2,
      type: ExcelJS.ValueType.Formula,
      get value(): unknown {
        throw new Error("corrupt cell");
      },
      formula: "A1",
      result: 1,
    };
    const read = readCell(throwing, "Data");
    expect(read.cell).toEqual({
      ref: { sheet: "Data", address: "B7", row: 7, col: 2 },
      cached: undefined,
      readError: "corrupt cell",
    });
    expect(read.nonEmpty).toBe(true);
    expect(read.warning?.code).toBe("CELL_READ_FAILED");
    expect(read.warning?.message).toContain("Data!B7");
  });

  it("continues past a broken shared-formula child and leaves it out of the ledger", async () => {
    const zip = await JSZip.loadAsync(await fixtureBytes("ugly-edge-cases.xlsx"));
    const sheetXml = await zip.file("xl/worksheets/sheet1.xml")?.async("string");
    if (sheetXml === undefined) throw new Error("sheet1.xml missing");
    const broken = sheetXml.replace(/(<c r="C4"[^>]*>)<f [^>]*\/>/, '$1<f t="shared" si="9"/>');
    expect(broken).not.toBe(sheetXml);
    zip.file("xl/worksheets/sheet1.xml", broken);
    const bytes = await zip.generateAsync({ type: "uint8array" });

    const { model, ledger } = expectLoaded(await loadWorkbook(bytes, "broken.xlsx"));
    const c4 = model.sheets[0].cells.find((c) => c.ref.address === "C4");
    expect(c4?.readError).toBeDefined();
    expect(model.warnings.filter((w) => w.code === "CELL_READ_FAILED").map((w) => w.cell?.address)).toEqual(["C4"]);
    expect(ledger.some((e) => e.ref.address === "C4")).toBe(false);
    expect(ledger.find((e) => e.ref.address === "C5")?.label).toBe("Verified");
  });

  it("adds DATE_1904, VBA_PRESENT, and PIVOT_PRESENT warnings", async () => {
    const workbook = new ExcelJS.Workbook();
    workbook.properties.date1904 = true;
    workbook.addWorksheet("S").getCell("A1").value = 1;
    const plain = new Uint8Array(await workbook.xlsx.writeBuffer());
    const bytes = await withParts(plain, {
      "xl/vbaProject.bin": "fake",
      "xl/pivotTables/pivotTable1.xml": "<pivotTableDefinition/>",
    });
    const { model } = expectLoaded(await loadWorkbook(bytes, "macro.xlsx"));
    expect(model.warnings.map((w) => w.code)).toEqual(["DATE_1904", "VBA_PRESENT", "PIVOT_PRESENT"]);
  });

  it("leaves the input ArrayBuffer and Uint8Array byte-for-byte unchanged", async () => {
    const original = await fixtureBytes("ugly-edge-cases.xlsx");
    const view = original.slice();
    const buffer = original.slice().buffer;
    const before = await sha256Hex(original);

    expectLoaded(await loadWorkbook(view, "ugly.xlsx"));
    expectLoaded(await loadWorkbook(buffer, "ugly.xlsx"));

    expect(view).toEqual(original);
    expect(new Uint8Array(buffer)).toEqual(original);
    expect(await sha256Hex(buffer)).toBe(before);
  });
});
