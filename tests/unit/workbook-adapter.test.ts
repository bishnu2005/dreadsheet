import { readFile } from "node:fs/promises";
import path from "node:path";
import * as ExcelJS from "exceljs";
import JSZip from "jszip";
import { describe, expect, it, vi } from "vitest";
import { CONTRACTS_VERSION, MAX_CELLS, MAX_FILE_BYTES, MAX_SHEETS, UPLOAD_LIMITS } from "../../src/core/contracts";
import { sha256Hex } from "../../src/core/sha256";
import {
  type ExcelCellLike,
  isLoadError,
  type LoadError,
  type LoadResult,
  loadWorkbook,
  readCell,
} from "../../src/core/workbook-adapter";
import { LOAD_MESSAGES } from "../../src/core/workbook-signature";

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

const builtWorkbooks = new Map<string, Promise<Uint8Array>>();

/**
 * Workbook with `sheetCount` sheets and exactly `cellCount` numeric cells spread over them.
 * Memoized per shape: at the limits each one holds 500,000 cells. Callers get a fresh copy.
 */
async function workbookBytes(sheetCount: number, cellCount: number): Promise<Uint8Array> {
  const id = `${sheetCount}x${cellCount}`;
  let built = builtWorkbooks.get(id);
  if (built === undefined) {
    built = (async () => {
      const workbook = new ExcelJS.Workbook();
      const sheets = Array.from({ length: sheetCount }, (_, i) => workbook.addWorksheet(`S${i + 1}`));
      for (let i = 0; i < cellCount; i++) {
        const sheet = sheets[i % sheetCount];
        const slot = Math.floor(i / sheetCount);
        sheet.getCell(Math.floor(slot / 50) + 1, (slot % 50) + 1).value = 1;
      }
      return new Uint8Array(await workbook.xlsx.writeBuffer());
    })();
    builtWorkbooks.set(id, built);
  }
  return (await built).slice();
}

/**
 * One sheet with exactly `count` non-empty cells: a formula (A1), a
 * whitespace-only string (A2), and `count - 2` numbers.
 */
async function mixedCellBytes(count: number): Promise<Uint8Array> {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Mixed");
  sheet.getCell("A1").value = { formula: "1+1", result: 2 };
  sheet.getCell("A2").value = "   ";
  for (let i = 0; i < count - 2; i++) sheet.getCell(Math.floor(i / 50) + 3, (i % 50) + 1).value = 1;
  return new Uint8Array(await workbook.xlsx.writeBuffer());
}

/** Spy (calling through) on ExcelJS's `Xlsx.prototype.load`, the adapter's parse entry point. */
function spyOnXlsxLoad() {
  const prototype = Object.getPrototypeOf(new ExcelJS.Workbook().xlsx) as ExcelJS.Xlsx;
  return vi.spyOn(prototype, "load");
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
  const maxBytes = MAX_FILE_BYTES;
  const maxSheets = MAX_SHEETS;
  const maxNonEmptyCells = MAX_CELLS;

  it("exports the limits once: 50 MB, 50 sheets, 500,000 cells, with UPLOAD_LIMITS derived from them", () => {
    expect(MAX_FILE_BYTES).toBe(50 * 1024 * 1024);
    expect(MAX_SHEETS).toBe(50);
    expect(MAX_CELLS).toBe(500_000);
    expect(UPLOAD_LIMITS).toEqual({ maxBytes: MAX_FILE_BYTES, maxSheets: MAX_SHEETS, maxNonEmptyCells: MAX_CELLS });
  });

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
    "returns FILE_TOO_LARGE without invoking ExcelJS when only the byte length is over and the others are at their limits",
    async () => {
      const bytes = await padTo(await workbookBytes(maxSheets, maxNonEmptyCells), maxBytes + 1);
      const load = spyOnXlsxLoad();
      try {
        expect(expectError(await loadWorkbook(bytes, "bytes.xlsx")).code).toBe("FILE_TOO_LARGE");
        expect(load).not.toHaveBeenCalled();
        // The spy observes the adapter's ExcelJS: a workbook within limits goes through it.
        expectLoaded(await loadWorkbook(await fixtureBytes("loan-irr.xlsx"), "loan-irr.xlsx"));
        expect(load).toHaveBeenCalledTimes(1);
      } finally {
        load.mockRestore();
      }
    },
    SLOW,
  );

  it(
    "counts formula cells and whitespace-only strings as non-empty toward TOO_MANY_CELLS",
    async () => {
      const { model } = expectLoaded(await loadWorkbook(await mixedCellBytes(maxNonEmptyCells), "mixed.xlsx"));
      expect(model.nonEmptyCellCount).toBe(maxNonEmptyCells);
      expect(model.formulaCount).toBe(1);
      expect(model.sheets[0].cells.find((c) => c.ref.address === "A2")?.cached).toBe("   ");

      // MAX_CELLS - 1 numbers + 1 formula + 1 whitespace string: over only if both special cells count.
      const over = expectError(await loadWorkbook(await mixedCellBytes(maxNonEmptyCells + 1), "mixed.xlsx"));
      expect(over.code).toBe("TOO_MANY_CELLS");
    },
    SLOW,
  );

  it(
    "rejects TOO_MANY_CELLS and TOO_MANY_SHEETS from the package census, before ExcelJS parses a sheet",
    async () => {
      const cells = await workbookBytes(maxSheets, maxNonEmptyCells + 1);
      const sheets = await workbookBytes(maxSheets + 1, maxSheets + 1);
      const load = spyOnXlsxLoad();
      try {
        const tooManyCells = expectError(await loadWorkbook(cells, "cells.xlsx"));
        expect(tooManyCells.code).toBe("TOO_MANY_CELLS");
        expect(tooManyCells.message).toBe("cells.xlsx has more than 500,000 non-empty cells (500,001 counted before stopping); the limit is 500,000.");
        const tooManySheets = expectError(await loadWorkbook(sheets, "sheets.xlsx"));
        expect(tooManySheets.code).toBe("TOO_MANY_SHEETS");
        expect(tooManySheets.message).toBe("sheets.xlsx has 51 worksheets; the limit is 50.");
        expect(load).not.toHaveBeenCalled();
      } finally {
        load.mockRestore();
      }
    },
    SLOW,
  );

  it("names the limit in the FILE_TOO_LARGE message", async () => {
    const error = expectError(await loadWorkbook(new Uint8Array(maxBytes + 1), "big.xlsx"));
    expect(error.message).toBe("big.xlsx is 52,428,801 bytes (50.0 MB); the limit is 52,428,800 bytes (50 MB).");
  });

  it(
    "[unconfirmed assumption: sheets before cells] returns TOO_MANY_SHEETS when sheets and cells are both over",
    async () => {
      const bytes = await workbookBytes(maxSheets + 1, maxNonEmptyCells + 1);
      expect(expectError(await loadWorkbook(bytes, "both.xlsx")).code).toBe("TOO_MANY_SHEETS");
    },
    SLOW,
  );

  it("returns PARSE_FAILED with a plain message for non-xlsx bytes", async () => {
    // A plain message, never the zip library's own text (see hostile-files.test.ts).
    const text = expectError(await loadWorkbook(new TextEncoder().encode("this is not a zip package"), "text.xlsx"));
    expect(text).toEqual({ code: "PARSE_FAILED", message: LOAD_MESSAGES.text });
    const binary = expectError(await loadWorkbook(Uint8Array.from([0x00, 0x01, 0xff, 0x7f, 0x00, 0x13]), "blob.xlsx"));
    expect(binary).toEqual({ code: "PARSE_FAILED", message: "This file is not a valid .xlsx workbook." });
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

  it("shifts shared-formula children by row and column offset and keeps absolute references", async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Grid");
    sheet.getCell("A1").value = 2;
    sheet.getCell("B1").value = 3;
    sheet.getCell("A2").value = 5;
    sheet.getCell("A3").value = 7;
    sheet.fillFormula("B2:C3", "A2*$A$1+A$1", [
      [12, 27],
      [16, 35],
    ]);
    const bytes = new Uint8Array(await workbook.xlsx.writeBuffer());

    const { model } = expectLoaded(await loadWorkbook(bytes, "grid.xlsx"));
    const formulas = model.sheets[0].cells.filter((c) => c.formula !== undefined);
    expect(formulas.map((c) => [c.ref.address, c.formula, c.formulaKind, c.sharedMaster])).toEqual([
      ["B2", "A2*$A$1+A$1", "sharedMaster", undefined],
      ["C2", "B2*$A$1+B$1", "sharedChild", "B2"],
      ["B3", "A3*$A$1+A$1", "sharedChild", "B2"],
      ["C3", "B3*$A$1+B$1", "sharedChild", "B2"],
    ]);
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

  it.each(["formula", "result", "numFmt"] as const)(
    "records readError and CELL_READ_FAILED when the %s getter throws",
    (property) => {
      const cell: ExcelCellLike = {
        address: "C9",
        row: 9,
        col: 3,
        type: ExcelJS.ValueType.Formula,
        value: { formula: "A1", result: 1 },
        formula: "A1",
        result: 1,
        numFmt: "0.00",
      };
      const throwing = Object.defineProperty({ ...cell }, property, {
        get(): unknown {
          throw new Error(`bad ${property}`);
        },
      });
      const ref = { sheet: "Data", address: "C9", row: 9, col: 3 };
      const read = readCell(throwing, "Data");
      expect(read.cell).toEqual({ ref, cached: undefined, readError: `bad ${property}` });
      expect(read.nonEmpty).toBe(true);
      expect(read.warning).toEqual({
        code: "CELL_READ_FAILED",
        message: `Could not read cell Data!C9: bad ${property}`,
        cell: ref,
      });
    },
  );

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
    // 1.6.0 (P0-1): the macros and the pivot table are also listed as parts a download will not include.
    expect(model.warnings.map((w) => w.code)).toEqual(["DATE_1904", "VBA_PRESENT", "PIVOT_PRESENT", "EXPORT_OMITS_PARTS"]);
    expect(model.omittedParts?.map((part) => [part.kind, part.count])).toEqual([
      ["pivotTable", 1],
      ["vbaProject", 1],
    ]);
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
