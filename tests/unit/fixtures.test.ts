import { readFile } from "node:fs/promises";
import path from "node:path";
import * as ExcelJS from "exceljs";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { UPLOAD_LIMITS } from "../../src/core/contracts";
import { FIXTURE_SPECS } from "../../tools/fixtures-spec";

const FIXTURES_DIR = path.resolve(process.cwd(), "fixtures");

async function loadFixture(fileName: string): Promise<{ bytes: Buffer; workbook: ExcelJS.Workbook }> {
  const bytes = await readFile(path.join(FIXTURES_DIR, fileName));
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes as unknown as ArrayBuffer);
  return { bytes, workbook };
}

describe.each(FIXTURE_SPECS.map((spec) => [spec.fileName, spec] as const))("fixture %s", (_name, spec) => {
  it("stays within upload limits", async () => {
    const { bytes, workbook } = await loadFixture(spec.fileName);
    let nonEmpty = 0;
    workbook.eachSheet((sheet) => sheet.eachRow((row) => row.eachCell(() => void nonEmpty++)));
    expect(bytes.byteLength).toBeLessThanOrEqual(UPLOAD_LIMITS.maxBytes);
    expect(workbook.worksheets.length).toBeLessThanOrEqual(UPLOAD_LIMITS.maxSheets);
    expect(nonEmpty).toBeLessThanOrEqual(UPLOAD_LIMITS.maxNonEmptyCells);
  });

  it("requests full recalculation on load", async () => {
    // ExcelJS does not read calcPr back, so inspect workbook.xml directly.
    const { bytes } = await loadFixture(spec.fileName);
    const zip = await JSZip.loadAsync(bytes);
    const workbookXml = await zip.file("xl/workbook.xml")?.async("string");
    expect(workbookXml).toMatch(/<calcPr\b[^>]*\bfullCalcOnLoad="1"/);
  });

  it("stores formulas without a leading '=' and with the specified cached results", async () => {
    const { workbook } = await loadFixture(spec.fileName);
    for (const sheetSpec of spec.sheets) {
      const sheet = workbook.getWorksheet(sheetSpec.name);
      expect(sheet, `sheet ${sheetSpec.name}`).toBeDefined();
      for (const cell of sheetSpec.cells.filter((c) => c.formula !== undefined)) {
        const read = sheet!.getCell(cell.address);
        expect(read.formula, `${sheetSpec.name}!${cell.address}`).toBe(cell.formula);
        expect(read.formula.startsWith("=")).toBe(false);
        if (cell.result === undefined) {
          expect(read.result ?? undefined, `${sheetSpec.name}!${cell.address} has no oracle`).toBeUndefined();
        } else {
          expect(read.result, `${sheetSpec.name}!${cell.address}`).toEqual(cell.result);
        }
      }
    }
  });

  it("keeps every defined name", async () => {
    const { workbook } = await loadFixture(spec.fileName);
    const names = workbook.definedNames.model.map((n) => n.name).sort();
    expect(names).toEqual(spec.definedNames.map((n) => n.name).sort());
  });
});

describe("ugly-edge-cases.xlsx", () => {
  it("contains an INDIRECT call and a shared formula block", async () => {
    const { workbook } = await loadFixture("ugly-edge-cases.xlsx");
    const edge = workbook.getWorksheet("Edge")!;
    expect(edge.getCell("D2").formula).toBe('INDIRECT("A1")');
    expect(edge.getCell("C3").formula).toBe("B3*2");
    for (const address of ["C4", "C5", "C6"]) {
      const value = edge.getCell(address).value;
      expect(value && typeof value === "object" && "sharedFormula" in value ? value.sharedFormula : null).toBe("C3");
    }
  });
});
