/**
 * Scale helpers in the core: the package census (counts before ExcelJS), the
 * per-sheet range index, and the iterative depth-first fold.
 */
import * as ExcelJS from "exceljs";
import * as fc from "fast-check";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { DEMO_SEED } from "../../src/core/contracts";
import { isLoadError, loadWorkbook } from "../../src/core/workbook-adapter";
import { countNonEmptyCells, countSheetCells, openPackage } from "../../src/core/workbook-census";
import { SheetGrid } from "../../src/core/workbook-grid";
import { foldDepthFirst } from "../../src/core/workbook-walk";

function sheetXml(cells: string, merges = ""): string {
  return `<?xml version="1.0"?><worksheet><dimension ref="A1:C3"/><cols><col min="1" max="2"/></cols><sheetData>${cells}</sheetData>${merges}</worksheet>`;
}

describe("Workbook_Census countSheetCells", () => {
  it("counts formulas, inline strings, and non-empty values, not styled empty cells", () => {
    const xml = sheetXml(
      '<row r="1"><c r="A1" s="1"/><c r="B1"><v>1</v></c><c r="C1" t="s"><v>0</v></c></row>' +
        '<row r="2"><c r="A2"><f>B1*2</f><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>4</v></c><c r="C2"><f>1/0</f></c></row>' +
        '<row r="3"><c r="A3" t="inlineStr"><is><t>note</t></is></c><c r="B3" s="2"></c><c r="C3"><v></v></c></row>',
    );
    expect(countSheetCells(xml)).toBe(6);
  });

  it("skips cells inside a merged range except its top-left cell", () => {
    const xml = sheetXml(
      '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row><row r="2"><c r="A2"><v>3</v></c><c r="B2"><v>4</v></c><c r="C2"><v>5</v></c></row>',
      '<mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells>',
    );
    expect(countSheetCells(xml)).toBe(2); // A1 (top-left) and C2
  });

  it("reads single-quoted merge and cell addresses the same as double-quoted ones (P2-9)", () => {
    const cells = "<row r='1'><c r='A1'><v>1</v></c><c r = 'B1'><v>2</v></c></row><row r='2'><c r='A2'><v>3</v></c><c r=\"B2\"><v>4</v></c><c r='C2'><v>5</v></c></row>";
    expect(countSheetCells(sheetXml(cells, "<mergeCells count='1'><mergeCell ref='A1:B2'/></mergeCells>"))).toBe(2);
    expect(countSheetCells(sheetXml(cells, '<mergeCells count="1"><mergeCell ref = "A1:B2"/></mergeCells>'))).toBe(2);
    // Mismatched quotes are not an address: the cell is counted as a value, never placed in a merge.
    // (Read as A2, it would sit inside A1:A2 and not count.)
    expect(countSheetCells(sheetXml("<row r='1'><c r='A1'><v>1</v></c></row><row r='2'><c r='A2\"><v>2</v></c></row>", "<mergeCells><mergeCell ref='A1:A2'/></mergeCells>"))).toBe(2);
  });

  it("ignores elements whose name only starts with c, and returns 0 without sheetData", () => {
    expect(countSheetCells(sheetXml('<row r="1"><col/><cell><v>9</v></cell><c r="A1"><v>1</v></c></row>'))).toBe(1);
    expect(countSheetCells("<worksheet/>")).toBe(0);
  });

  it("lists worksheet parts the way ExcelJS does and skips chart sheets", async () => {
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet("One").getCell("A1").value = 1;
    workbook.addWorksheet("Two").getCell("B2").value = { formula: "One!A1+1", result: 2 };
    const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
    // Add a chart sheet entry to workbook.xml and its relationship; ExcelJS ignores chart sheets.
    const book = (await zip.file("xl/workbook.xml")?.async("string")) ?? "";
    zip.file("xl/workbook.xml", book.replace("</sheets>", '<sheet name="Chart1" sheetId="9" r:id="rId99"/></sheets>'));
    const rels = (await zip.file("xl/_rels/workbook.xml.rels")?.async("string")) ?? "";
    zip.file(
      "xl/_rels/workbook.xml.rels",
      rels.replace(
        "</Relationships>",
        '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>',
      ),
    );
    zip.file("xl/chartsheets/sheet1.xml", "<chartsheet/>");
    const bytes = await zip.generateAsync({ type: "uint8array" });

    const pkg = await openPackage(bytes);
    expect(pkg?.worksheetParts).toEqual(["xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"]);
    if (pkg === undefined) return;
    expect(await countNonEmptyCells(pkg, Infinity)).toBe(2);
    const loaded = await loadWorkbook(bytes, "chart.xlsx");
    if (isLoadError(loaded)) throw new Error(loaded.message);
    expect(loaded.model.sheets.map((sheet) => sheet.name)).toEqual(["One", "Two"]);
    loaded.hf.destroy();
  });

  it("returns undefined for bytes that are not a zip package", async () => {
    expect(await openPackage(new TextEncoder().encode("not a zip"))).toBeUndefined();
  });
});

describe("SheetGrid range index", () => {
  it("returns exactly the stored cells inside a rectangle, row-major, for any bounds", () => {
    fc.assert(
      fc.property(
        fc.uniqueArray(fc.tuple(fc.integer({ min: 0, max: 30 }), fc.integer({ min: 0, max: 12 })), {
          selector: ([row, col]) => `${row}:${col}`,
          maxLength: 80,
        }),
        fc.tuple(fc.integer({ min: -2, max: 35 }), fc.integer({ min: -2, max: 15 }), fc.integer({ min: -2, max: 35 }), fc.integer({ min: -2, max: 15 })),
        fc.boolean(),
        (cells, [ra, ca, rb, cb], openEnded) => {
          const grid = new SheetGrid<string>();
          for (const [row, col] of [...cells].reverse()) grid.set(row, col, `${row}:${col}`);
          const rowEnd = openEnded ? Infinity : rb; // `A:A` ends at row Infinity in HyperFormula
          const expected = cells
            .filter(
              ([row, col]) =>
                row >= Math.min(ra, rowEnd) && row <= Math.max(ra, rowEnd) && col >= Math.min(ca, cb) && col <= Math.max(ca, cb),
            )
            .sort((a, b) => a[0] - b[0] || a[1] - b[1])
            .map(([row, col]) => `${row}:${col}`);
          expect(grid.inRange(ra, ca, rowEnd, cb)).toEqual(expected);
          expect(grid.size).toBe(cells.length);
        },
      ),
      { seed: DEMO_SEED, numRuns: 300 },
    );
  });
});

describe("foldDepthFirst", () => {
  /** The recursion the fold replaces, with the same cycle guard. */
  function recursive(start: number, edges: readonly (readonly number[])[], memo: Map<number, number>): number {
    const known = memo.get(start);
    if (known !== undefined) return known;
    memo.set(start, 0);
    const values = edges[start].map((child) => recursive(child, edges, memo));
    const value = values.reduce((max, v) => Math.max(max, v + 1), 0);
    memo.set(start, value);
    return value;
  }

  it("gives the same values and memo as the recursion on graphs with cycles", () => {
    fc.assert(
      fc.property(
        fc.integer({ min: 1, max: 12 }).chain((n) =>
          fc.tuple(fc.constant(n), fc.array(fc.array(fc.integer({ min: 0, max: n - 1 }), { maxLength: 4 }), { minLength: n, maxLength: n })),
        ),
        ([n, edges]) => {
          const iterative = new Map<number, number>();
          const plain = new Map<number, number>();
          for (let start = 0; start < n; start++) {
            const a = foldDepthFirst(start, iterative, 0, (key) => edges[key], (_, values) => values.reduce((max, v) => Math.max(max, v + 1), 0));
            expect(a).toBe(recursive(start, edges, plain));
          }
          expect([...iterative].sort()).toEqual([...plain].sort());
        },
      ),
      { seed: DEMO_SEED, numRuns: 300 },
    );
  });

  it("walks a 200,000-node chain without overflowing the stack", () => {
    const n = 200_000;
    const memo = new Map<number, number>();
    const depth = foldDepthFirst(0, memo, 0, (key) => (key + 1 < n ? [key + 1] : []), (_, values) => (values[0] ?? -1) + 1);
    expect(depth).toBe(n - 1);
  });
});
