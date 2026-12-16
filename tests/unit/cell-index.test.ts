/**
 * The shared cell index answers exactly what a plain scan of the model
 * answers, including after an edit appended a cell out of row order.
 */
import * as fc from "fast-check";
import { describe, expect, it } from "vitest";
import { cellIndexOf } from "../../src/core/cell-index";
import type { CellKey, WorkbookCell, WorkbookModel } from "../../src/core/contracts";

const letters = (col: number): string => (col > 26 ? letters(Math.floor((col - 1) / 26)) + letters(((col - 1) % 26) + 1) : String.fromCharCode(64 + col));

function cell(sheet: string, row: number, col: number, formula?: string): WorkbookCell {
  return { ref: { sheet, address: `${letters(col)}${row}`, row, col }, cached: row * 1_000 + col, ...(formula === undefined ? {} : { formula, formulaKind: "single" }) };
}

function model(...sheets: [string, WorkbookCell[]][]): Pick<WorkbookModel, "sheets"> {
  return { sheets: sheets.map(([name, cells], i) => ({ name, cells, index: i, rowCount: 100, columnCount: 100, merges: [] })) };
}

const keyOf = (c: WorkbookCell): CellKey =>`${c.ref.sheet}!${c.ref.address}`;

describe("cell index", () => {
  it("numbers cells in workbook order and finds each by key, position and reference", () => {
    const a = [cell("A", 1, 1), cell("A", 1, 3), cell("A", 2, 1, "A1*2")];
    const b = [cell("B", 5, 28)];
    const index = cellIndexOf(model(["A", a], ["B", b]));
    expect(index.size).toBe(4);
    [...a, ...b].forEach((c, id) => {
      expect(index.cellOf(id)).toBe(c);
      expect(index.idOf(keyOf(c))).toBe(id);
      expect(index.idOfCell(c)).toBe(id);
      expect(index.keyOf(id)).toBe(keyOf(c));
    });
    expect(index.get("B!AB5")).toBe(b[0]);
    expect(index.get("A!B1")).toBeUndefined();
    expect(index.get("Missing!A1")).toBeUndefined();
    expect(index.has("A!A2")).toBe(true);
    expect([...index.keys()]).toEqual(["A!A1", "A!C1", "A!A2", "B!AB5"]);
    expect([...index.formulas()].map(([key]) => key)).toEqual(["A!A2"]);
  });

  it("finds a patched copy of a cell by its address", () => {
    const original = cell("A", 2, 2, "A1");
    const index = cellIndexOf(model(["A", [cell("A", 1, 1), original]]));
    expect(index.idOfCell({ ...original, formula: "A1+1" })).toBe(1);
  });

  it("keeps a sheet whose name holds an exclamation mark or a quote apart", () => {
    const index = cellIndexOf(model(["A!B", [cell("A!B", 1, 1)]], ["It's", [cell("It's", 2, 2)]]));
    expect(index.idOf("A!B!A1")).toBe(0);
    expect(index.idOf("It's!B2")).toBe(1);
  });

  it("is built once per model", () => {
    const m = model(["A", [cell("A", 1, 1)]]);
    expect(cellIndexOf(m)).toBe(cellIndexOf(m));
    expect(cellIndexOf({ ...m, sheets: [...m.sheets] })).not.toBe(cellIndexOf(m));
  });

  it("lets the last of two cells at one address win, as a key map does", () => {
    const first = cell("A", 1, 1);
    const last = { ...first, cached: 99 };
    const index = cellIndexOf(model(["A", [first, cell("A", 1, 2), last]]));
    expect(index.get("A!A1")?.cached).toBe(99);
  });

  it("agrees with a plain scan for any cells, in any stored order", () => {
    const place = fc.record({ row: fc.integer({ min: 1, max: 12 }), col: fc.integer({ min: 1, max: 30 }) });
    const unique = fc.uniqueArray(place, { selector: (p) => `${p.row}:${p.col}`, maxLength: 60 });
    fc.assert(
      fc.property(unique, fc.nat(13), fc.nat(13), fc.nat(31), fc.nat(31), (places, r1, r2, c1, c2) => {
        const cells = places.map((p) => cell("S", p.row, p.col));
        const index = cellIndexOf(model(["S", cells]));
        const [top, bottom] = r1 <= r2 ? [r1, r2] : [r2, r1];
        const [left, right] = c1 <= c2 ? [c1, c2] : [c2, c1];
        const wanted = cells
          .filter((c) => c.ref.row - 1 >= top && c.ref.row - 1 <= bottom && c.ref.col - 1 >= left && c.ref.col - 1 <= right)
          .sort((a, b) => a.ref.row - b.ref.row || a.ref.col - b.ref.col)
          .map(keyOf);
        const found = [...index.inRange(0, top, left, bottom, right)].sort((a, b) => index.compare(a, b)).map((id) => index.keyOf(id));
        expect(found).toEqual(wanted);
        for (const c of cells) expect(index.get(keyOf(c))).toBe(c);
      }),
      { numRuns: 300 },
    );
  });
});
