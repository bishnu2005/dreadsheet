/**
 * The two-file Diff MVP (src/core/workbook-diff.ts): five pairs of workbooks, each saved and read back through the
 * same reader the app uses (`readWorkbookContent`), must give exactly the expected report. Shifted copies of a
 * formula, and formulas Excel rewrote because rows, columns, or a sheet name moved, are never changes.
 */
import * as ExcelJS from "exceljs";
import { describe, expect, it } from "vitest";
import { readWorkbookContent } from "../../src/core/workbook-adapter";
import { type CellContent, diffWorkbooks, type DiffSource, reversedDiff, type WorkbookDiff } from "../../src/core/workbook-diff";
import { renameSheets } from "../../src/core/patch-family";
import { rawPackage } from "./support/raw-package";

type CellSpec = number | string | { readonly formula: string; readonly result?: number | string };

/** A workbook from sheets of `address -> content`, written by ExcelJS and read back by DreadSheet's reader. */
async function workbook(fileName: string, sheets: Readonly<Record<string, Readonly<Record<string, CellSpec>>>>, names: Readonly<Record<string, string>> = {}): Promise<DiffSource> {
  const book = new ExcelJS.Workbook();
  for (const [name, cells] of Object.entries(sheets)) {
    const sheet = book.addWorksheet(name);
    for (const [address, content] of Object.entries(cells)) sheet.getCell(address).value = typeof content === "object" ? { formula: content.formula, result: content.result ?? 0 } : content;
  }
  for (const [name, range] of Object.entries(names)) book.definedNames.add(range, name);
  return read(fileName, new Uint8Array(await book.xlsx.writeBuffer()));
}

async function read(fileName: string, bytes: Uint8Array): Promise<DiffSource> {
  const source = await readWorkbookContent(bytes, fileName);
  if ("code" in source) throw new Error(source.message);
  return source;
}

function shown(content: CellContent | undefined): string {
  if (content === undefined) return "empty";
  if (content.formula !== undefined) return `=${content.formula}`;
  const value = content.value;
  return typeof value === "object" && value !== null ? value.code : String(value);
}

/** The report as lines: sheets, then each entry, then names. */
function lines(diff: WorkbookDiff): string[] {
  const out: string[] = [];
  for (const sheet of diff.sheets) {
    const name = sheet.before === sheet.after ? (sheet.after ?? "") : `${sheet.before ?? "(none)"} -> ${sheet.after ?? "(none)"}`;
    out.push(`sheet ${name}: ${sheet.status}`);
    for (const entry of sheet.entries) {
      if (entry.type === "cell") out.push(`  ${entry.kind} ${entry.at.before} -> ${entry.at.after}: ${shown(entry.before)} -> ${shown(entry.after)}${entry.cells > 1 ? ` (${entry.cells} cells)` : ""}`);
      else if (entry.type === "rows") out.push(`  rows ${entry.side} ${entry.from}-${entry.to} (${entry.cells} cells)`);
      else out.push(`  column ${entry.side} ${entry.letters} (${entry.cells} cells)`);
    }
  }
  if (diff.tabOrder !== undefined) out.push(`tabs ${diff.tabOrder.before.join(", ")} -> ${diff.tabOrder.after.join(", ")}`);
  for (const name of diff.names) out.push(`name ${name.name}${name.sheet === undefined ? "" : ` (${name.sheet})`}: ${name.before ?? "(none)"} -> ${name.after ?? "(none)"}${name.hidden ? " hidden" : ""}`);
  return out;
}

const f = (formula: string, result: number | string = 0): CellSpec => ({ formula, result });

/** A budget: items in rows 2 to 6, each with an amount, a formula column, and totals under them. */
function budget(items: readonly [string, number][]): Record<string, CellSpec> {
  const cells: Record<string, CellSpec> = { A1: "Item", B1: "Amount", C1: "With tax" };
  items.forEach(([label, amount], i) => {
    const row = i + 2;
    cells[`A${row}`] = label;
    cells[`B${row}`] = amount;
    cells[`C${row}`] = f(`B${row}*1.2`, amount * 1.2);
  });
  const total = items.length + 2;
  const sum = items.reduce((acc, [, amount]) => acc + amount, 0);
  cells[`A${total}`] = "Total";
  cells[`B${total}`] = f(`SUM(B2:B${total - 1})`, sum);
  cells[`C${total}`] = f(`SUM(C2:C${total - 1})`, sum * 1.2);
  return cells;
}

const ITEMS: [string, number][] = [
  ["Rent", 1000],
  ["Payroll", 5000],
  ["Travel", 300],
  ["Software", 200],
  ["Training", 150],
];

describe("diff pair 1: rows inserted in the middle", () => {
  it("reports two added rows and the totals' new results, and no formula as changed", async () => {
    const withTwo: [string, number][] = [...ITEMS.slice(0, 2), ["Legal", 400], ["Insurance", 250], ...ITEMS.slice(2)];
    const before = await workbook("budget-v1.xlsx", { Budget: budget(ITEMS), Summary: { A1: "Total", B1: f("Budget!B7", 6650), B2: f("Budget!C7*0.5", 3990) } }, { Total: "Budget!$B$7" });
    const after = await workbook("budget-v2.xlsx", { Budget: budget(withTwo), Summary: { A1: "Total", B1: f("Budget!B9", 7300), B2: f("Budget!C9*0.5", 4380) } }, { Total: "Budget!$B$9" });
    const diff = diffWorkbooks(before, after);
    expect(lines(diff)).toEqual([
      "sheet Budget: changed",
      "  rows added 4-5 (6 cells)",
      "  result B7 -> B9: =SUM(B2:B6) -> =SUM(B2:B8)",
      "  result C7 -> C9: =SUM(C2:C6) -> =SUM(C2:C8)",
      "sheet Summary: changed",
      "  result B1 -> B1: =Budget!B7 -> =Budget!B9",
      "  result B2 -> B2: =Budget!C7*0.5 -> =Budget!C9*0.5",
    ]);
    expect(diff.sheets[0].counts).toMatchObject({ rowsAdded: 2, formulas: 0, values: 0, results: 2 });
    expect(diff.same).toBe(false);
  });

  it("finds nothing between a workbook and itself", async () => {
    const one = await workbook("a.xlsx", { Budget: budget(ITEMS) }, { Total: "Budget!$B$7" });
    const diff = diffWorkbooks(one, one);
    expect(lines(diff)).toEqual(["sheet Budget: same"]);
    expect(diff.same).toBe(true);
  });
});

describe("diff pair 2: values and formulas", () => {
  it("reports each changed constant, and one entry for a formula changed the same way down a column", async () => {
    const base = budget(ITEMS);
    const before = await workbook("v1.xlsx", { Budget: { ...base, D1: "Fee", ...Object.fromEntries([2, 3, 4, 5, 6].map((r) => [`D${r}`, f(`B${r}*0.1`)])), E3: "check" } });
    const after = await workbook("v2.xlsx", {
      Budget: {
        ...base,
        B3: 5200,
        C5: f("B5*1.25", 250),
        D1: "Fee",
        ...Object.fromEntries([2, 3, 4, 5, 6].map((r) => [`D${r}`, f(`B${r}*0.15`)])),
        E2: "new note",
      },
    });
    expect(lines(diffWorkbooks(before, after))).toEqual([
      "sheet Budget: changed",
      "  formula D2:D6 -> D2:D6: =B2*0.1 -> =B2*0.15 (5 cells)",
      "  value E2 -> E2: empty -> new note",
      "  value B3 -> B3: 5000 -> 5200",
      "  value E3 -> E3: check -> empty",
      "  formula C5 -> C5: =B5*1.2 -> =B5*1.25",
    ]);
  });
});

describe("diff pair 3: sheets renamed, added, and removed", () => {
  it("follows a renamed sheet into the formulas that name it", async () => {
    const before = await workbook("v1.xlsx", {
      Inputs: { A1: "Rate", B1: 0.05, A2: "Base", B2: 1000 },
      Model: { A1: "Interest", B1: f("Inputs!B1*Inputs!B2", 50), A2: "Doubled", B2: f("B1*2", 100) },
      Scratch: { A1: "tmp" },
    });
    const after = await workbook("v2.xlsx", {
      Assumptions: { A1: "Rate", B1: 0.05, A2: "Base", B2: 1000 },
      Model: { A1: "Interest", B1: f("Assumptions!B1*Assumptions!B2", 50), A2: "Doubled", B2: f("B1*2", 100) },
      Notes: { A1: "Read me" },
    });
    expect(lines(diffWorkbooks(before, after))).toEqual([
      "sheet Inputs -> Assumptions: same",
      "sheet Model: same",
      "sheet (none) -> Notes: added",
      "sheet Scratch -> (none): removed",
    ]);
  });
});

describe("tab order", () => {
  const inputs = { A1: "Rate", B1: 0.05 };
  const model = { A1: "Interest", B1: f("Inputs!B1*1000", 50) };
  const notes = { A1: "Read me", A2: "Version 3" };

  it("reports sheets that only changed places, and reads the same the other way round", async () => {
    const before = await workbook("v1.xlsx", { Inputs: inputs, Model: model, Notes: notes });
    const after = await workbook("v2.xlsx", { Notes: notes, Inputs: inputs, Model: model });
    const diff = diffWorkbooks(before, after);
    expect(lines(diff)).toEqual(["sheet Notes: same", "sheet Inputs: same", "sheet Model: same", "tabs Inputs, Model, Notes -> Notes, Inputs, Model"]);
    expect(diff.same).toBe(false);
    expect(reversedDiff(diff).tabOrder).toEqual(diffWorkbooks(after, before).tabOrder);
  });

  it("follows a renamed sheet that moved", async () => {
    const before = await workbook("v1.xlsx", { Inputs: inputs, Notes: notes });
    const after = await workbook("v2.xlsx", { "Read first": notes, Inputs: inputs });
    expect(lines(diffWorkbooks(before, after))).toEqual(["sheet Notes -> Read first: same", "sheet Inputs: same", "tabs Inputs, Notes -> Read first, Inputs"]);
  });

  it("does not count a sheet put in or taken out as a new order", async () => {
    const two = await workbook("v1.xlsx", { Inputs: inputs, Model: model });
    const three = await workbook("v2.xlsx", { Notes: notes, Inputs: inputs, Model: model });
    expect(diffWorkbooks(two, three).tabOrder).toBeUndefined();
    expect(diffWorkbooks(three, two).tabOrder).toBeUndefined();
  });
});

describe("diff pair 4: defined names", () => {
  const row = (n: number, cells: string): string => `<row r="${n}">${cells}</row>`;
  const v = (address: string, value: number): string => `<c r="${address}"><v>${value}</v></c>`;
  const inputs = (extraRow: boolean): string =>
    row(1, v("B1", 0.05)) + row(2, v("B2", 0.07)) + (extraRow ? row(3, v("B3", 9)) : "") + row(extraRow ? 4 : 3, v(`B${extraRow ? 4 : 3}`, 0.2));

  it("reports names added, deleted, and pointed elsewhere, and not a name that moved with its row", async () => {
    const before = await read(
      "v1.xlsx",
      await rawPackage({
        sheets: [{ name: "Inputs", rows: inputs(false) }],
        names:
          '<definedName name="Rate">Inputs!$B$1</definedName>' +
          '<definedName name="Tax">Inputs!$B$3</definedName>' +
          '<definedName name="Old">Inputs!$B$2</definedName>' +
          '<definedName name="_cache" hidden="1">Inputs!$B$1:$B$2</definedName>' +
          '<definedName name="Local" localSheetId="0">Inputs!$B$2</definedName>' +
          '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Inputs!$B$1:$B$3</definedName>',
      }),
    );
    const after = await read(
      "v2.xlsx",
      await rawPackage({
        sheets: [{ name: "Inputs", rows: inputs(true) }],
        names:
          '<definedName name="Rate">Inputs!$B$2</definedName>' +
          '<definedName name="Tax">Inputs!$B$4</definedName>' +
          '<definedName name="Growth">0.03</definedName>' +
          '<definedName name="_cache" hidden="1">Inputs!$B$1:$B$4</definedName>' +
          '<definedName name="Local" localSheetId="0">Inputs!$B$2</definedName>' +
          '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Inputs!$B$1:$B$4</definedName>',
      }),
    );
    expect(lines(diffWorkbooks(before, after))).toEqual([
      "sheet Inputs: changed",
      "  rows added 3-3 (1 cells)",
      "name Rate: Inputs!$B$1 -> Inputs!$B$2",
      "name Growth: (none) -> 0.03",
      "name _cache: Inputs!$B$1:$B$2 -> Inputs!$B$1:$B$4 hidden",
      "name Old: Inputs!$B$2 -> (none)",
    ]);
  });
});

describe("references into other workbooks", () => {
  it("compares [1]Sheet! and '[1]Sheet'! as the same reference", () => {
    const same = (sheet: string) => sheet;
    expect(renameSheets("[1]Rates!$B$2*2", same)).toBe("'[1]Rates'!$B$2*2");
    expect(renameSheets("'[1]Rates'!$B$2*2", same)).toBe("'[1]Rates'!$B$2*2");
    expect(renameSheets("SUM([2]Q1!A1:A3)+Sheet1!B2", same)).toBe("SUM('[2]Q1'!A1:A3)+'Sheet1'!B2");
  });
});

describe("diff pair 5: rows deleted and a column inserted", () => {
  it("places every reference where it went, and reports a reference to a deleted row as changed", async () => {
    const data = (rows: readonly number[], inserted: boolean): Record<string, CellSpec> => {
      const col = (letter: string) => (inserted ? String.fromCharCode(letter.charCodeAt(0) + 1) : letter);
      const cells: Record<string, CellSpec> = { A1: "Region", [`${col("B")}1`]: "Units", [`${col("C")}1`]: "Price", [`${col("D")}1`]: "Revenue" };
      if (inserted) cells.B1 = "Owner";
      rows.forEach((n, i) => {
        const r = i + 2;
        cells[`A${r}`] = `Region ${n}`;
        cells[`${col("B")}${r}`] = n * 10;
        cells[`${col("C")}${r}`] = n;
        cells[`${col("D")}${r}`] = f(`${col("B")}${r}*${col("C")}${r}`, n * n * 10);
        if (inserted) cells[`B${r}`] = `Owner ${n}`;
      });
      const total = rows.length + 2;
      cells[`A${total}`] = "Total";
      cells[`${col("D")}${total}`] = f(`SUM(${col("D")}2:${col("D")}${total - 1})`, 0);
      return cells;
    };
    const before = await workbook("v1.xlsx", { Sales: data([1, 2, 3, 4, 5, 6], false), Check: { A1: f("Sales!D3", 40), A2: f("Sales!D5", 160) } });
    const after = await workbook("v2.xlsx", { Sales: data([1, 4, 5, 6], true), Check: { A1: f("#REF!", 0), A2: f("Sales!E3", 160) } });
    expect(lines(diffWorkbooks(before, after))).toEqual([
      "sheet Sales: changed",
      "  column added B (5 cells)",
      "  rows removed 3-4 (8 cells)",
      "sheet Check: changed",
      "  formula A1 -> A1: =Sales!D3 -> =#REF!",
    ]);
  });

  it("reads the same the other way round", async () => {
    const before = await workbook("v1.xlsx", { Budget: budget(ITEMS) });
    const after = await workbook("v2.xlsx", { Budget: budget([...ITEMS.slice(0, 2), ["Legal", 400], ...ITEMS.slice(2)]) });
    const forward = diffWorkbooks(before, after);
    const back = diffWorkbooks(after, before);
    expect(lines(reversedDiff(forward)).filter((line) => !line.includes("result"))).toEqual(lines(back).filter((line) => !line.includes("result")));
    expect(lines(back)[1]).toBe("  rows removed 4-4 (3 cells)");
  });
});
