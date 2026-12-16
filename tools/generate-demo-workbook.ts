/**
 * Writes demo/saas-operating-model.xlsx, the workbook behind the start page's Try Demo button
 * (Phase 1A, P2-3/P2-4). Run with `npm run demo-workbook`. Deterministic: the same code gives the
 * same bytes.
 *
 * A SaaS operating model on 3 sheets, about 19,500 filled cells, about 130 KB:
 * - Assumptions: the plan-wide inputs (minimum cash buffer, target gross margin), each named.
 * - Customers: 1,600 accounts, with MRR and CAC payback copied down every row. (About 3,300 formulas
 *   in all: the worker's load time grows with the formula count, and the demo must open in under 1 s.)
 * - Model: 24 months of actuals (revenue, COGS, operating costs, closing cash) with gross margin,
 *   margin against target, net burn, and runway months.
 *
 * Every formula reads its own row and at most the two named assumptions, so a stress test of one
 * cell recalculates a handful of cells: the whole demo (audit, Verify all, download) takes seconds.
 * (A month-on-month chain, such as cash = last month's cash - burn, makes every test recalculate
 * every month, and Verify all took about a minute.)
 *
 * Three planted bug families, each a division whose divisor the inputs can drive to zero:
 * 1. Customers!K2:K1601 payback months `=J2/H2` (CAC / MRR): #DIV/0! for an account with 0 seats.
 *    One formula copied down 1,600 rows, so the fix shows "fix every copy".
 * 2. Model!F5:F28 gross margin `=(B5-C5)/B5`: #DIV/0! in a month with no revenue.
 * 3. Model!I5:I28 runway months `=(E5-MinCash)/H5`: #DIV/0! in a month that breaks even.
 * Plus one phantom link: the defined name FX_EUR_USD points into "FX Rates 2024.xlsx", a file
 * nothing in the workbook reads any more.
 *
 * Cached values come from HyperFormula, so the file opens with every formula checkable. A copy
 * saved by desktop Excel or LibreOffice can replace it (same name and path);
 * tests/unit/demo-workbook.test.ts checks these properties on whichever file is there.
 */
import { writeFile } from "node:fs/promises";
import path from "node:path";
import * as ExcelJS from "exceljs";
import { HyperFormula } from "hyperformula";
import { FIXED_DATE, withExternalLinks } from "./external-link-writer";

const DEMO_FILE = path.join(process.cwd(), "demo", "saas-operating-model.xlsx");
const CUSTOMER_ROWS = 1_600;
const MONTHS = 24;
/** First data row of the Model sheet. */
const MODEL_TOP = 5;

type Cell = number | string | { readonly formula: string };

interface SheetSpec {
  readonly name: string;
  readonly cells: Map<string, Cell>;
  /** Formula families written as one shared formula: range and master formula. */
  readonly families: { readonly range: string; readonly formula: string }[];
  readonly headerRow: number;
  readonly widths: readonly number[];
  readonly formats: readonly { readonly column: string; readonly numFmt: string }[];
}

function column(index: number): string {
  let name = "";
  for (let n = index; n > 0; n = Math.floor((n - 1) / 26)) name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
  return name;
}

/** mulberry32: a small seeded generator, so the data is the same on every run. */
function random(seed: number): () => number {
  let state = seed >>> 0;
  return () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let t = state;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

/** Name, label, value, number format. Row 5 onward on the Assumptions sheet. */
const ASSUMPTIONS: readonly (readonly [string, string, number, string])[] = [
  ["MinCash", "Minimum cash buffer", 750_000, "#,##0"],
  ["TargetMargin", "Target gross margin", 0.78, "0%"],
];

function assumptionsSheet(): SheetSpec {
  const cells = new Map<string, Cell>([
    ["A1", "SaaS operating model: assumptions"],
    ["A2", "Blue cells are inputs. The Model sheet reads them by name."],
    ["A4", "Input"],
    ["B4", "Value"],
  ]);
  ASSUMPTIONS.forEach(([, label, value], i) => {
    cells.set(`A${5 + i}`, label);
    cells.set(`B${5 + i}`, value);
  });
  return { name: "Assumptions", cells, families: [], headerRow: 4, widths: [30, 14], formats: [] };
}

const FIRST = ["Northwind", "Bluegate", "Ironleaf", "Copperline", "Harbor", "Juniper", "Summit", "Redwood", "Lakeshore", "Granite", "Meridian", "Foxglove", "Silverpine", "Oakridge", "Brightwater", "Stonebridge", "Westfield", "Larkspur", "Cobalt", "Evergreen"];
const SECOND = ["Labs", "Logistics", "Health", "Studio", "Foods", "Capital", "Freight", "Clinics", "Retail", "Energy", "Robotics", "Media", "Legal", "Dental", "Analytics", "Travel", "Supply", "Learning", "Insurance", "Builders"];
const REGIONS = ["APAC", "EMEA", "AMER", "LATAM"];
const PLANS: readonly (readonly [string, number])[] = [
  ["Starter", 29],
  ["Growth", 42],
  ["Scale", 65],
];
const DISCOUNTS = [0, 0.05, 0.1, 0.15];
const CONTRACT_MONTHS = [1, 12, 12, 24, 36];

function customersSheet(): SheetSpec {
  const next = random(20_260_101);
  const pick = <T>(list: readonly T[]): T => list[Math.floor(next() * list.length)];
  const headers = ["Account", "Company", "Region", "Plan", "Seats", "Price per seat", "Discount", "MRR", "Contract months", "CAC", "Payback months", "Start month"];
  const cells = new Map<string, Cell>(headers.map((header, i) => [`${column(i + 1)}1`, header]));
  const last = CUSTOMER_ROWS + 1;
  for (let row = 2; row <= last; row++) {
    const [plan, price] = pick(PLANS);
    const seats = 3 + Math.floor(next() * (plan === "Scale" ? 140 : plan === "Growth" ? 45 : 15));
    cells.set(`A${row}`, `C-${String(row - 1).padStart(4, "0")}`);
    cells.set(`B${row}`, `${pick(FIRST)} ${pick(SECOND)}`);
    cells.set(`C${row}`, pick(REGIONS));
    cells.set(`D${row}`, plan);
    cells.set(`E${row}`, seats);
    cells.set(`F${row}`, price);
    cells.set(`G${row}`, pick(DISCOUNTS));
    cells.set(`H${row}`, { formula: `E${row}*F${row}*(1-G${row})` });
    cells.set(`I${row}`, pick(CONTRACT_MONTHS));
    cells.set(`J${row}`, Math.round((800 + next() * 19_200) / 50) * 50);
    cells.set(`K${row}`, { formula: `J${row}/H${row}` });
    cells.set(`L${row}`, `M${1 + Math.floor(next() * MONTHS)}`);
  }
  return {
    name: "Customers",
    cells,
    families: [
      { range: `H2:H${last}`, formula: "E2*F2*(1-G2)" },
      { range: `K2:K${last}`, formula: "J2/H2" },
    ],
    headerRow: 1,
    widths: [10, 24, 9, 10, 8, 14, 10, 12, 12, 10, 16, 12],
    formats: [
      { column: "F", numFmt: "#,##0" },
      { column: "G", numFmt: "0%" },
      { column: "H", numFmt: "#,##0" },
      { column: "J", numFmt: "#,##0" },
      { column: "K", numFmt: "0.0" },
    ],
  };
}

const MONTH_NAMES = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

function modelSheet(): SheetSpec {
  const headers = ["Month", "Revenue", "COGS", "Operating costs", "Cash at month end", "Gross margin", "Margin vs target", "Net burn", "Runway months"];
  const cells = new Map<string, Cell>([
    ["A1", `SaaS operating model: ${MONTHS} months of actuals`],
    ["A2", "Runway months = (cash at month end - minimum cash buffer) / that month's net burn."],
  ]);
  headers.forEach((header, i) => cells.set(`${column(i + 1)}4`, header));
  const bottom = MODEL_TOP + MONTHS - 1;
  let cash = 6_400_000;
  for (let row = MODEL_TOP; row <= bottom; row++) {
    const month = row - MODEL_TOP;
    const revenue = Math.round((180_000 * 1.04 ** month) / 100) * 100;
    const cogs = Math.round((revenue * 0.21) / 100) * 100;
    const opex = Math.round((388_000 + month * 1_800) / 100) * 100;
    cash -= opex + cogs - revenue;
    cells.set(`A${row}`, `${MONTH_NAMES[month % 12]} ${2025 + Math.floor(month / 12)}`);
    cells.set(`B${row}`, revenue);
    cells.set(`C${row}`, cogs);
    cells.set(`D${row}`, opex);
    cells.set(`E${row}`, cash);
    cells.set(`F${row}`, { formula: `(B${row}-C${row})/B${row}` });
    cells.set(`G${row}`, { formula: `F${row}-TargetMargin` });
    cells.set(`H${row}`, { formula: `C${row}+D${row}-B${row}` });
    cells.set(`I${row}`, { formula: `(E${row}-MinCash)/H${row}` });
  }
  cells.set(`A${bottom + 2}`, "Total revenue");
  cells.set(`B${bottom + 2}`, { formula: `SUM(B${MODEL_TOP}:B${bottom})` });
  return {
    name: "Model",
    cells,
    families: [
      { range: `F${MODEL_TOP}:F${bottom}`, formula: `(B${MODEL_TOP}-C${MODEL_TOP})/B${MODEL_TOP}` },
      { range: `G${MODEL_TOP}:G${bottom}`, formula: `F${MODEL_TOP}-TargetMargin` },
      { range: `H${MODEL_TOP}:H${bottom}`, formula: `C${MODEL_TOP}+D${MODEL_TOP}-B${MODEL_TOP}` },
      { range: `I${MODEL_TOP}:I${bottom}`, formula: `(E${MODEL_TOP}-MinCash)/H${MODEL_TOP}` },
    ],
    headerRow: 4,
    widths: [10, 12, 12, 16, 18, 14, 16, 12, 15],
    formats: [
      { column: "B", numFmt: "#,##0" },
      { column: "C", numFmt: "#,##0" },
      { column: "D", numFmt: "#,##0" },
      { column: "E", numFmt: "#,##0" },
      { column: "F", numFmt: "0.0%" },
      { column: "G", numFmt: "0.0%" },
      { column: "H", numFmt: "#,##0" },
      { column: "I", numFmt: "0.0" },
    ],
  };
}

function cellRef(address: string): { col: number; row: number } {
  const match = /^([A-Z]+)(\d+)$/.exec(address);
  if (match === null) throw new Error(`bad address ${address}`);
  const col = [...match[1]].reduce((sum, letter) => sum * 26 + letter.charCodeAt(0) - 64, 0);
  return { col, row: Number(match[2]) };
}

/** Every formula's value, computed by HyperFormula from the same cells and names. */
function evaluate(sheets: readonly SheetSpec[]): Map<string, number> {
  const hf = HyperFormula.buildEmpty({ licenseKey: "gpl-v3" });
  try {
    for (const sheet of sheets) hf.addSheet(sheet.name);
    ASSUMPTIONS.forEach(([name], i) => hf.addNamedExpression(name, `=Assumptions!$B$${5 + i}`));
    hf.suspendEvaluation();
    for (const sheet of sheets) {
      const id = hf.getSheetId(sheet.name);
      if (id === undefined) throw new Error(`no sheet ${sheet.name}`);
      for (const [address, cell] of sheet.cells) {
        const { col, row } = cellRef(address);
        hf.setCellContents({ sheet: id, row: row - 1, col: col - 1 }, typeof cell === "object" ? `=${cell.formula}` : cell);
      }
    }
    hf.resumeEvaluation();
    const values = new Map<string, number>();
    for (const sheet of sheets) {
      const id = hf.getSheetId(sheet.name) ?? -1;
      for (const [address, cell] of sheet.cells) {
        if (typeof cell !== "object") continue;
        const { col, row } = cellRef(address);
        const value = hf.getCellValue({ sheet: id, row: row - 1, col: col - 1 });
        if (typeof value !== "number") throw new Error(`${sheet.name}!${address} = ${String(value)}: the demo must open without errors`);
        values.set(`${sheet.name}!${address}`, value);
      }
    }
    return values;
  } finally {
    hf.destroy();
  }
}

async function demoWorkbookBytes(): Promise<Uint8Array> {
  const sheets = [assumptionsSheet(), customersSheet(), modelSheet()];
  const values = evaluate(sheets);

  const workbook = new ExcelJS.Workbook();
  workbook.creator = "DreadSheet";
  workbook.created = FIXED_DATE;
  workbook.modified = FIXED_DATE;
  for (const spec of sheets) {
    const sheet = workbook.addWorksheet(spec.name, { views: [{ state: "frozen", ySplit: spec.headerRow }] });
    spec.widths.forEach((width, i) => {
      sheet.getColumn(i + 1).width = width;
    });
    for (const format of spec.formats) sheet.getColumn(format.column).numFmt = format.numFmt;
    const inFamily = new Set<string>();
    for (const family of spec.families) {
      const [from, to] = family.range.split(":").map(cellRef);
      const results: number[] = [];
      for (let row = from.row; row <= to.row; row++) {
        const address = `${column(from.col)}${row}`;
        inFamily.add(address);
        const value = values.get(`${spec.name}!${address}`);
        if (value === undefined) throw new Error(`no value for ${spec.name}!${address}`);
        results.push(value);
      }
      sheet.fillFormula(family.range, family.formula, results);
    }
    for (const [address, cell] of spec.cells) {
      if (inFamily.has(address)) continue;
      sheet.getCell(address).value = typeof cell === "object" ? { formula: cell.formula, result: values.get(`${spec.name}!${address}`) } : cell;
    }
    sheet.getRow(spec.headerRow).font = { bold: true };
    if (spec.headerRow > 1) sheet.getCell("A1").font = { bold: true, size: 13 };
  }
  const assumptions = workbook.getWorksheet("Assumptions");
  ASSUMPTIONS.forEach(([name, , , numFmt], i) => {
    workbook.definedNames.add(`Assumptions!$B$${5 + i}`, name);
    // Blue for inputs, as financial models mark them.
    const input = assumptions?.getCell(`B${5 + i}`);
    if (input !== undefined) {
      input.font = { color: { argb: "FF1F4E9A" } };
      input.numFmt = numFmt;
    }
  });

  const written = new Uint8Array(await workbook.xlsx.writeBuffer());
  return withExternalLinks(written, [{ file: "FX Rates 2024.xlsx", sheet: "Rates", cells: [{ address: "B2", value: 1.0824 }] }], [{ name: "FX_EUR_USD", formula: "[1]Rates!$B$2" }]);
}

async function main(): Promise<void> {
  const bytes = await demoWorkbookBytes();
  await writeFile(DEMO_FILE, bytes);
  console.log(`demo-workbook: ${path.relative(process.cwd(), DEMO_FILE)} (${bytes.byteLength.toLocaleString("en-US")} bytes)`);
}

main().catch((error: unknown) => {
  console.error(error);
  process.exitCode = 1;
});
