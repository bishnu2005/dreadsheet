/**
 * Generates the stress workbooks in `tests/stress-workbooks/` (described in
 * `tests/stress-workbooks/INDEX.md`): real .xlsx models built around the
 * traps the audits of 2026-12-04 found, and the hostile files of
 * `08-hostile-and-security-suite/`.
 *
 * Cached values. Every formula cell carries the value DreadSheet's
 * Excel-parity engine computes for it, except
 * - cells marked `stale`: the cache Excel keeps after a manual-calculation
 *   save, deliberately different from the formula's result, and
 * - formulas DreadSheet does not evaluate (INDIRECT, OFFSET, add-ins, LET,
 *   DDE), which carry the value Excel shows (`oracle`), worked out here.
 * `check` recomputes the key numbers in plain TypeScript, so a file is
 * written only when the engine and the arithmetic agree, and every file is
 * read back through `loadWorkbook` and compared cell by cell.
 *
 * Usage: npm run stress-workbooks
 */
import { mkdir, writeFile } from "node:fs/promises";
import path from "node:path";
import * as ExcelJS from "exceljs";
import JSZip from "jszip";
import type { CellKey, CellScalar, NamedRange, WorkbookCell, WorkbookSheet } from "../src/core/contracts";
import { buildEvaluatedInstance, toScalar } from "../src/core/hf-parity";
import { isLoadError, loadWorkbook } from "../src/core/workbook-adapter";

const OUT_DIR = path.resolve(process.cwd(), "tests/stress-workbooks");
const HOSTILE_DIR = path.join(OUT_DIR, "08-hostile-and-security-suite");
const FIXED_DATE = new Date("2026-12-01T00:00:00.000Z");
/** Every zip entry gets this date, so regenerating gives the same bytes (as tools/generate-fixtures.ts does). */
const FIXED_PACKAGE_DATE_MS = Date.UTC(1980, 0, 1);

type Value = number | string | boolean;

interface CellSpec {
  readonly value?: Value;
  /** Without a leading `=`. */
  readonly formula?: string;
  /** What Excel shows for a formula DreadSheet does not evaluate. */
  readonly oracle?: CellScalar;
  /** A cache that is out of date on purpose. */
  readonly stale?: CellScalar;
  readonly numFmt?: string;
}

class Sheet {
  readonly cells = new Map<string, CellSpec>();
  readonly merges: string[] = [];
  readonly widths: [number, number][] = [];
  constructor(readonly name: string) {}

  put(address: string, spec: CellSpec): this {
    this.cells.set(address.toUpperCase(), spec);
    return this;
  }

  v(address: string, value: Value, numFmt?: string): this {
    return this.put(address, numFmt === undefined ? { value } : { value, numFmt });
  }

  f(address: string, formula: string, extra: Omit<CellSpec, "formula" | "value"> = {}): this {
    if (formula.startsWith("=")) throw new Error(`${this.name}!${address}: formulas are stored without "="`);
    return this.put(address, { formula, ...extra });
  }

  /** Values from column `startCol` (1-based) along `row`; `null` leaves a cell empty. */
  row(row: number, values: readonly (Value | null)[], startCol = 1): this {
    values.forEach((value, i) => {
      if (value !== null) this.v(`${letters(startCol + i)}${row}`, value);
    });
    return this;
  }

  merge(range: string): this {
    this.merges.push(range);
    return this;
  }

  width(col: number, width: number): this {
    this.widths.push([col, width]);
    return this;
  }
}

class Book {
  readonly sheets: Sheet[] = [];
  readonly names: NamedRange[] = [];
  /** Plain-arithmetic checks of the engine's values, run before the file is written. */
  readonly checks: ((value: (key: CellKey) => CellScalar | undefined) => void)[] = [];
  constructor(readonly fileName: string) {}

  sheet(name: string): Sheet {
    const sheet = new Sheet(name);
    this.sheets.push(sheet);
    return sheet;
  }

  name(name: string, range: string): this {
    this.names.push({ name, range });
    return this;
  }

  check(run: (value: (key: CellKey) => CellScalar | undefined) => void): this {
    this.checks.push(run);
    return this;
  }
}

function letters(col: number): string {
  let out = "";
  for (let n = col; n > 0; n = Math.floor((n - 1) / 26)) out = String.fromCharCode(65 + ((n - 1) % 26)) + out;
  return out;
}

function parseAddress(address: string): { row: number; col: number } {
  const match = /^([A-Z]{1,3})(\d+)$/.exec(address);
  if (match === null) throw new Error(`not an A1 address: ${address}`);
  let col = 0;
  for (const ch of match[1]) col = col * 26 + (ch.charCodeAt(0) - 64);
  return { row: Number(match[2]), col };
}

function near(actual: CellScalar | undefined, expected: number, what: string, tolerance = 1e-9): void {
  if (typeof actual !== "number" || Math.abs(actual - expected) > tolerance * Math.max(1, Math.abs(expected))) {
    throw new Error(`${what}: expected ${expected}, the engine computed ${JSON.stringify(actual)}`);
  }
}

function same(actual: CellScalar | undefined, expected: CellScalar, what: string): void {
  if (JSON.stringify(actual) !== JSON.stringify(expected)) {
    throw new Error(`${what}: expected ${JSON.stringify(expected)}, the engine computed ${JSON.stringify(actual)}`);
  }
}

const err = (code: "#N/A" | "#DIV/0!" | "#NAME?" | "#VALUE!" | "#NUM!" | "#REF!"): CellScalar => ({ kind: "error", code });

// ---------------------------------------------------------------------------
// Evaluation and writing
// ---------------------------------------------------------------------------

function modelSheets(book: Book): WorkbookSheet[] {
  return book.sheets.map((sheet, index) => {
    const cells: WorkbookCell[] = [];
    let rowCount = 0;
    let columnCount = 0;
    for (const [address, spec] of sheet.cells) {
      const { row, col } = parseAddress(address);
      rowCount = Math.max(rowCount, row);
      columnCount = Math.max(columnCount, col);
      const ref = { sheet: sheet.name, address, row, col };
      const format = spec.numFmt === undefined ? {} : { numFmt: spec.numFmt };
      if (spec.formula !== undefined) cells.push({ ref, cached: spec.oracle, formula: spec.formula, formulaKind: "single", ...format });
      else cells.push({ ref, cached: spec.value ?? null, ...format });
    }
    cells.sort((a, b) => a.ref.row - b.ref.row || a.ref.col - b.ref.col);
    return { name: sheet.name, index, rowCount, columnCount, cells, merges: [...sheet.merges] };
  });
}

/** The value the engine computes for every formula cell (Unsupported cells keep their oracle). */
function evaluate(book: Book): Map<CellKey, CellScalar> {
  const sheets = modelSheets(book);
  const { hf } = buildEvaluatedInstance({ sheets, namedRanges: book.names });
  const values = new Map<CellKey, CellScalar>();
  try {
    for (const sheet of sheets) {
      const id = hf.getSheetId(sheet.name);
      if (id === undefined) throw new Error(`the engine has no sheet ${sheet.name}`);
      for (const cell of sheet.cells) {
        if (cell.formula === undefined) continue;
        values.set(`${sheet.name}!${cell.ref.address}`, toScalar(hf.getCellValue({ sheet: id, row: cell.ref.row - 1, col: cell.ref.col - 1 })));
      }
    }
  } finally {
    hf.destroy();
  }
  return values;
}

type ExcelResult = number | string | boolean | ExcelJS.CellErrorValue;
const EXCEL_ERRORS: ReadonlySet<string> = new Set(["#N/A", "#REF!", "#NAME?", "#DIV/0!", "#NULL!", "#VALUE!", "#NUM!"]);

function excelResult(value: CellScalar | undefined, where: string): ExcelResult | undefined {
  if (value === undefined || value === null) return undefined;
  if (typeof value === "object") {
    if (!EXCEL_ERRORS.has(value.code)) throw new Error(`${where}: Excel never saves ${value.code}; give the cell a stale or oracle value`);
    return { error: value.code as ExcelJS.CellErrorValue["error"] };
  }
  return value;
}

/** What the file caches for a formula cell. */
function cachedOf(spec: CellSpec, computed: CellScalar | undefined): CellScalar | undefined {
  return spec.stale ?? spec.oracle ?? computed;
}

async function withFixedEntryDates(written: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(written);
  for (const entry of Object.values(zip.files)) entry.date = new Date(FIXED_PACKAGE_DATE_MS);
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

function workbookOf(book: Book, values: ReadonlyMap<CellKey, CellScalar>): ExcelJS.Workbook {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = "DreadSheet stress workbooks";
  workbook.created = FIXED_DATE;
  workbook.modified = FIXED_DATE;
  for (const sheet of book.sheets) {
    const ws = workbook.addWorksheet(sheet.name);
    for (const [col, width] of sheet.widths) ws.getColumn(col).width = width;
    for (const [address, spec] of sheet.cells) {
      const cell = ws.getCell(address);
      if (spec.formula !== undefined) {
        const key: CellKey = `${sheet.name}!${address}`;
        const result = excelResult(cachedOf(spec, values.get(key)), key);
        cell.value = result === undefined ? { formula: spec.formula } : ({ formula: spec.formula, result } as ExcelJS.CellFormulaValue);
      } else if (spec.value !== undefined) {
        cell.value = spec.value;
      }
      if (spec.numFmt !== undefined) cell.numFmt = spec.numFmt;
    }
    for (const range of sheet.merges) ws.mergeCells(range);
  }
  for (const { name, range } of book.names) workbook.definedNames.add(range, name);
  return workbook;
}

interface Written {
  readonly fileName: string;
  readonly bytes: number;
  readonly sheets: number;
  readonly cells: number;
  readonly formulas: number;
}

/** Reads the written file back and compares every cell with the spec. */
async function verifyRoundTrip(book: Book, bytes: Uint8Array, values: ReadonlyMap<CellKey, CellScalar>): Promise<{ cells: number; formulas: number }> {
  // Checked as .xlsx: the macro-enabled copy gets its .xlsm name only after this check.
  const loaded = await loadWorkbook(bytes, "round-trip.xlsx");
  if (isLoadError(loaded)) throw new Error(`${book.fileName} does not load back: ${loaded.message}`);
  try {
    const problems: string[] = [];
    for (const sheet of book.sheets) {
      const model = loaded.model.sheets.find((candidate) => candidate.name === sheet.name);
      if (model === undefined) {
        problems.push(`sheet ${sheet.name} is missing`);
        continue;
      }
      const byAddress = new Map(model.cells.map((cell) => [cell.ref.address, cell]));
      for (const [address, spec] of sheet.cells) {
        const cell = byAddress.get(address);
        const key = `${sheet.name}!${address}`;
        if (spec.formula !== undefined) {
          const expected = cachedOf(spec, values.get(key as CellKey));
          if (cell?.formula !== spec.formula) problems.push(`${key} formula ${JSON.stringify(cell?.formula)}`);
          else if (JSON.stringify(cell.cached ?? null) !== JSON.stringify(expected ?? null)) problems.push(`${key} cached ${JSON.stringify(cell.cached)} not ${JSON.stringify(expected)}`);
        } else if (spec.value !== undefined && JSON.stringify(cell?.cached) !== JSON.stringify(spec.value)) {
          problems.push(`${key} value ${JSON.stringify(cell?.cached)} not ${JSON.stringify(spec.value)}`);
        }
        if (problems.length > 10) break;
      }
    }
    if (problems.length > 0) throw new Error(`${book.fileName} round trip: ${problems.join("; ")}`);
    return { cells: loaded.model.nonEmptyCellCount, formulas: loaded.model.formulaCount };
  } finally {
    loaded.hf.destroy();
  }
}

async function build(book: Book, extraParts: Readonly<Record<string, Uint8Array | string>> = {}, fileName = book.fileName, dir = OUT_DIR): Promise<Written> {
  const values = evaluate(book);
  const value = (key: CellKey): CellScalar | undefined => values.get(key);
  for (const run of book.checks) run(value);
  let bytes = await withFixedEntryDates(new Uint8Array(await workbookOf(book, values).xlsx.writeBuffer()));
  const counts = await verifyRoundTrip(book, bytes, values);
  if (Object.keys(extraParts).length > 0) {
    const zip = await JSZip.loadAsync(bytes);
    for (const [part, content] of Object.entries(extraParts)) zip.file(part, content, { date: new Date(FIXED_PACKAGE_DATE_MS) });
    bytes = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
  }
  await writeFile(path.join(dir, fileName), bytes);
  return { fileName, bytes: bytes.byteLength, sheets: book.sheets.length, ...counts };
}

// ---------------------------------------------------------------------------
// 01: a clean model full of false-positive traps
// ---------------------------------------------------------------------------

function cleanModel(): Book {
  const book = new Book("01-clean-and-false-positive-traps.xlsx");
  const customers = book.sheet("Customers");
  customers.v("A1", "Customer Register FY2026").merge("A1:K1");
  customers.row(3, ["Customer ID", "Region", "Number of Customers", "Month Number", "Week Number", "No. of Dependents", "# of Units", "Order ID", "Revenue", "Cost", "Margin"]);
  const regions = ["North", "South", "East", "West"];
  const first = 4;
  const last = 603;
  for (let r = first; r <= last; r++) {
    const i = r - first;
    const revenue = 1_000 + ((i * 37) % 9_000);
    customers.row(r, [1001 + i, regions[i % 4], 5 + ((i * 7) % 40), 1 + (i % 12), 1 + (i % 52), i % 5, 10 + ((i * 13) % 200), 50_001 + i, revenue]);
    customers.v(`J${r}`, Math.round(revenue * 60) / 100);
    customers.f(`K${r}`, `IF(I${r}=0,0,(I${r}-J${r})/I${r})`, { numFmt: "0.0%" });
  }
  for (const [col, width] of [[1, 12], [3, 20], [4, 14], [5, 13], [6, 17], [7, 11], [8, 10], [11, 9]] as const) customers.width(col, width);

  const plan = book.sheet("Plan");
  plan.v("A1", "Annual budget").v("B1", 1_200_000, "#,##0");
  plan.v("A2", "Growth per month").v("B2", 0.02, "0.0%");
  plan.row(4, ["Month Number", "Month", "Base budget", "With growth", "Year index"]);
  const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  for (let m = 1; m <= 12; m++) {
    const r = m + 4;
    plan.v(`A${r}`, m).v(`B${r}`, months[m - 1]);
    // Divisions by a non-zero number cannot fail: no rule should be spent on them.
    plan.f(`C${r}`, "$B$1/12", { numFmt: "#,##0" });
    plan.f(`D${r}`, `C${r}*(1+$B$2)^(A${r}-1)`, { numFmt: "#,##0" });
    plan.f(`E${r}`, `INT((A${r}-1)/12)`);
  }

  const dash = book.sheet("Dashboard");
  dash.v("A1", "Total revenue").f("B1", `SUM(Customers!I${first}:I${last})`, { numFmt: "#,##0" });
  dash.v("A2", "Total cost").f("B2", `SUM(Customers!J${first}:J${last})`, { numFmt: "#,##0" });
  dash.v("A3", "Blended margin").f("B3", "IF(B1=0,0,(B1-B2)/B1)", { numFmt: "0.0%" });
  dash.v("A4", "Customers served").f("B4", `SUM(Customers!C${first}:C${last})`, { numFmt: "#,##0" });
  dash.v("A5", "Revenue per customer").f("B5", "IF(B4=0,0,B1/B4)", { numFmt: "#,##0.00" });
  dash.v("A6", "Average units per order").f("B6", `AVERAGE(Customers!G${first}:G${last})`, { numFmt: "0.0" });
  dash.v("A7", "Monthly budget").f("B7", "Plan!C5", { numFmt: "#,##0" });
  dash.v("A8", "Planned year total").f("B8", "SUM(Plan!D5:D16)", { numFmt: "#,##0" });
  dash.width(1, 24);

  return book.check((value) => {
    let revenue = 0;
    let cost = 0;
    for (let i = 0; i <= last - first; i++) {
      const r = 1_000 + ((i * 37) % 9_000);
      revenue += r;
      cost += Math.round(r * 60) / 100;
    }
    near(value("Dashboard!B1"), revenue, "total revenue");
    near(value("Dashboard!B3"), (revenue - cost) / revenue, "blended margin");
    near(value("Plan!C5"), 100_000, "monthly budget");
    near(value("Customers!K4"), 0.4, "row margin");
  });
}

// ---------------------------------------------------------------------------
// 02: structural traps
// ---------------------------------------------------------------------------

function structuralNightmare(): Book {
  const book = new Book("02-structural-nightmare.xlsx");
  const inventory = book.sheet("Inventory");
  inventory.v("A1", "Inventory Report Q4 FY2026").merge("A1:H1");
  inventory.row(3, ["SKU", "Item", "Warehouse", "Qty", "Unit Cost", "Stock Value", "Reorder Point", "Status"]);
  const items = ["Bolt", "Nut", "Washer", "Bracket", "Hinge", "Spring", "Gasket"];
  const warehouses = ["Leeds", "Pune", "Austin"];
  const fill = (r: number, i: number): void => {
    const code = 418 + i;
    // "00418" as text next to 419 as a number: the number lost its leading zeros.
    inventory.v(`A${r}`, i % 4 === 1 ? code : String(code).padStart(5, "0"));
    inventory.v(`B${r}`, `${items[i % items.length]} ${i + 1}`);
    inventory.v(`C${r}`, warehouses[i % 3]);
    inventory.v(`D${r}`, 20 + ((i * 17) % 300));
    inventory.v(`E${r}`, Math.round((1.5 + ((i * 7) % 40) * 0.35) * 100) / 100, "#,##0.00");
    inventory.f(`F${r}`, `D${r}*E${r}`, { numFmt: "#,##0.00" });
    inventory.v(`G${r}`, 50 + ((i * 11) % 120));
    inventory.f(`H${r}`, `IF(D${r}<G${r},"Reorder","OK")`);
  };
  let i = 0;
  for (let r = 4; r <= 60; r++) fill(r, i++);
  // Rows 61 and 62 are blank spacers; row 63 is a section title. The table goes on below them.
  inventory.v("A63", "Overflow stock").merge("A63:H63");
  for (let r = 64; r <= 120; r++) fill(r, i++);
  // Merged cells inside the data: one in each block, the second below the spacer rows.
  inventory.cells.delete("C11");
  inventory.merge("C10:C11");
  inventory.cells.delete("C90");
  inventory.merge("B90:C90");
  inventory.width(2, 14).width(6, 12).width(7, 14);

  const loop = book.sheet("Loop");
  loop.v("A1", "Rolling chain (each row reads the next; the last reads the first)");
  for (let r = 2; r <= 121; r++) loop.f(`B${r}`, r < 121 ? `B${r + 1}+1` : "B2+1", { stale: 0 });

  const ops = book.sheet("Ops");
  ops.v("A1", "Cross-sheet allocation loop");
  ops.v("A2", "Overhead pool").f("B2", "Finance!B2+100", { stale: 0 });
  ops.v("A3", "Allocated share").f("B3", "B2/2", { stale: 0 });
  ops.v("A5", "Iteration switch").v("B5", 0);
  // Excel computes B6 = 0 with the switch off; the reference to B7 makes a loop all the same.
  ops.v("A6", "Guarded estimate").f("B6", "IF(B5>0,B7,0)", { stale: 0 });
  ops.v("A7", "Next estimate").f("B7", "B6*0.5+B8", { stale: 10 });
  ops.v("A8", "Base estimate").v("B8", 10);
  ops.width(1, 22);

  const finance = book.sheet("Finance");
  finance.v("A1", "Shared services");
  finance.v("A2", "Allocated cost").f("B2", "Ops!B3*1.1", { stale: 0 });
  finance.v("A4", "Headcount").v("B4", 42);
  finance.v("A5", "Cost per head").f("B5", "IF(B4=0,0,B2/B4)", { stale: 0 });

  return book.check((value) => {
    same(value("Loop!B2"), { kind: "error", code: "#CALC!" }, "the engine reports the chain as a cycle");
    near(value("Inventory!F4"), 20 * 1.5, "stock value");
  });
}

// ---------------------------------------------------------------------------
// 03: modern Excel functions and parity
// ---------------------------------------------------------------------------

function modernParity(): Book {
  const book = new Book("03-modern-excel-and-parity.xlsx");
  const lookup = book.sheet("Lookup");
  lookup.row(1, ["Code", "Product", "Price"]);
  const products: [string, string, number][] = [
    ["A100", "Widget", 12.5],
    ["B200", "Gadget", 30],
    ["C300", "Gizmo", 7.25],
    ["D400", "Doohickey", 99],
    ["E500", "Sprocket", 3.4],
  ];
  products.forEach(([code, name, price], k) => lookup.row(k + 2, [code, name, price]));
  lookup.v("E1", "Pick code").v("F1", "C300");
  lookup.v("E2", "XLOOKUP price").f("F2", "_xlfn.XLOOKUP(F1,A2:A6,C2:C6)", { numFmt: "#,##0.00" });
  lookup.v("E3", "VLOOKUP product").f("F3", "VLOOKUP(F1,A2:C6,2,FALSE)");
  lookup.v("E4", "Price band").f("F4", '_xlfn.IFS(F2>50,"Premium",F2>10,"Standard",TRUE,"Budget")');
  lookup.v("E5", "Cheap items total").f("F5", 'SUMIF(C2:C6,"<20",C2:C6)', { numFmt: "#,##0.00" });
  lookup.v("E6", "Units").v("F6", 40);
  lookup.v("E7", "Order value").f("F7", "F2*F6", { numFmt: "#,##0.00" });
  lookup.v("E8", "Unit share").f("F8", "F2/F5", { numFmt: "0.0%" });
  lookup.width(5, 18);

  const unsupported = book.sheet("Unsupported");
  unsupported.v("A1", "Source").v("B1", 125);
  unsupported.v("A2", "Via INDIRECT").f("B2", 'INDIRECT("B1")', { oracle: 125 });
  unsupported.v("A3", "Doubled").f("B3", "B2*2");
  unsupported.v("A4", "Via OFFSET").f("B4", "OFFSET(B1,0,0)", { oracle: 125 });
  unsupported.v("A5", "Plus tax").f("B5", "B4*1.2");
  unsupported.v("A6", "Independent").f("B6", "B1*3");
  unsupported.v("A7", "LET").f("B7", "_xlfn.LET(_xlpm.x,B1,_xlpm.x*2)", { oracle: 250 });
  unsupported.v("A8", "Add-in score").f("B8", "_xludf.RISKSCORE(B1)", { oracle: 0.42 });
  unsupported.v("A9", "Typo (Excel shows #NAME? too)").f("B9", "SUMM(B1,B6)", { oracle: err("#NAME?") });
  unsupported.v("A10", "Function only a newer Excel has").f("B10", "FORECASTX(B1)", { oracle: 42 });
  unsupported.width(1, 30);

  const stale = book.sheet("Stale");
  stale.v("A1", "Revenue").v("B1", 100_000, "#,##0");
  stale.v("A2", "Cost").v("B2", 60_000, "#,##0");
  // Saved with manual calculation after Cost changed from 70,000: two caches are out of date.
  stale.v("A3", "Profit").f("B3", "B1-B2", { stale: 30_000, numFmt: "#,##0" });
  stale.v("A4", "Margin").f("B4", "B3/B1", { stale: 0.3, numFmt: "0.0%" });
  stale.v("A5", "Tax").f("B5", "B2*0.25", { numFmt: "#,##0" });

  const percents = book.sheet("Percents");
  percents.row(1, ["Metric", "Value"]);
  percents.v("A2", "Growth").v("B2", 0.125, "0.0%");
  percents.v("A3", "Churn").v("B3", -0.034, "0.0%");
  percents.v("A4", "Share").v("B4", 0.5, "0%");
  percents.v("A5", "Decline").v("B5", -0.25, "0%");
  percents.v("A6", "Net change").f("B6", "B2+B3", { numFmt: "0.0%" });
  percents.v("A7", "Accounting style").v("B7", -0.05, "0.0%;(0.0%)");
  percents.v("A8", "Zero").v("B8", 0, "0.0%");

  return book.check((value) => {
    near(value("Lookup!F2"), 7.25, "XLOOKUP");
    same(value("Lookup!F3"), "Gizmo", "VLOOKUP");
    same(value("Lookup!F4"), "Budget", "IFS");
    near(value("Lookup!F5"), 12.5 + 7.25 + 3.4, "SUMIF");
    near(value("Unsupported!B3"), 250, "dependent of INDIRECT");
    near(value("Stale!B3"), 40_000, "profit");
    near(value("Percents!B6"), 0.091, "net change");
  });
}

// ---------------------------------------------------------------------------
// 04: financial formulas, cliffs, and guards
// ---------------------------------------------------------------------------

function financialCliffs(): Book {
  const book = new Book("04-financial-cliffs-and-guards.xlsx");
  const runway = book.sheet("Runway");
  runway.v("A1", "Cash").v("B1", 1_200_000, "#,##0");
  runway.v("A2", "Monthly revenue").v("B2", 50_000, "#,##0");
  runway.v("A3", "Monthly costs").v("B3", 200_000, "#,##0");
  runway.v("A4", "Monthly burn").f("B4", "B3-B2", { numFmt: "#,##0" });
  runway.v("A5", "Runway (months)").f("B5", "Cash/MonthlyBurn", { numFmt: "0.0" });
  runway.v("A6", "Runway (weeks)").f("B6", "B5*52/12", { numFmt: "0.0" });
  book.name("Cash", "Runway!$B$1").name("MonthlyBurn", "Runway!$B$4");

  const loan = book.sheet("Loan");
  loan.v("A1", "Principal").v("B1", 250_000, "#,##0");
  loan.v("A2", "Annual rate").v("B2", 0.065, "0.00%");
  loan.v("A3", "Term (months)").v("B3", 360);
  loan.v("A4", "Monthly payment").f("B4", "PMT(B2/12,B3,-B1)", { numFmt: "#,##0.00" });
  loan.v("A5", "Total interest").f("B5", "B4*B3-B1", { numFmt: "#,##0" });
  loan.v("A6", "Net operating income").v("B6", 30_000, "#,##0");
  loan.v("A7", "Debt service (annual)").f("B7", "B4*12", { numFmt: "#,##0" });
  loan.v("A8", "DSCR").f("B8", "B6/B7", { numFmt: "0.00" });

  const returns = book.sheet("Returns");
  returns.row(1, ["Month", "Cash flow"]);
  returns.v("A2", 0).v("B2", -100_000, "#,##0");
  for (let m = 1; m <= 59; m++) returns.v(`A${m + 2}`, m).v(`B${m + 2}`, 3_000 + (m % 6) * 50, "#,##0");
  returns.v("D1", "Monthly IRR").f("E1", "IRR(B2:B61)", { numFmt: "0.00%" });
  returns.v("D2", "Annual IRR").f("E2", "(1+E1)^12-1", { numFmt: "0.0%" });
  returns.v("D3", "Monthly discount rate").v("E3", 0.01, "0.00%");
  returns.v("D4", "NPV").f("E4", "NPV(E3,B3:B61)+B2", { numFmt: "#,##0" });
  returns.v("G1", "Mortgage flows");
  returns.v("G2", -250_000, "#,##0");
  for (let m = 1; m <= 360; m++) returns.v(`G${m + 2}`, 1_580, "#,##0");
  returns.v("H1", "Mortgage IRR").f("I1", "IRR(G2:G362)", { numFmt: "0.000%" });
  returns.width(4, 22).width(8, 14);

  const tax = book.sheet("Tax");
  tax.v("A1", "Gross income").v("B1", 48_000, "#,##0");
  tax.row(1, ["Band", "Threshold", "Rate"], 4);
  tax.row(2, ["Band 1", 12_000, 0.1], 4).row(3, ["Band 2", 50_000, 0.22], 4).row(4, ["Band 3", 120_000, 0.35], 4);
  for (const r of [2, 3, 4]) tax.put(`F${r}`, { value: [0.1, 0.22, 0.35][r - 2], numFmt: "0%" });
  // The whole income is taxed at the highest band it reaches: crossing 50,000 lowers take-home pay.
  tax.v("A5", "Income tax").f("B5", "IF(B1>$E$4,B1*$F$4,IF(B1>$E$3,B1*$F$3,IF(B1>$E$2,B1*$F$2,0)))", { numFmt: "#,##0" });
  tax.v("A6", "Take-home pay").f("B6", "B1-B5", { numFmt: "#,##0" });
  tax.v("A7", "Monthly take-home").f("B7", "B6/12", { numFmt: "#,##0.00" });

  const discount = book.sheet("Discount");
  discount.v("A1", "Units").v("B1", 80);
  discount.v("A2", "Unit price").v("B2", 25, "#,##0.00");
  discount.v("A3", "Bulk threshold").v("B3", 100);
  discount.v("A4", "Bulk discount").v("B4", 0.15, "0%");
  discount.v("A5", "Order total").f("B5", "IF(B1>=B3,B1*B2*(1-B4),B1*B2)", { numFmt: "#,##0.00" });
  discount.v("A6", "Total with sales tax").f("B6", "B5*1.08", { numFmt: "#,##0.00" });

  const monthly = book.sheet("Monthly");
  monthly.row(1, ["Line item", "Annual", "Monthly", "Quarterly"]);
  for (let k = 0; k < 200; k++) {
    const r = k + 2;
    monthly.v(`A${r}`, `Cost line ${k + 1}`).v(`B${r}`, 12_000 + k * 120, "#,##0");
    monthly.f(`C${r}`, `B${r}/12`, { numFmt: "#,##0" });
    monthly.f(`D${r}`, `B${r}/4`, { numFmt: "#,##0" });
  }
  monthly.width(1, 16);

  return book.check((value) => {
    near(value("Runway!B5"), 8, "runway");
    const r = 0.065 / 12;
    const payment = (250_000 * r) / (1 - (1 + r) ** -360);
    near(value("Loan!B4"), payment, "PMT", 1e-9);
    near(value("Loan!B8"), 30_000 / (payment * 12), "DSCR", 1e-9);
    const irr = value("Returns!E1");
    if (typeof irr !== "number") throw new Error(`IRR: ${JSON.stringify(irr)}`);
    let npv = -100_000;
    for (let m = 1; m <= 59; m++) npv += (3_000 + (m % 6) * 50) / (1 + irr) ** m;
    near(npv, 0, `NPV at the IRR ${irr}`, 1e-6);
    const mortgage = value("Returns!I1");
    if (typeof mortgage !== "number") throw new Error(`mortgage IRR: ${JSON.stringify(mortgage)}`);
    near((1_580 * (1 - (1 + mortgage) ** -360)) / mortgage, 250_000, "mortgage annuity at its IRR", 1e-6);
    near(value("Tax!B6"), 48_000 * 0.9, "take-home pay");
    near(value("Discount!B5"), 2_000, "order total");
  });
}

// ---------------------------------------------------------------------------
// 05: 3,000 copies of one formula across six blocks
// ---------------------------------------------------------------------------

const LEDGER_REGIONS = ["North", "South", "East", "West", "Central", "Online"];
const LEDGER_ROWS_PER_REGION = 500;
/** First row of block `b`: its region title row; data follows, then one blank spacer row. */
const ledgerBlockStart = (b: number): number => 4 + b * (LEDGER_ROWS_PER_REGION + 2);

function siblingRows(): Book {
  const book = new Book("05-sibling-rows-and-export-honesty.xlsx");
  const ledger = book.sheet("Ledger");
  ledger.v("A1", "Regional ledger FY2026").merge("A1:J1");
  ledger.row(3, ["Region", "Product", "Units", "Price", "Unit Cost", "Discount", "Revenue", "Cost", "Profit", "Margin"]);
  const products = ["Alpha", "Beta", "Gamma", "Delta"];
  let n = 0;
  LEDGER_REGIONS.forEach((region, b) => {
    const start = ledgerBlockStart(b);
    ledger.v(`A${start}`, `${region} region`);
    for (let k = 1; k <= LEDGER_ROWS_PER_REGION; k++) {
      const r = start + k;
      n++;
      ledger.row(r, [region, products[n % 4], 10 + ((n * 37) % 900), 5 + (n % 40), 2 + (n % 17)]);
      ledger.v(`F${r}`, (n % 10) / 100, "0%");
      ledger.f(`G${r}`, `C${r}*D${r}*(1-F${r})`, { numFmt: "#,##0.00" });
      ledger.f(`H${r}`, `C${r}*E${r}`, { numFmt: "#,##0.00" });
      ledger.f(`I${r}`, `G${r}-H${r}`, { numFmt: "#,##0.00" });
      ledger.f(`J${r}`, `I${r}/G${r}`, { numFmt: "0.0%" });
    }
  });
  ledger.width(1, 16).width(2, 10);
  const lastRow = ledgerBlockStart(LEDGER_REGIONS.length - 1) + LEDGER_ROWS_PER_REGION;

  const summary = book.sheet("Summary");
  summary.v("A1", "Total revenue").f("B1", `SUM(Ledger!G4:G${lastRow})`, { numFmt: "#,##0" });
  summary.v("A2", "Total profit").f("B2", `SUM(Ledger!I4:I${lastRow})`, { numFmt: "#,##0" });
  summary.v("A3", "Blended margin").f("B3", "B2/B1", { numFmt: "0.0%" });
  summary.v("A4", "Average row margin").f("B4", `AVERAGE(Ledger!J4:J${lastRow})`, { numFmt: "0.0%" });
  summary.width(1, 20);

  return book.check((value) => {
    const r = ledgerBlockStart(0) + 1;
    const units = 10 + ((1 * 37) % 900);
    const price = 5 + (1 % 40);
    const revenue = units * price * (1 - (1 % 10) / 100);
    near(value(`Ledger!G${r}`), revenue, "revenue");
    near(value(`Ledger!J${r}`), (revenue - units * (2 + (1 % 17))) / revenue, "margin");
  });
}

// ---------------------------------------------------------------------------
// 06: about 350,000 cells
// ---------------------------------------------------------------------------

const MEGA_REGIONS = ["APAC", "EMEA", "AMER", "LATAM"];
const MEGA_ROWS = 5_000;

function megaScale(): Book {
  const book = new Book("06-mega-scale-350k.xlsx");
  const fx = book.sheet("FX_Rates");
  fx.row(1, ["Region", "Local units per USD"]);
  MEGA_REGIONS.forEach((region, k) => fx.v(`A${k + 2}`, region).v(`B${k + 2}`, [1.35, 0.92, 1, 4.95][k], "0.0000"));
  for (const [k, region] of MEGA_REGIONS.entries()) {
    const sheet = book.sheet(region);
    sheet.row(1, ["Account", ...Array.from({ length: 12 }, (_, m) => `M${m + 1}`), "Total USD"]);
    for (let r = 2; r <= MEGA_ROWS + 1; r++) {
      sheet.v(`A${r}`, `ACC-${region}-${String(r - 1).padStart(5, "0")}`);
      for (let m = 0; m < 12; m++) sheet.v(`${letters(m + 2)}${r}`, ((r * 31 + m * 17 + k * 7) % 1_000) + 100);
      // FX division: a rate of 0 breaks all 5,000 rows of the region.
      sheet.f(`N${r}`, `SUM(B${r}:M${r})/FX_Rates!$B$${k + 2}`, { numFmt: "#,##0.00" });
    }
  }
  const raw = book.sheet("Raw_Data");
  for (let r = 1; r <= 7_000; r++) for (let c = 1; c <= 10; c++) raw.v(`${letters(c)}${r}`, r * c);

  const consolidation = book.sheet("Consolidation");
  consolidation.row(1, ["Region", "Total USD", "Share"]);
  MEGA_REGIONS.forEach((region, k) => {
    const r = k + 2;
    consolidation.v(`A${r}`, region);
    consolidation.f(`B${r}`, `SUM(${region}!N2:N${MEGA_ROWS + 1})`, { numFmt: "#,##0" });
    consolidation.f(`C${r}`, `B${r}/$B$6`, { numFmt: "0.0%" });
  });
  consolidation.v("A6", "Group total").f("B6", "SUM(B2:B5)", { numFmt: "#,##0" });
  consolidation.v("A8", "Largest region").f("B8", "MAX(B2:B5)", { numFmt: "#,##0" });
  const accounts = MEGA_REGIONS.map((region) => `${region}!N2:N${MEGA_ROWS + 1}`).join(",");
  consolidation.v("A9", "Average account (USD)").f("B9", `AVERAGE(${accounts})`, { numFmt: "#,##0.00" });
  consolidation.width(1, 22);

  return book.check((value) => {
    let total = 0;
    for (let m = 0; m < 12; m++) total += ((2 * 31 + m * 17) % 1_000) + 100;
    near(value("APAC!N2"), total / 1.35, "first APAC row");
  });
}

// ---------------------------------------------------------------------------
// 07: nothing DreadSheet can test
// ---------------------------------------------------------------------------

function rawData(sheet: Sheet, rows: number, cols: number): void {
  sheet.row(1, Array.from({ length: cols }, (_, c) => `Field ${c + 1}`));
  for (let r = 2; r <= rows + 1; r++) for (let c = 1; c <= cols; c++) sheet.v(`${letters(c)}${r}`, ((r * 13 + c * 7) % 500) + c);
}

function nothingToTest(): Book {
  const book = new Book("07-zero-formula-and-all-unsupported.xlsx");
  rawData(book.sheet("Raw"), 200, 6);
  const linked = book.sheet("Linked");
  const rawB2 = ((2 * 13 + 2 * 7) % 500) + 2;
  linked.v("A1", "Source sheet").v("B1", "Raw");
  linked.v("A2", "Pointer").f("B2", 'INDIRECT(B1&"!B2")', { oracle: rawB2 });
  linked.v("A3", "Offset").f("B3", "OFFSET(Raw!A1,1,1)", { oracle: rawB2 });
  linked.v("A4", "Both").f("B4", "B2+B3");
  linked.v("A5", "Share of both").f("B5", "B2/B4", { numFmt: "0.0%" });
  return book.check((value) => {
    near(value("Linked!B4"), rawB2 * 2, "sum of the two pointers");
  });
}

function zeroFormulas(): Book {
  const book = new Book("07b-zero-formula.xlsx");
  rawData(book.sheet("Data"), 500, 8);
  return book;
}

// ---------------------------------------------------------------------------
// 08: hostile and malformed uploads
// ---------------------------------------------------------------------------

/** A Compound File Binary header and one directory sector of UTF-16LE stream names, as Excel writes them. */
function ole2(streams: readonly string[]): Uint8Array {
  const bytes = new Uint8Array(512 * 4);
  bytes.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  bytes.set([0x3e, 0x00, 0x03, 0x00, 0xfe, 0xff, 0x09, 0x00], 0x18);
  ["Root Entry", ...streams].forEach((name, entry) => {
    const at = 512 + entry * 128;
    for (let k = 0; k < name.length; k++) bytes[at + k * 2] = name.charCodeAt(k);
    bytes[at + 64] = (name.length + 1) * 2;
  });
  return bytes;
}

async function zipBytes(files: Readonly<Record<string, string>>): Promise<Uint8Array> {
  const zip = new JSZip();
  for (const [name, text] of Object.entries(files)) zip.file(name, text, { date: new Date(FIXED_PACKAGE_DATE_MS) });
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

const CONTENT_TYPES = '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>';

function smallModel(fileName: string): Book {
  const book = new Book(fileName);
  const sheet = book.sheet("Model");
  sheet.v("A1", "Cash").v("B1", 90_000);
  sheet.v("A2", "Burn").v("B2", 15_000);
  sheet.v("A3", "Runway").f("B3", "B1/B2");
  return book;
}

function xssPayloads(): Book {
  const book = new Book("xss-payloads.xlsx");
  const sheet = book.sheet("<svg onload=alert(1)>");
  const payloads = [
    "<script>alert('xss')</script>",
    "<img src=x onerror=alert(document.domain)>",
    "javascript:alert(1)",
    '"><iframe src="https://example.com"></iframe>',
    "{{constructor.constructor('alert(1)')()}}",
    "=cmd|' /C calc'!A0",
    "x".repeat(5_000),
  ];
  sheet.row(1, ["Payload", "Echo", "Length"]);
  payloads.forEach((payload, k) => {
    const r = k + 2;
    sheet.v(`A${r}`, payload);
    sheet.f(`B${r}`, `"<b>"&A${r}&"</b>"`);
    sheet.f(`C${r}`, `LEN(A${r})`);
  });
  const named = book.sheet("Notes");
  named.v("A1", "<u>Quarterly</u> notes");
  named.v("A2", 1_000).v("A3", 4).f("A4", "A2/A3");
  return book;
}

function ddeFormula(): Book {
  const book = new Book("dde-cmd.xlsx");
  const sheet = book.sheet("Links");
  sheet.v("A1", "Live quote (DDE)").f("B1", "cmd|'/C calc'!A0", { oracle: 0 });
  sheet.v("A2", "Doubled").f("B2", "B1*2");
  sheet.v("A3", "Web service").f("B3", 'WEBSERVICE("https://example.com/rate")', { oracle: "1.08" });
  sheet.v("A4", "Plain math").v("B4", 12).f("C4", "B4*3");
  return book;
}

async function hostileSuite(): Promise<Written[]> {
  await mkdir(HOSTILE_DIR, { recursive: true });
  const raw = async (fileName: string, bytes: Uint8Array): Promise<Written> => {
    await writeFile(path.join(HOSTILE_DIR, fileName), bytes);
    return { fileName: `08-hostile-and-security-suite/${fileName}`, bytes: bytes.byteLength, sheets: 0, cells: 0, formulas: 0 };
  };
  const written: Written[] = [];
  written.push(await raw("encrypted-password.xlsx", ole2(["EncryptionInfo", "EncryptedPackage", "\u0006DataSpaces"])));
  written.push(await raw("legacy-xls-renamed.xlsx", ole2(["Workbook", "\u0005SummaryInformation"])));
  written.push(await raw("csv-renamed.xlsx", new TextEncoder().encode("Account,Region,Amount\n004571,West,1200.50\n004572,East,980.00\n")));
  written.push(await raw("empty-file.xlsx", new Uint8Array(0)));
  written.push(await raw("empty-zip.xlsx", await zipBytes({})));
  written.push(
    await raw(
      "docx-renamed.xlsx",
      await zipBytes({ "[Content_Types].xml": CONTENT_TYPES, "_rels/.rels": "<Relationships/>", "word/document.xml": "<w:document/>" }),
    ),
  );
  written.push(await raw("pptx-renamed.xlsx", await zipBytes({ "[Content_Types].xml": CONTENT_TYPES, "ppt/presentation.xml": "<p:presentation/>" })));
  written.push(
    await raw("xlsb-renamed.xlsx", await zipBytes({ "[Content_Types].xml": CONTENT_TYPES, "xl/workbook.bin": "\u0083\u0001", "xl/worksheets/sheet1.bin": "\u0081\u0001" })),
  );
  const model = smallModel("truncated.xlsx");
  const whole = await withFixedEntryDates(new Uint8Array(await workbookOf(model, evaluate(model)).xlsx.writeBuffer()));
  written.push(await raw("truncated.xlsx", whole.slice(0, Math.floor(whole.byteLength / 2))));
  const vba = new TextEncoder().encode("Attribute VB_Name = \"Module1\"\nSub AutoOpen()\n  Shell \"calc.exe\"\nEnd Sub\n");
  const withMacro = async (fileName: string): Promise<Written> => {
    const done = await build(smallModel(fileName), { "xl/vbaProject.bin": vba }, fileName, HOSTILE_DIR);
    return { ...done, fileName: `08-hostile-and-security-suite/${fileName}` };
  };
  written.push(await withMacro("macro-enabled.xlsm"));
  written.push(await withMacro("vba-inside.xlsx"));
  for (const book of [xssPayloads(), ddeFormula()]) {
    const done = await build(book, {}, book.fileName, HOSTILE_DIR);
    written.push({ ...done, fileName: `08-hostile-and-security-suite/${book.fileName}` });
  }
  return written;
}

async function main(): Promise<void> {
  await mkdir(OUT_DIR, { recursive: true });
  const written: Written[] = [];
  for (const make of [cleanModel, structuralNightmare, modernParity, financialCliffs, siblingRows, megaScale, nothingToTest, zeroFormulas]) {
    const started = performance.now();
    const book = make();
    const result = await build(book);
    written.push(result);
    console.log(`wrote ${result.fileName}: ${result.cells.toLocaleString("en-US")} cells, ${result.formulas.toLocaleString("en-US")} formulas, ${result.sheets} sheets, ${(result.bytes / 1024).toFixed(0)} KB in ${Math.round(performance.now() - started)} ms`);
  }
  for (const result of await hostileSuite()) {
    written.push(result);
    console.log(`wrote ${result.fileName}: ${result.bytes.toLocaleString("en-US")} bytes`);
  }
}

main().catch((error: unknown) => {
  console.error(error);
  process.exitCode = 1;
});
