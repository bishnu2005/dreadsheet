/**
 * Property_Suite, instant scan: P10, P11, P12.
 * Run with `npm run test:props`. Seed 4242 and at least 100 runs per property. Each property
 * fails when it runs past DETERMINISTIC_TIME_LIMIT_MS (10,000 ms, the CI limit): fast-check
 * interrupts between runs and counts the interruption as a failure, and Vitest times out the
 * test at the same limit.
 *
 * P10 and P11 build the WorkbookModel and the HF_Instance directly (as P3 does) and judge the
 * report against a precedent graph computed from the generator's own reference lists, so the
 * oracle shares no code with `src/core/instant-scan.ts`. P12 writes real `.xlsx` bytes with
 * ExcelJS and loads them with the Workbook_Adapter, so merged ranges come from the ExcelJS load.
 */
import * as ExcelJS from "exceljs";
import { fc, test } from "@fast-check/vitest";
import { DetailedCellError, ErrorType } from "hyperformula";
import { describe, expect } from "vitest";
import { CONTRACTS_VERSION, type WorkbookCell, type WorkbookModel } from "../../src/core/contracts";
import { DETERMINISTIC_TIME_LIMIT_MS } from "../../src/core/fuzz-engine";
import { buildParityInstance } from "../../src/core/hf-parity";
import { runInstantScan } from "../../src/core/instant-scan";
import { loadBytes, MIN_RUNS, SEED } from "./support";

const MERGED_CELL_TIP = "Use Center Across Selection instead of merging so filters and lookups keep working.";

/** fast-check parameters: seed 4242, at least MIN_RUNS runs, and running past the CI limit fails the property. */
function params(numRuns: number) {
  if (numRuns < MIN_RUNS) throw new Error(`numRuns ${numRuns} is below the minimum of ${MIN_RUNS}`);
  return { seed: SEED, numRuns, interruptAfterTimeLimit: DETERMINISTIC_TIME_LIMIT_MS, markInterruptAsFailure: true };
}

function columnLetters(col: number): string {
  let letters = "";
  for (let n = col; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
  return letters;
}

// ---------------------------------------------------------------------------
// P10 / P11 generators: two-sheet formula grids with cell, range, whole-column, and name references
// ---------------------------------------------------------------------------

const SHEETS = ["Calc", "Side Sheet"] as const;
const SHEET_PREFIX = ["Calc!", "'Side Sheet'!"] as const;
const ROWS = 5;
const COLS = 4;

/** 1-based inclusive rectangle on sheet `sheet` (index into SHEETS). `r2` is Infinity for a whole column. */
interface Area {
  readonly sheet: number;
  readonly r1: number;
  readonly c1: number;
  readonly r2: number;
  readonly c2: number;
}

type NameId = "Alpha" | "Beta" | "Gamma";

type Term =
  | { readonly kind: "cell"; readonly area: Area }
  | { readonly kind: "range"; readonly area: Area }
  | { readonly kind: "column"; readonly area: Area }
  | { readonly kind: "name"; readonly name: NameId }
  | { readonly kind: "number"; readonly value: number };

interface FormulaSpec {
  readonly terms: readonly Term[];
  readonly wrap: "none" | "if" | "iferror";
}

interface GridSpec {
  /** `cells[sheet][row - 1][col - 1]`. */
  readonly cells: readonly (readonly (readonly (FormulaSpec | number | null)[])[])[];
  /** Alpha is one cell, Beta a block, Gamma a whole column. */
  readonly names: Readonly<Record<NameId, Area>>;
}

const sheetArb = fc.integer({ min: 0, max: SHEETS.length - 1 });
const rowArb = fc.integer({ min: 1, max: ROWS });
const colArb = fc.integer({ min: 1, max: COLS });

const cellAreaArb: fc.Arbitrary<Area> = fc
  .tuple(sheetArb, rowArb, colArb)
  .map(([sheet, row, col]) => ({ sheet, r1: row, c1: col, r2: row, c2: col }));

const blockAreaArb: fc.Arbitrary<Area> = fc
  .tuple(sheetArb, rowArb, rowArb, colArb, colArb)
  .map(([sheet, ra, rb, ca, cb]) => ({
    sheet,
    r1: Math.min(ra, rb),
    c1: Math.min(ca, cb),
    r2: Math.max(ra, rb),
    c2: Math.max(ca, cb),
  }));

const columnAreaArb: fc.Arbitrary<Area> = fc
  .tuple(sheetArb, colArb)
  .map(([sheet, col]) => ({ sheet, r1: 1, c1: col, r2: Number.POSITIVE_INFINITY, c2: col }));

/** `areaWeight` sets how often a term is a block or whole-column range, the references most likely to close a loop. */
function termArb(areaWeight: number): fc.Arbitrary<Term> {
  return fc.oneof(
    { arbitrary: cellAreaArb.map((area): Term => ({ kind: "cell", area })), weight: 4 },
    { arbitrary: blockAreaArb.map((area): Term => ({ kind: "range", area })), weight: areaWeight },
    { arbitrary: columnAreaArb.map((area): Term => ({ kind: "column", area })), weight: areaWeight },
    { arbitrary: fc.constantFrom<NameId>("Alpha", "Beta", "Gamma").map((name): Term => ({ kind: "name", name })), weight: 1 },
    { arbitrary: fc.integer({ min: -9, max: 9 }).map((value): Term => ({ kind: "number", value })), weight: 2 },
  );
}

function formulaArb(areaWeight: number): fc.Arbitrary<FormulaSpec> {
  return fc.record({
    terms: fc.array(termArb(areaWeight), { minLength: 1, maxLength: 3 }),
    wrap: fc.constantFrom<FormulaSpec["wrap"]>("none", "if", "iferror"),
  });
}

/** `formulaWeight` sets formula density against 6 empty and 3 value cells, from sparse acyclic grids to dense tangles. */
function contentArb(formulaWeight: number, areaWeight: number): fc.Arbitrary<FormulaSpec | number | null> {
  return fc.oneof(
    { arbitrary: fc.constant(null), weight: 6 },
    { arbitrary: fc.integer({ min: -100, max: 100 }), weight: 3 },
    { arbitrary: formulaArb(areaWeight), weight: formulaWeight },
  );
}

const gridArb: fc.Arbitrary<GridSpec> = fc
  .tuple(fc.integer({ min: 1, max: 6 }), fc.integer({ min: 0, max: 2 }))
  .chain(([formulaWeight, areaWeight]) =>
    fc.record({
      cells: fc.tuple(
        ...SHEETS.map(() =>
          fc.array(fc.array(contentArb(formulaWeight, areaWeight), { minLength: COLS, maxLength: COLS }), {
            minLength: ROWS,
            maxLength: ROWS,
          }),
        ),
      ),
      names: fc.record({ Alpha: cellAreaArb, Beta: blockAreaArb, Gamma: columnAreaArb }),
    }),
  );

function areaText(area: Area, absolute: boolean): string {
  const d = absolute ? "$" : "";
  const from = `${d}${columnLetters(area.c1)}`;
  const to = `${d}${columnLetters(area.c2)}`;
  if (!Number.isFinite(area.r2)) return `${from}:${to}`;
  const start = `${from}${d}${area.r1}`;
  return area.r1 === area.r2 && area.c1 === area.c2 ? start : `${start}:${to}${d}${area.r2}`;
}

function termText(term: Term, host: number): string {
  switch (term.kind) {
    case "number":
      return String(term.value);
    case "name":
      return term.name === "Alpha" ? "Alpha" : `SUM(${term.name})`;
    case "cell":
    case "range":
    case "column": {
      const prefix = term.area.sheet === host ? "" : SHEET_PREFIX[term.area.sheet];
      const ref = `${prefix}${areaText(term.area, false)}`;
      return term.kind === "cell" ? ref : `SUM(${ref})`;
    }
  }
}

function formulaText(spec: FormulaSpec, host: number): string {
  const body = spec.terms.map((term) => termText(term, host)).join("+");
  if (spec.wrap === "if") return `IF(${termText(spec.terms[0], host)}>0,${body},0)`;
  if (spec.wrap === "iferror") return `IFERROR(${body},0)`;
  return body;
}

function gridModel(grid: GridSpec): WorkbookModel {
  let formulaCount = 0;
  let nonEmptyCellCount = 0;
  const sheets = SHEETS.map((name, index) => {
    const cells: WorkbookCell[] = [];
    grid.cells[index].forEach((row, r) =>
      row.forEach((content, c) => {
        if (content === null) return;
        nonEmptyCellCount++;
        const ref = { sheet: name, address: `${columnLetters(c + 1)}${r + 1}`, row: r + 1, col: c + 1 };
        if (typeof content === "number") {
          cells.push({ ref, cached: content });
          return;
        }
        formulaCount++;
        cells.push({ ref, cached: undefined, formula: formulaText(content, index), formulaKind: "single" });
      }),
    );
    return { name, index, rowCount: ROWS, columnCount: COLS, cells, merges: [] };
  });
  const namedRanges = (Object.keys(grid.names) as NameId[]).map((name) => {
    const area = grid.names[name];
    return { name, range: `${SHEET_PREFIX[area.sheet]}${areaText(area, true)}` };
  });
  return {
    contractsVersion: CONTRACTS_VERSION,
    fileName: "p10-p11.xlsx",
    byteLength: 0,
    sha256: "",
    sheets,
    namedRanges,
    nonEmptyCellCount,
    formulaCount,
    warnings: [],
  };
}

type Key = string;

function keyOf(sheet: string, address: string): Key {
  return `${sheet}!${address}`;
}

/**
 * The oracle: every formula cell's direct precedents among formula cells, from the generator's
 * reference lists. A value cell has no precedents, so it can never lie on a path to a loop.
 */
function oracleGraph(grid: GridSpec): Map<Key, Set<Key>> {
  const formulaCells: { sheet: number; row: number; col: number; spec: FormulaSpec }[] = [];
  grid.cells.forEach((rows, sheet) =>
    rows.forEach((row, r) =>
      row.forEach((content, c) => {
        if (content !== null && typeof content !== "number") formulaCells.push({ sheet, row: r + 1, col: c + 1, spec: content });
      }),
    ),
  );
  const key = (cell: { sheet: number; row: number; col: number }): Key =>
    keyOf(SHEETS[cell.sheet], `${columnLetters(cell.col)}${cell.row}`);
  const graph = new Map<Key, Set<Key>>();
  for (const cell of formulaCells) {
    const areas: Area[] = [];
    for (const term of cell.spec.terms) {
      if (term.kind === "number") continue;
      areas.push(term.kind === "name" ? grid.names[term.name] : term.area);
    }
    const precedents = new Set<Key>();
    for (const other of formulaCells) {
      const inside = areas.some(
        (a) => a.sheet === other.sheet && other.row >= a.r1 && other.row <= a.r2 && other.col >= a.c1 && other.col <= a.c2,
      );
      if (inside) precedents.add(key(other));
    }
    graph.set(key(cell), precedents);
  }
  return graph;
}

/** Cells reachable from `from` in one or more precedent steps, optionally stepping only through `within`. */
function reachable(graph: ReadonlyMap<Key, ReadonlySet<Key>>, from: Key, within?: ReadonlySet<Key>): Set<Key> {
  const allowed = (node: Key): boolean => within === undefined || within.has(node);
  const seen = new Set<Key>();
  const queue = [...(graph.get(from) ?? [])].filter(allowed);
  for (let head = 0; head < queue.length; head++) {
    const node = queue[head];
    if (seen.has(node)) continue;
    seen.add(node);
    for (const next of graph.get(node) ?? []) if (!seen.has(next) && allowed(next)) queue.push(next);
  }
  return seen;
}

// ---------------------------------------------------------------------------
// P12 generators: one data table with merged ranges planted inside it, plus merged ranges outside it
// ---------------------------------------------------------------------------

const HEADER_POOL = ["Invoice No", "Customer", "Amount", "Region", "Status", "SKU", "Notes", "Qty"] as const;

/** 1-based inclusive merged range. */
interface Merge {
  readonly r1: number;
  readonly c1: number;
  readonly r2: number;
  readonly c2: number;
}

interface TableSpec {
  readonly top: number;
  readonly left: number;
  readonly headers: readonly string[];
  readonly rows: readonly (readonly ExcelJS.CellValue[])[];
  /** Candidate merges, as offsets into the table; the planted set is chosen from them in `plantedMerges`. */
  readonly candidates: readonly Merge[];
  /** Merged ranges outside the table, each separated from it by an empty row or column. */
  readonly title: boolean;
  readonly note: boolean;
  readonly side: boolean;
}

const dataValueArb: fc.Arbitrary<ExcelJS.CellValue> = fc.oneof(
  fc.integer({ min: -1_000_000, max: 1_000_000 }),
  fc.integer({ min: 0, max: 1_000_000 }).map((c) => c / 100),
  fc.constantFrom("Acme", "North", "Paid", "x", "00142"),
  fc.boolean(),
);

const tableArb: fc.Arbitrary<TableSpec> = fc
  .record({
    top: fc.integer({ min: 1, max: 5 }),
    left: fc.integer({ min: 1, max: 4 }),
    width: fc.integer({ min: 2, max: 6 }),
    dataRows: fc.integer({ min: 2, max: 8 }),
  })
  .chain(({ top, left, width, dataRows }) =>
    fc.record({
      top: fc.constant(top),
      left: fc.constant(left),
      headers: fc.shuffledSubarray([...HEADER_POOL], { minLength: width, maxLength: width }),
      rows: fc.array(fc.array(dataValueArb, { minLength: width, maxLength: width }), {
        minLength: dataRows,
        maxLength: dataRows,
      }),
      candidates: fc.array(
        fc
          .record({
            row: fc.integer({ min: 0, max: dataRows }),
            col: fc.integer({ min: 0, max: width - 1 }),
            height: fc.integer({ min: 1, max: 3 }),
            span: fc.integer({ min: 1, max: 3 }),
          })
          .map(({ row, col, height, span }) => ({
            r1: top + row,
            c1: left + col,
            r2: Math.min(top + row + height - 1, top + dataRows),
            c2: Math.min(left + col + span - 1, left + width - 1),
          })),
        { maxLength: 8 },
      ),
      title: fc.boolean(),
      note: fc.boolean(),
      side: fc.boolean(),
    }),
  );

function overlaps(a: Merge, b: Merge): boolean {
  return a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;
}

/**
 * The planted merges: candidates of two or more cells, kept in order when they overlap no kept
 * merge and leave the header row with at least two text labels, so the table stays a data table.
 */
function plantedMerges(spec: TableSpec): Merge[] {
  const lastCol = spec.left + spec.headers.length - 1;
  const headerLabels = (merges: readonly Merge[]): number => {
    let labels = 0;
    for (let col = spec.left; col <= lastCol; col++) {
      const cover = merges.find((m) => m.r1 === spec.top && col >= m.c1 && col <= m.c2);
      if (cover === undefined || cover.c1 === col) labels++;
    }
    return labels;
  };
  const kept: Merge[] = [];
  for (const candidate of spec.candidates) {
    if (candidate.r1 === candidate.r2 && candidate.c1 === candidate.c2) continue;
    if (kept.some((m) => overlaps(m, candidate))) continue;
    if (headerLabels([...kept, candidate]) < 2) continue;
    kept.push(candidate);
  }
  return kept;
}

function distractors(spec: TableSpec): { merge: Merge; label: string }[] {
  const width = spec.headers.length;
  const bottom = spec.top + spec.rows.length;
  const found: { merge: Merge; label: string }[] = [];
  if (spec.title && spec.top >= 3) {
    found.push({ merge: { r1: spec.top - 2, c1: spec.left, r2: spec.top - 2, c2: spec.left + width - 1 }, label: "Report" });
  }
  if (spec.note) found.push({ merge: { r1: bottom + 2, c1: spec.left, r2: bottom + 2, c2: spec.left + 1 }, label: "Note" });
  if (spec.side) {
    const col = spec.left + width + 1;
    found.push({ merge: { r1: spec.top, c1: col, r2: spec.top + 1, c2: col }, label: "Side" });
  }
  return found;
}

function mergeText(merge: Merge): string {
  return `${columnLetters(merge.c1)}${merge.r1}:${columnLetters(merge.c2)}${merge.r2}`;
}

async function tableBytes(spec: TableSpec, planted: readonly Merge[]): Promise<Uint8Array> {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Data");
  spec.headers.forEach((header, i) => {
    sheet.getCell(spec.top, spec.left + i).value = header;
  });
  spec.rows.forEach((row, r) =>
    row.forEach((value, c) => {
      sheet.getCell(spec.top + 1 + r, spec.left + c).value = value;
    }),
  );
  const outside = distractors(spec);
  for (const { merge, label } of outside) sheet.getCell(merge.r1, merge.c1).value = label;
  for (const merge of [...planted, ...outside.map((d) => d.merge)]) sheet.mergeCells(mergeText(merge));
  return new Uint8Array(await workbook.xlsx.writeBuffer());
}

// ---------------------------------------------------------------------------
// Properties
// ---------------------------------------------------------------------------

describe("Property_Suite: instant scan", () => {
  // EARS (instant-scan P10): FOR ALL generated workbooks of cell, range, whole-column, and
  // defined-name references, every loop in InstantScanReport.loops SHALL be a genuine directed
  // cycle of the precedent graph: its cells are distinct formula cells, and following precedents
  // from every member, stepping only through the loop's own cells, reaches every member, itself
  // included, in one or more steps.
  // Feature: instant-scan, Property 10: Cycle soundness
  test.prop([gridArb], params(300))(
    "P10: every reported loop is a directed cycle in the precedent graph",
    (grid) => {
      const model = gridModel(grid);
      const hf = buildParityInstance(model);
      try {
        const graph = oracleGraph(grid);
        const report = runInstantScan(model, hf);
        expect(report.counts.loops).toBe(report.loops.length);
        for (const loop of report.loops) {
          const keys = loop.cells.map((ref) => keyOf(ref.sheet, ref.address));
          const members = new Set(keys);
          expect(members.size, `${loop.id} lists a cell twice: ${keys.join(", ")}`).toBe(keys.length);
          for (const key of keys) {
            expect(graph.has(key), `${loop.id}: ${key} is not a formula cell`).toBe(true);
            const reach = reachable(graph, key, members);
            for (const member of keys) {
              expect(reach.has(member), `${loop.id} (${loop.chainText}): no precedent path ${key} -> ${member}`).toBe(true);
            }
          }
        }
      } finally {
        hf.destroy();
      }
    },
    DETERMINISTIC_TIME_LIMIT_MS,
  );

  // EARS (instant-scan P11): FOR ALL generated workbooks, every formula cell that HyperFormula
  // evaluates to #CYCLE! SHALL either belong to a loop in InstantScanReport.loops or have a
  // precedent path that reaches a cell of a reported loop.
  // Feature: instant-scan, Property 11: #CYCLE! completeness
  test.prop([gridArb], params(300))(
    "P11: every #CYCLE! cell is in a reported loop or has a precedent path into one",
    (grid) => {
      const model = gridModel(grid);
      const hf = buildParityInstance(model);
      try {
        const graph = oracleGraph(grid);
        const report = runInstantScan(model, hf);
        const inLoop = new Set(report.loops.flatMap((loop) => loop.cells.map((ref) => keyOf(ref.sheet, ref.address))));
        for (const sheet of model.sheets) {
          const sheetId = hf.getSheetId(sheet.name);
          if (sheetId === undefined) throw new Error(`buildParityInstance did not create sheet ${sheet.name}`);
          for (const cell of sheet.cells) {
            if (cell.formula === undefined) continue;
            const value = hf.getCellValue({ sheet: sheetId, row: cell.ref.row - 1, col: cell.ref.col - 1 });
            if (!(value instanceof DetailedCellError) || value.type !== ErrorType.CYCLE) continue;
            const key = keyOf(sheet.name, cell.ref.address);
            const reachesLoop = inLoop.has(key) || [...reachable(graph, key)].some((node) => inLoop.has(node));
            expect(reachesLoop, `${key} = ${cell.formula} is #CYCLE! but reaches no reported loop`).toBe(true);
          }
        }
      } finally {
        hf.destroy();
      }
    },
    DETERMINISTIC_TIME_LIMIT_MS,
  );

  // EARS (instant-scan P12): FOR ALL generated workbooks with k non-overlapping merged ranges
  // planted inside a data table, InstantScanReport SHALL report exactly k merged traps, one per
  // planted range, while merged ranges outside the table are not reported.
  // Feature: instant-scan, Property 12: Merged-trap exactness
  test.prop([tableArb], params(200))(
    "P12: k merged ranges planted inside a data table give exactly k merged traps",
    async (spec) => {
      const planted = plantedMerges(spec);
      const loaded = await loadBytes(await tableBytes(spec, planted), "p12.xlsx");
      try {
        const report = runInstantScan(loaded.model, loaded.hf);
        const expected = planted.map(mergeText).sort();
        expect(report.counts.mergedTraps).toBe(planted.length);
        expect(report.mergedTraps.map((trap) => trap.range).sort()).toStrictEqual(expected);
        for (const trap of report.mergedTraps) {
          expect(trap.sheet).toBe("Data");
          expect(trap.headerRow).toBe(spec.top);
          expect(trap.tip).toBe(MERGED_CELL_TIP);
        }
      } finally {
        loaded.hf.destroy();
      }
    },
    DETERMINISTIC_TIME_LIMIT_MS,
  );
});
