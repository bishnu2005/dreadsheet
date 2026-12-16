/**
 * Diff of two versions of a workbook: sheets added, removed, renamed, and reordered; rows and columns inserted and
 * deleted; and every change to a constant, a formula, a saved result, or a defined name.
 *
 * Rows are matched by their content (`row-align.ts`), so a row inserted near the top does not make every row below
 * it look changed. A formula counts as changed only when it means something else: the copies of one formula down a
 * column (`=B2*C2`, `=B3*C3`) are one formula in relative form (`relativeFormula`), and a formula Excel rewrote
 * because rows, columns, or a sheet name moved (`=SUM(B2:B10)` becoming `=SUM(B2:B11)` after a row went in) is the
 * same once its references are placed where they went (`placedFormula`). Formats, charts, and column widths are not
 * compared.
 *
 * Pure: two models in, a report out. No engine.
 */
import type { CellScalar, WorkbookCell, WorkbookSheet } from "./contracts";
import type { DefinedName } from "./package-xml";
import { formulaSkeleton, placedFormula, type RangeEnd, type ReferenceMap, relativeFormula, renameSheets } from "./patch-family";
import { alignRows, BLANK_ROW, bestPairs, type RowContent } from "./row-align";

/** One version: its file name, sheets in tab order, and defined names. */
export interface DiffSource {
  readonly fileName: string;
  readonly sheets: readonly WorkbookSheet[];
  readonly names: readonly DefinedName[];
}

/** What a cell holds. */
export interface CellContent {
  /** Without the leading "=". */
  readonly formula?: string;
  /** The constant, or the result the file saved for a formula. */
  readonly value?: CellScalar;
  readonly numFmt?: string;
}

/**
 * - value: a constant changed, appeared, or went
 * - formula: a formula changed, or a formula took a constant's place (or the other way)
 * - result: the same formula with another saved result (an input it reads changed)
 */
export type ChangeKind = "value" | "formula" | "result";

export interface CellEntry {
  readonly type: "cell";
  readonly kind: ChangeKind;
  /** Address or range in each version, such as `C5` or `C5:C40`. */
  readonly at: { readonly before: string; readonly after: string };
  /** Absent: the cell was empty. For a range, the first cell. */
  readonly before?: CellContent;
  readonly after?: CellContent;
  /** Cells the entry stands for: copies of one formula changed the same way down a column. */
  readonly cells: number;
}

export interface RowsEntry {
  readonly type: "rows";
  readonly side: "added" | "removed";
  /** 1-based, inclusive, in the version that has them. */
  readonly from: number;
  readonly to: number;
  /** The first rows' cells, for a look at what they hold. */
  readonly preview: readonly { readonly row: number; readonly cells: readonly ({ readonly address: string } & CellContent)[] }[];
  /** Cells in the rows. */
  readonly cells: number;
}

export interface ColumnsEntry {
  readonly type: "columns";
  readonly side: "added" | "removed";
  /** The column's letters in the version that has it. */
  readonly letters: string;
  readonly cells: number;
}

export type DiffEntry = CellEntry | RowsEntry | ColumnsEntry;

export interface SheetCounts {
  readonly values: number;
  readonly formulas: number;
  readonly results: number;
  readonly rowsAdded: number;
  readonly rowsRemoved: number;
  readonly columnsAdded: number;
  readonly columnsRemoved: number;
}

export interface SheetDiff {
  /** Name in the first version; absent for an added sheet. */
  readonly before?: string;
  /** Name in the second version; absent for a removed sheet. */
  readonly after?: string;
  readonly status: "same" | "changed" | "added" | "removed";
  /** Cells with content in the sheet (the version that has it). */
  readonly cells: number;
  readonly counts: SheetCounts;
  /** In row order of both versions; columns first. */
  readonly entries: readonly DiffEntry[];
  /** Entries past MAX_ENTRIES, counted but not listed. */
  readonly unlisted: number;
}

export interface NameDiff {
  readonly name: string;
  /** The sheet a local name belongs to, as the second version calls it. */
  readonly sheet?: string;
  /** Absent: the name is new. */
  readonly before?: string;
  /** Absent: the name was deleted. */
  readonly after?: string;
  readonly hidden: boolean;
}

/** Every sheet of each version by name, in tab order. */
export interface TabOrder {
  readonly before: readonly string[];
  readonly after: readonly string[];
}

export interface WorkbookDiff {
  readonly before: string;
  readonly after: string;
  /** Sheets in the second version's order, then the removed ones. */
  readonly sheets: readonly SheetDiff[];
  readonly names: readonly NameDiff[];
  /** Present when the sheets both versions have are in another order. A sheet added or removed moves no other. */
  readonly tabOrder?: TabOrder;
  /** Nothing differs, saved results included. */
  readonly same: boolean;
}

/** Entries listed per sheet; the rest are counted (`SheetDiff.unlisted`). */
export const MAX_ENTRIES = 5_000;
/** Rows of an added or removed block shown in its preview, and cells per row. */
const PREVIEW_ROWS = 20;
const PREVIEW_CELLS = 8;
/** Columns of a sheet matched by content; wider sheets keep their columns in place. */
const MAX_ALIGNED_COLUMNS = 160;
/** A column at the end with fewer cells than this is cells added or removed, not a column. */
const MIN_COLUMN_CELLS = 3;

// ---------------------------------------------------------------------------
// Content ids
// ---------------------------------------------------------------------------

class Interner {
  private readonly ids = new Map<string, number>();

  id(text: string): number {
    let id = this.ids.get(text);
    if (id === undefined) {
      id = this.ids.size + 1;
      this.ids.set(text, id);
    }
    return id;
  }
}

function valueText(value: CellScalar | undefined): string {
  if (value === undefined || value === null) return "";
  if (typeof value === "object") return `error:${value.code}`;
  return `${typeof value}:${String(value)}`;
}

function sameValue(a: CellScalar | undefined, b: CellScalar | undefined): boolean {
  if (typeof a === "number" && typeof b === "number") return a === b || Math.abs(a - b) <= 1e-9 * Math.max(Math.abs(a), Math.abs(b));
  return valueText(a) === valueText(b);
}

/** What a value is, without the value: the loose id of a constant. */
function valueKind(value: CellScalar | undefined): string {
  if (typeof value === "string") return `string:${value}`;
  if (typeof value === "object" && value !== null) return "error";
  return typeof value;
}

function hasContent(cell: WorkbookCell): boolean {
  return cell.formula !== undefined || (cell.cached !== undefined && cell.cached !== null && cell.cached !== "");
}

function columnLetters(col: number): string {
  let letters = "";
  for (let n = col; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
  return letters;
}

const addressOf = (row: number, col: number): string => `${columnLetters(col)}${row}`;

function contentOf(cell: WorkbookCell | undefined): CellContent | undefined {
  if (cell === undefined || !hasContent(cell)) return undefined;
  return {
    ...(cell.formula === undefined ? {} : { formula: cell.formula }),
    ...(cell.cached === undefined ? {} : { value: cell.cached }),
    ...(cell.numFmt === undefined ? {} : { numFmt: cell.numFmt }),
  };
}

interface CellIds {
  /** Exact: `=` and the relative formula, or the typed value. */
  readonly id: number;
  /** Loose: the formula without its references, or the kind of value (text stays). */
  readonly loose: number;
}

/** One version of one sheet: cells by row, with content ids for matching. */
class SheetIndex {
  readonly rows = new Map<number, WorkbookCell[]>();
  readonly lastRow: number;
  readonly lastCol: number;
  readonly cells: number;
  private readonly ids = new Map<WorkbookCell, CellIds>();

  constructor(
    readonly sheet: WorkbookSheet,
    private readonly interner: Interner,
  ) {
    let lastRow = 0;
    let lastCol = 0;
    let cells = 0;
    for (const cell of sheet.cells) {
      if (!hasContent(cell)) continue;
      const { row, col } = cell.ref;
      const list = this.rows.get(row);
      if (list === undefined) this.rows.set(row, [cell]);
      else list.push(cell);
      lastRow = Math.max(lastRow, row);
      lastCol = Math.max(lastCol, col);
      cells++;
    }
    for (const list of this.rows.values()) list.sort((x, y) => x.ref.col - y.ref.col);
    this.lastRow = lastRow;
    this.lastCol = lastCol;
    this.cells = cells;
  }

  get name(): string {
    return this.sheet.name;
  }

  idsOf(cell: WorkbookCell): CellIds {
    let ids = this.ids.get(cell);
    if (ids === undefined) {
      const { formula, cached, ref } = cell;
      ids =
        formula === undefined
          ? { id: this.interner.id(valueText(cached)), loose: this.interner.id(valueKind(cached)) }
          : { id: this.interner.id(`=${relativeFormula(formula, ref.row, ref.col)}`), loose: this.interner.id(`=${formulaSkeleton(formula)}`) };
      this.ids.set(cell, ids);
    }
    return ids;
  }

  /** Rows 1..lastRow as content, with columns renumbered by `column` (cells in a column it drops are left out). */
  contents(column: (col: number) => number | undefined): RowContent[] {
    const out: RowContent[] = [];
    for (let row = 1; row <= this.lastRow; row++) {
      const cols: number[] = [];
      const ids: number[] = [];
      const looseIds: number[] = [];
      for (const cell of this.rows.get(row) ?? []) {
        const col = column(cell.ref.col);
        if (col === undefined) continue;
        const own = this.idsOf(cell);
        cols.push(col);
        ids.push(own.id);
        looseIds.push(own.loose);
      }
      if (cols.length === 0) {
        out.push(BLANK_ROW);
        continue;
      }
      const key = this.interner.id(`row ${cols.map((col, i) => `${col}:${ids[i]}`).join(",")}`);
      const loose = this.interner.id(`loose ${cols.map((col, i) => `${col}:${looseIds[i]}`).join(",")}`);
      out.push({ key, loose, cols, ids, looseIds });
    }
    return out;
  }

  /** What each column holds, wherever its rows went: counts of exact ids for constants, loose ids for formulas. */
  columnBags(): Map<number, Map<number, number>> {
    const bags = new Map<number, Map<number, number>>();
    for (const cells of this.rows.values()) {
      for (const cell of cells) {
        const { id, loose } = this.idsOf(cell);
        const key = cell.formula === undefined ? id : loose;
        let bag = bags.get(cell.ref.col);
        if (bag === undefined) {
          bag = new Map<number, number>();
          bags.set(cell.ref.col, bag);
        }
        bag.set(key, (bag.get(key) ?? 0) + 1);
      }
    }
    return bags;
  }

  cellsInColumn(col: number): number {
    let count = 0;
    for (const cells of this.rows.values()) for (const cell of cells) if (cell.ref.col === col) count++;
    return count;
  }
}

function bagSize(bag: ReadonlyMap<number, number> | undefined): number {
  let size = 0;
  for (const count of bag?.values() ?? []) size += count;
  return size;
}

/** How alike two bags of ids are, 0 to 1. Two empty ones are a little alike. */
function bagLikeness(a: ReadonlyMap<number, number> | undefined, b: ReadonlyMap<number, number> | undefined): number {
  const sizeA = bagSize(a);
  const sizeB = bagSize(b);
  if (sizeA === 0 || sizeB === 0) return sizeA === sizeB ? 0.1 : 0;
  let shared = 0;
  for (const [id, count] of b ?? []) shared += Math.min(count, a?.get(id) ?? 0);
  return shared / Math.max(sizeA, sizeB);
}

// ---------------------------------------------------------------------------
// Where rows and columns went
// ---------------------------------------------------------------------------

/** Positions (1-based) of the first version mapped to the second. */
class PositionMap {
  /** How far positions past the end moved: as far as the last one that has a match. */
  private readonly shift: number;

  /** `to[i]` is the new position of old position i + 1, or 0 when it went. */
  constructor(private readonly to: Int32Array) {
    let shift = 0;
    for (let i = to.length - 1; i >= 0; i--) {
      if (to[i] > 0) {
        shift = to[i] - (i + 1);
        break;
      }
    }
    this.shift = shift;
  }

  get(position: number, end: RangeEnd = "only"): number | undefined {
    if (position > this.to.length) return position + this.shift;
    const direct = this.to[position - 1];
    if (direct > 0) return direct;
    if (end === "only") return undefined;
    // A range end on a deleted row or column moves in to the nearest one left, as Excel shrinks the range.
    if (end === "first") {
      for (let p = position + 1; p <= this.to.length; p++) if (this.to[p - 1] > 0) return this.to[p - 1];
      return this.to.length + 1 + this.shift;
    }
    for (let p = position - 1; p >= 1; p--) if (this.to[p - 1] > 0) return this.to[p - 1];
    return undefined;
  }
}

function identityMap(count: number): PositionMap {
  const to = new Int32Array(count);
  for (let i = 0; i < count; i++) to[i] = i + 1;
  return new PositionMap(to);
}

interface ColumnMatch {
  readonly map: PositionMap;
  /** Columns of the first version that were deleted. */
  readonly removed: readonly number[];
  /** Columns of the second version that were inserted. */
  readonly added: ReadonlySet<number>;
}

/**
 * Columns of the first version matched to the second by what they hold. Most sheets keep every column in place and
 * stop at the first check. A column counts as inserted or deleted when it has real content or pushes others along;
 * a short column at the end is cells added or removed in place.
 */
function alignColumns(before: SheetIndex, after: SheetIndex): ColumnMatch {
  const n = before.lastCol;
  const m = after.lastCol;
  const inPlace: ColumnMatch = { map: identityMap(n), removed: [], added: new Set() };
  if (n === 0 || m === 0 || n > MAX_ALIGNED_COLUMNS || m > MAX_ALIGNED_COLUMNS) return inPlace;
  const bagsA = before.columnBags();
  const bagsB = after.columnBags();
  let same = true;
  for (let c = 1; c <= Math.max(n, m) && same; c++) {
    const a = bagsA.get(c);
    const b = bagsB.get(c);
    same = (bagSize(a) === 0 && bagSize(b) === 0) || bagLikeness(a, b) >= 0.9 || (c > Math.min(n, m) && bagSize(a) + bagSize(b) < MIN_COLUMN_CELLS);
  }
  if (same) return inPlace;

  const pairs = bestPairs(n, m, (i, j) => {
    const own = bagLikeness(bagsA.get(i + 1), bagsB.get(j + 1));
    return own >= 0.3 ? own + (i === j ? 0.01 : 0) : 0;
  });
  const to = new Int32Array(n);
  let i = 0;
  let j = 0;
  for (const pair of [...pairs, { a: n, b: m }]) {
    // Columns left between two matched ones pair up in order: rewritten columns.
    while (i < pair.a && j < pair.b) to[i++] = 1 + j++;
    if (pair.a < n) to[pair.a] = pair.b + 1;
    i = pair.a + 1;
    j = pair.b + 1;
  }
  let lastSource = 0;
  let lastTarget = 0;
  to.forEach((target, k) => {
    if (target > 0) {
      lastSource = k + 1;
      lastTarget = Math.max(lastTarget, target);
    }
  });
  const taken = new Set(to);
  for (let c = lastSource + 1; c <= n; c++) {
    if (bagSize(bagsA.get(c)) < MIN_COLUMN_CELLS && !taken.has(c)) {
      to[c - 1] = c;
      taken.add(c);
    }
  }
  const removed: number[] = [];
  to.forEach((target, k) => {
    if (target === 0) removed.push(k + 1);
  });
  const added = new Set<number>();
  for (let c = 1; c <= m; c++) {
    if (taken.has(c) || (c > lastTarget && bagSize(bagsB.get(c)) < MIN_COLUMN_CELLS)) continue;
    added.add(c);
  }
  return { map: new PositionMap(to), removed, added };
}

// ---------------------------------------------------------------------------
// Comparing
// ---------------------------------------------------------------------------

interface SheetPair {
  readonly before: SheetIndex;
  readonly after: SheetIndex;
  readonly rows: PositionMap;
  readonly columns: ColumnMatch;
  /** For each row of the first version (0-based), its row in the second (0-based), or -1. */
  readonly rowPairs: Int32Array;
}

/** How alike two sheets are, 0 to 1, by the rows they share. */
function sheetLikeness(a: SheetIndex, b: SheetIndex): number {
  if (a.cells === 0 || b.cells === 0) return a.cells === b.cells ? 0.5 : 0;
  const bag = (index: SheetIndex) => {
    const counts = new Map<number, number>();
    for (const row of index.contents((col) => col)) if (row.key !== 0) counts.set(row.loose, (counts.get(row.loose) ?? 0) + 1);
    return counts;
  };
  return bagLikeness(bag(a), bag(b));
}

const lower = (name: string): string => name.toLowerCase();

/** Pairs the sheets: the same name first (Excel's sheet names ignore case), then a renamed sheet by what it holds. */
function pairSheets(before: readonly SheetIndex[], after: readonly SheetIndex[]): Map<SheetIndex, SheetIndex> {
  const pairs = new Map<SheetIndex, SheetIndex>();
  const free = new Set(after);
  for (const sheet of before) {
    const match = after.find((other) => free.has(other) && lower(other.name) === lower(sheet.name));
    if (match === undefined) continue;
    pairs.set(sheet, match);
    free.delete(match);
  }
  const options: { a: SheetIndex; b: SheetIndex; score: number }[] = [];
  for (const a of before) {
    if (pairs.has(a)) continue;
    for (const b of free) {
      const score = sheetLikeness(a, b) - Math.abs(a.sheet.index - b.sheet.index) * 1e-3;
      if (score >= 0.4) options.push({ a, b, score });
    }
  }
  options.sort((x, y) => y.score - x.score);
  for (const { a, b } of options) {
    if (pairs.has(a) || !free.has(b)) continue;
    pairs.set(a, b);
    free.delete(b);
  }
  return pairs;
}

function emptyCounts(): { -readonly [K in keyof SheetCounts]: SheetCounts[K] } {
  return { values: 0, formulas: 0, results: 0, rowsAdded: 0, rowsRemoved: 0, columnsAdded: 0, columnsRemoved: 0 };
}

/** One formula change running down a column, extended while the next row repeats it. */
interface Run {
  entry: CellEntry;
  readonly ids: { readonly before: number; readonly after: number };
  readonly from: { readonly before: string; readonly after: string };
  lastRow: number;
}

/** Builds the entries of one pair of sheets, in row order. */
class SheetComparer {
  readonly entries: DiffEntry[] = [];
  readonly counts = emptyCounts();
  unlisted = 0;
  /** Open runs, by column of the second version. */
  private readonly runs = new Map<number, Run>();
  /** Column of the first version for each column of the second. */
  private readonly oldColumn = new Map<number, number>();

  constructor(
    private readonly pair: SheetPair,
    private readonly sameFormula: (before: WorkbookCell, after: WorkbookCell) => boolean,
  ) {
    for (let c = 1; c <= pair.before.lastCol; c++) {
      const target = pair.columns.map.get(c);
      if (target !== undefined) this.oldColumn.set(target, c);
    }
  }

  private push(entry: DiffEntry): void {
    if (this.entries.length < MAX_ENTRIES) this.entries.push(entry);
    else this.unlisted++;
  }

  columns(side: "added" | "removed", columns: readonly number[]): void {
    const index = side === "added" ? this.pair.after : this.pair.before;
    for (const col of columns) {
      if (side === "added") this.counts.columnsAdded++;
      else this.counts.columnsRemoved++;
      this.push({ type: "columns", side, letters: columnLetters(col), cells: index.cellsInColumn(col) });
    }
  }

  rows(side: "added" | "removed", from: number, to: number): void {
    const index = side === "added" ? this.pair.after : this.pair.before;
    let cells = 0;
    const preview: RowsEntry["preview"][number][] = [];
    for (let row = from; row <= to; row++) {
      const list = index.rows.get(row) ?? [];
      cells += list.length;
      if (preview.length < PREVIEW_ROWS && list.length > 0) {
        preview.push({ row, cells: list.slice(0, PREVIEW_CELLS).map((cell) => ({ address: cell.ref.address, ...contentOf(cell) })) });
      }
    }
    if (side === "added") this.counts.rowsAdded += to - from + 1;
    else this.counts.rowsRemoved += to - from + 1;
    this.runs.clear();
    this.push({ type: "rows", side, from, to, preview, cells });
  }

  /** Two versions of one row. */
  row(oldRow: number, newRow: number): void {
    const { before, after, columns } = this.pair;
    const olds = new Map<number, WorkbookCell>();
    for (const cell of before.rows.get(oldRow) ?? []) {
      const col = columns.map.get(cell.ref.col);
      if (col !== undefined) olds.set(col, cell);
    }
    const news = new Map<number, WorkbookCell>();
    for (const cell of after.rows.get(newRow) ?? []) if (!columns.added.has(cell.ref.col)) news.set(cell.ref.col, cell);
    const cols = [...new Set([...olds.keys(), ...news.keys()])].sort((x, y) => x - y);
    for (const col of cols) {
      const a = olds.get(col);
      const b = news.get(col);
      const kind = this.kindOf(a, b);
      if (kind === undefined) continue;
      this.counts[kind === "value" ? "values" : kind === "formula" ? "formulas" : "results"]++;
      const at = { before: addressOf(oldRow, a?.ref.col ?? this.oldColumn.get(col) ?? col), after: addressOf(newRow, col) };
      const ids = { before: a === undefined ? 0 : before.idsOf(a).id, after: b === undefined ? 0 : after.idsOf(b).id };
      const run = this.runs.get(col);
      if (kind !== "value" && run !== undefined && run.entry.kind === kind && run.lastRow === newRow - 1 && run.ids.before === ids.before && run.ids.after === ids.after) {
        // The next copy of the same change down the column: the run's entry grows.
        run.lastRow = newRow;
        const grown: CellEntry = { ...run.entry, cells: run.entry.cells + 1, at: { before: `${run.from.before}:${at.before}`, after: `${run.from.after}:${at.after}` } };
        const position = this.entries.lastIndexOf(run.entry);
        if (position >= 0) this.entries[position] = grown;
        run.entry = grown;
        continue;
      }
      const old = contentOf(a);
      const now = contentOf(b);
      const entry: CellEntry = { type: "cell", kind, at, ...(old === undefined ? {} : { before: old }), ...(now === undefined ? {} : { after: now }), cells: 1 };
      this.push(entry);
      if (kind === "value") this.runs.delete(col);
      else this.runs.set(col, { entry, ids, from: at, lastRow: newRow });
    }
  }

  private kindOf(a: WorkbookCell | undefined, b: WorkbookCell | undefined): ChangeKind | undefined {
    if (a === undefined && b === undefined) return undefined;
    if (a?.formula === undefined && b?.formula === undefined) return a !== undefined && b !== undefined && sameValue(a.cached, b.cached) ? undefined : "value";
    if (a?.formula === undefined || b?.formula === undefined) return "formula";
    if (!this.sameFormula(a, b)) return "formula";
    return a.cached === undefined || b.cached === undefined || sameValue(a.cached, b.cached) ? undefined : "result";
  }
}

/** Runs of consecutive numbers, such as [3, 4, 5, 9] -> [[3, 5], [9, 9]]. */
function spans(numbers: readonly number[]): [number, number][] {
  const out: [number, number][] = [];
  for (const n of numbers) {
    const last = out.at(-1);
    if (last !== undefined && last[1] === n - 1) last[1] = n;
    else out.push([n, n]);
  }
  return out;
}

function comparePair(pair: SheetPair, sameFormula: (before: WorkbookCell, after: WorkbookCell) => boolean): SheetDiff {
  const comparer = new SheetComparer(pair, sameFormula);
  comparer.columns("removed", pair.columns.removed);
  comparer.columns("added", [...pair.columns.added].sort((x, y) => x - y));
  // Both versions in order: rows between two matched rows were removed (first version) or added (second).
  let nextNew = 1;
  let removed: number[] = [];
  const flush = (side: "added" | "removed", rows: readonly number[]) => {
    for (const [from, to] of spans(rows)) comparer.rows(side, from, to);
  };
  pair.rowPairs.forEach((target, i) => {
    if (target < 0) {
      removed.push(i + 1);
      return;
    }
    flush("removed", removed);
    removed = [];
    const added: number[] = [];
    for (; nextNew <= target; nextNew++) added.push(nextNew);
    flush("added", added);
    comparer.row(i + 1, target + 1);
    nextNew = target + 2;
  });
  flush("removed", removed);
  const rest: number[] = [];
  for (; nextNew <= pair.after.lastRow; nextNew++) rest.push(nextNew);
  flush("added", rest);
  return {
    before: pair.before.name,
    after: pair.after.name,
    status: comparer.entries.length + comparer.unlisted > 0 ? "changed" : "same",
    cells: pair.after.cells,
    counts: comparer.counts,
    entries: comparer.entries,
    unlisted: comparer.unlisted,
  };
}

/** The tabs of both versions when the sheets they share changed places. */
function reorderedTabs(olds: readonly SheetIndex[], news: readonly SheetIndex[], matched: ReadonlyMap<SheetIndex, SheetIndex>): TabOrder | undefined {
  const shared = new Set(matched.values());
  const places = news.filter((sheet) => shared.has(sheet));
  const moved = olds.flatMap((sheet) => matched.get(sheet) ?? []).some((sheet, i) => sheet !== places[i]);
  return moved ? { before: olds.map((sheet) => sheet.name), after: news.map((sheet) => sheet.name) } : undefined;
}

/** Compares two versions of a workbook. `before` is the older one. */
export function diffWorkbooks(before: DiffSource, after: DiffSource): WorkbookDiff {
  const interner = new Interner();
  const olds = before.sheets.map((sheet) => new SheetIndex(sheet, interner));
  const news = after.sheets.map((sheet) => new SheetIndex(sheet, interner));
  const matched = pairSheets(olds, news);
  const newName = new Map([...matched].map(([a, b]) => [lower(a.name), b.name]));

  /** Matched pairs by the second version's (lowercased) name. */
  const pairs = new Map<string, SheetPair>();
  for (const [a, b] of matched) {
    const columns = alignColumns(a, b);
    const rowPairs = alignRows(
      a.contents((col) => columns.map.get(col)),
      b.contents((col) => (columns.added.has(col) ? undefined : col)),
    );
    const to = new Int32Array(rowPairs.length);
    rowPairs.forEach((target, i) => (to[i] = target + 1));
    pairs.set(lower(b.name), { before: a, after: b, rows: new PositionMap(to), columns, rowPairs });
  }

  // A formula of the first version, written the way the second would hold it if only positions and names had changed.
  const placedBefore = (formula: string, own: SheetPair | undefined): string => {
    const renamed = renameSheets(formula, (sheet) => newName.get(lower(sheet)) ?? sheet);
    const pairOf = (sheet: string | undefined): SheetPair | undefined => (sheet === undefined ? own : pairs.get(lower(sheet)));
    const map: ReferenceMap = {
      row: (sheet, row, end) => {
        const pair = pairOf(sheet);
        return pair === undefined ? row : pair.rows.get(row, end);
      },
      col: (sheet, col, end) => {
        const pair = pairOf(sheet);
        return pair === undefined ? col : pair.columns.map.get(col, end);
      },
    };
    return placedFormula(renamed, map);
  };
  const asIs: ReferenceMap = { row: (_sheet, row) => row, col: (_sheet, col) => col };
  const placedAfter = (formula: string): string => placedFormula(renameSheets(formula, (sheet) => sheet), asIs);

  const byAfter = new Map<SheetIndex, SheetDiff>();
  for (const pair of pairs.values()) {
    const same = (a: WorkbookCell, b: WorkbookCell): boolean =>
      pair.before.idsOf(a).id === pair.after.idsOf(b).id || placedBefore(a.formula ?? "", pair) === placedAfter(b.formula ?? "");
    byAfter.set(pair.after, comparePair(pair, same));
  }
  const sheets: SheetDiff[] = news.map(
    (b) => byAfter.get(b) ?? { after: b.name, status: "added", cells: b.cells, counts: emptyCounts(), entries: [], unlisted: 0 },
  );
  for (const a of olds) {
    if (!matched.has(a)) sheets.push({ before: a.name, status: "removed", cells: a.cells, counts: emptyCounts(), entries: [], unlisted: 0 });
  }

  const names = diffNames(
    before.names,
    after.names,
    newName,
    (text, sheet) => placedBefore(text, sheet === undefined ? undefined : pairs.get(lower(sheet))),
    placedAfter,
  );
  const tabOrder = reorderedTabs(olds, news, matched);
  const same = names.length === 0 && tabOrder === undefined && sheets.every((sheet) => sheet.status === "same" && sheet.before === sheet.after);
  return { before: before.fileName, after: after.fileName, sheets, names, ...(tabOrder === undefined ? {} : { tabOrder }), same };
}

/** Defined names Excel keeps for itself. */
const INTERNAL_NAME = /^_xlnm\._FilterDatabase$/i;

function diffNames(
  before: readonly DefinedName[],
  after: readonly DefinedName[],
  newName: ReadonlyMap<string, string>,
  placeBefore: (text: string, sheet: string | undefined) => string,
  placeAfter: (text: string) => string,
): NameDiff[] {
  const keyOf = (name: string, sheet: string | undefined) => `${lower(name)}|${sheet === undefined ? "" : lower(sheet)}`;
  const olds = new Map<string, { readonly name: DefinedName; readonly scope: string | undefined }>();
  for (const name of before) {
    if (INTERNAL_NAME.test(name.name)) continue;
    const scope = name.sheet === undefined ? undefined : (newName.get(lower(name.sheet)) ?? name.sheet);
    olds.set(keyOf(name.name, scope), { name, scope });
  }
  const out: NameDiff[] = [];
  const seen = new Set<string>();
  for (const name of after) {
    if (INTERNAL_NAME.test(name.name)) continue;
    const key = keyOf(name.name, name.sheet);
    seen.add(key);
    const old = olds.get(key);
    const sheet = name.sheet === undefined ? {} : { sheet: name.sheet };
    if (old === undefined) out.push({ name: name.name, ...sheet, after: name.text, hidden: name.hidden });
    else if (placeBefore(old.name.text, old.scope) !== placeAfter(name.text)) {
      out.push({ name: name.name, ...sheet, before: old.name.text, after: name.text, hidden: name.hidden });
    }
  }
  for (const [key, { name, scope }] of olds) {
    if (!seen.has(key)) out.push({ name: name.name, ...(scope === undefined ? {} : { sheet: scope }), before: name.text, hidden: name.hidden });
  }
  return out;
}

function swapContent<T extends { readonly before?: U; readonly after?: U }, U>(entry: T): Omit<T, "before" | "after"> & { before?: U; after?: U } {
  const { before, after, ...rest } = entry;
  return { ...rest, ...(after === undefined ? {} : { before: after }), ...(before === undefined ? {} : { after: before }) };
}

/** The same diff read the other way round: what was added is removed, and before is after. */
export function reversedDiff(diff: WorkbookDiff): WorkbookDiff {
  const flip = (side: "added" | "removed"): "added" | "removed" => (side === "added" ? "removed" : "added");
  return {
    before: diff.after,
    after: diff.before,
    same: diff.same,
    names: diff.names.map((name) => swapContent(name)),
    ...(diff.tabOrder === undefined ? {} : { tabOrder: { before: diff.tabOrder.after, after: diff.tabOrder.before } }),
    sheets: diff.sheets.map(({ counts, entries, status, ...sheet }) => ({
      ...swapContent(sheet),
      status: status === "added" ? "removed" : status === "removed" ? "added" : status,
      counts: {
        ...counts,
        rowsAdded: counts.rowsRemoved,
        rowsRemoved: counts.rowsAdded,
        columnsAdded: counts.columnsRemoved,
        columnsRemoved: counts.columnsAdded,
      },
      entries: entries.map((entry): DiffEntry => {
        if (entry.type !== "cell") return { ...entry, side: flip(entry.side) };
        return { ...swapContent(entry), at: { before: entry.at.after, after: entry.at.before } };
      }),
    })),
  };
}
