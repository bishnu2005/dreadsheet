/**
 * The stored cells of one workbook model, found by position or by key.
 *
 * Every module that walks precedents needs "which cells are in this range"
 * and "which cell is this key". A `Map` with a key string and an object per
 * cell costs about 150 bytes a cell, and two modules each kept one: 100 MB
 * on a 350,000-cell workbook. Here a cell is a small integer (its position
 * in workbook order) and each sheet holds three typed arrays, about 3 bytes
 * a cell, so one index per model serves the fuzz engine, the patch verifier,
 * and the worker's precedent graph (`cellIndexOf`).
 *
 * Rows and columns are 0-based, as in HyperFormula addresses. Pure TypeScript.
 */
import type { CellKey, WorkbookCell, WorkbookModel } from "./contracts";

/** Cells packed per row and column; Excel has 16,384 columns. */
const COLUMN_SPAN = 16_384;

interface SheetCells {
  readonly name: string;
  /** Stored rows, ascending, and where each one's cells start in `cols` (one extra entry ends the last row). */
  readonly rows: Uint32Array;
  readonly starts: Uint32Array;
  /** Columns of the stored cells, row by row, ascending within a row. */
  readonly cols: Uint16Array;
  /** Cell id of each entry of `cols`; `undefined` when it is `first` plus the position. */
  readonly ids: Uint32Array | undefined;
  readonly first: number;
  /** Largest stored row and column, -1 for an empty sheet. */
  readonly maxRow: number;
  readonly maxCol: number;
}

/** First index in ascending `items[from..to)` whose value is `>= target`. */
function lowerBound(items: Uint32Array | Uint16Array, target: number, from: number, to: number): number {
  let lo = from;
  let hi = to;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (items[mid] < target) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

function indexSheet(name: string, cells: readonly WorkbookCell[], list: WorkbookCell[]): SheetCells {
  const first = list.length;
  let ordered = true;
  for (let i = 1; i < cells.length && ordered; i++) {
    const a = cells[i - 1].ref;
    const b = cells[i].ref;
    if (a.row > b.row || (a.row === b.row && a.col >= b.col)) ordered = false;
  }
  let sorted: readonly WorkbookCell[] = cells;
  let ids: Uint32Array | undefined;
  if (ordered) {
    for (const cell of cells) list.push(cell);
  } else {
    // Cells out of row order (an edit added one), or two at one address: the last one wins, at the first one's place.
    const idAt = new Map<number, number>();
    for (const cell of cells) {
      const at = cell.ref.row * COLUMN_SPAN + cell.ref.col;
      const known = idAt.get(at);
      if (known !== undefined) {
        list[known] = cell;
        continue;
      }
      idAt.set(at, list.length);
      list.push(cell);
    }
    const order = [...idAt].sort((a, b) => a[0] - b[0]).map(([, id]) => id);
    ids = Uint32Array.from(order);
    sorted = order.map((id) => list[id]);
  }
  const cols = new Uint16Array(sorted.length);
  const rows: number[] = [];
  const starts: number[] = [];
  let maxCol = -1;
  sorted.forEach(({ ref }, i) => {
    const row = ref.row - 1;
    if (rows.length === 0 || rows[rows.length - 1] !== row) {
      rows.push(row);
      starts.push(i);
    }
    cols[i] = ref.col - 1;
    if (ref.col - 1 > maxCol) maxCol = ref.col - 1;
  });
  starts.push(sorted.length);
  return { name, rows: Uint32Array.from(rows), starts: Uint32Array.from(starts), cols, ids, first, maxRow: rows.length === 0 ? -1 : rows[rows.length - 1], maxCol };
}

/** Row (0-based) and column (0-based) of an A1 address without `$`, or `undefined`. */
function parseAddress(address: string): { readonly row: number; readonly col: number } | undefined {
  let col = 0;
  let i = 0;
  for (; i < address.length && i < 3; i++) {
    const code = address.charCodeAt(i);
    if (code < 65 || code > 90) break;
    col = col * 26 + (code - 64);
  }
  if (i === 0 || i === address.length) return undefined;
  let row = 0;
  for (let j = i; j < address.length; j++) {
    const digit = address.charCodeAt(j) - 48;
    if (digit < 0 || digit > 9 || (j === i && digit === 0)) return undefined;
    row = row * 10 + digit;
  }
  return col > COLUMN_SPAN ? undefined : { row: row - 1, col: col - 1 };
}

export class CellIndex {
  /** Every cell by id, in workbook order. */
  private readonly list: WorkbookCell[] = [];
  private readonly sheets: SheetCells[] = [];
  private readonly positionByName = new Map<string, number>();

  constructor(model: Pick<WorkbookModel, "sheets">) {
    model.sheets.forEach((sheet, position) => {
      this.sheets.push(indexSheet(sheet.name, sheet.cells, this.list));
      this.positionByName.set(sheet.name, position);
    });
  }

  /** How many cells the model stores. Ids run from 0 to `size - 1`, in workbook order. */
  get size(): number {
    return this.list.length;
  }

  /** Position of a sheet in the workbook, by its exact name. */
  sheetPosition(name: string): number | undefined {
    return this.positionByName.get(name);
  }

  /** Largest stored row and column of a sheet, -1 for an empty one. */
  extent(position: number): { readonly maxRow: number; readonly maxCol: number } {
    const sheet = this.sheets[position];
    return { maxRow: sheet?.maxRow ?? -1, maxCol: sheet?.maxCol ?? -1 };
  }

  cellOf(id: number): WorkbookCell {
    return this.list[id];
  }

  keyOf(id: number): CellKey {
    const { sheet, address } = this.list[id].ref;
    return `${sheet}!${address}`;
  }

  /** The id of the cell stored at a position, or -1. */
  idAt(position: number, row: number, col: number): number {
    const sheet = this.sheets[position];
    if (sheet === undefined || !(row >= 0) || !(col >= 0) || col >= COLUMN_SPAN || sheet.rows.length === 0) return -1;
    const { rows, starts, cols } = sheet;
    // Most sheets store every row from the first one on, so the row is usually at its own offset.
    const guess = row - rows[0];
    const r = guess >= 0 && guess < rows.length && rows[guess] === row ? guess : lowerBound(rows, row, 0, rows.length);
    if (r >= rows.length || rows[r] !== row) return -1;
    const at = lowerBound(cols, col, starts[r], starts[r + 1]);
    if (at >= starts[r + 1] || cols[at] !== col) return -1;
    return sheet.ids === undefined ? sheet.first + at : sheet.ids[at];
  }

  /** The id of `Sheet!A1` (exact sheet name, upper-case address, no `$`), or -1. */
  idOf(key: CellKey): number {
    const bang = key.lastIndexOf("!");
    const position = bang < 0 ? undefined : this.positionByName.get(key.slice(0, bang));
    if (position === undefined) return -1;
    const at = parseAddress(key.slice(bang + 1));
    return at === undefined ? -1 : this.idAt(position, at.row, at.col);
  }

  /** The id of a cell of this model, or of a model with the same cells (a patched copy), or -1. */
  idOfCell(cell: WorkbookCell): number {
    const position = this.positionByName.get(cell.ref.sheet);
    return position === undefined ? -1 : this.idAt(position, cell.ref.row - 1, cell.ref.col - 1);
  }

  get(key: CellKey): WorkbookCell | undefined {
    const id = this.idOf(key);
    return id < 0 ? undefined : this.list[id];
  }

  has(key: CellKey): boolean {
    return this.idOf(key) >= 0;
  }

  *keys(): IterableIterator<CellKey> {
    for (let id = 0; id < this.list.length; id++) yield this.keyOf(id);
  }

  /** Every cell with its key, in workbook order. */
  *[Symbol.iterator](): IterableIterator<[CellKey, WorkbookCell]> {
    for (let id = 0; id < this.list.length; id++) yield [this.keyOf(id), this.list[id]];
  }

  /** Every formula cell with its key, in workbook order. */
  *formulas(): IterableIterator<[CellKey, WorkbookCell]> {
    for (let id = 0; id < this.list.length; id++) if (this.list[id].formula !== undefined) yield [this.keyOf(id), this.list[id]];
  }

  /**
   * Ids of the cells inside the inclusive rectangle, row by row, left to
   * right. Bounds may be in any order and may be infinite (`A:A` ends at row
   * Infinity in HyperFormula); negative bounds are clamped to 0.
   */
  inRange(position: number, rowA: number, colA: number, rowB: number, colB: number): number[] {
    const found: number[] = [];
    const sheet = this.sheets[position];
    const r1 = Math.max(0, Math.min(rowA, rowB));
    const r2 = Math.max(rowA, rowB);
    const c1 = Math.max(0, Math.min(colA, colB));
    const c2 = Math.max(colA, colB);
    if (sheet === undefined || !(r1 <= r2) || !(c1 <= c2)) return found;
    const { rows, starts, cols, ids, first } = sheet;
    for (let r = lowerBound(rows, r1, 0, rows.length); r < rows.length && rows[r] <= r2; r++) {
      const end = starts[r + 1];
      for (let at = lowerBound(cols, c1, starts[r], end); at < end && cols[at] <= c2; at++) found.push(ids === undefined ? first + at : ids[at]);
    }
    return found;
  }

  /** Workbook order of two ids: sheet, then row, then column. */
  compare(a: number, b: number): number {
    const x = this.list[a].ref;
    const y = this.list[b].ref;
    if (x.sheet !== y.sheet) return (this.positionByName.get(x.sheet) ?? 0) - (this.positionByName.get(y.sheet) ?? 0);
    return x.row - y.row || x.col - y.col;
  }
}

const INDEXES = new WeakMap<WorkbookModel["sheets"], CellIndex>();

/** The one `CellIndex` of a model. Models are never mutated, so it lives as long as the model's sheets do. */
export function cellIndexOf(model: Pick<WorkbookModel, "sheets">): CellIndex {
  let index = INDEXES.get(model.sheets);
  if (index === undefined) {
    index = new CellIndex(model);
    INDEXES.set(model.sheets, index);
  }
  return index;
}
