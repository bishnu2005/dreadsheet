/**
 * Instant_Scan: structural diagnostics for a loaded workbook, before the
 * analyst writes any EARS rule or runs a fuzz job.
 *
 * 1. Circular reference loops. The precedent graph comes from HyperFormula's
 *    `getCellPrecedents()`. Range precedents expand to the cells inside them,
 *    clamped to the sheet's populated bounds, so `A:A` costs no more than the
 *    populated part of column A. Precedents through a defined name are
 *    followed through the name (HyperFormula reports them as `sheet: -1`
 *    vertices). Tarjan's algorithm finds the strongly connected components.
 *    Every component of two or more cells is a loop, and so is a single cell
 *    with an edge to itself.
 * 2. Merged-cell traps. A data table is a header row of at least two text
 *    labels in contiguous columns, followed by at least two rows with a value
 *    in those columns. Every merged range that overlaps a table is a trap.
 * 3. Lost leading zeros. A table column whose header names an identifier
 *    (`Invoice No`, `Customer ID`, `SKU`; never a count such as `Number of
 *    Customers` or a period such as `Month Number`) and whose data shows
 *    positive evidence of stripped zeros: zero-padded text next to shorter
 *    IDs, numbers shown through a zero-padding format (`000000`), or a
 *    fixed-width code (ZIP, SKU) holding numbers shorter than its widest value.
 *
 * Only formula cells can be in a loop (a value cell has no precedents), so
 * graph nodes are the cells HyperFormula holds as formulas. Cells loaded
 * from Excel's cache (Unsupported constructs, read errors) are not nodes.
 *
 * Reads the WorkbookModel and the HF_Instance and writes neither. Call after
 * every `hf.batch()` has returned. Same inputs give the same report.
 */
import type { SimpleCellAddress, SimpleCellRange } from "hyperformula";
import type {
  CircularLoop,
  InstantScanReport,
  LostLeadingZerosFinding,
  MergedCellTrap,
  WorkbookCell,
  WorkbookModel,
  WorkbookSheet,
} from "./contracts";
import type { HfInstance } from "./hf-parity";
import { calledFunctions } from "./preflight-scanner";
import { SheetGrid as RangeIndex } from "./workbook-grid";

export const MERGED_CELL_TIP = "Use Center Across Selection instead of merging so filters and lookups keep working.";

/** Functions whose presence makes a loop a possible guarded iteration. */
export const BRANCHING_FUNCTIONS: readonly string[] = Object.freeze(["IF", "IFS", "IFERROR", "SWITCH"]);

/** Header tokens that mark an identifier column on their own, matched case-insensitively as whole tokens. */
export const IDENTIFIER_TOKENS: readonly string[] = Object.freeze([
  "invoice",
  "inv",
  "doc",
  "bill",
  "voucher",
  "ref",
  "code",
  "id",
  "gstin",
  "pan",
  "hsn",
  "sku",
  "zip",
  "postal",
  "postcode",
  "upc",
  "ean",
  "gtin",
]);

/**
 * Nouns after which a number word ("no", "number", "num", "nbr", "#") names an
 * identifier: "Account No", "Order #". On its own, or after a calendar or
 * count word ("Month Number", "Number of Customers"), a number word is not one.
 */
export const ID_NOUNS: readonly string[] = Object.freeze([
  "account",
  "acct",
  "order",
  "employee",
  "emp",
  "customer",
  "cust",
  "client",
  "member",
  "document",
  "reference",
  "policy",
  "ticket",
  "part",
  "item",
  "serial",
  "product",
  "batch",
  "lot",
  "tracking",
  "transaction",
  "txn",
  "receipt",
  "case",
  "claim",
  "contract",
  "vendor",
  "supplier",
  "registration",
  "license",
  "licence",
  "vehicle",
  "student",
  "patient",
  "phone",
  "mobile",
  "folio",
  "cheque",
  "check",
  "card",
  "tax",
  "vat",
]);

const BRANCHING_SET: ReadonlySet<string> = new Set(BRANCHING_FUNCTIONS);
const IDENTIFIER_SET: ReadonlySet<string> = new Set(IDENTIFIER_TOKENS);
const ID_NOUN_SET: ReadonlySet<string> = new Set(ID_NOUNS);
const NUMBER_WORDS: ReadonlySet<string> = new Set(["no", "number", "num", "nbr", "#"]);
/** Codes with a fixed number of digits, so a shorter number in the column shows a stripped leading zero. */
const FIXED_WIDTH_TOKENS: ReadonlySet<string> = new Set(["zip", "postal", "postcode", "pin", "sku", "upc", "ean", "gtin"]);
/** Fewest digits a fixed-width code needs before a shorter value counts as evidence. */
const MIN_FIXED_WIDTH = 5;

const LOOKUP_MISS =
  'Excel strips leading zeros from numeric IDs, so VLOOKUP, XLOOKUP, and MATCH silently miss when one side holds "00142" and the other 142.';

// ---------------------------------------------------------------------------
// Sheet index
// ---------------------------------------------------------------------------

/** 1-based inclusive rectangle. */
interface Rect {
  readonly r1: number;
  readonly c1: number;
  readonly r2: number;
  readonly c2: number;
}

interface SheetGrid {
  readonly sheet: WorkbookSheet;
  readonly hfId: number | undefined;
  readonly cellAt: ReadonlyMap<string, WorkbookCell>;
  /** Stored columns per row, ascending. */
  readonly rowCols: ReadonlyMap<number, readonly number[]>;
  /** Stored rows per column, ascending. */
  readonly colRows: ReadonlyMap<number, readonly number[]>;
  /** Parsed merged ranges, ordered by top row, then left column. */
  readonly merges: readonly Rect[];
  /** Populated bounds over stored cells; 0 for an empty sheet. */
  readonly maxRow: number;
  readonly maxCol: number;
}

function pos(row: number, col: number): string {
  return `${row}:${col}`;
}

function columnLetters(col: number): string {
  let letters = "";
  for (let n = col; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
  return letters;
}

function columnNumber(letters: string): number {
  let col = 0;
  for (const ch of letters.toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64);
  return col;
}

const RANGE_TEXT = /^\$?([A-Za-z]{1,3})\$?([1-9]\d*)(?::\$?([A-Za-z]{1,3})\$?([1-9]\d*))?$/;

/** Parses `A1` or `A1:B2` (with or without `$`), corners in any order. */
function parseRect(text: string): Rect | undefined {
  const match = RANGE_TEXT.exec(text.trim());
  if (match === null) return undefined;
  const ca = columnNumber(match[1]);
  const ra = Number(match[2]);
  const cb = match[3] === undefined ? ca : columnNumber(match[3]);
  const rb = match[4] === undefined ? ra : Number(match[4]);
  return { r1: Math.min(ra, rb), c1: Math.min(ca, cb), r2: Math.max(ra, rb), c2: Math.max(ca, cb) };
}

function rectText(rect: Rect): string {
  return `${columnLetters(rect.c1)}${rect.r1}:${columnLetters(rect.c2)}${rect.r2}`;
}

function intersects(a: Rect, b: Rect): boolean {
  return a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;
}

function pushTo<V>(map: Map<number, V[]>, key: number, value: V): void {
  const list = map.get(key);
  if (list === undefined) map.set(key, [value]);
  else list.push(value);
}

function buildGrid(sheet: WorkbookSheet, hf: HfInstance): SheetGrid {
  const cellAt = new Map<string, WorkbookCell>();
  const rowCols = new Map<number, number[]>();
  const colRows = new Map<number, number[]>();
  let maxRow = 0;
  let maxCol = 0;
  for (const cell of sheet.cells) {
    const { row, col } = cell.ref;
    cellAt.set(pos(row, col), cell);
    pushTo(rowCols, row, col);
    pushTo(colRows, col, row);
    maxRow = Math.max(maxRow, row);
    maxCol = Math.max(maxCol, col);
  }
  for (const list of rowCols.values()) list.sort((a, b) => a - b);
  for (const list of colRows.values()) list.sort((a, b) => a - b);
  const merges = sheet.merges
    .map(parseRect)
    .filter((rect): rect is Rect => rect !== undefined)
    .sort((a, b) => a.r1 - b.r1 || a.c1 - b.c1 || a.r2 - b.r2 || a.c2 - b.c2);
  return { sheet, hfId: hf.getSheetId(sheet.name), cellAt, rowCols, colRows, merges, maxRow, maxCol };
}

/** A literal text cell with visible text. */
function labelText(cell: WorkbookCell | undefined): string | undefined {
  if (cell === undefined || cell.formula !== undefined || cell.readError !== undefined) return undefined;
  if (typeof cell.cached !== "string") return undefined;
  const text = cell.cached.trim();
  return text === "" ? undefined : text;
}

function quoteSheet(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

// ---------------------------------------------------------------------------
// Circular reference loops
// ---------------------------------------------------------------------------

interface GraphNode {
  readonly cell: WorkbookCell;
  readonly grid: SheetGrid;
  /** HyperFormula sheet id. */
  readonly sheet: number;
}

interface PrecedentGraph {
  /** Nodes in workbook order: sheet order, then row, then column. */
  readonly nodes: readonly GraphNode[];
  /** Direct precedents of each node, ascending node index, no duplicates. */
  readonly precedents: readonly (readonly number[])[];
}

function isRange(value: SimpleCellAddress | SimpleCellRange): value is SimpleCellRange {
  return "start" in value && "end" in value;
}

function buildGraph(grids: readonly SheetGrid[], hf: HfInstance): PrecedentGraph {
  const nodes: GraphNode[] = [];
  const nodeAt = new Map<number, Map<string, number>>();
  /** Formula nodes of each HF sheet by 0-based position, for range expansion. */
  const nodeGrid = new Map<number, RangeIndex<number>>();

  for (const grid of grids) {
    const sheet = grid.hfId;
    if (sheet === undefined) continue;
    const at = new Map<string, number>();
    const index = new RangeIndex<number>();
    const formulaCells = grid.sheet.cells
      .filter((cell) => cell.formula !== undefined && cell.readError === undefined)
      .sort((a, b) => a.ref.row - b.ref.row || a.ref.col - b.ref.col);
    for (const cell of formulaCells) {
      if (!hf.doesCellHaveFormula({ sheet, row: cell.ref.row - 1, col: cell.ref.col - 1 })) continue;
      at.set(pos(cell.ref.row, cell.ref.col), nodes.length);
      index.set(cell.ref.row - 1, cell.ref.col - 1, nodes.length);
      nodes.push({ cell, grid, sheet });
    }
    nodeAt.set(sheet, at);
    nodeGrid.set(sheet, index);
  }

  const rangeCache = new Map<string, readonly number[]>();
  /**
   * Formula nodes inside an HF range, in row-major order. The range index only
   * visits populated rows, so `A:A` (end row Infinity) costs the populated
   * part of column A and a range over value cells costs one lookup per row.
   */
  const expandRange = (range: SimpleCellRange): readonly number[] => {
    const index = nodeGrid.get(range.start.sheet);
    if (index === undefined) return [];
    const key = `${range.start.sheet}:${range.start.row}:${range.start.col}:${range.end.row}:${range.end.col}`;
    const cached = rangeCache.get(key);
    if (cached !== undefined) return cached;
    const found = index.inRange(range.start.row, range.start.col, range.end.row, range.end.col);
    rangeCache.set(key, found);
    return found;
  };

  const nameCache = new Map<string, readonly number[]>();
  /** `open` holds the names being expanded, so names that refer to each other terminate. */
  const targetsOf = (target: SimpleCellAddress | SimpleCellRange, open: Set<string>): readonly number[] => {
    if (isRange(target)) return expandRange(target);
    if (target.sheet >= 0) {
      const node = nodeAt.get(target.sheet)?.get(pos(target.row + 1, target.col + 1));
      return node === undefined ? [] : [node];
    }
    // A named-expression vertex: follow its own precedents.
    const key = `${target.sheet}:${target.row}:${target.col}`;
    const cached = nameCache.get(key);
    if (cached !== undefined) return cached;
    if (open.has(key)) return [];
    open.add(key);
    let inner: (SimpleCellAddress | SimpleCellRange)[];
    try {
      inner = hf.getCellPrecedents(target);
    } catch {
      // P11 guards this in CI: a HyperFormula release that rejects name vertices would miss loops through names.
      inner = [];
    }
    const found = new Set<number>();
    for (const next of inner) for (const node of targetsOf(next, open)) found.add(node);
    open.delete(key);
    const result = [...found].sort((a, b) => a - b);
    // A nested name may have skipped an enclosing open name, so only the outermost result is complete.
    if (open.size === 0) nameCache.set(key, result);
    return result;
  };

  const precedents = nodes.map(({ cell, sheet }) => {
    const found = new Set<number>();
    for (const target of hf.getCellPrecedents({ sheet, row: cell.ref.row - 1, col: cell.ref.col - 1 })) {
      for (const node of targetsOf(target, new Set())) found.add(node);
    }
    return [...found].sort((a, b) => a - b);
  });
  return { nodes, precedents };
}

/** Tarjan's strongly connected components, iterative so long chains cannot overflow the call stack. */
function stronglyConnected(edges: readonly (readonly number[])[]): number[][] {
  const count = edges.length;
  const index = new Array<number>(count).fill(-1);
  const low = new Array<number>(count).fill(0);
  const onStack = new Array<boolean>(count).fill(false);
  const stack: number[] = [];
  const components: number[][] = [];
  let next = 0;

  for (let root = 0; root < count; root++) {
    if (index[root] !== -1) continue;
    index[root] = low[root] = next++;
    stack.push(root);
    onStack[root] = true;
    const frames: { node: number; edge: number }[] = [{ node: root, edge: 0 }];
    while (frames.length > 0) {
      const frame = frames[frames.length - 1];
      const v = frame.node;
      if (frame.edge < edges[v].length) {
        const w = edges[v][frame.edge++];
        if (index[w] === -1) {
          index[w] = low[w] = next++;
          stack.push(w);
          onStack[w] = true;
          frames.push({ node: w, edge: 0 });
        } else if (onStack[w]) {
          low[v] = Math.min(low[v], index[w]);
        }
        continue;
      }
      frames.pop();
      if (frames.length > 0) {
        const parent = frames[frames.length - 1].node;
        low[parent] = Math.min(low[parent], low[v]);
      }
      if (low[v] !== index[v]) continue;
      const component: number[] = [];
      for (;;) {
        const w = stack.pop();
        if (w === undefined) break;
        onStack[w] = false;
        component.push(w);
        if (w === v) break;
      }
      components.push(component.sort((a, b) => a - b));
    }
  }
  return components;
}

/** Shortest path from `from` (excluded) to the first node meeting `isGoal`, breadth-first. */
function shortestPath(
  from: number,
  isGoal: (node: number) => boolean,
  next: ReadonlyMap<number, readonly number[]>,
): number[] {
  const parent = new Map<number, number>([[from, from]]);
  const queue = [from];
  for (let head = 0; head < queue.length; head++) {
    const node = queue[head];
    for (const step of next.get(node) ?? []) {
      if (parent.has(step)) continue;
      parent.set(step, node);
      if (isGoal(step)) {
        const path = [step];
        for (let at = node; at !== from; at = parent.get(at) ?? from) path.push(at);
        return path.reverse();
      }
      queue.push(step);
    }
  }
  return [];
}

/**
 * A closed walk along calculation order (precedent to dependent) that starts
 * at the first member in workbook order and visits every member. For a
 * simple cycle this is the cycle itself; in a denser component it moves to
 * the nearest unvisited member each time, then returns to the start.
 */
function closedWalk(members: readonly number[], precedents: readonly (readonly number[])[]): number[] {
  const start = members[0];
  if (members.length === 1) return [start, start];
  const inLoop = new Set(members);
  const dependents = new Map<number, number[]>(members.map((member) => [member, []]));
  for (const member of members) {
    for (const precedent of precedents[member]) {
      if (inLoop.has(precedent)) dependents.get(precedent)?.push(member);
    }
  }
  const walk = [start];
  const seen = new Set([start]);
  let current = start;
  while (seen.size < members.length) {
    const path = shortestPath(current, (node) => !seen.has(node), dependents);
    if (path.length === 0) break;
    for (const node of path) {
      walk.push(node);
      seen.add(node);
    }
    current = path[path.length - 1];
  }
  const back = shortestPath(current, (node) => node === start, dependents);
  walk.push(...(back.length === 0 ? [start] : back));
  return walk;
}

/** Nearest text label to the left in the same row, else above in the same column; "" when none. */
function nearbyLabel(grid: SheetGrid, row: number, col: number): string {
  const mergedLabel = (fits: (rect: Rect) => boolean, distance: (rect: Rect) => number): [string, number] | undefined => {
    let best: [string, number] | undefined;
    for (const rect of grid.merges) {
      if (!fits(rect)) continue;
      const text = labelText(grid.cellAt.get(pos(rect.r1, rect.c1)));
      if (text !== undefined && (best === undefined || distance(rect) < best[1])) best = [text, distance(rect)];
    }
    return best;
  };
  const nearestStored = (indices: readonly number[] | undefined, before: number, at: (i: number) => WorkbookCell | undefined): [string, number] | undefined => {
    if (indices === undefined) return undefined;
    for (let i = indices.length - 1; i >= 0; i--) {
      if (indices[i] >= before) continue;
      const text = labelText(at(indices[i]));
      if (text !== undefined) return [text, before - indices[i]];
    }
    return undefined;
  };
  const pick = (a: [string, number] | undefined, b: [string, number] | undefined): string | undefined => {
    if (a === undefined) return b?.[0];
    if (b === undefined) return a[0];
    return a[1] <= b[1] ? a[0] : b[0];
  };

  const left = pick(
    nearestStored(grid.rowCols.get(row), col, (c) => grid.cellAt.get(pos(row, c))),
    mergedLabel((rect) => rect.r1 <= row && rect.r2 >= row && rect.c2 < col, (rect) => col - rect.c2),
  );
  if (left !== undefined) return left;
  const above = pick(
    nearestStored(grid.colRows.get(col), row, (r) => grid.cellAt.get(pos(r, col))),
    mergedLabel((rect) => rect.c1 <= col && rect.c2 >= col && rect.r2 < row, (rect) => row - rect.r2),
  );
  return above ?? "";
}

function findLoops(graph: PrecedentGraph): CircularLoop[] {
  const { nodes, precedents } = graph;
  const found: { first: number; loop: CircularLoop }[] = [];
  for (const members of stronglyConnected(precedents)) {
    const first = members[0];
    if (members.length === 1 && !precedents[first].includes(first)) continue;

    const walk = closedWalk(members, precedents);
    const order = [...new Set(walk)];
    const crossSheet = new Set(order.map((node) => nodes[node].cell.ref.sheet)).size > 1;
    const labelOf = new Map<number, string>(
      order.map((node) => {
        const { grid, cell } = nodes[node];
        return [node, nearbyLabel(grid, cell.ref.row, cell.ref.col)];
      }),
    );
    const step = (node: number): string => {
      const { ref } = nodes[node].cell;
      const address = crossSheet ? `${quoteSheet(ref.sheet)}!${ref.address}` : ref.address;
      const label = labelOf.get(node) ?? "";
      return label === "" ? address : `${label} (${address})`;
    };
    const firstRef = nodes[first].cell.ref;
    found.push({
      first,
      loop: {
        id: `loop:${firstRef.sheet}!${firstRef.address}`,
        cells: order.map((node) => nodes[node].cell.ref),
        labels: order.map((node) => labelOf.get(node) ?? ""),
        chainText: walk.map(step).join(" -> "),
        isPossibleLoop: order.some((node) =>
          calledFunctions(nodes[node].cell.formula ?? "").some((name) => BRANCHING_SET.has(name)),
        ),
        intentional: false,
      },
    });
  }
  // Tarjan emits components in completion order; report them in workbook order of their first member.
  return found.sort((a, b) => a.first - b.first).map(({ loop }) => loop);
}

// ---------------------------------------------------------------------------
// Data tables
// ---------------------------------------------------------------------------

interface DataTable {
  readonly grid: SheetGrid;
  readonly headerRow: number;
  readonly firstCol: number;
  readonly lastCol: number;
  readonly lastRow: number;
  /** Section title rows between the blocks of the table ("Overflow stock" after a blank spacer row). */
  readonly sections: readonly number[];
}

function tableRect(table: DataTable): Rect {
  return { r1: table.headerRow, c1: table.firstCol, r2: table.lastRow, c2: table.lastCol };
}

/** Merged ranges covering each row, clamped to the populated rows. */
function mergesByRow(grid: SheetGrid): Map<number, Rect[]> {
  const byRow = new Map<number, Rect[]>();
  for (const rect of grid.merges) {
    const last = Math.min(rect.r2, Math.max(grid.maxRow, rect.r1));
    for (let row = rect.r1; row <= last; row++) {
      const list = byRow.get(row);
      if (list === undefined) byRow.set(row, [rect]);
      else list.push(rect);
    }
  }
  return byRow;
}

/** Contiguous occupied column runs of a row; merged ranges count as occupied. */
function occupiedRuns(row: number, grid: SheetGrid, merged: ReadonlyMap<number, Rect[]>): [number, number][] {
  const spans: [number, number][] = [
    ...(grid.rowCols.get(row) ?? []).map((col): [number, number] => [col, col]),
    ...(merged.get(row) ?? []).map((rect): [number, number] => [rect.c1, rect.c2]),
  ].sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  const runs: [number, number][] = [];
  for (const [start, end] of spans) {
    const last = runs[runs.length - 1];
    if (last !== undefined && start <= last[1] + 1) last[1] = Math.max(last[1], end);
    else runs.push([start, end]);
  }
  return runs;
}

function rowHasValueIn(row: number, first: number, last: number, grid: SheetGrid, merged: ReadonlyMap<number, Rect[]>): boolean {
  if ((grid.rowCols.get(row) ?? []).some((col) => col >= first && col <= last)) return true;
  return (merged.get(row) ?? []).some((rect) => rect.c1 <= last && rect.c2 >= first);
}

/** Blank spacer rows a table continues across. */
const MAX_SPACER_ROWS = 3;

type ValueKind = "number" | "text" | "other";

/** What a stored cell holds, by its value (a formula by its cached value). */
function kindAt(grid: SheetGrid, row: number, col: number): ValueKind | undefined {
  const cell = grid.cellAt.get(pos(row, col));
  if (cell === undefined) return undefined;
  if (typeof cell.cached === "number") return "number";
  if (typeof cell.cached === "string") return cell.cached.trim() === "" ? undefined : "text";
  return cell.formula !== undefined || cell.cached !== null ? "other" : undefined;
}

/**
 * Whether `row` reads as another data row of the table whose last data row
 * is `model`: values in at least half of the columns `model` fills, mostly
 * of the same kinds (numbers where it has numbers, text where it has text).
 * A repeated header row of text labels over number columns does not match.
 */
function sameShape(grid: SheetGrid, row: number, model: number, first: number, last: number): boolean {
  let width = 0;
  let filled = 0;
  let shared = 0;
  let sameKind = 0;
  for (let col = first; col <= last; col++) {
    const a = kindAt(grid, model, col);
    const b = kindAt(grid, row, col);
    if (a !== undefined) width++;
    if (b !== undefined) filled++;
    if (a !== undefined && b !== undefined) {
      shared++;
      if (a === b) sameKind++;
    }
  }
  return filled >= 2 && shared >= Math.ceil(width / 2) && sameKind >= Math.ceil(shared * 0.75);
}

/** A section title row: exactly one text label (or one merged range) in the table's columns. */
function isSectionLabel(grid: SheetGrid, row: number, first: number, last: number, merged: ReadonlyMap<number, Rect[]>): boolean {
  const stored = (grid.rowCols.get(row) ?? []).filter((col) => col >= first && col <= last);
  const spans = (merged.get(row) ?? []).filter((rect) => rect.c1 <= last && rect.c2 >= first);
  if (stored.length !== 1 || spans.length > 1) return false;
  return labelText(grid.cellAt.get(pos(row, stored[0]))) !== undefined;
}

/**
 * Tables top to bottom. A header candidate is a run in which every stored
 * cell is a text label and at least two are; rows already claimed by a table
 * above cannot start another one. A table continues across up to
 * MAX_SPACER_ROWS blank rows, and one section title row after them, when the
 * rows below are shaped like its data rows: one report with spacer rows
 * between its blocks is one table, so merged cells and IDs in every block
 * are checked.
 */
function findTables(grid: SheetGrid): DataTable[] {
  const merged = mergesByRow(grid);
  const tables: DataTable[] = [];
  const rows = [...grid.rowCols.keys()].sort((a, b) => a - b);
  for (const row of rows) {
    for (const [first, last] of occupiedRuns(row, grid, merged)) {
      const stored = (grid.rowCols.get(row) ?? []).filter((col) => col >= first && col <= last);
      const labels = stored.filter((col) => labelText(grid.cellAt.get(pos(row, col))) !== undefined);
      if (labels.length < 2 || labels.length !== stored.length) continue;
      const header: Rect = { r1: row, c1: first, r2: row, c2: last };
      if (tables.some((table) => intersects(tableRect(table), header))) continue;
      let lastRow = row;
      const sections: number[] = [];
      for (;;) {
        while (rowHasValueIn(lastRow + 1, first, last, grid, merged)) lastRow++;
        if (lastRow - row < 2) break;
        let next = lastRow + 1;
        let gap = 0;
        while (gap < MAX_SPACER_ROWS && !rowHasValueIn(next, first, last, grid, merged)) {
          next++;
          gap++;
        }
        if (gap === 0 || !rowHasValueIn(next, first, last, grid, merged)) break;
        let section: number | undefined;
        if (!sameShape(grid, next, lastRow, first, last) && isSectionLabel(grid, next, first, last, merged)) {
          section = next;
          next++;
        }
        if (!sameShape(grid, next, lastRow, first, last)) break;
        if (section !== undefined) sections.push(section);
        lastRow = next;
      }
      if (lastRow - row >= 2) tables.push({ grid, headerRow: row, firstCol: first, lastCol: last, lastRow, sections });
    }
  }
  return tables;
}

function findMergedTraps(grid: SheetGrid, tables: readonly DataTable[]): MergedCellTrap[] {
  const traps: MergedCellTrap[] = [];
  const seen = new Set<string>();
  for (const rect of grid.merges) {
    if (rect.r1 === rect.r2 && rect.c1 === rect.c2) continue;
    const range = rectText(rect);
    if (seen.has(range)) continue;
    // A merged section title between two blocks of a table is a heading, not a data cell.
    const table = tables.find((candidate) => intersects(tableRect(candidate), rect) && !(rect.r1 === rect.r2 && candidate.sections.includes(rect.r1)));
    if (table === undefined) continue;
    seen.add(range);
    traps.push({
      id: `merge:${grid.sheet.name}!${range}`,
      sheet: grid.sheet.name,
      range,
      headerRow: table.headerRow,
      tip: MERGED_CELL_TIP,
    });
  }
  return traps;
}

// ---------------------------------------------------------------------------
// Lost leading zeros
// ---------------------------------------------------------------------------

/** Lowercase word tokens: `InvoiceNo` -> invoice, no; `GSTINNumber` -> gstin, number; `SKU-12` -> sku, 12; `Ref #` -> ref, #. */
function headerTokens(header: string): string[] {
  const split = header.replace(/([a-z])([A-Z])/g, "$1 $2").replace(/([A-Z]+)([A-Z][a-z])/g, "$1 $2");
  return (split.match(/[A-Za-z]+|[0-9]+|#/g) ?? []).map((token) => token.toLowerCase());
}

/**
 * Whether a header names an identifier column. An identifier token anywhere
 * (`Customer ID`, `SKU`, `ZIP`) or a number word right after an ID noun
 * (`Account No`). Never a count (`Number of Customers`, `No. of Dependents`,
 * `# of Units`) or a period (`Month Number`, `Week Number`).
 */
export function isIdentifierHeader(header: string): boolean {
  const tokens = headerTokens(header);
  if (tokens.length >= 2 && NUMBER_WORDS.has(tokens[0]) && tokens[1] === "of") return false;
  if (tokens.some((token) => IDENTIFIER_SET.has(token))) return true;
  return tokens.some((token, i) => i > 0 && NUMBER_WORDS.has(token) && ID_NOUN_SET.has(tokens[i - 1]));
}

function isFixedWidthHeader(header: string): boolean {
  return headerTokens(header).some((token) => FIXED_WIDTH_TOKENS.has(token));
}

/** Digits a zero-padding number format shows, e.g. 6 for `000000` or 5 for `00000-0000`; undefined otherwise. */
function paddedFormatWidth(numFmt: string | undefined): number | undefined {
  const bare = numFmt?.replace(/"[^"]*"/g, "").trim();
  if (bare === undefined || !/^0{2,}(?:-0+)*$/.test(bare)) return undefined;
  return bare.split("-")[0].length;
}

/** Date and time formats hold serial numbers, not IDs. Quoted text, `[...]` sections, and escapes are ignored. */
function isDateFormat(numFmt: string | undefined): boolean {
  if (numFmt === undefined) return false;
  const bare = numFmt
    .replace(/"[^"]*"/g, "")
    .replace(/\[[^\]]*\]/g, "")
    .replace(/[\\_*]./g, "");
  return /[dmyhs]/i.test(bare);
}

function digitLength(value: number): number | undefined {
  return Number.isSafeInteger(value) && value >= 0 ? String(value).length : undefined;
}

function shown(cell: WorkbookCell): string {
  return typeof cell.cached === "string" ? JSON.stringify(cell.cached) : String(cell.cached);
}

function byRow(a: WorkbookCell, b: WorkbookCell): number {
  return a.ref.row - b.ref.row;
}

function lostZerosIn(table: DataTable, col: number, header: string): LostLeadingZerosFinding | undefined {
  const { grid } = table;
  const numbers: WorkbookCell[] = [];
  const digitText: WorkbookCell[] = [];
  for (let row = table.headerRow + 1; row <= table.lastRow; row++) {
    const cell = grid.cellAt.get(pos(row, col));
    if (cell === undefined || cell.formula !== undefined || cell.readError !== undefined) continue;
    if (typeof cell.cached === "number" && !isDateFormat(cell.numFmt)) numbers.push(cell);
    else if (typeof cell.cached === "string" && /^\d+$/.test(cell.cached.trim())) digitText.push(cell);
  }
  const digits = (cell: WorkbookCell): string => String(cell.cached).trim();
  const padded = new Set(digitText.filter((cell) => /^0\d/.test(digits(cell))));
  const width = [...padded].reduce((max, cell) => Math.max(max, digits(cell).length), 0);
  const shorterText = digitText.filter((cell) => !padded.has(cell) && digits(cell).length < width);
  const shorterNumbers = numbers.filter((cell) => {
    const length = typeof cell.cached === "number" ? digitLength(cell.cached) : undefined;
    return length !== undefined && length < width;
  });

  // Plain numbers in an ID column are flagged only on positive evidence that zeros were stripped:
  // zero-padded text beside them, a zero-padding number format, or a fixed-width code with shorter values.
  // Sequential IDs (101, 102) and mixed number/text IDs without padding are not evidence.
  let first: string;
  let affected: WorkbookCell[];
  const firstPadded = [...padded][0];
  const formatted = numbers.filter((cell) => {
    const width = paddedFormatWidth(cell.numFmt);
    const length = typeof cell.cached === "number" ? digitLength(cell.cached) : undefined;
    return width !== undefined && length !== undefined && length < width;
  });
  const widest = [...numbers, ...digitText].reduce<WorkbookCell | undefined>(
    (best, cell) => (best === undefined || digits(cell).length > digits(best).length ? cell : best),
    undefined,
  );
  const fixedWidth = widest === undefined ? 0 : digits(widest).length;
  const shortCodes =
    isFixedWidthHeader(header) && fixedWidth >= MIN_FIXED_WIDTH
      ? numbers.filter((cell) => {
          const length = typeof cell.cached === "number" ? digitLength(cell.cached) : undefined;
          return length !== undefined && length < fixedWidth;
        })
      : [];
  if (firstPadded !== undefined && shorterNumbers.length + shorterText.length > 0) {
    const shorter = [...shorterNumbers, ...shorterText].sort(byRow)[0];
    first =
      `"${header}" holds zero-padded IDs (${shown(firstPadded)} in ${firstPadded.ref.address}) next to shorter IDs ` +
      `(${shown(shorter)} in ${shorter.ref.address}) that look like they lost their leading zeros.`;
    affected = [...numbers, ...shorterText];
  } else if (formatted.length > 0) {
    const cell = formatted[0];
    const width = paddedFormatWidth(cell.numFmt) ?? 0;
    first =
      `"${header}" stores IDs as numbers shown with leading zeros (${shown(cell)} in ${cell.ref.address} uses the format ` +
      `${cell.numFmt ?? ""}), so text lookups for "${digits(cell).padStart(width, "0")}" miss.`;
    affected = formatted;
  } else if (shortCodes.length > 0 && widest !== undefined) {
    const cell = shortCodes[0];
    first =
      `"${header}" is a fixed-width code, but ${shown(cell)} in ${cell.ref.address} has fewer digits than ` +
      `${shown(widest)} in ${widest.ref.address}, so it looks like it lost its leading zeros.`;
    affected = shortCodes;
  } else {
    return undefined;
  }
  const sheet = grid.sheet.name;
  const column = columnLetters(col);
  return {
    id: `zeros:${sheet}!${column}${table.headerRow}`,
    sheet,
    column,
    header,
    affectedCells: affected.sort(byRow).map((cell) => cell.ref),
    reason: `${first} ${LOOKUP_MISS}`,
  };
}

function findLostLeadingZeros(tables: readonly DataTable[]): LostLeadingZerosFinding[] {
  const findings: LostLeadingZerosFinding[] = [];
  for (const table of tables) {
    for (let col = table.firstCol; col <= table.lastCol; col++) {
      const header = labelText(table.grid.cellAt.get(pos(table.headerRow, col)));
      if (header === undefined || !isIdentifierHeader(header)) continue;
      const finding = lostZerosIn(table, col, header);
      if (finding !== undefined) findings.push(finding);
    }
  }
  return findings;
}

// ---------------------------------------------------------------------------
// Entry point
// ---------------------------------------------------------------------------

/**
 * Structural diagnostics for a loaded workbook: circular reference loops,
 * merged ranges inside data tables, and identifier columns that lose
 * leading zeros. Pure and deterministic; reads `model` and `hf` only.
 */
export function runInstantScan(model: WorkbookModel, hf: HfInstance): InstantScanReport {
  const grids = model.sheets.map((sheet) => buildGrid(sheet, hf));
  const loops = findLoops(buildGraph(grids, hf));
  const mergedTraps: MergedCellTrap[] = [];
  const lostLeadingZeros: LostLeadingZerosFinding[] = [];
  for (const grid of grids) {
    const tables = findTables(grid);
    mergedTraps.push(...findMergedTraps(grid, tables));
    lostLeadingZeros.push(...findLostLeadingZeros(tables));
  }
  return {
    loops,
    mergedTraps,
    lostLeadingZeros,
    counts: { loops: loops.length, mergedTraps: mergedTraps.length, lostLeadingZeros: lostLeadingZeros.length },
  };
}
