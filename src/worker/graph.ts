/**
 * Read-only precedent graph over a loaded workbook, for the worker.
 *
 * Direct precedents come from the HF_Instance the core built
 * (`getCellPrecedents`), with precedents reached through a defined name
 * resolved via `WorkbookModel.namedRanges`, as the fuzz engine does: HF
 * reports those as `sheet: -1` vertices. Cells loaded as values (including
 * Unsupported cells, which load their cached value) have no precedents.
 *
 * Range precedents are expanded through the model's cell index, so a range
 * costs the rows it covers plus the cells it holds. Reader counts never
 * expand ranges: each range adds +1/-1 row events per covered column, so a
 * column of running totals (`SUM($B$2:B2)`, `SUM($B$2:B3)`, ...) is counted
 * in O(n log n) instead of O(n^2).
 *
 * Cells are small integers here (`core/cell-index.ts`), and a key string is
 * built only for a caller that asks for one: a consolidation total over
 * 260,000 cells used to leave a 260,000-entry `Map` of strings behind every
 * time something asked what it reads. Only formula cells are remembered.
 *
 * The graph never writes to the HF_Instance.
 */
import type { SimpleCellAddress, SimpleCellRange } from "hyperformula";
import { type CellIndex, cellIndexOf } from "../core/cell-index";
import type { CellKey, EarsOperand, EarsPredicate, EarsRuleAst, WorkbookCell, WorkbookModel } from "../core/contracts";
import type { HfInstance } from "../core/hf-parity";

/** `Runway!$B$5` or `'Side Sheet'!$A$1`: a defined name that refers to one cell. */
const SINGLE_CELL_RANGE = /^(?:'((?:[^']|'')*)'|([^'!]+))!\$?([A-Za-z]{1,3})\$?(\d+)$/;

export function keyOf(sheet: string, address: string): CellKey {
  return `${sheet}!${address}`;
}

export function columnLetters(index0: number): string {
  let letters = "";
  for (let n = index0 + 1; n > 0; n = Math.floor((n - 1) / 26)) {
    letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
  }
  return letters;
}

function isRange(target: SimpleCellAddress | SimpleCellRange): target is SimpleCellRange {
  return "start" in target && "end" in target;
}

/** Every operand of a rule that names a cell or a defined name. */
export function ruleOperands(ast: EarsRuleAst): EarsOperand[] {
  const found: EarsOperand[] = [ast.subject];
  const visit = (predicate: EarsPredicate): void => {
    switch (predicate.kind) {
      case "compare":
        found.push(predicate.left, predicate.right);
        return;
      case "isNumber":
      case "isError":
        found.push(predicate.operand);
        return;
      case "and":
      case "or":
        predicate.clauses.forEach(visit);
        return;
      case "not":
        visit(predicate.clause);
        return;
      case "monotonic":
        found.push(predicate.subject, predicate.input);
        return;
      case "conservation_sum":
        found.push(predicate.subject, ...predicate.operands);
        return;
    }
  };
  if (ast.trigger !== undefined) visit(ast.trigger);
  visit(ast.assertion);
  return found.filter((operand) => operand.kind === "cell" || operand.kind === "name");
}

/** One range a formula reads, shared by every formula that reads the same one; its cells are listed on first use. */
interface RangeTarget {
  readonly sheet: number;
  readonly r1: number;
  readonly c1: number;
  readonly r2: number;
  readonly c2: number;
  ids: readonly number[] | undefined;
}

/** What a formula reads, in the engine's order: a cell id, or a range. Empty cells read one by one are left out. */
type Target = number | RangeTarget;

const NONE: readonly number[] = Object.freeze([]);
const NO_TARGETS: readonly Target[] = Object.freeze([]);

/**
 * The cells some start cells read, through any number of formulas, with the
 * breadth-first distance of each (start cells are at 0). Keys come out in
 * breadth-first order. A start key the workbook stores no cell for counts.
 */
export class Reach {
  /** Distance plus one of every cell id; 0 for a cell that is not reached. */
  private readonly depth: Int32Array;
  /** Reached cells in order: a cell id, or `-1 - i` for `unknown[i]`. */
  private readonly order: number[] = [];
  private readonly unknown: CellKey[] = [];

  constructor(
    private readonly cells: CellIndex,
    starts: Iterable<CellKey>,
    direct: (id: number) => readonly number[],
  ) {
    const depth = new Int32Array(cells.size);
    for (const key of starts) {
      const id = cells.idOf(key);
      if (id >= 0) {
        if (depth[id] !== 0) continue;
        depth[id] = 1;
        this.order.push(id);
      } else if (!this.unknown.includes(key)) {
        this.unknown.push(key);
        this.order.push(-this.unknown.length);
      }
    }
    for (let head = 0; head < this.order.length; head++) {
      const id = this.order[head];
      if (id < 0) continue;
      const level = depth[id] + 1;
      for (const precedent of direct(id)) {
        if (depth[precedent] !== 0) continue;
        depth[precedent] = level;
        this.order.push(precedent);
      }
    }
    this.depth = depth;
  }

  get size(): number {
    return this.order.length;
  }

  hasId(id: number): boolean {
    return id >= 0 && this.depth[id] !== 0;
  }

  /** Whether a cell of the workbook (or of a patched copy of it) is reached. */
  hasCell(cell: WorkbookCell): boolean {
    return this.hasId(this.cells.idOfCell(cell));
  }

  has(key: CellKey): boolean {
    return this.get(key) !== undefined;
  }

  /** The distance of `key` from the nearest start cell; `undefined` when it is not reached. */
  get(key: CellKey): number | undefined {
    const id = this.cells.idOf(key);
    if (id < 0) return this.unknown.includes(key) ? 0 : undefined;
    return this.depth[id] === 0 ? undefined : this.depth[id] - 1;
  }

  /** The distance of a reached cell by id; -1 for a cell that is not reached. */
  depthOf(id: number): number {
    return this.depth[id] - 1;
  }

  /** Ids of the reached cells the workbook stores, in order. */
  *ids(): IterableIterator<number> {
    for (const id of this.order) if (id >= 0) yield id;
  }

  *[Symbol.iterator](): IterableIterator<CellKey> {
    for (const id of this.order) yield id < 0 ? this.unknown[-1 - id] : this.cells.keyOf(id);
  }
}

export class WorkbookGraph {
  /** Every model cell by key, in workbook order. */
  readonly cells: CellIndex;
  private readonly sheetIdByName = new Map<string, number>();
  /** HF sheet id -> position of the sheet in the workbook. */
  private readonly positionById = new Map<number, number>();
  private readonly rangeByLowerName = new Map<string, string>();
  private readonly nameByKey = new Map<CellKey, string>();
  private readonly targetCache = new Map<number, readonly Target[]>();
  private readonly directCache = new Map<number, readonly number[]>();
  private readonly ranges = new Map<string, RangeTarget>();
  private readerCounts: Uint32Array | undefined;

  constructor(
    private readonly model: WorkbookModel,
    private readonly hf: HfInstance,
  ) {
    this.cells = cellIndexOf(model);
    model.sheets.forEach((sheet, position) => {
      const id = hf.getSheetId(sheet.name);
      if (id === undefined) return;
      this.sheetIdByName.set(sheet.name, id);
      this.positionById.set(id, position);
    });
    for (const named of model.namedRanges) {
      const lower = named.name.toLowerCase();
      if (!this.rangeByLowerName.has(lower)) this.rangeByLowerName.set(lower, named.range);
      const key = this.singleCellKey(named.range);
      if (key !== undefined && this.cells.has(key) && !this.nameByKey.has(key)) this.nameByKey.set(key, named.name);
    }
  }

  /** The defined name that refers to exactly this cell, if any. */
  nameOf(key: CellKey): string | undefined {
    return this.nameByKey.get(key);
  }

  /** Whether a defined name refers to exactly the cell `id`. */
  isNamed(id: number): boolean {
    return this.nameByKey.size > 0 && this.nameByKey.has(this.cells.keyOf(id));
  }

  /** Cell key of a defined name that refers to one cell of the model. */
  nameKey(name: string): CellKey | undefined {
    const range = this.rangeByLowerName.get(name.toLowerCase());
    if (range === undefined) return undefined;
    const key = this.singleCellKey(range);
    return key !== undefined && this.cells.has(key) ? key : undefined;
  }

  operandKey(operand: EarsOperand): CellKey | undefined {
    if (operand.kind === "cell") return keyOf(operand.ref.sheet, operand.ref.address);
    if (operand.kind === "name") return this.nameKey(operand.name);
    return undefined;
  }

  /** Model cells the formula in `key` reads directly, through cells, ranges, and names. Empty for value cells. */
  direct(key: CellKey): readonly CellKey[] {
    return this.directIds(this.cells.idOf(key)).map((id) => this.cells.keyOf(id));
  }

  /** How many cells `direct` lists. */
  directCount(key: CellKey): number {
    return this.directIds(this.cells.idOf(key)).length;
  }

  /** Model cells the formula in `key` names one by one (`B4`, `Cash`), not through a range. */
  directSingles(key: CellKey): readonly CellKey[] {
    return this.singleIds(this.cells.idOf(key)).map((id) => this.cells.keyOf(id));
  }

  /** `directSingles` by cell id. */
  singleIds(id: number): readonly number[] {
    const targets = this.targets(id);
    if (targets.length === 0) return NONE;
    return [...new Set(targets.filter((target): target is number => typeof target === "number" && target !== id))];
  }

  /** Transitive precedents of `keys`, each start key included, with their breadth-first distance. */
  closure(keys: Iterable<CellKey>): Reach {
    return new Reach(this.cells, keys, (id) => this.directIds(id));
  }

  /**
   * How many formula references read `key`: one per cell reference and one
   * per range reference that covers it. A formula that names a cell twice
   * counts twice; the input detection only asks whether the count is 0.
   */
  readers(key: CellKey): number {
    return this.readersOfId(this.cells.idOf(key));
  }

  /** `readers` by cell id. */
  readersOfId(id: number): number {
    this.readerCounts ??= this.countReaders();
    return id < 0 ? 0 : this.readerCounts[id];
  }

  hfAddress(key: CellKey): SimpleCellAddress | undefined {
    const cell = this.cells.get(key);
    return cell === undefined ? undefined : this.addressOf(cell);
  }

  private addressOf(cell: WorkbookCell): SimpleCellAddress | undefined {
    const sheet = this.sheetIdByName.get(cell.ref.sheet);
    return sheet === undefined ? undefined : { sheet, row: cell.ref.row - 1, col: cell.ref.col - 1 };
  }

  /** `direct` by cell id. */
  private directIds(id: number): readonly number[] {
    const targets = this.targets(id);
    if (targets.length === 0) return NONE;
    const cached = this.directCache.get(id);
    if (cached !== undefined) return cached;
    const found = new Set<number>();
    for (const target of targets) {
      if (typeof target === "number") {
        if (target !== id) found.add(target);
      } else {
        for (const cell of this.idsIn(target)) if (cell !== id) found.add(cell);
      }
    }
    const result = [...found];
    this.directCache.set(id, result);
    return result;
  }

  /** HF precedents of the formula cell `id`, names resolved to their ranges. Empty for value cells. */
  private targets(id: number): readonly Target[] {
    if (id < 0) return NO_TARGETS;
    const cached = this.targetCache.get(id);
    if (cached !== undefined) return cached;
    const cell = this.cells.cellOf(id);
    const address = cell.formula === undefined ? undefined : this.addressOf(cell);
    if (address === undefined || !this.hf.doesCellHaveFormula(address)) return NO_TARGETS;
    const targets: Target[] = [];
    const add = (target: SimpleCellAddress | SimpleCellRange): void => {
      const one = this.target(target);
      if (one !== undefined) targets.push(one);
    };
    for (const target of this.hf.getCellPrecedents(address)) if ((isRange(target) ? target.start : target).sheet >= 0) add(target);
    this.namedTargets(address).forEach(add);
    this.targetCache.set(id, targets);
    return targets;
  }

  /** A precedent as the graph keeps it; `undefined` for a single cell the workbook stores nothing in. */
  private target(target: SimpleCellAddress | SimpleCellRange): Target | undefined {
    if (!isRange(target)) {
      const position = this.positionById.get(target.sheet);
      const id = position === undefined ? -1 : this.cells.idAt(position, target.row, target.col);
      return id < 0 ? undefined : id;
    }
    const { start, end } = target;
    const text = `${start.sheet}:${start.row}:${start.col}:${end.row}:${end.col}`;
    let range = this.ranges.get(text);
    if (range === undefined) {
      range = { sheet: start.sheet, r1: start.row, c1: start.col, r2: end.row, c2: end.col, ids: undefined };
      this.ranges.set(text, range);
    }
    return range;
  }

  private idsIn(range: RangeTarget): readonly number[] {
    if (range.ids === undefined) {
      const position = this.positionById.get(range.sheet);
      range.ids = position === undefined ? NONE : this.cells.inRange(position, range.r1, range.c1, range.r2, range.c2);
    }
    return range.ids;
  }

  private countReaders(): Uint32Array {
    const counts = new Uint32Array(this.cells.size);
    /** `${sheet}:${col}` -> row -> net change in covering ranges at that row. */
    const events = new Map<string, Map<number, number>>();
    for (let formula = 0; formula < this.cells.size; formula++) {
      if (this.cells.cellOf(formula).formula === undefined) continue;
      for (const target of this.targets(formula)) {
        if (typeof target === "number") {
          if (target !== formula) counts[target]++;
          continue;
        }
        const position = this.positionById.get(target.sheet);
        if (position === undefined) continue;
        const { maxRow, maxCol } = this.cells.extent(position);
        const r1 = Math.max(0, Math.min(target.r1, target.r2));
        const r2 = Math.min(maxRow, Math.max(target.r1, target.r2));
        const c1 = Math.max(0, Math.min(target.c1, target.c2));
        const c2 = Math.min(maxCol, Math.max(target.c1, target.c2));
        for (let col = c1; col <= c2 && r1 <= r2; col++) {
          const at = `${position}:${col}`;
          let column = events.get(at);
          if (column === undefined) {
            column = new Map();
            events.set(at, column);
          }
          column.set(r1, (column.get(r1) ?? 0) + 1);
          column.set(r2 + 1, (column.get(r2 + 1) ?? 0) - 1);
        }
      }
    }
    for (const [at, column] of events) {
      const [position, col] = at.split(":").map(Number);
      const rows = [...column.keys()].sort((a, b) => a - b);
      let open = 0;
      for (let i = 0; i < rows.length - 1; i++) {
        open += column.get(rows[i]) ?? 0;
        if (open <= 0) continue;
        for (const id of this.cells.inRange(position, rows[i], col, rows[i + 1] - 1, col)) counts[id] += open;
      }
    }
    return counts;
  }

  private singleCellKey(range: string): CellKey | undefined {
    const match = SINGLE_CELL_RANGE.exec(range.trim());
    if (match === null) return undefined;
    const sheet = match[1] !== undefined ? match[1].replace(/''/g, "'") : match[2];
    const model = this.model.sheets.find((candidate) => candidate.name.toLowerCase() === sheet.toLowerCase());
    if (model === undefined) return undefined;
    return keyOf(model.name, `${match[3].toUpperCase()}${match[4]}`);
  }

  private namedTargets(address: SimpleCellAddress): (SimpleCellAddress | SimpleCellRange)[] {
    if (this.rangeByLowerName.size === 0) return [];
    const formula = this.hf.getCellFormula(address);
    if (formula === undefined) return [];
    let names: string[];
    try {
      names = this.hf.getNamedExpressionsFromFormula(formula);
    } catch {
      return [];
    }
    const targets: (SimpleCellAddress | SimpleCellRange)[] = [];
    for (const name of names) {
      const range = this.rangeByLowerName.get(name.toLowerCase());
      if (range === undefined) continue; // TRUE/FALSE and other HF-only names
      const parsed = this.parseRange(range, address.sheet) ?? this.parseAddress(range, address.sheet);
      if (parsed !== undefined) targets.push(parsed);
    }
    return targets;
  }

  private parseAddress(text: string, contextSheet: number): SimpleCellAddress | undefined {
    try {
      return this.hf.simpleCellAddressFromString(text, contextSheet);
    } catch {
      return undefined;
    }
  }

  private parseRange(text: string, contextSheet: number): SimpleCellRange | undefined {
    try {
      return this.hf.simpleCellRangeFromString(text, contextSheet);
    } catch {
      return undefined;
    }
  }
}
