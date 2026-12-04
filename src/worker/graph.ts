/**
 * Read-only precedent graph over a loaded workbook, for the worker.
 *
 * Direct precedents come from the HF_Instance the core built
 * (`getCellPrecedents`), with precedents reached through a defined name
 * resolved via `WorkbookModel.namedRanges`, as the fuzz engine does: HF
 * reports those as `sheet: -1` vertices. Cells loaded as values (including
 * Unsupported cells, which load their cached value) have no precedents.
 *
 * Range precedents are expanded through a per-sheet range index, so a range
 * costs the rows it covers plus the cells it holds. Reader counts never
 * expand ranges: each range adds +1/-1 row events per covered column, so a
 * column of running totals (`SUM($B$2:B2)`, `SUM($B$2:B3)`, ...) is counted
 * in O(n log n) instead of O(n^2).
 *
 * The graph never writes to the HF_Instance.
 */
import type { SimpleCellAddress, SimpleCellRange } from "hyperformula";
import type { CellKey, EarsOperand, EarsPredicate, EarsRuleAst, WorkbookCell, WorkbookModel } from "../core/contracts";
import type { HfInstance } from "../core/hf-parity";
import { SheetGrid } from "../core/workbook-grid";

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

interface SheetInfo {
  readonly name: string;
  readonly grid: SheetGrid<CellKey>;
  /** Largest stored 0-based row and column, -1 for an empty sheet. */
  readonly maxRow: number;
  readonly maxCol: number;
}

export class WorkbookGraph {
  /** Every model cell by key, in workbook order. */
  readonly cells = new Map<CellKey, WorkbookCell>();
  private readonly sheetIdByName = new Map<string, number>();
  private readonly sheets = new Map<number, SheetInfo>();
  private readonly rangeByLowerName = new Map<string, string>();
  private readonly nameByKey = new Map<CellKey, string>();
  private readonly directCache = new Map<CellKey, readonly CellKey[]>();
  private readonly singleCache = new Map<CellKey, readonly CellKey[]>();
  private readonly rangeCache = new Map<string, readonly CellKey[]>();
  private readonly targetCache = new Map<CellKey, readonly (SimpleCellAddress | SimpleCellRange)[]>();
  private readerCounts: Map<CellKey, number> | undefined;

  constructor(
    private readonly model: WorkbookModel,
    private readonly hf: HfInstance,
  ) {
    for (const sheet of model.sheets) {
      const id = hf.getSheetId(sheet.name);
      if (id === undefined) continue;
      this.sheetIdByName.set(sheet.name, id);
      const grid = new SheetGrid<CellKey>();
      let maxRow = -1;
      let maxCol = -1;
      for (const cell of sheet.cells) {
        const key = keyOf(cell.ref.sheet, cell.ref.address);
        this.cells.set(key, cell);
        grid.set(cell.ref.row - 1, cell.ref.col - 1, key);
        maxRow = Math.max(maxRow, cell.ref.row - 1);
        maxCol = Math.max(maxCol, cell.ref.col - 1);
      }
      this.sheets.set(id, { name: sheet.name, grid, maxRow, maxCol });
    }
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
    const cached = this.directCache.get(key);
    if (cached !== undefined) return cached;
    const found = new Set<CellKey>();
    for (const target of this.targets(key)) for (const cell of this.cellsIn(target)) if (cell !== key) found.add(cell);
    const result = [...found];
    this.directCache.set(key, result);
    return result;
  }

  /** Model cells the formula in `key` names one by one (`B4`, `Cash`), not through a range. */
  directSingles(key: CellKey): readonly CellKey[] {
    const cached = this.singleCache.get(key);
    if (cached !== undefined) return cached;
    const found = new Set<CellKey>();
    for (const target of this.targets(key)) {
      if (isRange(target)) continue;
      for (const cell of this.cellsIn(target)) if (cell !== key) found.add(cell);
    }
    const result = [...found];
    this.singleCache.set(key, result);
    return result;
  }

  /** Transitive precedents of `keys`, each start key included. */
  closure(keys: Iterable<CellKey>): Set<CellKey> {
    return new Set(this.distances(keys).keys());
  }

  /** Transitive precedents of `keys` with their breadth-first distance; start keys are at 0. */
  distances(keys: Iterable<CellKey>): Map<CellKey, number> {
    const depth = new Map<CellKey, number>();
    const queue: CellKey[] = [];
    for (const key of keys) {
      if (depth.has(key)) continue;
      depth.set(key, 0);
      queue.push(key);
    }
    for (let head = 0; head < queue.length; head++) {
      const next = queue[head];
      const level = (depth.get(next) ?? 0) + 1;
      for (const precedent of this.direct(next)) {
        if (depth.has(precedent)) continue;
        depth.set(precedent, level);
        queue.push(precedent);
      }
    }
    return depth;
  }

  /**
   * How many formula references read `key`: one per cell reference and one
   * per range reference that covers it. A formula that names a cell twice
   * counts twice; the input detection only asks whether the count is 0.
   */
  readers(key: CellKey): number {
    this.readerCounts ??= this.countReaders();
    return this.readerCounts.get(key) ?? 0;
  }

  hfAddress(key: CellKey): SimpleCellAddress | undefined {
    const cell = this.cells.get(key);
    if (cell === undefined) return undefined;
    const sheet = this.sheetIdByName.get(cell.ref.sheet);
    return sheet === undefined ? undefined : { sheet, row: cell.ref.row - 1, col: cell.ref.col - 1 };
  }

  /** HF precedents of the formula in `key`, names resolved to their ranges. Empty for value cells. */
  private targets(key: CellKey): readonly (SimpleCellAddress | SimpleCellRange)[] {
    const cached = this.targetCache.get(key);
    if (cached !== undefined) return cached;
    const address = this.hfAddress(key);
    let targets: (SimpleCellAddress | SimpleCellRange)[] = [];
    if (address !== undefined && this.hf.doesCellHaveFormula(address)) {
      targets = this.hf.getCellPrecedents(address).filter((t) => (isRange(t) ? t.start : t).sheet >= 0);
      targets.push(...this.namedTargets(address));
    }
    this.targetCache.set(key, targets);
    return targets;
  }

  private countReaders(): Map<CellKey, number> {
    const counts = new Map<CellKey, number>();
    /** `${sheet}:${col}` -> row -> net change in covering ranges at that row. */
    const events = new Map<string, Map<number, number>>();
    for (const [formulaKey, cell] of this.cells) {
      if (cell.formula === undefined) continue;
      for (const target of this.targets(formulaKey)) {
        if (!isRange(target)) {
          for (const key of this.cellsIn(target)) if (key !== formulaKey) counts.set(key, (counts.get(key) ?? 0) + 1);
          continue;
        }
        const sheet = this.sheets.get(target.start.sheet);
        if (sheet === undefined) continue;
        const r1 = Math.max(0, Math.min(target.start.row, target.end.row));
        const r2 = Math.min(sheet.maxRow, Math.max(target.start.row, target.end.row));
        const c1 = Math.max(0, Math.min(target.start.col, target.end.col));
        const c2 = Math.min(sheet.maxCol, Math.max(target.start.col, target.end.col));
        for (let col = c1; col <= c2 && r1 <= r2; col++) {
          const id = `${target.start.sheet}:${col}`;
          let column = events.get(id);
          if (column === undefined) {
            column = new Map();
            events.set(id, column);
          }
          column.set(r1, (column.get(r1) ?? 0) + 1);
          column.set(r2 + 1, (column.get(r2 + 1) ?? 0) - 1);
        }
      }
    }
    for (const [id, column] of events) {
      const [sheetId, col] = id.split(":").map(Number);
      const sheet = this.sheets.get(sheetId);
      if (sheet === undefined) continue;
      const rows = [...column.keys()].sort((a, b) => a - b);
      let open = 0;
      for (let i = 0; i < rows.length - 1; i++) {
        open += column.get(rows[i]) ?? 0;
        if (open <= 0) continue;
        for (const key of sheet.grid.inRange(rows[i], col, rows[i + 1] - 1, col)) counts.set(key, (counts.get(key) ?? 0) + open);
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

  private cellsIn(target: SimpleCellAddress | SimpleCellRange): readonly CellKey[] {
    if (!isRange(target)) {
      const sheet = this.sheets.get(target.sheet);
      const key = sheet?.grid.get(target.row, target.col);
      return key === undefined ? [] : [key];
    }
    const { start, end } = target;
    const cacheKey = `${start.sheet}:${start.row}:${start.col}:${end.row}:${end.col}`;
    const cached = this.rangeCache.get(cacheKey);
    if (cached !== undefined) return cached;
    const result = this.sheets.get(start.sheet)?.grid.inRange(start.row, start.col, end.row, end.col) ?? [];
    this.rangeCache.set(cacheKey, result);
    return result;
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
