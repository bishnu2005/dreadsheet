/**
 * Read-only precedent graph over a loaded workbook, for the worker.
 *
 * Direct precedents come from the HF_Instance the core built
 * (`getCellPrecedents`), with precedents reached through a defined name
 * resolved via `WorkbookModel.namedRanges`, as the fuzz engine does: HF
 * reports those as `sheet: -1` vertices. Cells loaded as values (including
 * Unsupported cells, which load their cached value) have no precedents.
 *
 * The graph never writes to the HF_Instance.
 */
import type { SimpleCellAddress, SimpleCellRange } from "hyperformula";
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

export class WorkbookGraph {
  /** Every model cell by key, in workbook order. */
  readonly cells = new Map<CellKey, WorkbookCell>();
  private readonly sheetIdByName = new Map<string, number>();
  private readonly sheetNameById = new Map<number, string>();
  private readonly cellsBySheetId = new Map<number, WorkbookCell[]>();
  private readonly rangeByLowerName = new Map<string, string>();
  private readonly nameByKey = new Map<CellKey, string>();
  private readonly directCache = new Map<CellKey, readonly CellKey[]>();
  private readonly rangeCache = new Map<string, readonly CellKey[]>();
  private readerCounts: Map<CellKey, number> | undefined;

  constructor(
    private readonly model: WorkbookModel,
    private readonly hf: HfInstance,
  ) {
    for (const sheet of model.sheets) {
      const id = hf.getSheetId(sheet.name);
      if (id === undefined) continue;
      this.sheetIdByName.set(sheet.name, id);
      this.sheetNameById.set(id, sheet.name);
      this.cellsBySheetId.set(id, [...sheet.cells]);
      for (const cell of sheet.cells) this.cells.set(keyOf(cell.ref.sheet, cell.ref.address), cell);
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

  /** Model cells the formula in `key` reads directly. Empty for value cells. */
  direct(key: CellKey): readonly CellKey[] {
    const cached = this.directCache.get(key);
    if (cached !== undefined) return cached;
    const address = this.hfAddress(key);
    let result: CellKey[] = [];
    if (address !== undefined && this.hf.doesCellHaveFormula(address)) {
      const targets = this.hf.getCellPrecedents(address).filter((t) => (isRange(t) ? t.start : t).sheet >= 0);
      targets.push(...this.namedTargets(address));
      const found = new Set<CellKey>();
      for (const target of targets) for (const cell of this.cellsIn(target)) if (cell !== key) found.add(cell);
      result = [...found];
    }
    this.directCache.set(key, result);
    return result;
  }

  /** Transitive precedents of `keys`, each start key included. */
  closure(keys: Iterable<CellKey>): Set<CellKey> {
    const seen = new Set<CellKey>();
    const pending = [...keys];
    for (let next = pending.pop(); next !== undefined; next = pending.pop()) {
      if (seen.has(next)) continue;
      seen.add(next);
      for (const precedent of this.direct(next)) if (!seen.has(precedent)) pending.push(precedent);
    }
    return seen;
  }

  /** How many formula cells read `key` directly. */
  readers(key: CellKey): number {
    if (this.readerCounts === undefined) {
      const counts = new Map<CellKey, number>();
      for (const [formulaKey, cell] of this.cells) {
        if (cell.formula === undefined) continue;
        for (const precedent of this.direct(formulaKey)) counts.set(precedent, (counts.get(precedent) ?? 0) + 1);
      }
      this.readerCounts = counts;
    }
    return this.readerCounts.get(key) ?? 0;
  }

  hfAddress(key: CellKey): SimpleCellAddress | undefined {
    const cell = this.cells.get(key);
    if (cell === undefined) return undefined;
    const sheet = this.sheetIdByName.get(cell.ref.sheet);
    return sheet === undefined ? undefined : { sheet, row: cell.ref.row - 1, col: cell.ref.col - 1 };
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
      const sheet = this.sheetNameById.get(target.sheet);
      if (sheet === undefined) return [];
      const key = keyOf(sheet, `${columnLetters(target.col)}${target.row + 1}`);
      return this.cells.has(key) ? [key] : [];
    }
    const { start, end } = target;
    const cacheKey = `${start.sheet}:${start.row}:${start.col}:${end.row}:${end.col}`;
    const cached = this.rangeCache.get(cacheKey);
    if (cached !== undefined) return cached;
    const result = (this.cellsBySheetId.get(start.sheet) ?? [])
      .filter((cell) => {
        const row = cell.ref.row - 1;
        const col = cell.ref.col - 1;
        return row >= start.row && row <= end.row && col >= start.col && col <= end.col;
      })
      .map((cell) => keyOf(cell.ref.sheet, cell.ref.address));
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
