/**
 * Scoped workbooks for fuzzing, verification, and the export check.
 *
 * A formula's value depends only on its transitive precedents. So the rules
 * on one subject cell can run against a workbook that holds just the
 * subject, the other cells the rules name, and everything those cells read,
 * through cells, ranges, and defined names. Every cell in the scope gets the
 * same content as in the full workbook (Unsupported cells keep their cached
 * value), so every value the fuzz engine reads, every counterexample, and
 * every shrink step is the same as on the full workbook. What changes is the
 * cost of one run: HyperFormula recalculates the scope, not the 15,000 other
 * cells of a large table.
 *
 * Every sheet is kept (empty when nothing of it is in scope), in workbook
 * order, so HyperFormula sheet ids and sheet positions do not change; every
 * defined name is kept.
 */
import type { CellKey, CellTrustEntry, WorkbookModel } from "../core/contracts";
import { buildParityInstance, type HfInstance } from "../core/hf-parity";
import { keyOf, type WorkbookGraph } from "./graph";

/**
 * Scopes holding at least this share of the stored cells and of the formula
 * cells use the full workbook instead of a copy. A copy costs one
 * HyperFormula build (about 40 ms for 10,000 cells) and saves recalculating
 * every formula outside the scope on each of up to 10,000 runs, so only a
 * near-complete scope is not worth copying. Formulas count separately: 600
 * lookups outside a scope of 14,000 data cells are 4% of the cells and most
 * of the cost of a run.
 */
export const FULL_WORKBOOK_SHARE = 0.9;

/**
 * Whether a scope computes exactly what the full workbook computes. Not when
 * a defined name is an expression rather than a cell or range reference (the
 * graph cannot see what it reads), or when an array formula could spill into
 * cells outside the scope.
 */
export function canScope(model: WorkbookModel, hf: HfInstance): boolean {
  for (const sheet of model.sheets) {
    const id = hf.getSheetId(sheet.name);
    for (const cell of sheet.cells) {
      if (cell.formulaKind === "array") return false;
      // A formula HyperFormula evaluates to an array spills (or reports #SPILL!) depending on its neighbors.
      if (cell.formula !== undefined && id !== undefined && hf.isCellPartOfArray({ sheet: id, row: cell.ref.row - 1, col: cell.ref.col - 1 })) {
        return false;
      }
    }
  }
  const context = 0;
  for (const named of model.namedRanges) {
    let parsed: unknown;
    try {
      parsed = hf.simpleCellRangeFromString(named.range, context) ?? hf.simpleCellAddressFromString(named.range, context);
    } catch {
      parsed = undefined;
    }
    if (parsed === undefined) return false;
  }
  return true;
}

export interface ScopedModel {
  readonly model: WorkbookModel;
  readonly ledger: readonly CellTrustEntry[];
  /** Stored cells in the scope. */
  readonly cells: number;
  /** `false` when the scope is the full workbook. */
  readonly partial: boolean;
}

export interface ScopedWorkbook extends ScopedModel {
  readonly hf: HfInstance;
  /** Destroys the scope's own HF_Instance; the full workbook's instance is left alone. */
  release(): void;
}

interface Workbook {
  readonly model: WorkbookModel;
  readonly ledger: readonly CellTrustEntry[];
  readonly hf: HfInstance;
}

/**
 * The cells `keys` need, as a model and ledger restricted to them, or the
 * full workbook when that is most of it or `scopable` is false (see `canScope`).
 */
export function scopeModel(
  full: Omit<Workbook, "hf">,
  graph: WorkbookGraph,
  keys: Iterable<CellKey>,
  scopable: boolean,
): ScopedModel {
  const total = graph.cells.size;
  if (!scopable) return { model: full.model, ledger: full.ledger, cells: total, partial: false };
  const needed = graph.closure(keys);
  if (needed.size >= total * FULL_WORKBOOK_SHARE) {
    const formulas = full.model.formulaCount;
    let neededFormulas = 0;
    for (const key of needed) if (graph.cells.get(key)?.formula !== undefined) neededFormulas++;
    if (neededFormulas >= formulas * FULL_WORKBOOK_SHARE) return { model: full.model, ledger: full.ledger, cells: total, partial: false };
  }
  const sheets = full.model.sheets.map((sheet) => ({
    ...sheet,
    cells: sheet.cells.filter((cell) => needed.has(keyOf(cell.ref.sheet, cell.ref.address))),
  }));
  const ledger = full.ledger.filter((entry) => needed.has(keyOf(entry.ref.sheet, entry.ref.address)));
  return { model: { ...full.model, sheets }, ledger, cells: needed.size, partial: true };
}

/** `scopeModel` plus an HF_Instance for it, built the way `loadWorkbook` builds one. */
export function scopeWorkbook(full: Workbook, graph: WorkbookGraph, keys: Iterable<CellKey>, scopable: boolean): ScopedWorkbook {
  const scoped = scopeModel(full, graph, keys, scopable);
  if (!scoped.partial) return { ...scoped, hf: full.hf, release: () => undefined };
  // Only the root Unsupported cells load Excel's cache, as in `loadWorkbook`; cells that are Unsupported
  // because they read one (`dependsOnUnsupported`) keep their formulas.
  const cachedOnly = new Set<CellKey>(
    scoped.ledger
      .filter((entry) => entry.label === "Unsupported" && entry.dependsOnUnsupported === undefined)
      .map((entry) => keyOf(entry.ref.sheet, entry.ref.address)),
  );
  const hf = buildParityInstance(scoped.model, { cachedOnly });
  return { ...scoped, hf, release: () => hf.destroy() };
}
