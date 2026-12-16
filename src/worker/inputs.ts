/**
 * Fuzz input detection and domain inference (worker side, not core).
 *
 * An input is a literal number cell that at least one formula reads
 * directly, has no read error, and is not formatted as a date or time.
 * Its domain is inferred from the loaded value so the fuzz search stays in a
 * plausible range and always reaches 0 (fast-check's boundary values):
 *
 * - percent format, or a fraction with |v| < 1 -> `cents` (steps of 0.01),
 *   up to max(0.25, 2|v|)
 * - whole number -> `integer` up to max(10, 2|v|)
 * - any other decimal -> `cents` up to max(10, 2|v|)
 *
 * Negative loaded values get a symmetric domain; non-negative ones start at 0.
 * Rates use cents, not `rate` doubles: HyperFormula 3.5 PMT returns #NUM! for
 * tiny positive rates, which would block every guard from verifying.
 */
import type { CellKey, FuzzDomain, FuzzInput, WorkbookCell, WorkbookModel } from "../core/contracts";
import type { DetectedInput } from "./protocol";
import { keyOf, type WorkbookGraph } from "./graph";

/** Largest magnitude an inferred bound may take; keeps cents within safe integers. */
const MAX_MAGNITUDE = 1e12;

/** A number format that renders dates or times: d, m, y, h, s, or AM/PM outside quotes and brackets. */
export function isDateFormat(numFmt: string | undefined): boolean {
  if (numFmt === undefined) return false;
  const bare = numFmt
    .replace(/"[^"]*"/g, "")
    .replace(/\[[^\]]*\]/g, "")
    .replace(/\\./g, "")
    .replace(/_./g, "")
    .replace(/\*./g, "");
  if (/general/i.test(bare)) return false;
  return /[dmyhs]|am\/pm|a\/p/i.test(bare);
}

function isPercentFormat(numFmt: string | undefined): boolean {
  if (numFmt === undefined) return false;
  return numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "").includes("%");
}

function clamp(value: number): number {
  return Math.min(MAX_MAGNITUDE, value);
}

export function inferDomain(value: number, numFmt: string | undefined): FuzzDomain {
  const magnitude = Math.abs(value);
  const negative = value < 0;
  if (isPercentFormat(numFmt) || (!Number.isInteger(value) && magnitude < 1)) {
    const maxCents = Math.max(25, Math.ceil(clamp(magnitude * 2) * 100));
    return { kind: "cents", minCents: negative ? -maxCents : 0, maxCents };
  }
  if (Number.isInteger(value)) {
    const max = Math.max(10, Math.ceil(clamp(magnitude * 2)));
    return { kind: "integer", min: negative ? -max : 0, max };
  }
  const maxCents = Math.max(1000, Math.ceil(clamp(magnitude * 2) * 100));
  return { kind: "cents", minCents: negative ? -maxCents : 0, maxCents };
}

function isLabelCell(cell: WorkbookCell): boolean {
  return cell.formula === undefined && typeof cell.cached === "string" && cell.cached.trim() !== "";
}

function text(cell: WorkbookCell | undefined): string {
  return typeof cell?.cached === "string" ? cell.cached.trim() : "";
}

function byPosition(a: WorkbookCell, b: WorkbookCell): number {
  return a.ref.row - b.ref.row || a.ref.col - b.ref.col;
}

/**
 * Display labels for every cell of one sheet, in one pass per row and per
 * column: the nearest text to the left in the same row, and the column
 * header when the cell sits in an unbroken run of numbers directly under a
 * text cell, joined as "row · column". Cells with neither get no entry.
 */
function sheetLabels(cells: readonly WorkbookCell[]): Map<WorkbookCell, string> {
  const left = new Map<WorkbookCell, string>();
  const header = new Map<WorkbookCell, string>();
  const rows = new Map<number, WorkbookCell[]>();
  const cols = new Map<number, WorkbookCell[]>();
  for (const cell of cells) {
    const row = rows.get(cell.ref.row);
    if (row === undefined) rows.set(cell.ref.row, [cell]);
    else row.push(cell);
    const col = cols.get(cell.ref.col);
    if (col === undefined) cols.set(cell.ref.col, [cell]);
    else col.push(cell);
  }
  for (const row of rows.values()) {
    let label = "";
    for (const cell of row.sort(byPosition)) {
      if (label !== "") left.set(cell, label);
      if (isLabelCell(cell)) label = text(cell);
    }
  }
  for (const col of cols.values()) {
    // `run` is the header text while every row since it holds a number, "" once the run breaks.
    let run = "";
    let previousRow = 0;
    for (const cell of col.sort(byPosition)) {
      if (cell.ref.row !== previousRow + 1) run = "";
      previousRow = cell.ref.row;
      if (isLabelCell(cell)) {
        run = text(cell);
        continue;
      }
      if (run !== "") header.set(cell, run);
      if (typeof cell.cached !== "number") run = "";
    }
  }
  const labels = new Map<WorkbookCell, string>();
  for (const cell of cells) {
    const joined = [left.get(cell) ?? "", header.get(cell) ?? ""].filter((part) => part !== "").join(" · ");
    if (joined !== "") labels.set(cell, joined);
  }
  return labels;
}

function isFuzzableValue(cell: WorkbookCell): cell is WorkbookCell & { readonly cached: number } {
  return (
    cell.formula === undefined &&
    cell.readError === undefined &&
    typeof cell.cached === "number" &&
    Number.isFinite(cell.cached) &&
    !isDateFormat(cell.numFmt)
  );
}

/**
 * The detected inputs of a workbook by cell id: scalar numbers with at least
 * one formula reading them. Value cells no formula reads (most of a raw data
 * table) are never inputs, so they cost nothing at fuzz time.
 *
 * A consolidation workbook has 260,000 of them and a rule fuzzes at most 24,
 * so an input's domain is worked out when a rule picks it, not kept per cell.
 */
export class InputSet {
  private readonly flags: Uint8Array;
  /** Cell ids of the inputs, in workbook order. */
  readonly ids: Uint32Array;

  constructor(private readonly graph: WorkbookGraph) {
    const { cells } = graph;
    const found: number[] = [];
    this.flags = new Uint8Array(cells.size);
    for (let id = 0; id < cells.size; id++) {
      if (!isFuzzableValue(cells.cellOf(id)) || graph.readersOfId(id) === 0) continue;
      this.flags[id] = 1;
      found.push(id);
    }
    this.ids = Uint32Array.from(found);
  }

  get size(): number {
    return this.ids.length;
  }

  has(key: CellKey): boolean {
    const id = this.graph.cells.idOf(key);
    return id >= 0 && this.flags[id] === 1;
  }

  /** What a rule fuzzes in the input cell `id`. */
  inputOf(id: number): FuzzInput {
    const cell = this.graph.cells.cellOf(id);
    if (!isFuzzableValue(cell)) throw new Error(`${this.graph.cells.keyOf(id)} is not an input.`);
    return { ref: cell.ref, domain: inferDomain(cell.cached, cell.numFmt) };
  }
}

/** Every detected input in full, in workbook order, with its display label. */
export function detectInputs(model: WorkbookModel, graph: WorkbookGraph): DetectedInput[] {
  const set = new InputSet(graph);
  const labels = new Map<string, Map<WorkbookCell, string>>();
  return Array.from(set.ids, (id) => {
    const cell = graph.cells.cellOf(id);
    const { sheet } = cell.ref;
    let own = labels.get(sheet);
    if (own === undefined) {
      own = sheetLabels(model.sheets.find((candidate) => candidate.name === sheet)?.cells ?? []);
      labels.set(sheet, own);
    }
    const key = keyOf(sheet, cell.ref.address);
    return { key, input: set.inputOf(id), label: graph.nameOf(key) ?? own.get(cell) ?? "", readBy: graph.readersOfId(id) };
  });
}
