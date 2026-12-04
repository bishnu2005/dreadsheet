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
import type { CellKey, FuzzDomain, WorkbookCell, WorkbookModel } from "../core/contracts";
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

interface LabelIndex {
  readonly byRow: ReadonlyMap<number, readonly WorkbookCell[]>;
  readonly byCol: ReadonlyMap<number, readonly WorkbookCell[]>;
}

function labelIndex(cells: readonly WorkbookCell[]): LabelIndex {
  const byRow = new Map<number, WorkbookCell[]>();
  const byCol = new Map<number, WorkbookCell[]>();
  const add = (map: Map<number, WorkbookCell[]>, at: number, cell: WorkbookCell): void => {
    const list = map.get(at);
    if (list === undefined) map.set(at, [cell]);
    else list.push(cell);
  };
  for (const cell of cells) {
    if (!isLabelCell(cell)) continue;
    add(byRow, cell.ref.row, cell);
    add(byCol, cell.ref.col, cell);
  }
  return { byRow, byCol };
}

function text(cell: WorkbookCell | undefined): string {
  return typeof cell?.cached === "string" ? cell.cached.trim() : "";
}

/**
 * Display label: the nearest text to the left in the same row, and the
 * column header when the cell sits in an unbroken run of numbers under a
 * text cell, joined as "row · column". "" when neither exists.
 */
function nearbyLabel(cell: WorkbookCell, index: LabelIndex, numbers: ReadonlySet<string>): string {
  let left: WorkbookCell | undefined;
  for (const candidate of index.byRow.get(cell.ref.row) ?? []) {
    if (candidate.ref.col < cell.ref.col && (left === undefined || candidate.ref.col > left.ref.col)) left = candidate;
  }
  let above: WorkbookCell | undefined;
  for (const candidate of index.byCol.get(cell.ref.col) ?? []) {
    if (candidate.ref.row < cell.ref.row && (above === undefined || candidate.ref.row > above.ref.row)) above = candidate;
  }
  let header = "";
  if (above !== undefined) {
    let unbroken = true;
    for (let row = above.ref.row + 1; row < cell.ref.row && unbroken; row++) unbroken = numbers.has(`${row}:${cell.ref.col}`);
    if (unbroken) header = text(above);
  }
  return [text(left), header].filter((part) => part !== "").join(" · ");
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

/** Detected inputs in workbook order. */
export function detectInputs(model: WorkbookModel, graph: WorkbookGraph): DetectedInput[] {
  const inputs: DetectedInput[] = [];
  for (const sheet of model.sheets) {
    const labels = labelIndex(sheet.cells);
    const numbers = new Set(
      sheet.cells.filter((cell) => typeof cell.cached === "number").map((cell) => `${cell.ref.row}:${cell.ref.col}`),
    );
    for (const cell of sheet.cells) {
      if (!isFuzzableValue(cell)) continue;
      const key: CellKey = keyOf(cell.ref.sheet, cell.ref.address);
      const readBy = graph.readers(key);
      if (readBy === 0) continue;
      inputs.push({
        key,
        input: { ref: cell.ref, domain: inferDomain(cell.cached, cell.numFmt) },
        label: graph.nameOf(key) ?? nearbyLabel(cell, labels, numbers),
        readBy,
      });
    }
  }
  return inputs;
}
