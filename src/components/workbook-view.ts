/**
 * The main thread's read-only view of one workbook: the worker's compact
 * `WorkbookSnapshot` (typed arrays, one slot per stored cell) plus an
 * overlay of the analyst's edits and the values they recalculated.
 *
 * Nothing is expanded up front. A cell is decoded when something asks for
 * it (the grid, the formula bar, a panel), so a 500,000-cell workbook costs
 * its buffers and a few small per-sheet indexes built on first use. Edits
 * return a new view that shares the snapshot, so React sees a new object
 * while the buffers stay put.
 */
import { type CellKey, type CellScalar, type CellTrustEntry, type OmittedPart, TRUST_LABELS, type TrustLabel, type WorkbookWarning } from "@/core/contracts";
import {
  type CellChanges,
  type EditedCell,
  ERROR_CODES,
  FLAG_ENGINE_VALUE,
  FLAG_FORMULA,
  FLAG_INPUT,
  FLAG_READ_ERROR,
  KIND_BOOLEAN,
  KIND_EMPTY,
  KIND_ERROR,
  KIND_NONE,
  KIND_NUMBER,
  KIND_STRING,
  type SheetSnapshot,
  TRUST_SHIFT,
  type WorkbookSnapshot,
} from "@/worker/protocol";
import { columnIndex, columnLetters, formatNumber, splitKey } from "./format";

/** One cell as the UI reads it. */
export interface ViewCell {
  readonly key: CellKey;
  readonly sheet: string;
  readonly address: string;
  readonly row: number;
  readonly col: number;
  /** What the grid shows: Excel's saved value, or DreadSheet's when the file saved none or an edit changed it. `undefined`: nothing to show. */
  readonly value: CellScalar | undefined;
  /** Formula without the leading `=`. */
  readonly formula?: string;
  readonly numFmt?: string;
  /** A number DreadSheet varies in tests. */
  readonly input: boolean;
  /** Trust Ledger label of a formula cell, as loaded (or as of the last re-check after edits). */
  readonly label?: TrustLabel;
  /** The value shown is DreadSheet's own: the file saved none, or an edit changed it. */
  readonly engineValue: boolean;
  readonly readError: boolean;
  /** The analyst typed into this cell. */
  readonly edited: boolean;
  /** An edit changed this formula's value: Excel never computed it. */
  readonly recalculated: boolean;
}

/** What an edit left in one cell, layered over the snapshot. */
interface OverlayCell {
  readonly value: CellScalar | undefined;
  /** `null`: the edit replaced a formula with a value. `undefined`: the snapshot's formula, if any. */
  readonly formula: string | null | undefined;
  readonly edited: boolean;
  readonly recalculated: boolean;
}

/** Per-sheet lookups built on first use. */
interface SheetIndex {
  /** `rowStarts[r]` = first slot of row r (1-based); slots of row r end at `rowStarts[r + 1]`. */
  readonly rowStarts: Uint32Array;
  readonly maxRow: number;
  /** Leftmost text cell of each row: its column and text. */
  readonly rowLabels: Map<number, { readonly col: number; readonly text: string }>;
  /** Text cells of each column: rows in order, and their texts. */
  readonly columnTexts: Map<number, { readonly rows: number[]; readonly texts: string[] }>;
}

const SINGLE_CELL_RANGE = /^(?:'((?:[^']|'')*)'|([^'!]+))!\$?([A-Za-z]{1,3})\$?(\d+)$/;

/** Reason shown for a formula an edit recalculated. */
export const RECALCULATED_REASON = "You changed the workbook, so Excel has not calculated this value yet. DreadSheet shows its own result.";

const STANDARD_REASONS: Readonly<Record<"Verified" | "No oracle", string>> = {
  Verified: "HyperFormula matches Excel's cached value.",
  "No oracle": "The file stores no cached Excel value to compare with the HyperFormula result.",
};

function parseAddress(address: string): { row: number; col: number } | undefined {
  const match = /^([A-Z]{1,3})(\d+)$/.exec(address);
  return match === null ? undefined : { row: Number(match[2]), col: columnIndex(match[1]) + 1 };
}

export class WorkbookView {
  readonly fileName: string;
  readonly sha256: string;
  readonly byteLength: number;
  readonly formulaCount: number;
  readonly nonEmptyCellCount: number;
  readonly inputCount: number;
  readonly warnings: readonly WorkbookWarning[];
  /** What a copy downloaded from DreadSheet will not include; empty when nothing (P0-1). */
  readonly omittedParts: readonly OmittedPart[];
  readonly sheets: readonly SheetSnapshot[];
  readonly counts: Readonly<Record<TrustLabel, number>>;
  /** Single-cell defined names, for display. */
  readonly names: ReadonlyMap<CellKey, string>;
  /** Cells the analyst changed since the file was opened (0 when every edit was undone), re-checked or not. */
  readonly editCount: number;
  /** Increases with every edit, so memoized grids redraw. */
  readonly version: number;

  private readonly strings: readonly string[];
  private readonly details: ReadonlyMap<CellKey, CellTrustEntry>;
  private readonly sheetIndex: ReadonlyMap<string, number>;
  private readonly indexes: Map<number, SheetIndex>;
  private readonly overlay: ReadonlyMap<CellKey, OverlayCell>;
  /** The snapshot was rebuilt with edits in it, so it is not the workbook as opened. */
  private readonly rebuilt: boolean;
  readonly snapshot: WorkbookSnapshot;

  constructor(
    snapshot: WorkbookSnapshot,
    overlay: ReadonlyMap<CellKey, OverlayCell> = new Map(),
    editCount = 0,
    version = 0,
    indexes?: Map<number, SheetIndex>,
    rebuilt = false,
  ) {
    this.snapshot = snapshot;
    this.rebuilt = rebuilt;
    this.fileName = snapshot.fileName;
    this.sha256 = snapshot.sha256;
    this.byteLength = snapshot.byteLength;
    this.formulaCount = snapshot.formulaCount;
    this.nonEmptyCellCount = snapshot.nonEmptyCellCount;
    this.inputCount = snapshot.inputCount;
    this.warnings = snapshot.warnings;
    this.omittedParts = snapshot.omittedParts;
    this.sheets = snapshot.sheets;
    this.counts = snapshot.trustCounts;
    this.strings = snapshot.strings;
    this.details = new Map(snapshot.trustDetails.map((entry) => [`${entry.ref.sheet}!${entry.ref.address}` as CellKey, entry]));
    this.sheetIndex = new Map(snapshot.sheets.map((sheet, i) => [sheet.name, i]));
    this.indexes = indexes ?? new Map();
    this.overlay = overlay;
    this.editCount = editCount;
    this.version = version;
    const names = new Map<CellKey, string>();
    for (const named of snapshot.namedRanges) {
      const match = SINGLE_CELL_RANGE.exec(named.range.trim());
      if (match === null) continue;
      const rawSheet = match[1] !== undefined ? match[1].replace(/''/g, "'") : match[2];
      const sheet = snapshot.sheets.find((s) => s.name.toLowerCase() === rawSheet.toLowerCase())?.name;
      if (sheet === undefined) continue;
      const key: CellKey = `${sheet}!${match[3].toUpperCase()}${match[4]}`;
      if (!names.has(key)) names.set(key, named.name);
    }
    this.names = names;
  }

  sheet(name: string): SheetSnapshot | undefined {
    const index = this.sheetIndex.get(name);
    return index === undefined ? undefined : this.sheets[index];
  }

  private index(sheetIndex: number): SheetIndex {
    let found = this.indexes.get(sheetIndex);
    if (found !== undefined) return found;
    const sheet = this.sheets[sheetIndex];
    let maxRow = 0;
    for (let i = 0; i < sheet.count; i++) if (sheet.rows[i] > maxRow) maxRow = sheet.rows[i];
    const rowStarts = new Uint32Array(maxRow + 2);
    // Slots are sorted by row: count per row, then a running sum.
    for (let i = 0; i < sheet.count; i++) rowStarts[sheet.rows[i] + 1]++;
    for (let r = 1; r < rowStarts.length; r++) rowStarts[r] += rowStarts[r - 1];
    const rowLabels = new Map<number, { col: number; text: string }>();
    const columnTexts = new Map<number, { rows: number[]; texts: string[] }>();
    for (let i = 0; i < sheet.count; i++) {
      if (sheet.kinds[i] !== KIND_STRING || (sheet.flags[i] & FLAG_FORMULA) !== 0) continue;
      const text = this.strings[sheet.strs[i]]?.trim() ?? "";
      if (text === "") continue;
      const row = sheet.rows[i];
      const col = sheet.cols[i];
      if (!rowLabels.has(row)) rowLabels.set(row, { col, text });
      let column = columnTexts.get(col);
      if (column === undefined) {
        column = { rows: [], texts: [] };
        columnTexts.set(col, column);
      }
      column.rows.push(row);
      column.texts.push(text);
    }
    found = { rowStarts, maxRow, rowLabels, columnTexts };
    this.indexes.set(sheetIndex, found);
    return found;
  }

  /** Slot of (row, col) in the sheet's arrays, or -1. */
  private slot(sheetIndex: number, row: number, col: number): number {
    const sheet = this.sheets[sheetIndex];
    const { rowStarts, maxRow } = this.index(sheetIndex);
    if (row < 1 || row > maxRow) return -1;
    let lo = rowStarts[row];
    let hi = rowStarts[row + 1] - 1;
    while (lo <= hi) {
      const mid = (lo + hi) >>> 1;
      const at = sheet.cols[mid];
      if (at === col) return mid;
      if (at < col) lo = mid + 1;
      else hi = mid - 1;
    }
    return -1;
  }

  private decode(sheet: SheetSnapshot, i: number): CellScalar | undefined {
    switch (sheet.kinds[i]) {
      case KIND_EMPTY:
        return null;
      case KIND_NUMBER:
        return sheet.nums[i];
      case KIND_STRING:
        return this.strings[sheet.strs[i]] ?? "";
      case KIND_BOOLEAN:
        return sheet.nums[i] !== 0;
      case KIND_ERROR:
        return { kind: "error", code: ERROR_CODES[sheet.nums[i]] ?? "#CALC!" };
      case KIND_NONE:
      default:
        return undefined;
    }
  }

  /** The cell at a 1-based position, or `undefined` for an empty cell. */
  cellAt(sheetIndex: number, row: number, col: number): ViewCell | undefined {
    const sheet = this.sheets[sheetIndex];
    if (sheet === undefined) return undefined;
    const address = `${columnLetters(col - 1)}${row}`;
    const key: CellKey = `${sheet.name}!${address}`;
    const over = this.overlay.size === 0 ? undefined : this.overlay.get(key);
    const i = this.slot(sheetIndex, row, col);
    if (i < 0 && over === undefined) return undefined;
    const flags = i < 0 ? 0 : sheet.flags[i];
    const trustBits = (flags >> TRUST_SHIFT) & 7;
    const stored = i >= 0 && sheet.formulas[i] >= 0 ? this.strings[sheet.formulas[i]] : undefined;
    const formula = over === undefined || over.formula === undefined ? stored : over.formula === null ? undefined : over.formula;
    const value = over !== undefined ? over.value : this.decode(sheet, i);
    if (over !== undefined && !over.edited && value === null && formula === undefined) return undefined;
    if (over !== undefined && over.edited && formula === undefined && value === null) return undefined;
    const numFmt = i >= 0 && sheet.fmts[i] >= 0 ? this.strings[sheet.fmts[i]] : undefined;
    const label = trustBits > 0 && formula !== undefined ? TRUST_LABELS[trustBits - 1] : undefined;
    return {
      key,
      sheet: sheet.name,
      address,
      row,
      col,
      value,
      ...(formula === undefined ? {} : { formula }),
      ...(numFmt === undefined ? {} : { numFmt }),
      input: (flags & FLAG_INPUT) !== 0 && over?.edited !== true,
      ...(label === undefined || over?.edited === true ? {} : { label }),
      engineValue: (flags & FLAG_ENGINE_VALUE) !== 0 || over?.recalculated === true,
      readError: (flags & FLAG_READ_ERROR) !== 0,
      edited: over?.edited === true,
      recalculated: over?.recalculated === true,
    };
  }

  cell(key: CellKey): ViewCell | undefined {
    const { sheet, address } = splitKey(key);
    const index = this.sheetIndex.get(sheet);
    const at = parseAddress(address);
    return index === undefined || at === undefined ? undefined : this.cellAt(index, at.row, at.col);
  }

  /**
   * The Trust Ledger entry of a formula cell. Entries the snapshot did not
   * carry in full (a plain Verified or No oracle) are rebuilt from the flags.
   * A formula an edit recalculated has no Excel value any more.
   */
  trust(key: CellKey): CellTrustEntry | undefined {
    const cell = this.cell(key);
    if (cell?.formula === undefined) return undefined;
    const ref = { sheet: cell.sheet, address: cell.address, row: cell.row, col: cell.col };
    if (cell.edited || cell.recalculated) {
      return { ref, label: "No oracle", formula: cell.formula, excelValue: undefined, engineValue: cell.value, reason: RECALCULATED_REASON };
    }
    const detail = this.details.get(key);
    if (detail !== undefined) return detail;
    if (cell.label === undefined) return undefined;
    if (cell.label === "Verified") {
      return { ref, label: "Verified", formula: cell.formula, excelValue: cell.value, engineValue: cell.value, reason: STANDARD_REASONS.Verified };
    }
    if (cell.label === "No oracle") {
      return { ref, label: "No oracle", formula: cell.formula, excelValue: undefined, engineValue: cell.value, reason: STANDARD_REASONS["No oracle"] };
    }
    return undefined;
  }

  /**
   * A readable name: the defined name, else "row label · column header" from
   * the leftmost text in the row and the nearest text above in the column,
   * e.g. "001000 · Effective Tax Rate" or "Revenue · Jan". "" when neither exists.
   */
  labelOf(key: CellKey): string {
    const name = this.names.get(key);
    if (name !== undefined) return name;
    const { sheet, address } = splitKey(key);
    const sheetIndex = this.sheetIndex.get(sheet);
    const at = parseAddress(address);
    if (sheetIndex === undefined || at === undefined) return "";
    const { rowLabels, columnTexts } = this.index(sheetIndex);
    const left = rowLabels.get(at.row);
    const rowLabel = left !== undefined && left.col < at.col ? left.text : "";
    let header = "";
    const column = columnTexts.get(at.col);
    if (column !== undefined) {
      let lo = 0;
      let hi = column.rows.length - 1;
      let best = -1;
      while (lo <= hi) {
        const mid = (lo + hi) >>> 1;
        if (column.rows[mid] < at.row) {
          best = mid;
          lo = mid + 1;
        } else {
          hi = mid - 1;
        }
      }
      if (best >= 0) header = column.texts[best];
    }
    if (header === rowLabel) header = "";
    return [rowLabel, header].filter((part) => part !== "").join(" · ");
  }

  /** Every formula cell, in workbook order (edits included). */
  *formulaKeys(): Generator<CellKey> {
    for (const [sheetIndex, sheet] of this.sheets.entries()) {
      for (let i = 0; i < sheet.count; i++) {
        if ((sheet.flags[i] & FLAG_FORMULA) === 0) continue;
        const key: CellKey = `${sheet.name}!${columnLetters(sheet.cols[i] - 1)}${sheet.rows[i]}`;
        const over = this.overlay.get(key);
        if (over?.formula === null) continue;
        yield key;
      }
      for (const [key, over] of this.overlay) {
        if (typeof over.formula !== "string" || splitKey(key).sheet !== sheet.name) continue;
        // Formulas the snapshot holds were listed above; this one is in a blank cell or over a value.
        const slot = this.slotOf(key, sheetIndex);
        if (slot < 0 || (sheet.flags[slot] & FLAG_FORMULA) === 0) yield key;
      }
    }
  }

  /** Every input cell, in workbook order. */
  *inputKeys(): Generator<CellKey> {
    for (const sheet of this.sheets) {
      for (let i = 0; i < sheet.count; i++) {
        if ((sheet.flags[i] & FLAG_INPUT) === 0) continue;
        const key: CellKey = `${sheet.name}!${columnLetters(sheet.cols[i] - 1)}${sheet.rows[i]}`;
        if (this.overlay.get(key)?.edited === true) continue;
        yield key;
      }
    }
  }

  private slotOf(key: CellKey, sheetIndex: number): number {
    const at = parseAddress(splitKey(key).address);
    return at === undefined ? -1 : this.slot(sheetIndex, at.row, at.col);
  }

  /** Last used row and column of a sheet (1-based), edits included. */
  extent(sheetIndex: number): { rows: number; cols: number } {
    const sheet = this.sheets[sheetIndex];
    let rows = this.index(sheetIndex).maxRow;
    let cols = 0;
    for (let i = 0; i < sheet.count; i++) if (sheet.cols[i] > cols) cols = sheet.cols[i];
    for (const key of this.overlay.keys()) {
      const { sheet: name, address } = splitKey(key);
      if (name !== sheet.name) continue;
      const at = parseAddress(address);
      if (at === undefined) continue;
      rows = Math.max(rows, at.row);
      cols = Math.max(cols, at.col);
    }
    return { rows, cols };
  }

  /**
   * The view after a re-check. `snapshot` holds the analyst's edits, and they still count: they are in no
   * file until one is downloaded.
   */
  rebased(snapshot: WorkbookSnapshot, editCount: number): WorkbookView {
    return new WorkbookView(snapshot, new Map(), editCount, this.version + 1, undefined, editCount > 0);
  }

  /** The view after an edit: typed-into cells and every value it changed. Shares the snapshot. */
  withChanges(edited: readonly EditedCell[], changes: CellChanges, editCount: number): WorkbookView {
    // With every edit undone the snapshot is the workbook again, unless a re-check built it with edits in it.
    if (editCount === 0 && !this.rebuilt) return new WorkbookView(this.snapshot, new Map(), 0, this.version + 1, this.indexes);
    const overlay = new Map(this.overlay);
    const typed = new Set<CellKey>();
    for (const cell of edited) {
      typed.add(cell.key);
      overlay.set(cell.key, { value: cell.value, formula: cell.formula ?? null, edited: editCount > 0, recalculated: cell.formula !== undefined });
    }
    for (let i = 0; i < changes.count; i++) {
      const sheet = this.sheets[changes.sheets[i]];
      if (sheet === undefined) continue;
      const key: CellKey = `${sheet.name}!${columnLetters(changes.cols[i] - 1)}${changes.rows[i]}`;
      if (typed.has(key)) continue;
      const kind = changes.kinds[i];
      const value: CellScalar | undefined =
        kind === KIND_NUMBER
          ? changes.nums[i]
          : kind === KIND_STRING
            ? (changes.texts[i] ?? "")
            : kind === KIND_BOOLEAN
              ? changes.nums[i] !== 0
              : kind === KIND_ERROR
                ? { kind: "error", code: ERROR_CODES[changes.nums[i]] ?? "#CALC!" }
                : kind === KIND_EMPTY
                  ? null
                  : undefined;
      const existing = overlay.get(key);
      overlay.set(key, { value, formula: existing?.formula, edited: existing?.edited ?? false, recalculated: true });
    }
    if (editCount === 0) for (const [key, cell] of overlay) if (cell.edited) overlay.set(key, { ...cell, edited: false });
    return new WorkbookView(this.snapshot, overlay, editCount, this.version + 1, this.indexes, this.rebuilt);
  }

  /** Every cell an edit touched or recalculated, for the "edited" marks. */
  editedKeys(): CellKey[] {
    return [...this.overlay.entries()].filter(([, cell]) => cell.edited).map(([key]) => key);
  }
}

/**
 * What an editor shows for a cell, as Excel's formula bar does: its formula
 * with "=", or its value as typed. Text that starts with "=" keeps a leading
 * apostrophe, so writing it back keeps it text.
 */
export function contentText(view: WorkbookView, key: CellKey | undefined): string {
  if (key === undefined) return "";
  const cell = view.cell(key);
  if (cell === undefined) return "";
  if (cell.formula !== undefined) return `=${cell.formula}`;
  if (typeof cell.value === "string") return cell.value.startsWith("=") || cell.value.startsWith("'") ? `'${cell.value}` : cell.value;
  if (typeof cell.value === "number") return String(cell.value);
  if (typeof cell.value === "boolean") return cell.value ? "TRUE" : "FALSE";
  if (cell.value === null || cell.value === undefined) return "";
  return cell.value.code;
}

/** A trust label's share of the formula cells, for badges. */
export function trustTotal(view: WorkbookView): number {
  return TRUST_LABELS.reduce((sum, label) => sum + view.counts[label], 0);
}

/**
 * Longest shown text per column (0-based, `cols` long) over a sheet's first
 * `maxRows` rows, read straight from the snapshot slots, for fitting widths.
 */
export function sampleTextLengths(snapshot: WorkbookSnapshot, sheetIndex: number, maxRows: number, cols: number): number[] {
  const longest = new Array<number>(cols).fill(0);
  const sheet = snapshot.sheets[sheetIndex];
  if (sheet === undefined) return longest;
  for (let i = 0; i < sheet.count && sheet.rows[i] <= maxRows; i++) {
    const col = sheet.cols[i] - 1;
    if (col >= cols) continue;
    const numFmt = sheet.fmts[i] >= 0 ? snapshot.strings[sheet.fmts[i]] : undefined;
    let text = "";
    switch (sheet.kinds[i]) {
      case KIND_NUMBER:
        text = formatNumber(sheet.nums[i], numFmt);
        break;
      case KIND_STRING:
        text = snapshot.strings[sheet.strs[i]] ?? "";
        break;
      case KIND_BOOLEAN:
        text = sheet.nums[i] !== 0 ? "TRUE" : "FALSE";
        break;
      case KIND_ERROR:
        text = ERROR_CODES[sheet.nums[i]] ?? "#CALC!";
        break;
      default:
        text = "";
    }
    if (text.length > longest[col]) longest[col] = text.length;
  }
  return longest;
}
