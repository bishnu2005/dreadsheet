/**
 * Formula families: a contiguous run of cells in one column (or one row)
 * whose formulas are the same in relative (R1C1) form, such as `=I2/G2`,
 * `=I3/G3`, ... A guard written into one member leaves its siblings
 * unguarded, so the export counts every member of a patched cell's family.
 *
 * Pure text processing over the WorkbookModel; no engine.
 */
import type { CellKey, WorkbookCell, WorkbookModel } from "./contracts";

const MAX_COLUMN = 16_384;
const MAX_ROW = 1_048_576;
/** A character that continues an identifier; a reference never starts right after one. */
const IDENTIFIER_CHAR = /[A-Za-z0-9_.\\$\u00C0-\uFFFF]/;
/** A reference ends where an identifier, call, or sheet name would go on. */
const END = String.raw`(?![A-Za-z0-9_.(!\u00C0-\uFFFF])`;
const CELL = new RegExp(String.raw`(\$?)([A-Za-z]{1,3})(\$?)([0-9]+)${END}`, "y");
const COLUMNS = new RegExp(String.raw`(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})${END}`, "y");
const ROWS = new RegExp(String.raw`(\$?)([0-9]+):(\$?)([0-9]+)${END}`, "y");

function columnNumber(letters: string): number {
  let col = 0;
  for (const ch of letters.toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64);
  return col;
}

function columnLetters(col: number): string {
  let letters = "";
  for (let n = col; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
  return letters;
}

const rowPart = (absolute: string, row: number, base: number): string => (absolute === "$" ? `R${row}` : `R[${row - base}]`);
const colPart = (absolute: string, col: number, base: number): string => (absolute === "$" ? `C${col}` : `C[${col - base}]`);

/** Index just past the quoted span (`"..."` or `'...'`, doubled quotes escaped) that opens at `start`. */
function quotedEnd(text: string, start: number): number {
  const quote = text[start];
  let i = start + 1;
  while (i < text.length) {
    if (text[i] === quote) {
      if (text[i + 1] === quote) {
        i += 2;
        continue;
      }
      return i + 1;
    }
    i++;
  }
  return text.length;
}

/** Index just past the `]` closing the `[` at `start` (structured and external references nest). */
function bracketEnd(text: string, start: number): number {
  let depth = 0;
  for (let i = start; i < text.length; i++) {
    if (text[i] === "[") depth++;
    else if (text[i] === "]" && --depth === 0) return i + 1;
  }
  return text.length;
}

/**
 * The formula with every A1 reference rewritten relative to the cell at
 * (`row`, `col`), 1-based: `I2/G2` in J2 and `I3/G3` in J3 both give
 * `R[0]C[-1]/R[0]C[-3]`. Absolute parts (`$B$1`) keep their position.
 * Strings, quoted sheet names, and bracketed parts are copied unchanged.
 */
export function relativeFormula(formula: string, row: number, col: number): string {
  let out = "";
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      const end = quotedEnd(formula, i);
      out += formula.slice(i, end);
      i = end;
      continue;
    }
    if (ch === "[") {
      const end = bracketEnd(formula, i);
      out += formula.slice(i, end);
      i = end;
      continue;
    }
    if (i === 0 || !IDENTIFIER_CHAR.test(formula[i - 1])) {
      COLUMNS.lastIndex = i;
      const columns = COLUMNS.exec(formula);
      if (columns !== null) {
        out += `${colPart(columns[1], columnNumber(columns[2]), col)}:${colPart(columns[3], columnNumber(columns[4]), col)}`;
        i = COLUMNS.lastIndex;
        continue;
      }
      ROWS.lastIndex = i;
      const rows = ROWS.exec(formula);
      if (rows !== null) {
        out += `${rowPart(rows[1], Number(rows[2]), row)}:${rowPart(rows[3], Number(rows[4]), row)}`;
        i = ROWS.lastIndex;
        continue;
      }
      CELL.lastIndex = i;
      const cell = CELL.exec(formula);
      if (cell !== null) {
        const c = columnNumber(cell[2]);
        const r = Number(cell[4]);
        if (c <= MAX_COLUMN && r >= 1 && r <= MAX_ROW) {
          out += `${rowPart(cell[3], r, row)}${colPart(cell[1], c, col)}`;
          i = CELL.lastIndex;
          continue;
        }
      }
    }
    out += ch;
    i++;
  }
  return out;
}

export interface FormulaFamily {
  /** Sheet-qualified A1 range, e.g. `Ledger!J2:J26`; one cell when the formula has no identical neighbors. */
  readonly range: string;
  readonly cells: number;
  /** Every member, top to bottom or left to right. */
  readonly members: readonly CellKey[];
}

/** Formula cells by position, with their relative forms computed on demand. */
export class FamilyIndex {
  private readonly bySheet = new Map<string, Map<string, WorkbookCell>>();
  private readonly forms = new Map<WorkbookCell, string>();

  constructor(model: Pick<WorkbookModel, "sheets">) {
    for (const sheet of model.sheets) {
      const cells = new Map<string, WorkbookCell>();
      for (const cell of sheet.cells) {
        if (cell.formula !== undefined && cell.readError === undefined) cells.set(`${cell.ref.row}:${cell.ref.col}`, cell);
      }
      this.bySheet.set(sheet.name, cells);
    }
  }

  private form(cell: WorkbookCell): string {
    let found = this.forms.get(cell);
    if (found === undefined) {
      found = relativeFormula(cell.formula ?? "", cell.ref.row, cell.ref.col);
      this.forms.set(cell, found);
    }
    return found;
  }

  /** The longer of the column run and the row run through `key` (the column run on a tie). */
  familyOf(key: CellKey): FormulaFamily {
    const bang = key.lastIndexOf("!");
    const sheet = key.slice(0, bang);
    const cells = this.bySheet.get(sheet);
    const single: FormulaFamily = { range: key, cells: 1, members: [key] };
    const at = /^([A-Z]{1,3})([0-9]+)$/.exec(key.slice(bang + 1));
    if (cells === undefined || at === null) return single;
    const start = cells.get(`${Number(at[2])}:${columnNumber(at[1])}`);
    if (start === undefined) return single;
    const form = this.form(start);
    const same = (row: number, col: number): boolean => {
      const cell = cells.get(`${row}:${col}`);
      return cell !== undefined && this.form(cell) === form;
    };
    const { row, col } = start.ref;
    let top = row;
    while (top > 1 && same(top - 1, col)) top--;
    let bottom = row;
    while (same(bottom + 1, col)) bottom++;
    let left = col;
    while (left > 1 && same(row, left - 1)) left--;
    let right = col;
    while (same(row, right + 1)) right++;
    const down = bottom - top + 1;
    const across = right - left + 1;
    if (down === 1 && across === 1) return single;
    const letters = columnLetters(col);
    if (down >= across) {
      const members: CellKey[] = [];
      for (let r = top; r <= bottom; r++) members.push(`${sheet}!${letters}${r}`);
      return { range: `${sheet}!${letters}${top}:${letters}${bottom}`, cells: down, members };
    }
    const members: CellKey[] = [];
    for (let c = left; c <= right; c++) members.push(`${sheet}!${columnLetters(c)}${row}`);
    return { range: `${sheet}!${columnLetters(left)}${row}:${columnLetters(right)}${row}`, cells: across, members };
  }
}

/** `FamilyIndex.familyOf` for a single lookup. */
export function familyOf(model: Pick<WorkbookModel, "sheets">, key: CellKey): FormulaFamily {
  return new FamilyIndex(model).familyOf(key);
}
