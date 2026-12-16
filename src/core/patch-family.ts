/**
 * Formula families: every cell in one column (or one row) of a sheet whose
 * formula is the same in relative (R1C1) form, such as `=I2/G2`, `=I3/G3`,
 * ... A guard written into one member leaves its siblings unguarded, so a
 * fix is written into every member (`translateFormula` restates it for each
 * position, as Excel's fill does) and the export counts every member.
 *
 * A family may skip rows (or columns): subheader rows, blank spacer rows, and
 * subtotal rows with another formula sit between the blocks of one table, and
 * every block holds a copy of the same formula. `runs` lists the blocks.
 *
 * Pure text processing over the WorkbookModel; no engine.
 */
import type { CellKey, PatchProposal, PatchSibling, WorkbookCell, WorkbookModel } from "./contracts";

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

/** One A1 reference part: a row or a column number and whether it carries `$`. */
interface Part {
  readonly absolute: boolean;
  readonly index: number;
}

/** What `scanReferences` found at one position. Returning `undefined` from the visitor aborts the scan. */
type Reference =
  | { readonly kind: "cell"; readonly col: Part; readonly row: Part }
  | { readonly kind: "columns"; readonly from: Part; readonly to: Part }
  | { readonly kind: "rows"; readonly from: Part; readonly to: Part };

/** Receives each reference with where it stands in the formula: from `start` up to, not including, `end`. */
type ReferenceVisitor = (reference: Reference, start: number, end: number) => string | undefined;

/**
 * Walks `formula` and replaces every A1 reference with what `visit` returns.
 * Strings, quoted sheet names, and bracketed parts are copied unchanged.
 * Returns `undefined` when `visit` does.
 */
function scanReferences(formula: string, visit: ReferenceVisitor): string | undefined {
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
        const text = visit({
          kind: "columns",
          from: { absolute: columns[1] === "$", index: columnNumber(columns[2]) },
          to: { absolute: columns[3] === "$", index: columnNumber(columns[4]) },
        }, i, COLUMNS.lastIndex);
        if (text === undefined) return undefined;
        out += text;
        i = COLUMNS.lastIndex;
        continue;
      }
      ROWS.lastIndex = i;
      const rows = ROWS.exec(formula);
      if (rows !== null) {
        const text = visit({
          kind: "rows",
          from: { absolute: rows[1] === "$", index: Number(rows[2]) },
          to: { absolute: rows[3] === "$", index: Number(rows[4]) },
        }, i, ROWS.lastIndex);
        if (text === undefined) return undefined;
        out += text;
        i = ROWS.lastIndex;
        continue;
      }
      CELL.lastIndex = i;
      const cell = CELL.exec(formula);
      if (cell !== null) {
        const c = columnNumber(cell[2]);
        const r = Number(cell[4]);
        if (c <= MAX_COLUMN && r >= 1 && r <= MAX_ROW) {
          const text = visit({
            kind: "cell",
            col: { absolute: cell[1] === "$", index: c },
            row: { absolute: cell[3] === "$", index: r },
          }, i, CELL.lastIndex);
          if (text === undefined) return undefined;
          out += text;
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

const rowPart = (part: Part, base: number): string => (part.absolute ? `R${part.index}` : `R[${part.index - base}]`);
const colPart = (part: Part, base: number): string => (part.absolute ? `C${part.index}` : `C[${part.index - base}]`);

/**
 * The formula with every A1 reference rewritten relative to the cell at
 * (`row`, `col`), 1-based: `I2/G2` in J2 and `I3/G3` in J3 both give
 * `R[0]C[-1]/R[0]C[-3]`. Absolute parts (`$B$1`) keep their position.
 * Strings, quoted sheet names, and bracketed parts are copied unchanged.
 */
export function relativeFormula(formula: string, row: number, col: number): string {
  return (
    scanReferences(formula, (reference) => {
      switch (reference.kind) {
        case "columns":
          return `${colPart(reference.from, col)}:${colPart(reference.to, col)}`;
        case "rows":
          return `${rowPart(reference.from, row)}:${rowPart(reference.to, row)}`;
        case "cell":
          return `${rowPart(reference.row, row)}${colPart(reference.col, col)}`;
      }
    }) ?? formula
  );
}

function shifted(part: Part, delta: number, max: number): number | undefined {
  const index = part.absolute ? part.index : part.index + delta;
  return index >= 1 && index <= max ? index : undefined;
}

/**
 * `formula` as it reads after copying its cell `rows` down and `cols` right,
 * the way Excel's fill and copy-paste rewrite it: relative row and column
 * parts move, `$` parts stay. `undefined` when a reference would leave the
 * sheet (Excel would write `#REF!` there).
 */
export function translateFormula(formula: string, rows: number, cols: number): string | undefined {
  if (rows === 0 && cols === 0) return formula;
  const dollar = (part: Part): string => (part.absolute ? "$" : "");
  return scanReferences(formula, (reference) => {
    switch (reference.kind) {
      case "columns": {
        const from = shifted(reference.from, cols, MAX_COLUMN);
        const to = shifted(reference.to, cols, MAX_COLUMN);
        if (from === undefined || to === undefined) return undefined;
        return `${dollar(reference.from)}${columnLetters(from)}:${dollar(reference.to)}${columnLetters(to)}`;
      }
      case "rows": {
        const from = shifted(reference.from, rows, MAX_ROW);
        const to = shifted(reference.to, rows, MAX_ROW);
        if (from === undefined || to === undefined) return undefined;
        return `${dollar(reference.from)}${from}:${dollar(reference.to)}${to}`;
      }
      case "cell": {
        const col = shifted(reference.col, cols, MAX_COLUMN);
        const row = shifted(reference.row, rows, MAX_ROW);
        if (col === undefined || row === undefined) return undefined;
        return `${dollar(reference.col)}${columnLetters(col)}${dollar(reference.row)}${row}`;
      }
    }
  });
}

/** A sheet name with its "!" that ends right before a reference. */
const QUALIFIER = /(?:'((?:[^']|'')+)'|([^\s!'"()[\]{},;:=+\-*/^&<>#]+))!$/;
/** Every string, and every sheet name with its "!", outside references to other workbooks. */
const QUALIFIERS = /"(?:[^"]|"")*"|'((?:[^']|'')+)'!|(?<![\p{L}\p{N}_.\\'\]])(\[[^\]'[]+\][\p{L}_\\][\p{L}\p{N}_.\\]*)!|(?<![\]#\p{L}\p{N}_.\\])([\p{L}_\\][\p{L}\p{N}_.\\]*)!/gu;

/** Which end of a range a row or column is; "only" for a reference to one cell. */
export type RangeEnd = "only" | "first" | "last";

/** Where rows and columns went. `sheet` is `undefined` for the formula's own sheet; `undefined` back means the row or column is gone. */
export interface ReferenceMap {
  readonly row: (sheet: string | undefined, row: number, end: RangeEnd) => number | undefined;
  readonly col: (sheet: string | undefined, col: number, end: RangeEnd) => number | undefined;
}

/**
 * The formula with every A1 reference written as the position it has after `map` moved it: what the formula would
 * say once rows and columns are inserted or deleted. Two formulas that mean the same cells give the same text. It is
 * for comparing only; a reference to something that is gone reads `<gone>`. References to other workbooks stay.
 */
export function placedFormula(formula: string, map: ReferenceMap): string {
  let previous: { readonly end: number; readonly sheet: string | undefined; readonly outside: boolean } | undefined;
  const text = (part: Part, letter: string, moved: number | undefined): string => `${part.absolute ? "$" : ""}${letter}${moved ?? "<gone>"}`;
  return (
    scanReferences(formula, (reference, start, end) => {
      // The second half of `Sheet!A1:B2` names the sheet of the first.
      const second = previous !== undefined && previous.end === start - 1 && formula[start - 1] === ":";
      let sheet: string | undefined;
      let outside: boolean;
      if (second && previous !== undefined) ({ sheet, outside } = previous);
      else {
        const qualifier = QUALIFIER.exec(formula.slice(0, start));
        sheet = qualifier === null ? undefined : (qualifier[1]?.replace(/''/g, "'") ?? qualifier[2]);
        outside = qualifier !== null && (sheet?.includes("[") === true || formula[qualifier.index - 1] === "]");
      }
      previous = { end, sheet, outside };
      const row = (part: Part, at: RangeEnd): string => text(part, "R", outside ? part.index : map.row(sheet, part.index, at));
      const col = (part: Part, at: RangeEnd): string => text(part, "C", outside ? part.index : map.col(sheet, part.index, at));
      switch (reference.kind) {
        case "columns":
          return `${col(reference.from, "first")}:${col(reference.to, "last")}`;
        case "rows":
          return `${row(reference.from, "first")}:${row(reference.to, "last")}`;
        case "cell": {
          const at: RangeEnd = second ? "last" : formula[end] === ":" ? "first" : "only";
          return row(reference.row, at) + col(reference.col, at);
        }
      }
    }) ?? formula
  );
}

/** The formula with every sheet name in quotes, and `rename` applied to it; names in other workbooks stay. */
export function renameSheets(formula: string, rename: (sheet: string) => string): string {
  if (!formula.includes("!")) return formula;
  return formula.replace(QUALIFIERS, (whole, quoted: string | undefined, external: string | undefined, bare: string | undefined) => {
    // A sheet in another workbook keeps its name; `[1]Rates!` and `'[1]Rates'!` are the same reference, written quoted.
    if (external !== undefined) return `'${external}'!`;
    const sheet = quoted?.replace(/''/g, "'") ?? bare;
    if (sheet === undefined || sheet.includes("[")) return whole;
    return `'${rename(sheet).replace(/'/g, "''")}'!`;
  });
}

/** The formula with its references and sheet names blanked: what stays the same when it moves, and when a range grows. */
export function formulaSkeleton(formula: string): string {
  const bare = renameSheets(formula, () => "").replaceAll("''!", "");
  return scanReferences(bare, () => "@") ?? bare;
}

export interface FormulaFamily {
  /**
   * Sheet-qualified A1 range from the first to the last member, e.g.
   * `Ledger!J2:J26`; one cell when the formula has no copy in its column or row.
   * Rows (or columns) between blocks are inside the range but not members.
   */
  readonly range: string;
  readonly cells: number;
  /** Every member, top to bottom or left to right. */
  readonly members: readonly CellKey[];
  /** The contiguous blocks of members, e.g. `["Ledger!J2:J13", "Ledger!J15:J26"]`. */
  readonly runs: readonly string[];
}

/** Formula cells by position and by column and row, with their relative forms computed on demand. */
export class FamilyIndex {
  private readonly bySheet = new Map<string, Map<string, WorkbookCell>>();
  /** Sheet -> column -> formula cells in row order. */
  private readonly columns = new Map<string, Map<number, WorkbookCell[]>>();
  /** Sheet -> row -> formula cells in column order. */
  private readonly rows = new Map<string, Map<number, WorkbookCell[]>>();
  private readonly forms = new Map<WorkbookCell, string>();
  private readonly cache = new Map<string, FormulaFamily>();

  constructor(model: Pick<WorkbookModel, "sheets">) {
    for (const sheet of model.sheets) {
      const cells = new Map<string, WorkbookCell>();
      const columns = new Map<number, WorkbookCell[]>();
      const rows = new Map<number, WorkbookCell[]>();
      for (const cell of sheet.cells) {
        if (cell.formula === undefined || cell.readError !== undefined) continue;
        cells.set(`${cell.ref.row}:${cell.ref.col}`, cell);
        const column = columns.get(cell.ref.col);
        if (column === undefined) columns.set(cell.ref.col, [cell]);
        else column.push(cell);
        const row = rows.get(cell.ref.row);
        if (row === undefined) rows.set(cell.ref.row, [cell]);
        else row.push(cell);
      }
      for (const list of columns.values()) list.sort((a, b) => a.ref.row - b.ref.row);
      for (const list of rows.values()) list.sort((a, b) => a.ref.col - b.ref.col);
      this.bySheet.set(sheet.name, cells);
      this.columns.set(sheet.name, columns);
      this.rows.set(sheet.name, rows);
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

  /** The formula cell at `key`, when the model has one. */
  cell(key: CellKey): WorkbookCell | undefined {
    const bang = key.lastIndexOf("!");
    const at = /^([A-Z]{1,3})([0-9]+)$/.exec(key.slice(bang + 1));
    if (at === null) return undefined;
    return this.bySheet.get(key.slice(0, bang))?.get(`${Number(at[2])}:${columnNumber(at[1])}`);
  }

  /**
   * Every copy of the cell's formula in its column, or in its row when the
   * row holds more copies (the column on a tie).
   */
  familyOf(key: CellKey): FormulaFamily {
    const cached = this.cache.get(key);
    if (cached !== undefined) return cached;
    const single: FormulaFamily = { range: key, cells: 1, members: [key], runs: [key] };
    const start = this.cell(key);
    if (start === undefined) return single;
    const sheet = start.ref.sheet;
    const form = this.form(start);
    const down = (this.columns.get(sheet)?.get(start.ref.col) ?? []).filter((cell) => this.form(cell) === form);
    const across = (this.rows.get(sheet)?.get(start.ref.row) ?? []).filter((cell) => this.form(cell) === form);
    const members = down.length >= across.length ? down : across;
    if (members.length <= 1) {
      this.cache.set(key, single);
      return single;
    }
    const vertical = members === down;
    const position = (cell: WorkbookCell): number => (vertical ? cell.ref.row : cell.ref.col);
    const name = (cell: WorkbookCell): string => `${columnLetters(cell.ref.col)}${cell.ref.row}`;
    const runs: string[] = [];
    let first = members[0];
    let last = members[0];
    for (const cell of [...members.slice(1), undefined]) {
      if (cell !== undefined && position(cell) === position(last) + 1) {
        last = cell;
        continue;
      }
      runs.push(first === last ? `${sheet}!${name(first)}` : `${sheet}!${name(first)}:${name(last)}`);
      if (cell !== undefined) {
        first = cell;
        last = cell;
      }
    }
    const family: FormulaFamily = {
      range: `${sheet}!${name(members[0])}:${name(members[members.length - 1])}`,
      cells: members.length,
      members: members.map((cell): CellKey => `${sheet}!${name(cell)}`),
      runs,
    };
    // Only this key: another member's own row may hold more copies, which would make its family a row.
    this.cache.set(key, family);
    return family;
  }
}

/** `FamilyIndex.familyOf` for a single lookup. */
export function familyOf(model: Pick<WorkbookModel, "sheets">, key: CellKey): FormulaFamily {
  return new FamilyIndex(model).familyOf(key);
}

/**
 * `patch` written into every copy of its target's formula: each member of
 * the target's family gets `afterFormula` translated to its own position.
 * Members that are array formulas, or whose translation would leave the
 * sheet, keep their formula. Returns `patch` itself when the family has no
 * other member. `skip` lists cells another fix already writes.
 */
export function familyPatch(index: FamilyIndex, patch: PatchProposal, skip: ReadonlySet<CellKey> = new Set()): PatchProposal {
  const targetKey: CellKey = `${patch.target.sheet}!${patch.target.address}`;
  const target = index.cell(targetKey);
  if (target === undefined || target.formulaKind === "array" || target.formula !== patch.beforeFormula) return patch;
  const family = index.familyOf(targetKey);
  if (family.cells <= 1) return patch;
  const siblings: PatchSibling[] = [];
  for (const member of family.members) {
    if (member === targetKey || skip.has(member)) continue;
    const cell = index.cell(member);
    if (cell?.formula === undefined || cell.formulaKind === "array") continue;
    const after = translateFormula(patch.afterFormula, cell.ref.row - target.ref.row, cell.ref.col - target.ref.col);
    if (after === undefined) continue;
    siblings.push({ target: cell.ref, beforeFormula: cell.formula, afterFormula: after });
  }
  if (siblings.length === 0) return patch;
  const copies = siblings.length + 1;
  return {
    ...patch,
    patchId: `${patch.patchId}@${family.range}`,
    siblings,
    rationale:
      `${patch.rationale} The same guard is written into all ${copies.toLocaleString("en-US")} copies of this formula in ${family.range}` +
      `${family.runs.length > 1 ? ` (${family.runs.length} blocks)` : ""}, each with its own row's cells.`,
  };
}
