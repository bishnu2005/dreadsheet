/**
 * HyperFormula Excel-parity engine: the one Parity_Config, the instance
 * builder, and the HyperFormula error -> Excel error mapping.
 *
 * Keeping these in one module prevents config drift between the workbook
 * adapter, the fuzz engine, and the patch verifier.
 */
import {
  type CellValue,
  type ConfigParams,
  DetailedCellError,
  ErrorType,
  HyperFormula,
  type RawCellContent,
} from "hyperformula";
import type {
  CellError,
  CellKey,
  CellScalar,
  ExcelErrorCode,
  WorkbookCell,
  WorkbookModel,
} from "./contracts";
import { isExcelFunction } from "./excel-functions";
import { registerParityFunctions } from "./hf-functions";
import { calledFunctions, engineGapConstructs, type PreflightFinding, scanFormula, withConstructs } from "./preflight-scanner";

export type HfInstance = HyperFormula;

// ---------------------------------------------------------------------------
// Formula text as the engine reads it
// ---------------------------------------------------------------------------

/**
 * File-format prefixes Excel writes before newer functions (`_xlfn.XLOOKUP`,
 * `_xlfn._xlws.SORT`), LAMBDA parameters (`_xlpm.x`), and user-defined
 * functions (`_xludf.F`). HyperFormula parses the bare names only.
 */
const ENGINE_PREFIX = /^_(?:xlfn|xlws|xlpm|xludf)\./i;
const IDENTIFIER_CHAR = /[A-Za-z0-9_.\\$\u00C0-\uFFFF]/;

/**
 * `formula` (no leading `=`) with the OOXML prefixes removed, as HyperFormula
 * must receive it. Text inside string literals and quoted sheet names, and a
 * prefix inside a longer identifier, is left alone. The WorkbookModel keeps
 * the stored text, so a patch export writes the prefixes back for Excel.
 */
export function engineFormula(formula: string): string {
  let out = "";
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      let j = i + 1;
      while (j < formula.length) {
        if (formula[j] === ch) {
          if (formula[j + 1] === ch) {
            j += 2;
            continue;
          }
          j++;
          break;
        }
        j++;
      }
      out += formula.slice(i, j);
      i = j;
      continue;
    }
    if (ch === "_" && (i === 0 || !IDENTIFIER_CHAR.test(formula[i - 1]))) {
      let j = i;
      for (let m = ENGINE_PREFIX.exec(formula.slice(j, j + 7)); m !== null; m = ENGINE_PREFIX.exec(formula.slice(j, j + 7))) j += m[0].length;
      if (j > i) {
        i = j;
        continue;
      }
    }
    out += ch;
    i++;
  }
  return out;
}

let registeredFunctions: ReadonlySet<string> | undefined;

/** Whether HyperFormula implements a worksheet function of this (English) name. */
export function engineHasFunction(name: string): boolean {
  registeredFunctions ??= new Set(HyperFormula.getRegisteredFunctionNames("enGB").map((fn) => fn.toUpperCase()));
  return registeredFunctions.has(name.toUpperCase());
}

/** Exactly the Parity_Config fields from the requirements glossary. */
export const PARITY_CONFIG = Object.freeze({
  licenseKey: "gpl-v3",
  useArrayArithmetic: true,
  ignoreWhiteSpace: "any",
  evaluateNullToZero: true,
  leapYear1900: true,
  nullDate: Object.freeze({ year: 1899, month: 12, day: 31 }),
  caseSensitive: false,
  accentSensitive: true,
  useWildcards: true,
  matchWholeCell: true,
  undoLimit: 0,
} as const) satisfies Partial<ConfigParams>;

export interface ParityBuildOptions {
  /**
   * Cells that must not be evaluated (Unsupported_Construct found by the
   * preflight scanner). Each loads its `cached` value instead of its formula,
   * or an empty cell when `cached` is `undefined`.
   */
  readonly cachedOnly?: ReadonlySet<CellKey>;
}

export function cellKey(cell: WorkbookCell): CellKey {
  return `${cell.ref.sheet}!${cell.ref.address}`;
}

/**
 * Converts a literal CellScalar to HyperFormula raw content.
 *
 * Strings get a leading apostrophe so HyperFormula stores them as text and
 * does not reinterpret "123", "TRUE", dates, or "=..." (it strips exactly one
 * apostrophe). Errors load as their code; HyperFormula 3.5 parses every code
 * except `#NULL!` and `#CALC!`, which it has no error type for and keeps as
 * text.
 */
function scalarToRaw(value: CellScalar | undefined): RawCellContent {
  if (value === undefined || value === null) return null;
  if (typeof value === "string") return `'${value}`;
  if (typeof value === "object") return value.code;
  return value;
}

function cellContent(cell: WorkbookCell, cachedOnly: ReadonlySet<CellKey>): RawCellContent {
  // A cell ExcelJS failed to read never gets its (possibly partial) formula.
  const evaluate =
    cell.formula !== undefined && cell.readError === undefined && !cachedOnly.has(cellKey(cell));
  return evaluate && cell.formula !== undefined ? `=${engineFormula(cell.formula)}` : scalarToRaw(cell.cached);
}

/**
 * Builds one HF_Instance for a workbook model with exactly PARITY_CONFIG:
 * named expressions `TRUE`/`FALSE`, one HF sheet per `WorkbookSheet` (same
 * name, workbook order), every `NamedRange` as a global named expression,
 * then all cell contents in one suspended evaluation, in sheet order.
 *
 * Throws if HyperFormula rejects a sheet name or defined name; the message
 * names the offending item, and the half-built instance is destroyed first.
 * Callers read values only after this returns.
 */
export function buildParityInstance(
  model: Pick<WorkbookModel, "sheets" | "namedRanges">,
  options: ParityBuildOptions = {},
): HfInstance {
  const cachedOnly = options.cachedOnly ?? new Set<CellKey>();
  // IRR that matches Excel on long series (see hf-functions.ts); before the first instance.
  registerParityFunctions();
  const hf = HyperFormula.buildEmpty({ ...PARITY_CONFIG, nullDate: { ...PARITY_CONFIG.nullDate } });
  // An instance that fails to build is destroyed here: the caller never gets it, so nothing else could free it.
  try {
    // HyperFormula 3.5 does not parse bare TRUE/FALSE the way Excel does.
    hf.addNamedExpression("TRUE", "=TRUE()");
    hf.addNamedExpression("FALSE", "=FALSE()");

    const sheetIds: number[] = [];
    for (const sheet of model.sheets) {
      hf.addSheet(sheet.name);
      const id = hf.getSheetId(sheet.name);
      if (id === undefined) throw new Error(`HyperFormula did not create sheet "${sheet.name}".`);
      sheetIds.push(id);
    }

    // Sheets exist first so range references in named expressions resolve.
    for (const named of model.namedRanges) {
      try {
        hf.addNamedExpression(named.name, `=${named.range}`);
      } catch (error) {
        const detail = error instanceof Error ? error.message : String(error);
        throw new Error(`HyperFormula rejected defined name "${named.name}" (${named.range}): ${detail}`);
      }
    }

    // One suspended evaluation instead of `hf.batch()`: HyperFormula 3.5 re-scans every operation
    // already in a batch's undo entry on each new write (UndoRedo.clearRedoStack), so a batch of n
    // writes costs O(n^2), about 20 s for 100,000 cells. With `undoLimit: 0` the two give the same
    // engine state; values are still read only after evaluation resumes.
    hf.suspendEvaluation();
    try {
      model.sheets.forEach((sheet, position) => {
        const sheetId = sheetIds[position];
        for (const cell of sheet.cells) {
          const content = cellContent(cell, cachedOnly);
          if (content === null) continue; // already empty
          hf.setCellContents({ sheet: sheetId, row: cell.ref.row - 1, col: cell.ref.col - 1 }, content);
        }
      });
    } finally {
      hf.resumeEvaluation();
    }
  } catch (error) {
    hf.destroy();
    throw error;
  }

  trimDependentLists(hf);
  return hf;
}

/**
 * HyperFormula keeps, per cell, a list of the cells that read it, filled
 * with `push`. The JavaScript engine reserves room for 17 entries in a list
 * grown that way, and most hold one, so a 350,000-cell workbook spent 22 MB
 * on empty room. Each list is replaced by a copy of its own length, with the
 * same entries; later edits append to the copy as before. The lists are not
 * part of HyperFormula's declared API, so any other shape is left alone.
 */
function trimDependentLists(hf: HfInstance): void {
  const graph: { readonly edgesSparseArray?: unknown } = hf.graph as unknown as { readonly edgesSparseArray?: unknown };
  const lists = graph.edgesSparseArray;
  if (!Array.isArray(lists)) return;
  lists.forEach((list: unknown, i) => {
    if (Array.isArray(list)) lists[i] = list.slice();
  });
}

// ---------------------------------------------------------------------------
// Which cells the engine never evaluates
// ---------------------------------------------------------------------------

/**
 * Cells that load Excel's cached value instead of their formula, found from
 * the formula text alone: every Preflight_Scanner construct, plus calls the
 * engine cannot run (Excel functions HyperFormula lacks, add-in functions).
 */
export function preflightFindings(model: Pick<WorkbookModel, "sheets">): Map<CellKey, PreflightFinding> {
  const findings = new Map<CellKey, PreflightFinding>();
  for (const sheet of model.sheets) {
    for (const cell of sheet.cells) {
      if (cell.formula === undefined || cell.readError !== undefined) continue;
      const finding = withConstructs(scanFormula(cell.formula), engineGapConstructs(cell.formula, engineHasFunction, isExcelFunction));
      if (finding !== null) findings.set(cellKey(cell), finding);
    }
  }
  return findings;
}

/** Whether formula text alone keeps a cell from being evaluated (a scanner construct or a call the engine cannot run). */
export function cannotEvaluate(formula: string): boolean {
  return scanFormula(formula) !== null || engineGapConstructs(formula, engineHasFunction, isExcelFunction).length > 0;
}

/**
 * Cells whose formula names a defined name the workbook model does not carry
 * (HyperFormula returns `#NAME?`) while Excel cached a normal value: Excel
 * knew the name, DreadSheet could not read it. Read after the build returned.
 */
function unknownNameFindings(
  model: Pick<WorkbookModel, "sheets" | "namedRanges">,
  hf: HfInstance,
  findings: ReadonlyMap<CellKey, PreflightFinding>,
): Map<CellKey, PreflightFinding> {
  const late = new Map<CellKey, PreflightFinding>();
  const defined = new Set(["true", "false", ...model.namedRanges.map((named) => named.name.toLowerCase())]);
  for (const sheet of model.sheets) {
    const sheetId = hf.getSheetId(sheet.name);
    if (sheetId === undefined) continue;
    for (const cell of sheet.cells) {
      if (cell.formula === undefined || cell.readError !== undefined || findings.has(cellKey(cell))) continue;
      if (cell.cached === undefined || (typeof cell.cached === "object" && cell.cached !== null)) continue;
      const value = hf.getCellValue({ sheet: sheetId, row: cell.ref.row - 1, col: cell.ref.col - 1 });
      if (!(value instanceof DetailedCellError) || value.type !== ErrorType.NAME) continue;
      // Functions neither Excel's list nor the engine knows: Excel computed a value, so it knew them
      // (an add-in or a newer function), and DreadSheet cannot evaluate them.
      const unknownFunctions = calledFunctions(cell.formula).filter((name) => !engineHasFunction(name) && !isExcelFunction(name));
      let names: string[];
      try {
        names = hf.getNamedExpressionsFromFormula(`=${engineFormula(cell.formula)}`);
      } catch {
        names = [];
      }
      const unknown = [...new Set(names.filter((name) => !defined.has(name.toLowerCase())))];
      if (unknown.length === 0 && unknownFunctions.length === 0) continue;
      late.set(cellKey(cell), {
        unsupportedFunctions: unknownFunctions,
        constructs: [
          ...unknownFunctions.map((name) => ({ kind: "unknownFunc" as const, text: name })),
          ...unknown.map((name) => ({ kind: "unknownName" as const, text: name })),
        ],
      });
    }
  }
  return late;
}

export interface EvaluatedInstance {
  readonly hf: HfInstance;
  /** Every cell loaded from Excel's cache, with the reason: the Trust_Ledger labels exactly these `Unsupported` roots. */
  readonly findings: ReadonlyMap<CellKey, PreflightFinding>;
}

/**
 * The HF_Instance every core module evaluates a workbook with: formulas the
 * engine cannot evaluate load Excel's cached value (`preflightFindings`, then
 * unknown defined names found on the first build, which triggers one rebuild).
 * Throws as `buildParityInstance` does.
 */
export function buildEvaluatedInstance(model: Pick<WorkbookModel, "sheets" | "namedRanges">): EvaluatedInstance {
  const findings = preflightFindings(model);
  const hf = buildParityInstance(model, { cachedOnly: new Set(findings.keys()) });
  let late: Map<CellKey, PreflightFinding>;
  try {
    late = unknownNameFindings(model, hf, findings);
  } catch (error) {
    hf.destroy();
    throw error;
  }
  if (late.size === 0) return { hf, findings };
  hf.destroy();
  const all = new Map([...findings, ...late]);
  return { hf: buildParityInstance(model, { cachedOnly: new Set(all.keys()) }), findings: all };
}

/**
 * HyperFormula ErrorType -> Excel error code, in one table.
 *
 * Assumption (open decision 2, not yet confirmed by the user): CYCLE, ERROR,
 * and LIC have no Excel equivalent and map to `#CALC!`.
 * HyperFormula 3.5 has no NULL error type, so `#NULL!` never comes from here.
 */
const HF_ERROR_TO_EXCEL: Readonly<Record<ErrorType, ExcelErrorCode>> = Object.freeze({
  [ErrorType.DIV_BY_ZERO]: "#DIV/0!",
  [ErrorType.NUM]: "#NUM!",
  [ErrorType.NA]: "#N/A",
  [ErrorType.NAME]: "#NAME?",
  [ErrorType.REF]: "#REF!",
  [ErrorType.VALUE]: "#VALUE!",
  [ErrorType.SPILL]: "#SPILL!",
  [ErrorType.CYCLE]: "#CALC!",
  [ErrorType.ERROR]: "#CALC!",
  [ErrorType.LIC]: "#CALC!",
});

/** Fallback for an ErrorType added by a later HyperFormula release. */
const UNKNOWN_HF_ERROR: ExcelErrorCode = "#CALC!";

export function toCellError(error: DetailedCellError): CellError {
  const mapped: ExcelErrorCode | undefined = HF_ERROR_TO_EXCEL[error.type];
  return { kind: "error", code: mapped ?? UNKNOWN_HF_ERROR };
}

/**
 * Converts a HyperFormula cell value to a CellScalar: errors through
 * `toCellError`, `-0` to `0`, everything else unchanged. Call only after
 * every `hf.batch()` has returned.
 */
export function toScalar(value: CellValue): CellScalar {
  if (value instanceof DetailedCellError) return toCellError(value);
  if (typeof value === "number") return value === 0 ? 0 : value;
  return value;
}
