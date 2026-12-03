/**
 * Workbook_Adapter: `.xlsx` bytes -> WorkbookModel + HF_Instance + Trust_Ledger.
 *
 * Pipeline (Requirements 2-6):
 * 1. upload limits: bytes before ExcelJS, then sheets, then non-empty cells
 * 2. defensive parse: one failure boundary per cell
 * 3. package inspection (jszip): VBA project, pivot tables
 * 4. Preflight_Scanner over every formula
 * 5. HF_Instance with the Parity_Config; flagged cells load their cached value
 * 6. Trust_Ledger, after the batch has returned
 *
 * Input errors are returned as `LoadError`, never thrown.
 */
import * as ExcelJS from "exceljs";
import JSZip from "jszip";
import {
  type CellKey,
  type CellRef,
  CONTRACTS_VERSION,
  type CellTrustEntry,
  type FormulaKind,
  type NamedRange,
  UPLOAD_LIMITS,
  type WorkbookCell,
  type WorkbookModel,
  type WorkbookSheet,
  type WorkbookWarning,
  type WorkerErrorCode,
} from "./contracts";
import { buildParityInstance, cellKey, type HfInstance } from "./hf-parity";
import { describeFinding, type PreflightFinding, scanFormula } from "./preflight-scanner";
import { normalizeScalar } from "./scalar";
import { sha256Hex } from "./sha256";
import { buildLedger } from "./trust-ledger";

export interface LoadResult {
  readonly model: WorkbookModel;
  readonly ledger: readonly CellTrustEntry[];
  /** Caller owns this instance and reuses it across fuzz runs. */
  readonly hf: HfInstance;
}

export interface LoadError {
  readonly code: WorkerErrorCode;
  readonly message: string;
}

export function isLoadError(result: LoadResult | LoadError): result is LoadError {
  return "code" in result;
}

/**
 * The subset of an ExcelJS cell the adapter reads. `ExcelJS.Cell` satisfies
 * it; tests can supply objects whose getters throw.
 */
export interface ExcelCellLike {
  readonly address: string;
  /** Numbers at runtime; ExcelJS 4.4 typings declare them as strings. */
  readonly row: number | string;
  readonly col: number | string;
  readonly type: number;
  readonly value: unknown;
  readonly formula: unknown;
  readonly result: unknown;
  readonly numFmt?: unknown;
}

export interface CellReadResult {
  /** `null` for cells that hold no value (empty, or a merged-range slave). */
  readonly cell: WorkbookCell | null;
  /** Counts toward `UPLOAD_LIMITS.maxNonEmptyCells` and `nonEmptyCellCount`. */
  readonly nonEmpty: boolean;
  readonly warning?: WorkbookWarning;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null;
}

function errorMessage(error: unknown): string {
  if (error instanceof Error && error.message !== "") return error.message;
  return String(error);
}

function keyOf(ref: CellRef): CellKey {
  return `${ref.sheet}!${ref.address}`;
}

function stripLeadingEquals(formula: string): string {
  return formula.startsWith("=") ? formula.slice(1) : formula;
}

function formulaKindOf(value: Record<string, unknown>): { kind: FormulaKind; sharedMaster?: string } {
  if ("sharedFormula" in value) {
    const master = typeof value.sharedFormula === "string" ? value.sharedFormula.replace(/\$/g, "").toUpperCase() : "";
    return master === "" ? { kind: "sharedChild" } : { kind: "sharedChild", sharedMaster: master };
  }
  if (value.shareType === "shared") return { kind: "sharedMaster" };
  if (value.shareType === "array") return { kind: "array" };
  return { kind: "single" };
}

/**
 * Reads one ExcelJS cell inside its own failure boundary (Requirement 3.2,
 * 3.3). Any throw while reading `value`, `formula`, `result`, or `numFmt`
 * sets `readError` and produces a `CELL_READ_FAILED` warning naming the cell.
 */
export function readCell(source: ExcelCellLike, sheetName: string): CellReadResult {
  const ref: CellRef = {
    sheet: sheetName,
    address: source.address.replace(/\$/g, "").toUpperCase(),
    row: Number(source.row),
    col: Number(source.col),
  };
  if (source.type === ExcelJS.ValueType.Merge) {
    // ExcelJS echoes the master's value on merged slaves; the file stores none.
    return { cell: null, nonEmpty: false };
  }
  try {
    const value = source.value;
    if (value === null || value === undefined) return { cell: null, nonEmpty: false };

    const numFmtRaw = source.numFmt;
    const numFmt = typeof numFmtRaw === "string" && numFmtRaw !== "" ? { numFmt: numFmtRaw } : {};
    const isFormula =
      source.type === ExcelJS.ValueType.Formula || (isRecord(value) && ("formula" in value || "sharedFormula" in value));

    if (!isFormula) {
      return { cell: { ref, cached: normalizeScalar(value), ...numFmt }, nonEmpty: true };
    }

    const formulaText = source.formula;
    const result = source.result;
    if (typeof formulaText !== "string" || formulaText.trim() === "") {
      throw new Error("formula cell has no formula text (unresolved shared formula)");
    }
    const { kind, sharedMaster } = formulaKindOf(isRecord(value) ? value : {});
    const cached = result === undefined || result === null ? undefined : normalizeScalar(result);
    const cell: WorkbookCell = {
      ref,
      cached,
      formula: stripLeadingEquals(formulaText),
      formulaKind: kind,
      ...(sharedMaster === undefined ? {} : { sharedMaster }),
      ...numFmt,
    };
    return { cell, nonEmpty: true };
  } catch (error) {
    const detail = errorMessage(error);
    return {
      cell: { ref, cached: undefined, readError: detail },
      nonEmpty: true,
      warning: {
        code: "CELL_READ_FAILED",
        message: `Could not read cell ${keyOf(ref)}: ${detail}`,
        cell: ref,
      },
    };
  }
}

function copyBytes(bytes: ArrayBuffer | Uint8Array): Uint8Array {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(ArrayBuffer.isView(bytes) ? bytes : new Uint8Array(bytes));
  return copy;
}

function readNamedRanges(workbook: ExcelJS.Workbook): NamedRange[] {
  const named: NamedRange[] = [];
  for (const entry of workbook.definedNames.model) {
    if (entry.ranges.length === 0) continue;
    named.push({ name: entry.name, range: entry.ranges.join(",") });
  }
  return named;
}

function readMerges(worksheet: ExcelJS.Worksheet): string[] {
  try {
    return [...worksheet.model.merges];
  } catch {
    return [];
  }
}

interface PackageParts {
  readonly vba: boolean;
  readonly pivot: boolean;
}

/** OPC part names are case-insensitive, so compare lowercased paths. */
async function inspectPackage(bytes: Uint8Array): Promise<PackageParts> {
  const zip = await JSZip.loadAsync(bytes);
  const names = Object.keys(zip.files).map((name) => name.replace(/^\//, "").toLowerCase());
  return {
    vba: names.includes("xl/vbaproject.bin"),
    pivot: names.some((name) => name.startsWith("xl/pivottables/")),
  };
}

/**
 * Parses `.xlsx` bytes, enforces upload limits, builds the HF_Instance with
 * the Parity_Config, and labels every formula cell. Never mutates `bytes`.
 */
export async function loadWorkbook(
  bytes: ArrayBuffer | Uint8Array,
  fileName: string,
): Promise<LoadResult | LoadError> {
  const byteLength = bytes.byteLength;
  if (byteLength > UPLOAD_LIMITS.maxBytes) {
    return {
      code: "FILE_TOO_LARGE",
      message: `${fileName} is ${byteLength} bytes; the limit is ${UPLOAD_LIMITS.maxBytes} bytes.`,
    };
  }

  // Private copies: neither ExcelJS nor jszip ever sees the caller's buffer.
  const workbook = new ExcelJS.Workbook();
  try {
    await workbook.xlsx.load(copyBytes(bytes) as unknown as Parameters<ExcelJS.Xlsx["load"]>[0]);
  } catch (error) {
    return { code: "PARSE_FAILED", message: errorMessage(error) };
  }

  const worksheets = workbook.worksheets;
  if (worksheets.length > UPLOAD_LIMITS.maxSheets) {
    return {
      code: "TOO_MANY_SHEETS",
      message: `${fileName} has ${worksheets.length} worksheets; the limit is ${UPLOAD_LIMITS.maxSheets}.`,
    };
  }

  const warnings: WorkbookWarning[] = [];
  const sheets: WorkbookSheet[] = [];
  let nonEmptyCellCount = 0;
  let formulaCount = 0;
  let overLimit = false;

  for (const [index, worksheet] of worksheets.entries()) {
    const cells: WorkbookCell[] = [];
    worksheet.eachRow({ includeEmpty: false }, (row) => {
      if (overLimit) return;
      row.eachCell({ includeEmpty: false }, (source) => {
        const read = readCell(source, worksheet.name);
        if (read.nonEmpty) nonEmptyCellCount++;
        if (read.warning !== undefined) warnings.push(read.warning);
        if (read.cell === null) return;
        if (read.cell.formula !== undefined) formulaCount++;
        cells.push(read.cell);
      });
      if (nonEmptyCellCount > UPLOAD_LIMITS.maxNonEmptyCells) overLimit = true;
    });
    if (overLimit) {
      return {
        code: "TOO_MANY_CELLS",
        message: `${fileName} has more than ${UPLOAD_LIMITS.maxNonEmptyCells} non-empty cells.`,
      };
    }
    sheets.push({
      name: worksheet.name,
      index,
      rowCount: worksheet.rowCount,
      columnCount: worksheet.columnCount,
      cells,
      merges: readMerges(worksheet),
    });
  }

  let parts: PackageParts;
  try {
    parts = await inspectPackage(copyBytes(bytes));
  } catch (error) {
    return { code: "PARSE_FAILED", message: errorMessage(error) };
  }
  if (workbook.properties.date1904) {
    warnings.push({
      code: "DATE_1904",
      message: "The workbook uses the 1904 date system; DreadSheet evaluates dates in the 1900 system.",
    });
  }
  if (parts.vba) {
    warnings.push({
      code: "VBA_PRESENT",
      message: "The workbook contains a VBA project (xl/vbaProject.bin); macros are never run.",
    });
  }
  if (parts.pivot) {
    warnings.push({
      code: "PIVOT_PRESENT",
      message: "The workbook contains pivot tables (xl/pivotTables/); pivot results are not recomputed.",
    });
  }

  const findings = new Map<CellKey, PreflightFinding>();
  for (const sheet of sheets) {
    for (const cell of sheet.cells) {
      if (cell.formula === undefined || cell.readError !== undefined) continue;
      const finding = scanFormula(cell.formula);
      if (finding === null) continue;
      const key = cellKey(cell);
      findings.set(key, finding);
      warnings.push({
        code: "UNSUPPORTED_FUNCTION",
        message: `${key} uses ${describeFinding(finding).join(", ")}, which DreadSheet does not evaluate.`,
        cell: cell.ref,
      });
      for (const construct of finding.constructs) {
        if (construct.kind !== "externalRef") continue;
        warnings.push({
          code: "EXTERNAL_LINK",
          message: `${key} references another workbook: "${construct.text}".`,
          cell: cell.ref,
        });
      }
    }
  }

  const model: WorkbookModel = {
    contractsVersion: CONTRACTS_VERSION,
    fileName,
    byteLength,
    sha256: await sha256Hex(bytes),
    sheets,
    namedRanges: readNamedRanges(workbook),
    nonEmptyCellCount,
    formulaCount,
    warnings,
  };

  let hf: HfInstance;
  try {
    hf = buildParityInstance(model, { cachedOnly: new Set(findings.keys()) });
  } catch (error) {
    return { code: "ENGINE_FAILED", message: errorMessage(error) };
  }

  // buildParityInstance has returned, so every batch is complete.
  const ledger = buildLedger(model, hf, findings);
  return { model, ledger, hf };
}
