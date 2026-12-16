/**
 * Workbook_Adapter: `.xlsx` bytes -> WorkbookModel + HF_Instance + Trust_Ledger.
 *
 * Pipeline:
 * 1. name and byte triage with plain-English messages
 *    (`workbook-signature.ts`): `.xlsm` names, empty files, files over
 *    `MAX_FILE_BYTES`, OLE2 bytes (encrypted or `.xls`), and bytes that are
 *    not a zip
 * 1b. zip-bomb limits (`zip-limits.ts`): the declared sizes in the central
 *    directory, then every part inflated as a stream with a running byte
 *    counter. A package past a limit is FILE_TOO_LARGE with how far it
 *    expands, before any part is unpacked for keeps.
 * 2. `openPackage` (Workbook_Census, `workbook-census.ts`) indexes the zip
 *    entries, finds the workbook part through `_rels/.rels` (any case, any
 *    leading "/"), lists the worksheets through the workbook's relationships,
 *    notes a VBA project or pivot tables, and works out whether ExcelJS can
 *    read the package as it is (`excelJsPlan`). A zip jszip cannot open, or
 *    one without a workbook part, is refused here.
 * 3. upload limits from the census (`MAX_SHEETS`, then `MAX_CELLS`), before
 *    ExcelJS expands any sheet
 * 4. `excelJsBytes` gives ExcelJS a private copy of the bytes, or, for a
 *    package with other part names, a stored zip with the parts renamed to
 *    ExcelJS's names and the relationship targets rewritten
 * 5. ExcelJS parses those bytes. A throw is classified (`load-failure.ts`):
 *    out of memory gives FILE_TOO_LARGE; damaged zip data, or a part whose
 *    XML is not well-formed, gives PARSE_FAILED naming the part; anything
 *    else gives INTERNAL, DreadSheet's fault, with a diagnostic line
 * 6. read boundary: the worksheets, cells, properties, and defined names are
 *    read inside one try, and a throw gives PARSE_FAILED. A single bad cell is
 *    a CELL_READ_FAILED warning instead. The sheet and cell limits are checked
 *    again on what ExcelJS parsed, with an early exit while reading.
 * 7. SHA-256 of the input bytes (`sha256Hex`: Web Crypto, or JavaScript on a
 *    page without it), before any HF_Instance exists
 * 8. HF_Instance with the Parity_Config (`buildEvaluatedInstance`); cells the
 *    Preflight_Scanner flags load their cached value. A throw gives
 *    ENGINE_FAILED.
 * 9. scanner warnings and the Trust_Ledger, after the build has returned
 *
 * A throw in step 7 or 9 gives INTERNAL, since the file was read and the
 * failure is DreadSheet's; after step 8 the HF_Instance is destroyed first.
 * Input errors are returned as `LoadError`, never thrown.
 */
import * as ExcelJS from "exceljs";
import {
  type CellKey,
  type CellRef,
  CONTRACTS_VERSION,
  type CellTrustEntry,
  type FormulaKind,
  MAX_CELLS,
  MAX_FILE_BYTES,
  MAX_SHEETS,
  type NamedRange,
  type WorkbookCell,
  type WorkbookModel,
  type WorkbookSheet,
  type WorkbookWarning,
  type WorkerErrorCode,
} from "./contracts";
import { omittedPartsWarning } from "./export-loss";
import { definedNamesOf } from "./package-xml";
import { buildEvaluatedInstance, type HfInstance } from "./hf-parity";
import {
  DAMAGED_DATA,
  damagedPart,
  expandsTooFar,
  grouped,
  internalFailure,
  isOutOfMemory,
  isZipDamage,
  tooLargeToUnpack,
  xmlProblem,
} from "./load-failure";
import { describeFinding } from "./preflight-scanner";
import { normalizeScalar } from "./scalar";
import { sha256Hex } from "./sha256";
import type { DiffSource } from "./workbook-diff";
import { buildLedger } from "./trust-ledger";
import { countNonEmptyCells, excelJsBytes, openPackage, type PackageIndex } from "./workbook-census";
import { byteSignature, LOAD_MESSAGES, looksLikeText, ole2Message, zipMessage } from "./workbook-signature";
import { compressedSizeOf, ExpansionLimitError, expansionProblem, readCentralDirectory, readPartText } from "./zip-limits";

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
  /** Counts toward `MAX_CELLS` and `nonEmptyCellCount`. */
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

/** Most columns whose saved width is read; wider sheets use default widths past it. */
const MAX_WIDTH_COLUMNS = 1_024;

/** Saved column widths (Excel character units) up to the last used column; 0 where none is set. */
function readColumnWidths(worksheet: ExcelJS.Worksheet, columns: number): number[] {
  const widths: number[] = [];
  try {
    for (let col = 1; col <= Math.min(columns, MAX_WIDTH_COLUMNS); col++) {
      const width: unknown = worksheet.getColumn(col).width;
      widths.push(typeof width === "number" && Number.isFinite(width) && width > 0 ? width : 0);
    }
  } catch {
    return [];
  }
  while (widths.length > 0 && widths[widths.length - 1] === 0) widths.pop();
  return widths;
}

/** Load stages reported to `LoadOptions.onStage`, in order. */
export const LOAD_STAGES = Object.freeze([
  "Checking the file",
  "Reading cells",
  "Building the formula engine",
  "Comparing with Excel's saved values",
] as const);

export interface LoadOptions {
  /** Called as each of `LOAD_STAGES` begins. */
  readonly onStage?: (stage: (typeof LOAD_STAGES)[number], index: number) => void;
}

function fileTooLarge(fileName: string, byteLength: number): LoadError {
  const megabytes = (byteLength / (1024 * 1024)).toFixed(1);
  return {
    code: "FILE_TOO_LARGE",
    message:
      `${fileName} is ${grouped(byteLength)} bytes (${megabytes} MB); ` +
      `the limit is ${grouped(MAX_FILE_BYTES)} bytes (${MAX_FILE_BYTES / (1024 * 1024)} MB).`,
  };
}

function tooManySheets(fileName: string, sheets: number): LoadError {
  return {
    code: "TOO_MANY_SHEETS",
    message: `${fileName} has ${grouped(sheets)} worksheets; the limit is ${grouped(MAX_SHEETS)}.`,
  };
}

/** `counted` is how many non-empty cells were seen before counting stopped. */
function tooManyCells(fileName: string, counted: number): LoadError {
  return {
    code: "TOO_MANY_CELLS",
    message:
      `${fileName} has more than ${grouped(MAX_CELLS)} non-empty cells ` +
      `(${grouped(counted)} counted before stopping); the limit is ${grouped(MAX_CELLS)}.`,
  };
}

/**
 * Parses `.xlsx` bytes, enforces upload limits, builds the HF_Instance with
 * the Parity_Config, and labels every formula cell. Never mutates `bytes`.
 */
export async function loadWorkbook(
  bytes: ArrayBuffer | Uint8Array,
  fileName: string,
  options: LoadOptions = {},
): Promise<LoadResult | LoadError> {
  const parsed = await parseWorkbook(bytes, fileName, options);
  if ("code" in parsed) return parsed;
  const { workbook, pkg, view } = parsed;
  const byteLength = bytes.byteLength;
  try {
    return await modelFromWorkbook(workbook, pkg, bytes, fileName, byteLength, options);
  } catch (error) {
    // Input errors are returned, never thrown. Only a failure while reading what ExcelJS parsed
    // (a part it accepted but left half-built) is the file's fault. A failure in DreadSheet's own
    // steps after that is reported as DreadSheet's, never as "not a valid .xlsx workbook".
    if (error instanceof WorkbookReadError) return parseFailed(LOAD_MESSAGES.unreadableWorkbook);
    if (error instanceof EngineBuildError) return { code: "ENGINE_FAILED", message: error.message };
    if (isOutOfMemory(error)) return tooLargeToUnpack(fileName, byteLength, readCentralDirectory(view)?.expandedBytes);
    return internalFailure(fileName, "check", error);
  }
}

/**
 * The sheets and defined names of a workbook as the file stores them, read with every check of `loadWorkbook` but
 * without the formula engine: the second file of a diff (`workbook-diff.ts`). Never mutates `bytes`.
 */
export async function readWorkbookContent(bytes: ArrayBuffer | Uint8Array, fileName: string): Promise<DiffSource | LoadError> {
  const parsed = await parseWorkbook(bytes, fileName, {});
  if ("code" in parsed) return parsed;
  try {
    const read = readSheets(parsed.workbook, fileName, []);
    if ("code" in read) return read;
    return { fileName, sheets: read.sheets, names: await definedNamesOf(parsed.pkg.zip) };
  } catch (error) {
    if (error instanceof WorkbookReadError) return parseFailed(LOAD_MESSAGES.unreadableWorkbook);
    if (isOutOfMemory(error)) return tooLargeToUnpack(fileName, bytes.byteLength, readCentralDirectory(parsed.view)?.expandedBytes);
    return internalFailure(fileName, "read", error);
  }
}

/** Steps 1 to 5: what the bytes are, the zip-bomb and upload limits, then ExcelJS's parse. */
async function parseWorkbook(
  bytes: ArrayBuffer | Uint8Array,
  fileName: string,
  options: LoadOptions,
): Promise<{ readonly workbook: ExcelJS.Workbook; readonly pkg: PackageIndex; readonly view: Uint8Array } | LoadError> {
  options.onStage?.(LOAD_STAGES[0], 0);
  if (/\.xlsm$/i.test(fileName.trim())) return parseFailed(LOAD_MESSAGES.xlsm);
  const byteLength = bytes.byteLength;
  if (byteLength === 0) return parseFailed(LOAD_MESSAGES.empty);
  if (byteLength > MAX_FILE_BYTES) return fileTooLarge(fileName, byteLength);

  // Byte signature first: an encrypted or legacy file is OLE2, and every .xlsx is a zip ("PK").
  const view = ArrayBuffer.isView(bytes) ? bytes : new Uint8Array(bytes);
  const signature = byteSignature(view.subarray(0, 8));
  if (signature === "ole2") return parseFailed(ole2Message(view));
  if (signature === "other") return parseFailed(looksLikeText(view) ? LOAD_MESSAGES.text : LOAD_MESSAGES.notXlsx);

  // Zip-bomb limits on a private copy, before any part is unpacked for keeps: declared sizes, then every part
  // inflated as a stream with a running byte counter (zip-limits.ts). After this, ExcelJS's own unpacking is bounded.
  const own = copyBytes(bytes);
  const expansion = await expansionProblem(own);
  if (expansion !== undefined) return expandsTooFar(fileName, byteLength, expansion);

  // Workbook_Census on the private copy: sheet and cell limits before ExcelJS expands any sheet.
  const pkg = await openPackage(own);
  if (pkg === undefined) return parseFailed(LOAD_MESSAGES.damagedZip);
  if (!pkg.hasWorkbookPart) return parseFailed(zipMessage(pkg.kind));
  if (pkg.worksheetParts.length > MAX_SHEETS) return tooManySheets(fileName, pkg.worksheetParts.length);
  const counted = await countNonEmptyCells(pkg, MAX_CELLS);
  if (counted !== undefined && counted > MAX_CELLS) return tooManyCells(fileName, counted);

  // Private copies: neither ExcelJS nor jszip ever sees the caller's buffer. ExcelJS reads the
  // package under its own part names (`excelJsBytes`), so a case or path variant loses no sheet.
  options.onStage?.(LOAD_STAGES[1], 1);
  const workbook = new ExcelJS.Workbook();
  try {
    const readable = await excelJsBytes(pkg, view);
    await workbook.xlsx.load(readable as unknown as Parameters<ExcelJS.Xlsx["load"]>[0]);
  } catch (error) {
    return readFailure(error, fileName, view, pkg);
  }
  return { workbook, pkg, view };
}

/**
 * What a throw while ExcelJS unpacks and parses the package means (P0-3):
 * a part past a zip-bomb limit or a tab out of memory is FILE_TOO_LARGE;
 * compressed data that does not unpack, or a part whose XML is not
 * well-formed, is PARSE_FAILED naming the part; anything else is
 * DreadSheet's own fault (INTERNAL, with a diagnostic line to copy).
 */
async function readFailure(error: unknown, fileName: string, bytes: Uint8Array, pkg: PackageIndex): Promise<LoadError> {
  if (error instanceof ExpansionLimitError) return expandsTooFar(fileName, bytes.byteLength, error.problem);
  if (isOutOfMemory(error)) return tooLargeToUnpack(fileName, bytes.byteLength, readCentralDirectory(bytes)?.expandedBytes);
  if (isZipDamage(error)) return parseFailed(DAMAGED_DATA);
  // ExcelJS reports broken XML as a parser error or, often, as a TypeError from a half-built model: look at the parts.
  try {
    const damaged = await malformedPart(pkg);
    if (damaged !== undefined) return damagedPart(damaged.part, damaged.reason, pkg.worksheetParts);
  } catch (inspection) {
    if (inspection instanceof ExpansionLimitError) return expandsTooFar(fileName, bytes.byteLength, inspection.problem);
    if (isZipDamage(inspection)) return parseFailed(DAMAGED_DATA);
  }
  return internalFailure(fileName, "read", error);
}

/** The first XML part of the package (worksheets first) that is not well-formed, with the reason. */
async function malformedPart(pkg: PackageIndex): Promise<{ part: string; reason: string } | undefined> {
  const sheets = new Set(pkg.worksheetParts);
  const names = Object.keys(pkg.zip.files).filter((name) => !pkg.zip.files[name].dir && XML_PART.test(name));
  names.sort((a, b) => Number(sheets.has(b)) - Number(sheets.has(a)));
  for (const name of names) {
    const file = pkg.zip.file(name);
    if (file === null) continue;
    const reason = xmlProblem(await readPartText(file, compressedSizeOf(file)));
    if (reason !== undefined) return { part: name.startsWith("/") ? name.slice(1) : name, reason };
  }
  return undefined;
}

const XML_PART = /\.(?:xml|rels|vml)$/i;

function parseFailed(message: string): LoadError {
  return { code: "PARSE_FAILED", message };
}

/** HyperFormula rejected the parsed model (a sheet or defined name); reported as ENGINE_FAILED. */
class EngineBuildError extends Error {}

/** Reading the workbook ExcelJS parsed failed: the file's content is at fault (PARSE_FAILED). */
class WorkbookReadError extends Error {}

async function modelFromWorkbook(
  workbook: ExcelJS.Workbook,
  pkg: NonNullable<Awaited<ReturnType<typeof openPackage>>>,
  bytes: ArrayBuffer | Uint8Array,
  fileName: string,
  byteLength: number,
  options: LoadOptions,
): Promise<LoadResult | LoadError> {
  const warnings: WorkbookWarning[] = [];
  const read = readSheets(workbook, fileName, warnings);
  if ("code" in read) return read;
  const { sheets, nonEmptyCellCount, formulaCount } = read;
  let date1904 = false;
  let namedRanges: NamedRange[];
  try {
    // A zip without a usable workbook part can load in ExcelJS with no properties at all.
    date1904 = workbook.properties?.date1904 === true;
    namedRanges = readNamedRanges(workbook);
  } catch (error) {
    throw new WorkbookReadError(errorMessage(error));
  }
  return modelFromSheets(sheets, namedRanges, nonEmptyCellCount, formulaCount, date1904, warnings, pkg, bytes, fileName, byteLength, options);
}

interface ReadSheets {
  readonly sheets: WorkbookSheet[];
  readonly nonEmptyCellCount: number;
  readonly formulaCount: number;
}

/**
 * Every worksheet ExcelJS parsed, with the sheet and cell limits checked again while reading. A throw means the
 * file's content is at fault (WorkbookReadError); a cell that cannot be read is a warning instead.
 */
function readSheets(workbook: ExcelJS.Workbook, fileName: string, warnings: WorkbookWarning[]): ReadSheets | LoadError {
  const sheets: WorkbookSheet[] = [];
  let nonEmptyCellCount = 0;
  let formulaCount = 0;
  let overLimit = false;
  try {
    const worksheets = workbook.worksheets;
    if (worksheets.length > MAX_SHEETS) return tooManySheets(fileName, worksheets.length);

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
        if (nonEmptyCellCount > MAX_CELLS) overLimit = true;
      });
      if (overLimit) return tooManyCells(fileName, nonEmptyCellCount);
      let lastColumn = 0;
      for (const cell of cells) lastColumn = Math.max(lastColumn, cell.ref.col);
      const columnWidths = readColumnWidths(worksheet, lastColumn);
      sheets.push({
        name: worksheet.name,
        index,
        rowCount: worksheet.rowCount,
        columnCount: worksheet.columnCount,
        cells,
        merges: readMerges(worksheet),
        ...(columnWidths.length > 0 ? { columnWidths } : {}),
      });
    }
  } catch (error) {
    throw new WorkbookReadError(errorMessage(error));
  }
  return { sheets, nonEmptyCellCount, formulaCount };
}

async function modelFromSheets(
  sheets: WorkbookSheet[],
  namedRanges: NamedRange[],
  nonEmptyCellCount: number,
  formulaCount: number,
  date1904: boolean,
  warnings: WorkbookWarning[],
  pkg: PackageIndex,
  bytes: ArrayBuffer | Uint8Array,
  fileName: string,
  byteLength: number,
  options: LoadOptions,
): Promise<LoadResult | LoadError> {
  // Before the HF_Instance exists, so a failed digest (INTERNAL) leaves nothing to destroy.
  const sha256 = await sha256Hex(bytes);

  if (date1904) {
    warnings.push({
      code: "DATE_1904",
      message: "This workbook uses the 1904 date system. DreadSheet evaluates dates in the 1900 system, so dates can be off by 1,462 days.",
    });
  }
  if (pkg.vba) {
    warnings.push({
      code: "VBA_PRESENT",
      message: "This workbook contains macros (VBA). DreadSheet never runs them; it checks the formulas as saved.",
    });
  }
  if (pkg.pivot) {
    warnings.push({
      code: "PIVOT_PRESENT",
      message: "This workbook contains pivot tables. DreadSheet does not recompute them; cells that read them use Excel's saved values.",
    });
  }
  // P0-1: what a downloaded copy will not include, named at load and again before every download.
  if (pkg.omitted.length > 0) warnings.push({ code: "EXPORT_OMITS_PARTS", message: omittedPartsWarning(pkg.omitted) });

  options.onStage?.(LOAD_STAGES[2], 2);
  let built: ReturnType<typeof buildEvaluatedInstance>;
  try {
    built = buildEvaluatedInstance({ sheets, namedRanges });
  } catch (error) {
    throw new EngineBuildError(errorMessage(error));
  }
  const { hf, findings } = built;
  // From here the caller owns `hf` only on success; any error destroys it before it leaves.
  try {
    // In workbook order, whichever check flagged the cell.
    for (const sheet of sheets) {
      for (const cell of sheet.cells) {
        const key = keyOf(cell.ref);
        const finding = findings.get(key);
        if (finding === undefined) continue;
        warnings.push({
          code: "UNSUPPORTED_FUNCTION",
          message: `${key} uses ${describeFinding(finding).join(", ")}, which DreadSheet does not evaluate.`,
          cell: cell.ref,
        });
        for (const construct of finding.constructs) {
          if (construct.kind === "ddeLink") {
            warnings.push({
              code: "EXTERNAL_LINK",
              message: `${key} holds a DDE link to another program ("${construct.text}"). DreadSheet never runs it; Excel may ask to start that program.`,
              cell: cell.ref,
            });
          }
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
      sha256,
      sheets,
      namedRanges,
      nonEmptyCellCount,
      formulaCount,
      warnings,
      ...(pkg.omitted.length > 0 ? { omittedParts: pkg.omitted } : {}),
    };

    // buildEvaluatedInstance has returned, so every batch is complete.
    options.onStage?.(LOAD_STAGES[3], 3);
    const ledger = buildLedger(model, hf, findings);
    return { model, ledger, hf };
  } catch (error) {
    hf.destroy();
    throw error;
  }
}
