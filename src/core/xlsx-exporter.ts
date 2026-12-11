/**
 * Xlsx_Exporter (Requirement 15): writes verified patches into the original
 * workbook and returns `.xlsx` bytes.
 *
 * Steps:
 * 1. refuse the whole export (`PATCH_NOT_VERIFIED`, no bytes) unless every
 *    patch carries its own `passed: true` receipt for these exact bytes
 * 2. evaluate the patched formulas in a private HF_Instance built from the
 *    WorkbookModel with every patch applied
 * 3. reopen the original bytes with ExcelJS; turn every shared-formula group
 *    that holds a patched cell into single formulas (same text, same cached
 *    result), then write each patch as `{ formula: afterFormula, result }`
 * 4. set `calcProperties.fullCalcOnLoad`, write `.xlsx` (never CSV), put back
 *    the links to other workbooks ExcelJS drops (`external-links.ts`), and
 *    stamp every zip entry with one fixed date so the bytes, and therefore
 *    `patchedSha256`, depend only on the input and not on the wall clock
 *
 * Input errors are returned as `ExportError`, never thrown. The caller's
 * bytes, WorkbookModel, and receipts are never mutated.
 */
import * as ExcelJS from "exceljs";
import JSZip from "jszip";
import type {
  CellKey,
  CellRef,
  CellScalar,
  OmittedPart,
  PatchProposal,
  VerificationReceipt,
  WorkbookCell,
  WorkbookModel,
  WorkerErrorCode,
} from "./contracts";
import { type ExternalLink, readExternalLinks, restoreExternalLinks } from "./external-links";
import { buildEvaluatedInstance, cannotEvaluate, cellKey, toScalar } from "./hf-parity";
import { sha256Hex } from "./sha256";
import { excelJsBytesOf } from "./workbook-census";

/** One patch to export and the receipt the Patch_Verifier issued for it. */
export interface ExportPatch {
  readonly patch: PatchProposal;
  /** Absent when the patch was never verified; the export is then refused. */
  readonly receipt?: VerificationReceipt;
}

export interface ExportResult {
  /** The patched `.xlsx` package. */
  readonly bytes: Uint8Array;
  /**
   * The input receipts, in input order, each with `patchedSha256` set to the SHA-256 of `bytes`, and
   * `omittedParts` when the copy does not include content of the source workbook.
   */
  readonly receipts: readonly VerificationReceipt[];
  /** What `bytes` does not include of the source workbook (`WorkbookModel.omittedParts`); empty when nothing. */
  readonly omittedParts: readonly OmittedPart[];
}

export type ExportErrorCode = Extract<WorkerErrorCode, "PATCH_NOT_VERIFIED" | "PARSE_FAILED" | "ENGINE_FAILED" | "INTERNAL">;

/** A refused or failed export. No bytes are produced. */
export interface ExportError {
  readonly code: ExportErrorCode;
  readonly message: string;
  /** The patch that caused a `PATCH_NOT_VERIFIED` refusal, when one did. */
  readonly patchId?: string;
}

export function isExportError(result: ExportResult | ExportError): result is ExportError {
  return "code" in result;
}

/**
 * Date written on every zip entry, and on `docProps/core.xml` created or
 * modified when the original has none (ExcelJS would otherwise write the
 * current time). 1980-01-01 is the earliest date a zip entry can hold.
 */
const FIXED_PACKAGE_DATE_MS = Date.UTC(1980, 0, 1);

/** One cell a patch writes: the target, or one of a family patch's siblings. */
interface WrittenCell {
  readonly key: CellKey;
  readonly cell: WorkbookCell;
  readonly after: string;
}

interface CheckedPatch {
  readonly patch: PatchProposal;
  readonly receipt: VerificationReceipt;
  /** The target first, then every sibling. */
  readonly cells: readonly WrittenCell[];
}

/**
 * A change the analyst typed into the workbook before the audit: a value, or
 * a formula (WITHOUT leading `=`). Written before the patches, so the file
 * holds what the audit and the verification saw.
 */
export interface CellEdit {
  readonly ref: CellRef;
  readonly formula?: string;
  /** Used when `formula` is absent; `null` clears the cell. */
  readonly value?: CellScalar;
}

function errorText(error: unknown): string {
  if (error instanceof Error && error.message !== "") return error.message;
  return String(error);
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null;
}

function copyBytes(bytes: ArrayBuffer | Uint8Array): Uint8Array {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(ArrayBuffer.isView(bytes) ? bytes : new Uint8Array(bytes));
  return copy;
}

function notVerified(message: string, patchId?: string): ExportError {
  return { code: "PATCH_NOT_VERIFIED", message, ...(patchId === undefined ? {} : { patchId }) };
}

/**
 * Requirement 15.2: every patch needs its own `passed: true` receipt, issued
 * for this workbook, and must still fit the model it was verified against.
 * A receipt for another patch or another workbook does not count.
 */
function checkPatches(
  model: WorkbookModel,
  sourceSha256: string,
  patches: readonly ExportPatch[],
): CheckedPatch[] | ExportError {
  if (patches.length === 0) return notVerified("No patch was supplied, so there is no verified patch to export.");
  if (model.sha256 !== sourceSha256) {
    return notVerified(
      `The supplied bytes (SHA-256 ${sourceSha256}) are not ${model.fileName} as loaded (SHA-256 ${model.sha256}).`,
    );
  }
  const cells = new Map<CellKey, WorkbookCell>();
  for (const sheet of model.sheets) for (const cell of sheet.cells) cells.set(cellKey(cell), cell);

  const checked: CheckedPatch[] = [];
  /** Cell -> the patch (id and position in `patches`) that writes it. */
  const targets = new Map<CellKey, { readonly id: string; readonly index: number }>();
  for (const [index, { patch, receipt }] of patches.entries()) {
    const id = patch.patchId;
    if (receipt === undefined || receipt === null) return notVerified(`Patch ${id} has no verification receipt.`, id);
    if (receipt.passed !== true) return notVerified(`Patch ${id} did not pass verification.`, id);
    if (receipt.patchId !== id) return notVerified(`Patch ${id} carries the receipt of patch ${receipt.patchId}.`, id);
    if (receipt.sourceSha256 !== sourceSha256) {
      return notVerified(`Patch ${id} was verified against a different workbook (SHA-256 ${receipt.sourceSha256}).`, id);
    }

    const written: WrittenCell[] = [];
    const parts: { target: CellRef; beforeFormula: string; afterFormula: string }[] = [
      { target: patch.target, beforeFormula: patch.beforeFormula, afterFormula: patch.afterFormula },
      ...(Array.isArray(patch.siblings) ? patch.siblings : []),
    ];
    for (const part of parts) {
      const key: CellKey = `${part.target.sheet}!${part.target.address.replace(/\$/g, "").toUpperCase()}`;
      const cell = cells.get(key);
      if (cell?.formula === undefined || cell.readError !== undefined) {
        return notVerified(`Patch ${id} targets ${key}, which holds no readable formula.`, id);
      }
      if (cell.formula !== part.beforeFormula) {
        return notVerified(`Patch ${id} expects ${key} to hold ${part.beforeFormula}, but it holds ${cell.formula}.`, id);
      }
      const after = part.afterFormula;
      if (typeof after !== "string" || after.trim() === "" || after.trimStart().startsWith("=")) {
        return notVerified(`Patch ${id} needs an afterFormula without a leading "=".`, id);
      }
      if (cannotEvaluate(after)) {
        return notVerified(`Patch ${id} uses a construct DreadSheet does not evaluate: ${after}.`, id);
      }
      const other = targets.get(key);
      if (other !== undefined) {
        return notVerified(other.index === index ? `Patch ${id} writes ${key} twice.` : `Patches ${other.id} and ${id} both target ${key}.`, id);
      }
      targets.set(key, { id, index });
      written.push({ key, cell, after });
    }
    checked.push({ patch, receipt, cells: written });
  }
  return checked;
}

/**
 * Values of the patched cells in a private HF_Instance holding every patch,
 * built the way `loadWorkbook` builds one: flagged cells load their cached
 * value, so no Unsupported formula reaches HyperFormula.
 */
function patchedValues(model: WorkbookModel, patches: readonly CheckedPatch[], edited: readonly CellRef[] = []): Map<CellKey, CellScalar> {
  const afterByKey = new Map<CellKey, string>();
  for (const patch of patches) for (const { key, after } of patch.cells) afterByKey.set(key, after);
  const sheets = model.sheets.map((sheet) => ({
    ...sheet,
    cells: sheet.cells.map((cell): WorkbookCell => {
      const formula = afterByKey.get(cellKey(cell));
      return formula === undefined ? cell : { ref: cell.ref, cached: cell.cached, formula, formulaKind: "single" };
    }),
  }));
  // The same cells load Excel's cache as in `loadWorkbook`.
  const { hf } = buildEvaluatedInstance({ sheets, namedRanges: model.namedRanges });
  try {
    // buildEvaluatedInstance has returned, so its batch is complete.
    const values = new Map<CellKey, CellScalar>();
    const read = (ref: CellRef): void => {
      const sheet = hf.getSheetId(ref.sheet);
      if (sheet === undefined) throw new Error(`HyperFormula has no sheet "${ref.sheet}".`);
      values.set(`${ref.sheet}!${ref.address}`, toScalar(hf.getCellValue({ sheet, row: ref.row - 1, col: ref.col - 1 })));
    };
    for (const patch of patches) for (const { cell } of patch.cells) read(cell.ref);
    for (const ref of edited) read(ref);
    return values;
  } finally {
    hf.destroy();
  }
}

type ExcelResult = ExcelJS.CellFormulaValue["result"];

/**
 * A CellScalar as an ExcelJS formula result. `null` (empty) and non-finite
 * numbers write no cached value: `.xlsx` cannot store NaN, which
 * HyperFormula 3.5 returns for some values below 1e-295.
 */
function toExcelResult(value: CellScalar): ExcelResult {
  if (value === null) return undefined;
  if (typeof value === "number" && !Number.isFinite(value)) return undefined;
  // ExcelJS typings omit #SPILL! and #CALC!, but it writes any code as `t="e"`.
  if (typeof value === "object") return { error: value.code } as ExcelJS.CellErrorValue;
  return value;
}

/** An existing cached result as ExcelJS read it (number, string, boolean, Date, or error). */
function keepExcelResult(value: unknown): ExcelResult {
  if (typeof value === "number" || typeof value === "string" || typeof value === "boolean") return value;
  if (value instanceof Date) return value;
  if (isRecord(value) && typeof value.error === "string") return value as unknown as ExcelJS.CellErrorValue;
  return undefined;
}

function formulaValue(formula: string, result: ExcelResult): ExcelJS.CellFormulaValue {
  return result === undefined ? { formula } : { formula, result };
}

function normalizeAddress(address: string): string {
  return address.replace(/\$/g, "").toUpperCase();
}

/** Master address of the shared-formula group `cell` belongs to, if any. */
function sharedGroupOf(cell: ExcelJS.Cell): string | undefined {
  const value: unknown = cell.value;
  if (!isRecord(value)) return undefined;
  if (typeof value.sharedFormula === "string") return normalizeAddress(value.sharedFormula);
  if (value.shareType === "shared") return normalizeAddress(cell.address);
  return undefined;
}

/**
 * Requirement 15.4: rewrites every member of the listed shared groups as a
 * single formula with its own (translated) text and its cached result, so a
 * patched master no longer drives its children and a patched child does not
 * sit inside a group range. Every member reads its formula before any member
 * is rewritten, because children translate from the master's current text.
 */
function unshareGroups(worksheet: ExcelJS.Worksheet, masters: ReadonlySet<string>): void {
  const members: { cell: ExcelJS.Cell; formula: unknown; result: unknown }[] = [];
  worksheet.eachRow({ includeEmpty: false }, (row) => {
    row.eachCell({ includeEmpty: false }, (cell) => {
      const master = sharedGroupOf(cell);
      if (master !== undefined && masters.has(master)) members.push({ cell, formula: cell.formula, result: cell.result });
    });
  });
  for (const { cell, formula, result } of members) {
    if (typeof formula !== "string" || formula.trim() === "") {
      throw new Error(`ExcelJS cannot read the shared formula in ${worksheet.name}!${cell.address}.`);
    }
    cell.value = formulaValue(formula, keepExcelResult(result));
  }
}

function worksheetOf(workbook: ExcelJS.Workbook, name: string): ExcelJS.Worksheet {
  const worksheet = workbook.getWorksheet(name);
  if (worksheet === undefined) throw new Error(`ExcelJS has no worksheet "${name}".`);
  return worksheet;
}

/** A literal CellScalar as an ExcelJS cell value; `null` clears the cell. */
function literalValue(value: CellScalar): ExcelJS.CellValue {
  if (value === null) return null;
  if (typeof value === "object") return { error: value.code } as ExcelJS.CellErrorValue;
  if (typeof value === "number" && !Number.isFinite(value)) return null;
  return value;
}

function writePatches(
  workbook: ExcelJS.Workbook,
  patches: readonly CheckedPatch[],
  values: ReadonlyMap<CellKey, CellScalar>,
  edits: readonly CellEdit[] = [],
): void {
  // Every shared-formula group that holds a written cell becomes single formulas first.
  const groups = new Map<string, Set<string>>();
  const refs: CellRef[] = [...patches.flatMap((patch) => patch.cells.map(({ cell }) => cell.ref)), ...edits.map((edit) => edit.ref)];
  for (const ref of refs) {
    const master = sharedGroupOf(worksheetOf(workbook, ref.sheet).getCell(ref.address));
    if (master === undefined) continue;
    const masters = groups.get(ref.sheet) ?? new Set<string>();
    masters.add(master);
    groups.set(ref.sheet, masters);
  }
  for (const [sheet, masters] of groups) unshareGroups(worksheetOf(workbook, sheet), masters);

  // The analyst's edits first, so a patch on an edited cell writes over it.
  for (const edit of edits) {
    const target = worksheetOf(workbook, edit.ref.sheet).getCell(edit.ref.address);
    if (edit.formula !== undefined) {
      const value = values.get(`${edit.ref.sheet}!${edit.ref.address}`);
      target.value = formulaValue(edit.formula, value === undefined ? undefined : toExcelResult(value));
    } else {
      target.value = literalValue(edit.value ?? null);
    }
  }
  for (const patch of patches) {
    for (const { key, cell, after } of patch.cells) {
      const value = values.get(key);
      if (value === undefined) throw new Error(`No HyperFormula value for ${key}.`);
      worksheetOf(workbook, cell.ref.sheet).getCell(cell.ref.address).value = formulaValue(after, toExcelResult(value));
    }
  }
}

function isValidDate(value: unknown): value is Date {
  return value instanceof Date && !Number.isNaN(value.getTime());
}

/**
 * Rewrites the package with the source's links to other workbooks put back (ExcelJS drops them) and
 * every zip entry dated FIXED_PACKAGE_DATE_MS; compressed data is reused.
 */
async function finishPackage(written: Uint8Array, links: readonly ExternalLink[]): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(written);
  await restoreExternalLinks(zip, links);
  for (const entry of Object.values(zip.files)) entry.date = new Date(FIXED_PACKAGE_DATE_MS);
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/**
 * Writes verified patches into the original workbook (Requirement 15).
 *
 * Refuses the whole export with `PATCH_NOT_VERIFIED` and no bytes if any
 * patch lacks its own `passed: true` receipt for these bytes, if the bytes
 * are not the ones `model` was loaded from, or if a patch no longer fits
 * `model`. Otherwise each patched cell gets `afterFormula` and, as its cached
 * result, the value HyperFormula computes for it with every patch applied.
 * Every other cell keeps its formula and cached value. Returns the bytes and
 * copies of the receipts with `patchedSha256` set.
 */
export async function exportPatched(
  originalBytes: ArrayBuffer | Uint8Array,
  model: WorkbookModel,
  patches: readonly ExportPatch[],
  edits: readonly CellEdit[] = [],
): Promise<ExportResult | ExportError> {
  const sourceSha256 = await sha256Hex(originalBytes);
  const checked = checkPatches(model, sourceSha256, patches);
  if (!Array.isArray(checked)) return checked;
  return writeWorkbook(originalBytes, model, checked, edits);
}

/**
 * Writes the analyst's edits, and no patch, into the original workbook: the
 * "save a copy" of an edited workbook. Never named or treated as verified.
 * `model` must already hold the edits (formulas evaluate from it).
 */
export async function exportEdited(
  originalBytes: ArrayBuffer | Uint8Array,
  model: WorkbookModel,
  edits: readonly CellEdit[],
): Promise<ExportResult | ExportError> {
  if (edits.length === 0) return { code: "INTERNAL", message: "There are no edits to save." };
  const sourceSha256 = await sha256Hex(originalBytes);
  if (model.sha256 !== sourceSha256) {
    return { code: "INTERNAL", message: `The supplied bytes are not ${model.fileName} as loaded.` };
  }
  return writeWorkbook(originalBytes, model, [], edits);
}

async function writeWorkbook(
  originalBytes: ArrayBuffer | Uint8Array,
  model: WorkbookModel,
  checked: readonly CheckedPatch[],
  edits: readonly CellEdit[],
): Promise<ExportResult | ExportError> {
  let values: Map<CellKey, CellScalar>;
  try {
    values = patchedValues(model, checked, edits.filter((edit) => edit.formula !== undefined).map((edit) => edit.ref));
  } catch (error) {
    return { code: "ENGINE_FAILED", message: `HyperFormula could not evaluate the patched workbook: ${errorText(error)}` };
  }

  // A private copy: ExcelJS never sees the caller's buffer. It reads the package under its own
  // part names, as `loadWorkbook` did, so a case or path variant writes every sheet back.
  const workbook = new ExcelJS.Workbook();
  let links: ExternalLink[];
  try {
    const readable = await excelJsBytesOf(copyBytes(originalBytes));
    links = await readExternalLinks(await JSZip.loadAsync(readable.slice()));
    await workbook.xlsx.load(readable as unknown as Parameters<ExcelJS.Xlsx["load"]>[0]);
  } catch (error) {
    return { code: "PARSE_FAILED", message: errorText(error) };
  }

  let bytes: Uint8Array;
  try {
    writePatches(workbook, checked, values, edits);
    workbook.calcProperties.fullCalcOnLoad = true;
    if (!isValidDate(workbook.created)) workbook.created = new Date(FIXED_PACKAGE_DATE_MS);
    if (!isValidDate(workbook.modified)) workbook.modified = new Date(FIXED_PACKAGE_DATE_MS);
    const written = await workbook.xlsx.writeBuffer();
    bytes = await finishPackage(new Uint8Array(written), links);
  } catch (error) {
    return { code: "INTERNAL", message: `Writing the patched workbook failed: ${errorText(error)}` };
  }

  const patchedSha256 = await sha256Hex(bytes);
  // P0-1: the receipt records what this copy does not include, the list the analyst confirmed before download.
  const omittedParts = model.omittedParts ?? [];
  const omitted = omittedParts.length > 0 ? { omittedParts } : {};
  return { bytes, receipts: checked.map(({ receipt }) => ({ ...receipt, patchedSha256, ...omitted })), omittedParts };
}
