/**
 * CellScalar normalization, Numeric_Tolerance, and Scalar_Equality.
 *
 * One definition of equality for the adapter, trust ledger, fuzz engine,
 * patch verifier, and exporter. Pure: no engine, DOM, or Node imports.
 */
import type { CellError, CellScalar, ExcelErrorCode } from "./contracts";

const MS_PER_DAY = 24 * 60 * 60 * 1000;

/**
 * Days from the 1900-system epoch (serial 0 = 1899-12-30 once the 1900
 * leap-year bug is accounted for) to 1970-01-01. Same constant ExcelJS uses
 * in `utils.dateToExcel`, so a cached serial read back as a `Date` converts
 * to the serial stored in the file, including serials below 61.
 */
const EXCEL_1900_UNIX_EPOCH_DAYS = 25569;

const EXCEL_ERROR_CODES: ReadonlySet<string> = new Set<ExcelErrorCode>([
  "#NULL!",
  "#DIV/0!",
  "#VALUE!",
  "#REF!",
  "#NAME?",
  "#NUM!",
  "#N/A",
  "#SPILL!",
  "#CALC!",
]);

function isExcelErrorCode(value: string): value is ExcelErrorCode {
  return EXCEL_ERROR_CODES.has(value);
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null;
}

function isDate(value: unknown): value is Date {
  // Tag check instead of `instanceof` so Dates from another realm still match.
  return Object.prototype.toString.call(value) === "[object Date]";
}

function normalizeNumber(value: number): number | undefined {
  if (!Number.isFinite(value)) return undefined;
  return value === 0 ? 0 : value; // folds -0 into 0
}

function richTextToString(runs: readonly unknown[]): string {
  let text = "";
  for (const run of runs) {
    if (isRecord(run) && typeof run.text === "string") text += run.text;
  }
  return text;
}

/** Converts a JS Date (as ExcelJS produces it) to a 1900-system serial. */
function dateToSerial(date: Date): number | undefined {
  const ms = date.getTime();
  if (!Number.isFinite(ms)) return undefined;
  return normalizeNumber(EXCEL_1900_UNIX_EPOCH_DAYS + ms / MS_PER_DAY);
}

/**
 * Normalizes an ExcelJS cell value or cached formula result to a CellScalar.
 *
 * - numbers: `-0` becomes `0`; NaN and infinities (not storable in .xlsx)
 *   become `undefined`
 * - strings and booleans: unchanged; `null` stays `null`
 * - `Date`: 1900-system serial
 * - `{ error: "#DIV/0!" }`: `CellError` with that code
 * - `{ richText: [...] }`: concatenated plain text
 * - `{ text, hyperlink }`: the display text
 * - `{ formula | sharedFormula, result }`: the normalized `result`
 *
 * Returns `undefined` for "no value" and for anything it cannot represent
 * faithfully (unknown error codes, invalid dates, unknown shapes). It never
 * throws, because workbook data is untrusted input.
 */
export function normalizeScalar(value: unknown): CellScalar | undefined {
  if (value === undefined) return undefined;
  if (value === null) return null;
  if (typeof value === "number") return normalizeNumber(value);
  if (typeof value === "string" || typeof value === "boolean") return value;
  if (isDate(value)) return dateToSerial(value);
  if (!isRecord(value)) return undefined;

  if ("error" in value) {
    const code = value.error;
    return typeof code === "string" && isExcelErrorCode(code)
      ? { kind: "error", code }
      : undefined;
  }
  if ("richText" in value) {
    return Array.isArray(value.richText) ? richTextToString(value.richText) : undefined;
  }
  if ("hyperlink" in value && "text" in value) {
    const text = value.text;
    if (typeof text === "string") return text;
    if (isRecord(text) && Array.isArray(text.richText)) return richTextToString(text.richText);
    return undefined;
  }
  if ("formula" in value || "sharedFormula" in value) {
    return normalizeScalar(value.result);
  }
  return undefined;
}

/** Numeric_Tolerance: `|a - b| <= 1e-9 * max(1, |a|, |b|)`. */
export function withinTolerance(a: number, b: number): boolean {
  return Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b));
}

function isCellError(value: CellScalar): value is CellError {
  return typeof value === "object" && value !== null && value.kind === "error";
}

/**
 * Scalar_Equality: numbers by Numeric_Tolerance, `CellError` by `code`,
 * strings and booleans strictly, `null` only with `null`. Values of different
 * kinds are unequal.
 */
export function scalarEqual(a: CellScalar, b: CellScalar): boolean {
  if (a === null || b === null) return a === b;
  if (typeof a === "number") return typeof b === "number" && withinTolerance(a, b);
  if (isCellError(a)) return isCellError(b) && a.code === b.code;
  return a === b;
}
