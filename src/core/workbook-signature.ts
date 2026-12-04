/**
 * Upload triage before any zip or workbook library reads the bytes: file
 * names DreadSheet refuses (macro-enabled and legacy formats) and byte
 * signatures that cannot be an `.xlsx` package.
 *
 * Pure and dependency-free, so the main thread can check a dropped file's
 * name with the same messages the worker returns.
 */

/** Plain-English load messages. No library text ever reaches the user. */
export const LOAD_MESSAGES = Object.freeze({
  notXlsx: "This file is not a valid .xlsx workbook.",
  damagedZip: "This file is not a valid .xlsx workbook. Its zip package is damaged or incomplete.",
  unreadableWorkbook: "This file is not a valid .xlsx workbook. Its workbook part could not be read.",
  ole2: "This file appears to be password-protected or an older .xls format. Save an unprotected .xlsx copy in Excel and try again.",
  zipNotWorkbook: "This file is a zip archive, not a valid Excel .xlsx workbook.",
  xlsm: "Macro-enabled .xlsm files can't be opened directly. Save a copy as .xlsx in Excel to audit its formulas.",
  xls: "Older .xls files can't be opened. Save a copy as .xlsx in Excel and try again.",
  csv: "CSV files can't be opened. DreadSheet reads .xlsx workbooks only.",
});

export type ByteSignature = "zip" | "ole2" | "other";

/** Compound File Binary (OLE2): legacy `.xls`, and every password-encrypted Office file. */
const OLE2_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1] as const;

/** What the first bytes say the file is. Every `.xlsx` is a zip and starts with `PK`. */
export function byteSignature(bytes: Uint8Array): ByteSignature {
  if (bytes.length >= OLE2_MAGIC.length && OLE2_MAGIC.every((byte, i) => bytes[i] === byte)) return "ole2";
  if (bytes.length >= 2 && bytes[0] === 0x50 && bytes[1] === 0x4b) return "zip";
  return "other";
}

/**
 * Why a file with this name is refused, or `undefined` for an `.xlsx` name.
 * Only the extension is read.
 */
export function fileNameProblem(fileName: string): string | undefined {
  const name = fileName.trim().toLowerCase();
  if (name.endsWith(".xlsx")) return undefined;
  if (name.endsWith(".xlsm")) return LOAD_MESSAGES.xlsm;
  if (name.endsWith(".xls")) return LOAD_MESSAGES.xls;
  if (name.endsWith(".csv")) return LOAD_MESSAGES.csv;
  return `${fileName} is not an .xlsx workbook. Only .xlsx files are read.`;
}
