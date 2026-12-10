/**
 * Upload triage before any zip or workbook library reads the bytes: file
 * names DreadSheet refuses (macro-enabled and legacy formats) and byte
 * signatures that cannot be an `.xlsx` package, each with a plain-English
 * message that says what the file is and what to do.
 *
 * Pure and dependency-free, so the main thread can check a dropped file's
 * name with the same messages the worker returns.
 */

/** Plain-English load messages. No library text ever reaches the user. */
export const LOAD_MESSAGES = Object.freeze({
  empty: "This file is empty (0 bytes), so there is no workbook to open.",
  notXlsx: "This file is not a valid .xlsx workbook.",
  text: "This file is plain text (it looks like a CSV or a text export) renamed to .xlsx. Open it in Excel and save a copy as .xlsx.",
  damagedZip: "This file is not a valid .xlsx workbook. Its zip package is damaged or incomplete.",
  unreadableWorkbook: "This file is not a valid .xlsx workbook. Its workbook part could not be read.",
  ole2: "This file appears to be password-protected or an older .xls format. Save an unprotected .xlsx copy in Excel and try again.",
  encrypted:
    "This workbook is password-protected (encrypted), so its cells cannot be read. In Excel, remove the password (File > Info > Protect Workbook), save it as .xlsx, and try again.",
  xlsLegacy: "This is an older Excel 97-2003 (.xls) workbook with an .xlsx name. Open it in Excel and save a copy as .xlsx.",
  xlsb: "This is an Excel Binary Workbook (.xlsb) with an .xlsx name. Open it in Excel and save a copy as .xlsx.",
  docx: "This file is a Word document, not an Excel workbook.",
  pptx: "This file is a PowerPoint presentation, not an Excel workbook.",
  zipNotWorkbook: "This file is a zip archive, not a valid Excel .xlsx workbook.",
  xlsm: "Macro-enabled .xlsm files can't be opened directly. Save a copy as .xlsx in Excel to audit its formulas.",
  xls: "Older .xls files can't be opened. Save a copy as .xlsx in Excel and try again.",
  csv: "CSV files can't be opened. DreadSheet reads .xlsx workbooks only.",
  xlsbName: "Excel Binary Workbooks (.xlsb) can't be opened. Save a copy as .xlsx in Excel and try again.",
});

export type ByteSignature = "zip" | "ole2" | "other";

/** What a zip package holds when it has no `xl/workbook.xml`. */
export type PackageKind = "xlsx" | "xlsb" | "docx" | "pptx" | "other";

/** Compound File Binary (OLE2): legacy `.xls`, and every password-encrypted Office file. */
const OLE2_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1] as const;

/** What the first bytes say the file is. Every `.xlsx` is a zip and starts with `PK`. */
export function byteSignature(bytes: Uint8Array): ByteSignature {
  if (bytes.length >= OLE2_MAGIC.length && OLE2_MAGIC.every((byte, i) => bytes[i] === byte)) return "ole2";
  if (bytes.length >= 2 && bytes[0] === 0x50 && bytes[1] === 0x4b) return "zip";
  return "other";
}

/** `text` as UTF-16LE bytes, the way OLE2 directory entries store stream names. */
function utf16(text: string): Uint8Array {
  const out = new Uint8Array(text.length * 2);
  for (let i = 0; i < text.length; i++) out[i * 2] = text.charCodeAt(i);
  return out;
}

function contains(haystack: Uint8Array, needle: Uint8Array): boolean {
  const first = needle[0];
  const last = haystack.length - needle.length;
  outer: for (let i = 0; i <= last; i++) {
    if (haystack[i] !== first) continue;
    for (let j = 1; j < needle.length; j++) if (haystack[i + j] !== needle[j]) continue outer;
    return true;
  }
  return false;
}

const ENCRYPTED_STREAMS = [utf16("EncryptedPackage"), utf16("EncryptionInfo")];
const XLS_STREAMS = [utf16("Workbook"), utf16("Book")];

/**
 * Which OLE2 file this is, from the stream names in its directory: an
 * encrypted Office package or a legacy `.xls`. Reads at most the first 8 MB.
 */
export function ole2Message(bytes: Uint8Array): string {
  const head = bytes.subarray(0, Math.min(bytes.length, 8 * 1024 * 1024));
  if (ENCRYPTED_STREAMS.some((name) => contains(head, name))) return LOAD_MESSAGES.encrypted;
  if (XLS_STREAMS.some((name) => contains(head, name))) return LOAD_MESSAGES.xlsLegacy;
  return LOAD_MESSAGES.ole2;
}

/**
 * Whether the first 4 KB read as text: no NUL bytes and almost only
 * printable characters, tabs, and line breaks (a CSV or text export).
 */
export function looksLikeText(bytes: Uint8Array): boolean {
  const sample = bytes.subarray(0, Math.min(bytes.length, 4096));
  if (sample.length === 0) return false;
  let printable = 0;
  for (const byte of sample) {
    if (byte === 0) return false;
    if (byte === 0x09 || byte === 0x0a || byte === 0x0d || (byte >= 0x20 && byte !== 0x7f)) printable++;
  }
  return printable / sample.length > 0.95;
}

/** The message for a zip package without `xl/workbook.xml`. */
export function zipMessage(kind: PackageKind): string {
  switch (kind) {
    case "xlsb":
      return LOAD_MESSAGES.xlsb;
    case "docx":
      return LOAD_MESSAGES.docx;
    case "pptx":
      return LOAD_MESSAGES.pptx;
    default:
      return LOAD_MESSAGES.zipNotWorkbook;
  }
}

/**
 * Why a file with this name is refused, or `undefined` for an `.xlsx` name.
 * Only the extension is read.
 */
export function fileNameProblem(fileName: string): string | undefined {
  const name = fileName.trim().toLowerCase();
  if (name.endsWith(".xlsx")) return undefined;
  if (name.endsWith(".xlsm")) return LOAD_MESSAGES.xlsm;
  if (name.endsWith(".xlsb")) return LOAD_MESSAGES.xlsbName;
  if (name.endsWith(".xls")) return LOAD_MESSAGES.xls;
  if (name.endsWith(".csv")) return LOAD_MESSAGES.csv;
  return `${fileName} is not an .xlsx workbook. Only .xlsx files are read.`;
}
