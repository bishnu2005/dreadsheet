/**
 * Hostile and non-workbook uploads: every one returns a typed LoadError with a
 * plain-English message, never a thrown TypeError and never raw zip-library text.
 */
import * as ExcelJS from "exceljs";
import JSZip from "jszip";
import { afterEach, describe, expect, it } from "vitest";
import { isLoadError, type LoadError, loadWorkbook } from "../../src/core/workbook-adapter";
import { fileNameProblem, LOAD_MESSAGES, looksLikeText, zipMessage } from "../../src/core/workbook-signature";
import { prominentNotices } from "../../src/components/audit-state";
import { Session, SessionError } from "../../src/worker/session";

/** Library and runtime text a user must never see. */
const RAW_INTERNALS = /jszip|central directory|corrupted zip|date1904|typeerror|cannot read properties/i;

const CONTENT_TYPES =
  '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>';

async function zipOf(files: Readonly<Record<string, string>>): Promise<Uint8Array> {
  const zip = new JSZip();
  for (const [name, text] of Object.entries(files)) zip.file(name, text);
  return zip.generateAsync({ type: "uint8array" });
}

async function workbookBytes(): Promise<Uint8Array> {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("S");
  sheet.getCell("A1").value = 1;
  sheet.getCell("B1").value = { formula: "A1*2", result: 2 };
  return new Uint8Array(await workbook.xlsx.writeBuffer());
}

/**
 * A minimal Compound File Binary: the OLE2 header, then one directory sector
 * holding 128-byte entries whose names are UTF-16LE, as Excel writes them.
 */
function ole2File(streams: readonly string[]): Uint8Array {
  const bytes = new Uint8Array(512 * 4);
  bytes.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  const names = ["Root Entry", ...streams];
  names.forEach((name, entry) => {
    const at = 512 + entry * 128;
    for (let i = 0; i < name.length; i++) bytes[at + i * 2] = name.charCodeAt(i);
    bytes[at + 64] = (name.length + 1) * 2;
  });
  return bytes;
}

/** `loadWorkbook` must resolve (never throw) with a LoadError. */
async function loadError(bytes: Uint8Array, fileName = "upload.xlsx"): Promise<LoadError> {
  const result = await loadWorkbook(bytes, fileName);
  if (!isLoadError(result)) {
    result.hf.destroy();
    throw new Error("expected a LoadError");
  }
  return result;
}

const sessions: Session[] = [];
afterEach(() => {
  for (const session of sessions.splice(0)) session.dispose();
});

describe("hostile files", () => {
  it("names OLE2 bytes: a password-protected .xlsx or an older .xls renamed to .xlsx", async () => {
    const ole2 = new Uint8Array(4096);
    ole2.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
    expect(await loadError(ole2, "budget.xlsx")).toEqual({
      code: "PARSE_FAILED",
      message:
        "This file appears to be password-protected or an older .xls format. Save an unprotected .xlsx copy in Excel and try again.",
    });
  });

  it.each([
    ["an encrypted (password-protected) workbook", ["EncryptionInfo", "EncryptedPackage"], LOAD_MESSAGES.encrypted],
    ["a legacy Excel 97-2003 workbook", ["Workbook", "SummaryInformation"], LOAD_MESSAGES.xlsLegacy],
    ["an Excel 5.0 workbook", ["Book"], LOAD_MESSAGES.xlsLegacy],
  ])("tells %s apart from the OLE2 directory's stream names", async (_what, streams, message) => {
    expect(await loadError(ole2File(streams), "renamed.xlsx")).toEqual({ code: "PARSE_FAILED", message });
  });

  it("refuses an empty file without reading it", async () => {
    expect(await loadError(new Uint8Array(0), "empty.xlsx")).toEqual({ code: "PARSE_FAILED", message: LOAD_MESSAGES.empty });
  });

  it("names a CSV or text export renamed to .xlsx", async () => {
    const csv = new TextEncoder().encode("Name,Amount\nAcme,100\nGlobex,250\n");
    expect(await loadError(csv, "export.xlsx")).toEqual({ code: "PARSE_FAILED", message: LOAD_MESSAGES.text });
    expect(looksLikeText(csv)).toBe(true);
  });

  it("rejects other bytes that do not start with PK", async () => {
    const binary = Uint8Array.from({ length: 512 }, (_, i) => (i * 37) % 256);
    expect(looksLikeText(binary)).toBe(false);
    expect(await loadError(binary, "blob.xlsx")).toEqual({ code: "PARSE_FAILED", message: "This file is not a valid .xlsx workbook." });
  });

  it.each([
    ["an empty zip", {}, LOAD_MESSAGES.zipNotWorkbook],
    [
      "a .docx-shaped zip",
      { "[Content_Types].xml": CONTENT_TYPES, "_rels/.rels": "<Relationships/>", "word/document.xml": "<w:document/>" },
      LOAD_MESSAGES.docx,
    ],
    ["a .pptx-shaped zip", { "[Content_Types].xml": CONTENT_TYPES, "ppt/presentation.xml": "<p:presentation/>" }, LOAD_MESSAGES.pptx],
    [
      "an .xlsb-shaped zip",
      { "[Content_Types].xml": CONTENT_TYPES, "xl/workbook.bin": "\u0083\u0001", "xl/worksheets/sheet1.bin": "\u0081\u0001" },
      LOAD_MESSAGES.xlsb,
    ],
    ["a zip with only [Content_Types].xml", { "[Content_Types].xml": CONTENT_TYPES }, LOAD_MESSAGES.zipNotWorkbook],
  ])("returns a typed error for %s with no xl/workbook.xml", async (_what, files, message) => {
    const error = await loadError(await zipOf(files), "renamed.xlsx");
    expect(error).toEqual({ code: "PARSE_FAILED", message });
    expect(error.message).not.toMatch(RAW_INTERNALS);
  });

  it.each([
    ["xlsb", LOAD_MESSAGES.xlsb],
    ["docx", LOAD_MESSAGES.docx],
    ["pptx", LOAD_MESSAGES.pptx],
    ["xlsx", LOAD_MESSAGES.zipNotWorkbook],
    ["other", LOAD_MESSAGES.zipNotWorkbook],
  ] as const)("zipMessage(%j)", (kind, message) => {
    expect(zipMessage(kind)).toBe(message);
  });

  it("keeps markup in cell text and sheet names as plain text", async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("<img src=x onerror=alert(1)>");
    sheet.getCell("A1").value = "<script>alert('x')</script>";
    sheet.getCell("A2").value = { formula: 'A1&"<b>"', result: "<script>alert('x')</script><b>" };
    const result = await loadWorkbook(new Uint8Array(await workbook.xlsx.writeBuffer()), "xss.xlsx");
    if (isLoadError(result)) throw new Error(result.message);
    try {
      expect(result.model.sheets[0].name).toBe("<img src=x onerror=alert(1)>");
      expect(result.model.sheets[0].cells.find((cell) => cell.ref.address === "A1")?.cached).toBe("<script>alert('x')</script>");
      expect(result.ledger.find((entry) => entry.ref.address === "A2")?.label).toBe("Verified");
    } finally {
      result.hf.destroy();
    }
  });

  it("reports a truncated workbook as damaged without zip-library text", async () => {
    const bytes = await workbookBytes();
    const error = await loadError(bytes.slice(0, Math.floor(bytes.length / 2)), "half.xlsx");
    expect(error.code).toBe("PARSE_FAILED");
    expect(error.message).toBe(LOAD_MESSAGES.damagedZip);
    expect(error.message).not.toMatch(RAW_INTERNALS);
  });

  it("refuses a macro-enabled .xlsm by name with a plain next step", async () => {
    expect(await loadError(await workbookBytes(), "model.xlsm")).toEqual({
      code: "PARSE_FAILED",
      message: "Macro-enabled .xlsm files can't be opened directly. Save a copy as .xlsx in Excel to audit its formulas.",
    });
  });

  it("loads an .xlsx that carries a VBA project and surfaces a plain-English macro notice", async () => {
    const zip = await JSZip.loadAsync(await workbookBytes());
    zip.file("xl/vbaProject.bin", "fake");
    const result = await loadWorkbook(await zip.generateAsync({ type: "uint8array" }), "macros-inside.xlsx");
    if (isLoadError(result)) throw new Error(result.message);
    try {
      const vba = result.model.warnings.find((warning) => warning.code === "VBA_PRESENT");
      expect(vba?.message).toBe("This workbook contains macros (VBA). DreadSheet never runs them; it checks the formulas as saved.");
      // The notice is shown as a banner, not only inside the collapsed load-warnings list, and so is the
      // fact that a downloaded copy will not include the macros (contracts 1.6.0, P0-1).
      const omits = result.model.warnings.find((warning) => warning.code === "EXPORT_OMITS_PARTS");
      expect(omits?.message).toContain("will not include: the macro project (VBA).");
      expect(prominentNotices(result.model.warnings)).toEqual([vba?.message, omits?.message]);
    } finally {
      result.hf.destroy();
    }
  });

  it("reaches the UI as PARSE_FAILED from the worker session, never INTERNAL", async () => {
    const session = new Session();
    sessions.push(session);
    const docx = await zipOf({ "[Content_Types].xml": CONTENT_TYPES, "word/document.xml": "<w:document/>" });
    const buffer = docx.buffer.slice(docx.byteOffset, docx.byteOffset + docx.byteLength) as ArrayBuffer;
    let caught: unknown;
    try {
      await session.load("letter.xlsx", buffer);
    } catch (error) {
      caught = error;
    }
    expect(caught).toBeInstanceOf(SessionError);
    expect(caught).toMatchObject({ code: "PARSE_FAILED", message: LOAD_MESSAGES.docx });
  });

  it.each([
    ["model.xlsm", LOAD_MESSAGES.xlsm],
    ["template.XLSM", LOAD_MESSAGES.xlsm],
    ["binary.xlsb", LOAD_MESSAGES.xlsbName],
    ["old.xls", "Older .xls files can't be opened. Save a copy as .xlsx in Excel and try again."],
    ["data.csv", "CSV files can't be opened. DreadSheet reads .xlsx workbooks only."],
    ["notes.txt", "notes.txt is not an .xlsx workbook. Only .xlsx files are read."],
    ["book.xlsx", undefined],
    ["BOOK.XLSX", undefined],
  ])("fileNameProblem(%j)", (name, expected) => {
    expect(fileNameProblem(name)).toBe(expected);
  });
});
