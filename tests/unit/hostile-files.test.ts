/**
 * Hostile and non-workbook uploads: every one returns a typed LoadError with a
 * plain-English message, never a thrown TypeError and never raw zip-library text.
 */
import * as ExcelJS from "exceljs";
import JSZip from "jszip";
import { afterEach, describe, expect, it } from "vitest";
import { isLoadError, type LoadError, loadWorkbook } from "../../src/core/workbook-adapter";
import { fileNameProblem, LOAD_MESSAGES } from "../../src/core/workbook-signature";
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

  it("rejects bytes that do not start with PK, such as a CSV renamed to .xlsx", async () => {
    const csv = new TextEncoder().encode("Name,Amount\nAcme,100\nGlobex,250\n");
    expect(await loadError(csv, "export.xlsx")).toEqual({ code: "PARSE_FAILED", message: "This file is not a valid .xlsx workbook." });
  });

  it.each([
    ["an empty zip", {}],
    [
      "a .docx-shaped zip",
      { "[Content_Types].xml": CONTENT_TYPES, "_rels/.rels": "<Relationships/>", "word/document.xml": "<w:document/>" },
    ],
    [
      "an .xlsb-shaped zip",
      { "[Content_Types].xml": CONTENT_TYPES, "xl/workbook.bin": "\u0083\u0001", "xl/worksheets/sheet1.bin": "\u0081\u0001" },
    ],
    ["a zip with only [Content_Types].xml", { "[Content_Types].xml": CONTENT_TYPES }],
  ])("returns a typed error for %s with no xl/workbook.xml", async (_what, files) => {
    const error = await loadError(await zipOf(files), "renamed.xlsx");
    expect(error).toEqual({ code: "PARSE_FAILED", message: "This file is a zip archive, not a valid Excel .xlsx workbook." });
    expect(error.message).not.toMatch(RAW_INTERNALS);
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
      // The notice is shown as a banner, not only inside the collapsed load-warnings list.
      expect(prominentNotices(result.model.warnings)).toEqual([vba?.message]);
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
    expect(caught).toMatchObject({ code: "PARSE_FAILED", message: LOAD_MESSAGES.zipNotWorkbook });
  });

  it.each([
    ["model.xlsm", LOAD_MESSAGES.xlsm],
    ["template.XLSM", LOAD_MESSAGES.xlsm],
    ["old.xls", "Older .xls files can't be opened. Save a copy as .xlsx in Excel and try again."],
    ["data.csv", "CSV files can't be opened. DreadSheet reads .xlsx workbooks only."],
    ["notes.txt", "notes.txt is not an .xlsx workbook. Only .xlsx files are read."],
    ["book.xlsx", undefined],
    ["BOOK.XLSX", undefined],
  ])("fileNameProblem(%j)", (name, expected) => {
    expect(fileNameProblem(name)).toBe(expected);
  });
});
