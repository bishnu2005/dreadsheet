/**
 * Which failure a load reports (Phase 0 P0-3). A throw while ExcelJS reads
 * the package used to say "not a valid .xlsx workbook" whatever the cause.
 * Now: running out of memory is FILE_TOO_LARGE, damage DreadSheet can point
 * at is PARSE_FAILED naming the part and the reason, and anything else is
 * INTERNAL, DreadSheet's fault, with one diagnostic line to copy. Also: the
 * 85k regression workbook and an ExcelJS-saved file still open without Web
 * Crypto (`crypto.subtle` removed, as on a page served over plain http).
 */
import { readFile } from "node:fs/promises";
import path from "node:path";
import * as ExcelJS from "exceljs";
import JSZip from "jszip";
import { afterEach, describe, expect, it, vi } from "vitest";
import { CONTRACTS_VERSION } from "../../src/core/contracts";
import { diagnosticLine, isOutOfMemory, isZipDamage, partLabel, xmlProblem } from "../../src/core/load-failure";
import { isLoadError, type LoadError, type LoadResult, loadWorkbook } from "../../src/core/workbook-adapter";
import { withoutWebCrypto } from "./support/web-crypto";

const RAW_INTERNALS = /jszip|central directory|corrupted zip|typeerror|cannot read properties/i;

afterEach(() => {
  vi.restoreAllMocks();
});

async function savedByExcelJs(): Promise<Uint8Array> {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Plan");
  sheet.getCell("A1").value = 120;
  sheet.getCell("A2").value = 80;
  sheet.getCell("A3").value = { formula: "A1-A2" };
  return new Uint8Array(await workbook.xlsx.writeBuffer());
}

async function rewritten(bytes: Uint8Array, part: string, text: string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  zip.file(part, text);
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

async function loadError(bytes: Uint8Array, fileName = "plan.xlsx"): Promise<LoadError> {
  const result = await loadWorkbook(bytes, fileName);
  if (!isLoadError(result)) {
    result.hf.destroy();
    throw new Error("expected a load error");
  }
  return result;
}

function loaded(result: LoadResult | LoadError): LoadResult {
  if (isLoadError(result)) throw new Error(`${result.code}: ${result.message}`);
  return result;
}

/** ExcelJS's XLSX reader, whose `load` a test makes throw. */
function xlsxReader(): { load: (...args: unknown[]) => Promise<unknown> } {
  return Object.getPrototypeOf(new ExcelJS.Workbook().xlsx) as { load: (...args: unknown[]) => Promise<unknown> };
}

describe("out of memory -> FILE_TOO_LARGE (P0-3)", () => {
  it.each([
    ["RangeError: Array buffer allocation failed", new RangeError("Array buffer allocation failed")],
    ["RangeError: Invalid string length", new RangeError("Invalid string length")],
    ["Error: out of memory", new Error("out of memory")],
    ["InternalError: too much recursion", Object.assign(new Error("too much recursion"), { name: "InternalError" })],
  ])("reports %s while ExcelJS reads as FILE_TOO_LARGE with the file's sizes", async (_name, thrown) => {
    vi.spyOn(xlsxReader(), "load").mockRejectedValueOnce(thrown);
    const bytes = await savedByExcelJs();
    const error = await loadError(bytes);
    expect(error.code).toBe("FILE_TOO_LARGE");
    expect(error.message).toMatch(/^plan\.xlsx is [\d,]+ bytes and expands to [\d,]+ bytes \([\d.]+ MB\) when unzipped, which needs more memory than this browser tab could give it\./);
    expect(error.message).toContain(String(bytes.byteLength).replace(/\B(?=(\d{3})+(?!\d))/g, ","));
  });

  it("reports running out of memory after parsing (the digest) as FILE_TOO_LARGE, not INTERNAL", async () => {
    vi.spyOn(globalThis.crypto.subtle, "digest").mockRejectedValueOnce(new RangeError("Array buffer allocation failed"));
    const error = await loadError(await savedByExcelJs());
    expect(error.code).toBe("FILE_TOO_LARGE");
  });

  it("recognizes out-of-memory errors from every engine, and nothing else", () => {
    expect(isOutOfMemory(new RangeError("Maximum call stack size exceeded"))).toBe(true);
    expect(isOutOfMemory(new Error("Invalid typed array length: 4294967296"))).toBe(true);
    expect(isOutOfMemory(new TypeError("Cannot read properties of undefined (reading 'sheets')"))).toBe(false);
    expect(isOutOfMemory(new Error("1:20: disallowed character in tag name"))).toBe(false);
  });
});

describe("zip or XML damage -> PARSE_FAILED with a plain reason (P0-3)", () => {
  it("names the worksheet part and the reason when its XML ends early", async () => {
    const bytes = await rewritten(
      await savedByExcelJs(),
      "xl/worksheets/sheet1.xml",
      '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c>',
    );
    const error = await loadError(bytes);
    expect(error).toEqual({
      code: "PARSE_FAILED",
      message:
        "This file is damaged: the part that holds sheet 1's cells (xl/worksheets/sheet1.xml) ends before its <row> element is closed. " +
        "If Excel still opens it, save a new copy as .xlsx and try that.",
    });
  });

  it("names the styles part when it is not XML at all", async () => {
    const error = await loadError(await rewritten(await savedByExcelJs(), "xl/styles.xml", "<styleSheet><<"));
    expect(error.code).toBe("PARSE_FAILED");
    expect(error.message).toMatch(/^This file is damaged: the part that holds cell formats \(xl\/styles\.xml\) ends in the middle of a tag\./);
    expect(error.message).not.toMatch(RAW_INTERNALS);
  });

  it("names an entity XML does not define", async () => {
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet("Plan").getCell("A1").value = "text";
    const base = new Uint8Array(await workbook.xlsx.writeBuffer());
    const error = await loadError(
      await rewritten(base, "xl/sharedStrings.xml", '<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>&bogus;</t></si></sst>'),
    );
    expect(error.code).toBe("PARSE_FAILED");
    expect(error.message).toContain("the part that holds the workbook's text (xl/sharedStrings.xml) uses &bogus;, which XML does not define");
  });

  it("reports packed data that does not unpack as damaged, without zip jargon", async () => {
    const bytes = await savedByExcelJs();
    const zip = await JSZip.loadAsync(bytes);
    const stored = new Uint8Array(await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" }));
    // Overwrite the middle of the worksheet part's deflate data.
    const name = new TextEncoder().encode("xl/worksheets/sheet1.xml");
    let at = -1;
    for (let i = 0; i + name.length < stored.length && at < 0; i++) {
      if (stored[i] === 0x50 && stored[i + 1] === 0x4b && stored[i + 2] === 0x03 && stored[i + 3] === 0x04) {
        const length = stored[i + 26] | (stored[i + 27] << 8);
        if (length === name.length && name.every((byte, j) => stored[i + 30 + j] === byte)) at = i + 30 + length + 8;
      }
    }
    expect(at).toBeGreaterThan(0);
    for (let i = at; i < at + 24; i++) stored[i] = 0xff;
    const error = await loadError(stored);
    expect(error.code).toBe("PARSE_FAILED");
    expect(error.message).toBe("This file is damaged: part of its packed data cannot be unpacked. If Excel still opens it, save a new copy as .xlsx and try that.");
  });

  it("recognizes jszip and inflater damage messages", () => {
    expect(isZipDamage(new Error("Bug : uncompressed data size mismatch"))).toBe(true);
    expect(isZipDamage(new Error("invalid distance too far back"))).toBe(true);
    expect(isZipDamage(new Error("Corrupted zip: missing 10 bytes."))).toBe(true);
    expect(isZipDamage(new TypeError("x is not a function"))).toBe(false);
  });
});

describe("anything else -> INTERNAL, DreadSheet's fault, with a diagnostic line (P0-3)", () => {
  it("blames DreadSheet, not the intact file, and gives one line to copy", async () => {
    vi.spyOn(xlsxReader(), "load").mockRejectedValueOnce(new TypeError("reader.parse is not a function"));
    const error = await loadError(await savedByExcelJs());
    expect(error).toEqual({
      code: "INTERNAL",
      message:
        "DreadSheet could not read plan.xlsx. This is a fault in DreadSheet, not in your file. " +
        `To report it, copy this line: DS-LOAD-READ TypeError: reader.parse is not a function [contracts ${CONTRACTS_VERSION}]`,
    });
    expect(error.message).not.toMatch(/not a valid \.xlsx/);
  });

  it("keeps the diagnostic line to one line of bounded length", () => {
    const line = diagnosticLine("load-read", new Error(`first\nsecond\t${"x".repeat(1_000)}`));
    expect(line).not.toMatch(/\n/);
    expect(line.length).toBeLessThan(320);
    expect(line).toMatch(/^DS-LOAD-READ Error: first second x+ \[contracts /);
  });
});

describe("xmlProblem", () => {
  it.each([
    ['<?xml version="1.0"?><a><b x="1"/>text &amp; more</a>', undefined],
    ["<a><![CDATA[<not a tag>]]><!-- <c> --></a>", undefined],
    ['﻿<?xml version="1.0"?>\r\n<a/>\r\n', undefined],
    ["<a><b></a>", "closes <a> while <b> is still open"],
    ["<a></b>", "closes <b> while <a> is still open"],
    ["<a><b>", "ends before its <b> element is closed"],
    ["<a/><b/>", "has more than one root element"],
    ["junk<a/>", "has text outside its XML document"],
    ['<a x="1>', "ends in the middle of a tag"],
    ["<a>&nbsp;</a>", "uses &nbsp;, which XML does not define"],
    ["<a>Tom & Jerry</a>", "has a bare & that is not escaped"],
    ['<a x="&ext;"/>', "uses &ext;, which XML does not define"],
    ["<a><!-- open", "ends inside a comment"],
    ["", "holds no XML"],
    ['<!DOCTYPE a [<!ENTITY lol "lol">]><a>&lol;</a>', "uses &lol;, which XML does not define"],
  ])("%j -> %s", (xml, expected) => {
    expect(xmlProblem(xml)).toBe(expected);
  });

  it("labels parts for a person", () => {
    expect(partLabel("xl/worksheets/sheet3.xml", ["xl/worksheets/sheet1.xml", "xl/worksheets/sheet3.xml"])).toBe(
      "the part that holds sheet 2's cells (xl/worksheets/sheet3.xml)",
    );
    expect(partLabel("xl/_rels/workbook.xml.rels", [])).toBe("a relationships part (xl/_rels/workbook.xml.rels)");
    expect(partLabel("xl/drawings/drawing1.xml", [])).toBe("the part xl/drawings/drawing1.xml");
  });
});

describe("without Web Crypto (crypto.subtle removed)", () => {
  it("opens an ExcelJS-saved file", async () => {
    const bytes = await savedByExcelJs();
    const result = loaded(await withoutWebCrypto(() => loadWorkbook(bytes, "plan.xlsx")));
    try {
      expect(result.model.formulaCount).toBe(1);
      expect(result.model.sha256).toMatch(/^[0-9a-f]{64}$/);
    } finally {
      result.hf.destroy();
    }
  });

  it("opens tests/regression-workbooks/05-global-budget-85k.partially-patched.xlsx", async () => {
    const name = "05-global-budget-85k.partially-patched.xlsx";
    const bytes = new Uint8Array(await readFile(path.join(process.cwd(), "tests/regression-workbooks", name)));
    const result = loaded(await withoutWebCrypto(() => loadWorkbook(bytes, name)));
    try {
      expect([result.model.nonEmptyCellCount, result.model.formulaCount]).toEqual([84_858, 4_686]);
    } finally {
      result.hf.destroy();
    }
  }, 60_000);
});
