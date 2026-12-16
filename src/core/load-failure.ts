/**
 * What a failure while reading a workbook means, in words for the analyst
 * (Phase 0 P0-2, P0-3). The Workbook_Adapter used to report every throw
 * from ExcelJS as "not a valid .xlsx workbook", which blamed the file for
 * DreadSheet's own faults and for a browser tab running out of memory.
 *
 * - FILE_TOO_LARGE: the package expands past the zip-bomb limits
 *   (`zip-limits.ts`), or unpacking it ran out of memory (a `RangeError`,
 *   "Array buffer allocation failed", "Invalid string length", ...). The
 *   message gives the file's size and how far it expands.
 * - PARSE_FAILED: damage DreadSheet can point at: zip data that does not
 *   inflate, or a part whose XML is not well-formed (`xmlProblem`, run on the
 *   package's XML parts after the failure), with the part and the reason.
 * - INTERNAL: anything else. The file looks intact, so the message says the
 *   fault is DreadSheet's and ends with one diagnostic line to copy into a
 *   bug report.
 *
 * Pure: strings and numbers in, `LoadError`s out.
 */
import { CONTRACTS_VERSION, type WorkerErrorCode } from "./contracts";
import {
  type ExpansionProblem,
  MAX_COMPRESSION_RATIO,
  MAX_EXPANDED_BYTES,
  MAX_PART_BYTES,
  MAX_ZIP_ENTRIES,
} from "./zip-limits";

export interface LoadFailure {
  readonly code: WorkerErrorCode;
  readonly message: string;
}

/** `1234567` -> `"1,234,567"`, independent of the runtime locale. */
export function grouped(value: number): string {
  return String(Math.round(value)).replace(/\B(?=(\d{3})+(?!\d))/g, ",");
}

function megabytes(bytes: number): string {
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function amount(bytes: number, atLeast: boolean): string {
  return `${atLeast ? "more than " : ""}${grouped(bytes)} bytes (${megabytes(bytes)})`;
}

/** FILE_TOO_LARGE for a package past a zip-bomb limit: what it expands to, and the limit. */
export function expandsTooFar(fileName: string, byteLength: number, problem: ExpansionProblem): LoadFailure {
  const size = `${fileName} is ${grouped(byteLength)} bytes`;
  const stopped = "DreadSheet stopped before unpacking it.";
  switch (problem.kind) {
    case "total":
      return {
        code: "FILE_TOO_LARGE",
        message:
          `${size} but expands to ${amount(problem.expandedBytes, problem.atLeast)} when unzipped; ` +
          `the limit is ${grouped(MAX_EXPANDED_BYTES)} bytes (${megabytes(MAX_EXPANDED_BYTES)}). ${stopped}`,
      };
    case "part":
      return {
        code: "FILE_TOO_LARGE",
        message:
          `${size} but its part ${problem.part} expands to ${amount(problem.expandedBytes, problem.atLeast)} when unzipped; ` +
          `the limit for one part is ${grouped(MAX_PART_BYTES)} bytes (${megabytes(MAX_PART_BYTES)}). ${stopped}`,
      };
    case "ratio":
      return {
        code: "FILE_TOO_LARGE",
        message:
          `${size} but its part ${problem.part} expands from ${grouped(problem.compressedBytes)} bytes to ` +
          `${amount(problem.expandedBytes, problem.atLeast)} when unzipped, more than ${MAX_COMPRESSION_RATIO} times its packed size. ` +
          `No real workbook packs that tightly, so this file looks like a zip bomb. ${stopped}`,
      };
    case "entries":
      return {
        code: "FILE_TOO_LARGE",
        message: `${size} but holds ${grouped(problem.entries)} packed parts; the limit is ${grouped(MAX_ZIP_ENTRIES)}. ${stopped}`,
      };
  }
}

/** A throw that means the tab ran out of memory (or stack) while unpacking, in any browser engine. */
export function isOutOfMemory(error: unknown): boolean {
  if (error instanceof RangeError) return true;
  const text = error instanceof Error ? `${error.name}: ${error.message}` : String(error);
  return /out of memory|allocation failed|invalid (?:typed )?array length|invalid string length|too much recursion|maximum call stack/i.test(text);
}

/** FILE_TOO_LARGE for a workbook that needs more memory than the tab has. */
export function tooLargeToUnpack(fileName: string, byteLength: number, expandedBytes: number | undefined): LoadFailure {
  const expanded = expandedBytes === undefined || expandedBytes <= 0 ? "" : ` and expands to ${grouped(expandedBytes)} bytes (${megabytes(expandedBytes)}) when unzipped`;
  return {
    code: "FILE_TOO_LARGE",
    message:
      `${fileName} is ${grouped(byteLength)} bytes${expanded}, which needs more memory than this browser tab could give it. ` +
      "Close other tabs and try again, or check a smaller copy of the workbook.",
  };
}

/**
 * Errors jszip and its inflater throw for damaged compressed data. jszip inflates raw deflate
 * (`raw: true`), so pako's zlib-header messages ("incorrect header check" aside) cannot occur.
 */
const ZIP_DAMAGE =
  /corrupted zip|end of data reached|end of central directory|is this a zip file|uncompressed data size mismatch|crc32|invalid (?:signature|block type|stored block lengths|code lengths set|bit length repeat|literal\/lengths set|distances set|literal\/length code|distance code|distance too far back)|incorrect (?:header|data|length) check|unknown compression method|unsupported compression|too many length or distance symbols|encrypted zip/i;

/** Whether `error` is jszip or its inflater reporting damaged compressed data. */
export function isZipDamage(error: unknown): boolean {
  const text = error instanceof Error ? error.message : String(error);
  return ZIP_DAMAGE.test(text);
}

/** The message for compressed data that does not unpack. */
export const DAMAGED_DATA =
  "This file is damaged: part of its packed data cannot be unpacked. If Excel still opens it, save a new copy as .xlsx and try that.";

const PREDEFINED_ENTITY = /&(?!(?:amp|lt|gt|quot|apos|#[0-9]+|#x[0-9a-fA-F]+);)([^;\s<&]{0,20});?/;

/** The first entity reference in `text` that XML does not define without a DTD, as written. */
function undefinedEntity(text: string): string | undefined {
  if (!text.includes("&")) return undefined;
  const match = PREDEFINED_ENTITY.exec(text);
  if (match === null) return undefined;
  return match[1] === "" ? "&" : `&${match[1]};`;
}

function entityReason(entity: string): string {
  return entity === "&" ? "has a bare & that is not escaped" : `uses ${entity}, which XML does not define`;
}

/** The index of the `>` that ends the tag whose body starts at `from`, skipping quoted attribute values. */
function tagEnd(xml: string, from: number): number {
  let quote = "";
  for (let i = from; i < xml.length; i++) {
    const ch = xml[i];
    if (quote !== "") {
      if (ch === quote) quote = "";
    } else if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === ">") {
      return i;
    } else if (ch === "<") {
      return -1;
    }
  }
  return -1;
}

const TAG_NAME = /^[A-Za-z_][\w.:-]*/;

/**
 * Why `xml` is not a well-formed XML document, in plain words ("ends before
 * its <row> element is closed"), or `undefined` when it is. Checks what
 * Office parts need: one root element, balanced and properly nested tags,
 * quoted attributes, closed comments and CDATA sections, no text outside the
 * root, and only XML's five predefined entities (Office never writes a DTD).
 */
export function xmlProblem(xml: string): string | undefined {
  const stack: string[] = [];
  let sawRoot = false;
  let i = 0;
  while (i < xml.length) {
    const lt = xml.indexOf("<", i);
    const text = lt < 0 ? xml.slice(i) : xml.slice(i, lt);
    if (stack.length === 0 && text.replace(/^﻿/, "").trim() !== "") return "has text outside its XML document";
    const entity = undefinedEntity(text);
    if (entity !== undefined) return entityReason(entity);
    if (lt < 0) break;
    if (xml.startsWith("<!--", lt)) {
      const end = xml.indexOf("-->", lt + 4);
      if (end < 0) return "ends inside a comment";
      i = end + 3;
      continue;
    }
    if (xml.startsWith("<![CDATA[", lt)) {
      const end = xml.indexOf("]]>", lt + 9);
      if (end < 0) return "ends inside a CDATA section";
      if (stack.length === 0) return "has text outside its XML document";
      i = end + 3;
      continue;
    }
    if (xml.startsWith("<?", lt)) {
      const end = xml.indexOf("?>", lt + 2);
      if (end < 0) return "ends inside its XML declaration";
      i = end + 2;
      continue;
    }
    if (xml.startsWith("<!", lt)) {
      // A DOCTYPE: Office never writes one. Skip it (an internal subset ends with "]>"); its entities stay undefined.
      const bracket = xml.indexOf("[", lt);
      const close = xml.indexOf(">", lt);
      const end = bracket >= 0 && bracket < close ? xml.indexOf("]>", bracket) + 1 : close;
      if (end <= 0) return "ends inside a document type declaration";
      i = end + 1;
      continue;
    }
    const end = tagEnd(xml, lt + 1);
    if (end < 0) return "ends in the middle of a tag";
    const body = xml.slice(lt + 1, end);
    if (body.startsWith("/")) {
      const name = body.slice(1).trim();
      const open = stack.pop();
      if (open === undefined) return `closes <${name}>, which was never opened`;
      if (open !== name) return `closes <${name}> while <${open}> is still open`;
    } else {
      const name = TAG_NAME.exec(body)?.[0];
      if (name === undefined) return "has a tag whose name XML does not allow";
      if (stack.length === 0 && sawRoot) return "has more than one root element";
      const values = body.match(/"[^"]*"|'[^']*'/g) ?? [];
      for (const value of values) {
        const bad = undefinedEntity(value);
        if (bad !== undefined) return entityReason(bad);
      }
      sawRoot = true;
      if (!body.endsWith("/")) stack.push(name);
    }
    i = end + 1;
  }
  if (stack.length > 0) return `ends before its <${stack[stack.length - 1]}> element is closed`;
  if (!sawRoot) return "holds no XML";
  return undefined;
}

/** The part of a workbook a path names, for a person: "the part that holds sheet 2's cells (xl/worksheets/sheet2.xml)". */
export function partLabel(part: string, worksheetParts: readonly string[]): string {
  const lower = part.toLowerCase();
  const sheet = worksheetParts.findIndex((name) => name.toLowerCase() === lower);
  if (sheet >= 0) return `the part that holds sheet ${sheet + 1}'s cells (${part})`;
  if (/(?:^|\/)sharedstrings\.xml$/.test(lower)) return `the part that holds the workbook's text (${part})`;
  if (/(?:^|\/)styles\.xml$/.test(lower)) return `the part that holds cell formats (${part})`;
  if (/(?:^|\/)workbook\.xml$/.test(lower)) return `the workbook part (${part})`;
  if (/\.rels$/.test(lower)) return `a relationships part (${part})`;
  if (/^\[content_types\]\.xml$/.test(lower)) return `the content types part (${part})`;
  return `the part ${part}`;
}

/** PARSE_FAILED for a part whose XML is not well-formed. */
export function damagedPart(part: string, reason: string, worksheetParts: readonly string[]): LoadFailure {
  return {
    code: "PARSE_FAILED",
    message: `This file is damaged: ${partLabel(part, worksheetParts)} ${reason}. If Excel still opens it, save a new copy as .xlsx and try that.`,
  };
}

/** One line a person can copy into a bug report: where DreadSheet failed and what was thrown. */
export function diagnosticLine(step: string, error: unknown): string {
  const name = error instanceof Error ? error.name : typeof error;
  const detail = (error instanceof Error ? error.message : String(error)).replace(/\s+/g, " ").trim().slice(0, 240);
  return `DS-${step.toUpperCase()} ${name}: ${detail} [contracts ${CONTRACTS_VERSION}]`;
}

/** INTERNAL for a failure that is DreadSheet's own: the file looks intact. */
export function internalFailure(fileName: string, step: "read" | "check", error: unknown): LoadFailure {
  const what = step === "read" ? `could not read ${fileName}` : `read ${fileName} but could not finish checking it`;
  return {
    code: "INTERNAL",
    message: `DreadSheet ${what}. This is a fault in DreadSheet, not in your file. To report it, copy this line: ${diagnosticLine(`load-${step}`, error)}`,
  };
}
