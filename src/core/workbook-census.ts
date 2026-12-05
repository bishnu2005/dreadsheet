/**
 * Workbook_Census: worksheet and non-empty cell counts read straight from the
 * `.xlsx` package with jszip, before ExcelJS parses anything, so the
 * Workbook_Adapter can reject an oversized workbook without expanding a
 * single sheet.
 *
 * The counts follow ExcelJS 4.4, so a workbook the census accepts is counted
 * the same way again after parsing:
 * - A worksheet is a `<sheet>` of `xl/workbook.xml` whose relationship target
 *   is an `xl/worksheets/sheetN.xml` part of the package. Chart sheets and
 *   sheets without a part are skipped, as ExcelJS skips them.
 * - A non-empty cell is a `<c>` in `<sheetData>` that holds a formula (`<f>`),
 *   an inline string (`<is>`), or a non-empty value (`<v>`). Cells inside a
 *   merged range other than its top-left cell do not count: ExcelJS reads them
 *   as merge placeholders, and the adapter stores no value for them.
 *
 * Pure: takes bytes, returns numbers. Never throws; a package jszip cannot
 * read gives `undefined`, and ExcelJS then reports the parse error.
 */
import JSZip from "jszip";
import type { PackageKind } from "./workbook-signature";

/** The parts of an `.xlsx` package the census and the adapter need. */
export interface PackageIndex {
  readonly zip: JSZip;
  /** Worksheet part names in workbook order, as jszip stores them. */
  readonly worksheetParts: readonly string[];
  /** `xl/workbook.xml` is present. Without it the zip is not an `.xlsx` workbook. */
  readonly hasWorkbookPart: boolean;
  /** `xl/vbaProject.bin` is present. */
  readonly vba: boolean;
  /** A part under `xl/pivotTables/` is present. */
  readonly pivot: boolean;
  /** What the package holds, from its main part: an `.xlsx`, `.xlsb`, Word, or PowerPoint file. */
  readonly kind: PackageKind;
}

/** ExcelJS loads a part as a worksheet when its name matches this (xlsx.js, unanchored). */
const WORKSHEET_PART = /xl\/worksheets\/sheet(\d+)[.]xml/;
const SHEET_ELEMENT = /<sheet\b([^>]*)>/g;
const RELATIONSHIP_ELEMENT = /<Relationship\b([^>]*)>/g;
const MERGE_ELEMENT = /<mergeCell\b[^>]*?\bref="([^"]+)"/g;
const NON_EMPTY_VALUE = /<v(?:\s[^>]*)?>[^<]/;
const CELL_ADDRESS = /(?:^|\s)r="\$?([A-Za-z]{1,3})\$?(\d+)"/;
const RANGE_TEXT = /^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/;

function attribute(attributes: string, name: string): string | undefined {
  const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const match = new RegExp(`(?:^|\\s)${escaped}\\s*=\\s*"([^"]*)"`).exec(attributes);
  return match?.[1];
}

function columnNumber(letters: string): number {
  let col = 0;
  for (const ch of letters.toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64);
  return col;
}

function stripSlash(name: string): string {
  return name.startsWith("/") ? name.slice(1) : name;
}

async function readText(zip: JSZip, byName: ReadonlyMap<string, string>, name: string): Promise<string | undefined> {
  const stored = byName.get(name);
  const file = stored === undefined ? null : zip.file(stored);
  return file === null ? undefined : file.async("string");
}

/**
 * Opens the package and lists its worksheet parts the way ExcelJS reconciles
 * them. `undefined` when jszip cannot read the bytes or a part is unreadable.
 */
export async function openPackage(bytes: Uint8Array): Promise<PackageIndex | undefined> {
  try {
    const zip = await JSZip.loadAsync(bytes);
    // Part name without a leading "/" -> the name jszip stores it under (ExcelJS strips the "/").
    const byName = new Map<string, string>();
    for (const name of Object.keys(zip.files)) if (!zip.files[name].dir) byName.set(stripSlash(name), name);
    const lower = [...byName.keys()].map((name) => name.toLowerCase());

    const workbookText = await readText(zip, byName, "xl/workbook.xml");
    const workbookXml = workbookText ?? "";
    const relsXml = (await readText(zip, byName, "xl/_rels/workbook.xml.rels")) ?? "";
    const targets = new Map<string, string>();
    for (const [, attributes] of relsXml.matchAll(RELATIONSHIP_ELEMENT)) {
      const id = attribute(attributes, "Id");
      const target = attribute(attributes, "Target");
      if (id !== undefined && target !== undefined && !targets.has(id)) targets.set(id, target);
    }

    // ExcelJS stores worksheets by numeric sheetId from 1 up, so a repeated id keeps one sheet.
    const parts: string[] = [];
    const seenIds = new Set<number>();
    for (const [, attributes] of workbookXml.matchAll(SHEET_ELEMENT)) {
      const target = targets.get(attribute(attributes, "r:id") ?? "");
      if (target === undefined) continue;
      const part = `xl/${target.replace(/^(\s|\/xl\/)+/, "")}`;
      if (!byName.has(part) || !WORKSHEET_PART.test(part)) continue;
      const id = Number.parseInt(attribute(attributes, "sheetId") ?? "", 10);
      if (!(id >= 1) || seenIds.has(id)) continue;
      seenIds.add(id);
      parts.push(byName.get(part) ?? part);
    }
    const kind: PackageKind =
      workbookText !== undefined
        ? "xlsx"
        : lower.includes("xl/workbook.bin")
          ? "xlsb"
          : lower.includes("word/document.xml")
            ? "docx"
            : lower.includes("ppt/presentation.xml")
              ? "pptx"
              : "other";
    return {
      zip,
      worksheetParts: parts,
      hasWorkbookPart: workbookText !== undefined,
      vba: lower.includes("xl/vbaproject.bin"),
      pivot: lower.some((name) => name.startsWith("xl/pivottables/")),
      kind,
    };
  } catch {
    return undefined;
  }
}

interface Rect {
  readonly r1: number;
  readonly c1: number;
  readonly r2: number;
  readonly c2: number;
}

function parseRect(text: string): Rect | undefined {
  const match = RANGE_TEXT.exec(text.trim());
  if (match === null) return undefined;
  const ca = columnNumber(match[1]);
  const ra = Number(match[2]);
  const cb = match[3] === undefined ? ca : columnNumber(match[3]);
  const rb = match[4] === undefined ? ra : Number(match[4]);
  return { r1: Math.min(ra, rb), c1: Math.min(ca, cb), r2: Math.max(ra, rb), c2: Math.max(ca, cb) };
}

/** Cells at `rows[i]`, `cols[i]` that sit in a merged range but are not its top-left cell. Row sweep. */
function mergedSlaves(rows: readonly number[], cols: readonly number[], merges: readonly Rect[]): number {
  const order = rows.map((_, i) => i).sort((a, b) => rows[a] - rows[b]);
  const byTop = [...merges].sort((a, b) => a.r1 - b.r1);
  let active: Rect[] = [];
  let next = 0;
  let activeRow = 0;
  let slaves = 0;
  for (const i of order) {
    const row = rows[i];
    const col = cols[i];
    if (row !== activeRow) {
      while (next < byTop.length && byTop[next].r1 <= row) active.push(byTop[next++]);
      active = active.filter((rect) => rect.r2 >= row);
      activeRow = row;
    }
    for (const rect of active) {
      if (col >= rect.c1 && col <= rect.c2 && !(row === rect.r1 && col === rect.c1)) {
        slaves++;
        break;
      }
    }
  }
  return slaves;
}

/** `<c` starts a cell element only when the next character ends the tag name. */
function isCellTagEnd(code: number): boolean {
  return code === 0x20 || code === 0x09 || code === 0x0a || code === 0x0d || code === 0x3e || code === 0x2f;
}

/** Non-empty cells of one worksheet part's XML (see the module comment). Linear in the XML length. */
export function countSheetCells(xml: string): number {
  const start = xml.indexOf("<sheetData");
  if (start < 0) return 0;
  const found = xml.indexOf("</sheetData>", start);
  const end = found < 0 ? xml.length : found;
  const merges: Rect[] = [];
  for (const [, ref] of xml.slice(end).matchAll(MERGE_ELEMENT)) {
    const rect = parseRect(ref);
    if (rect !== undefined && (rect.r1 !== rect.r2 || rect.c1 !== rect.c2)) merges.push(rect);
  }

  let count = 0;
  const rows: number[] = [];
  const cols: number[] = [];
  let pos = start;
  while (pos < end) {
    const open = xml.indexOf("<c", pos);
    if (open < 0 || open >= end) break;
    if (!isCellTagEnd(xml.charCodeAt(open + 2))) {
      pos = open + 2;
      continue;
    }
    const tagEnd = xml.indexOf(">", open + 2);
    if (tagEnd < 0 || tagEnd >= end) break;
    if (xml.charCodeAt(tagEnd - 1) === 0x2f) {
      pos = tagEnd + 1; // <c .../> holds nothing
      continue;
    }
    const close = xml.indexOf("</c>", tagEnd + 1);
    if (close < 0 || close >= end) break;
    const content = xml.slice(tagEnd + 1, close);
    pos = close + 4;
    if (!content.includes("<f") && !content.includes("<is") && !NON_EMPTY_VALUE.test(content)) continue;
    count++;
    if (merges.length === 0) continue;
    const address = CELL_ADDRESS.exec(xml.slice(open + 2, tagEnd));
    if (address === null) continue; // no position to place it in a merge; counted as a value
    rows.push(Number(address[2]));
    cols.push(columnNumber(address[1]));
  }
  return merges.length === 0 ? count : count - mergedSlaves(rows, cols, merges);
}

/**
 * Non-empty cells over every worksheet part, in workbook order. Stops after
 * the first sheet that takes the total above `stopAbove`, so an oversized
 * workbook is not decompressed further. `undefined` when a part is unreadable.
 */
export async function countNonEmptyCells(index: PackageIndex, stopAbove: number): Promise<number | undefined> {
  let total = 0;
  try {
    for (const part of index.worksheetParts) {
      const file = index.zip.file(part);
      if (file === null) continue;
      total += countSheetCells(await file.async("string"));
      if (total > stopAbove) return total;
    }
  } catch {
    return undefined;
  }
  return total;
}
