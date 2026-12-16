/**
 * Workbook_Census: worksheet and non-empty cell counts read straight from the
 * `.xlsx` package with jszip, before ExcelJS parses anything, so the
 * Workbook_Adapter can reject an oversized workbook without expanding a
 * single sheet.
 *
 * Parts are found the way the Open Packaging Conventions define them, not by
 * fixed paths: zip entry names match without regard to case or a leading
 * "/", the workbook part is the target of the package's officeDocument
 * relationship in `_rels/.rels` (`xl/workbook.xml` when there is none), and
 * every relationship target resolves against the folder of its source part.
 * ExcelJS 4.4 finds parts only under its own spellings (`xl/workbook.xml`,
 * `xl/worksheets/sheetN.xml`, `xl/sharedStrings.xml`, ...) and skips the
 * rest, so it drops such a worksheet without an error. It throws when a sheet
 * it did load links to comments, a table, or a drawing that it skipped or
 * that the sheet names by a target it does not look up, such as the absolute
 * targets openpyxl writes. `excelJsBytes` therefore hands it a copy of any
 * such package with ExcelJS's part names and every relationship target
 * rewritten to match. Packages written by Excel or ExcelJS are passed on as
 * they are.
 *
 * The counts follow what ExcelJS then loads, so a workbook the census accepts
 * is counted the same way again after parsing:
 * - A worksheet is a `<sheet>` of the workbook part whose relationship is a
 *   worksheet relationship (or ExcelJS's `xl/worksheets/sheetN.xml` name) to
 *   a part of the package. Chart sheets and sheets without a part are
 *   skipped, as ExcelJS skips them.
 * - A non-empty cell is a `<c>` in `<sheetData>` that holds a formula (`<f>`),
 *   an inline string (`<is>`), or a non-empty value (`<v>`). Cells inside a
 *   merged range other than its top-left cell do not count: ExcelJS reads them
 *   as merge placeholders, and the adapter stores no value for them.
 *
 * Pure: takes bytes, returns numbers. Never throws; a package jszip cannot
 * read gives `undefined`, and ExcelJS then reports the parse error.
 */
import JSZip from "jszip";
import type { OmittedPart } from "./contracts";
import { omittedParts } from "./export-loss";
import type { PackageKind } from "./workbook-signature";
import { compressedSizeOf, readPartBytes, readPartText } from "./zip-limits";

/** The parts of an `.xlsx` package the census and the adapter need. */
export interface PackageIndex {
  readonly zip: JSZip;
  /** Worksheet part names in workbook order, as jszip stores them. */
  readonly worksheetParts: readonly string[];
  /** A workbook part was found (see the module comment). Without one the zip is not an `.xlsx` workbook. */
  readonly hasWorkbookPart: boolean;
  /** A VBA project (`vbaProject.bin`) is present. */
  readonly vba: boolean;
  /** A part under a `pivotTables/` folder is present. */
  readonly pivot: boolean;
  /** What the package holds, from its main part: an `.xlsx`, `.xlsb`, Word, or PowerPoint file. */
  readonly kind: PackageKind;
  /** How `excelJsBytes` renames parts for ExcelJS; `undefined` when ExcelJS reads the package as it is. */
  readonly excelJsPlan: ExcelJsPlan | undefined;
  /** Added in 1.6.0: what a copy written by ExcelJS will not include (`export-loss.ts`); empty when nothing. */
  readonly omitted: readonly OmittedPart[];
}

/** Part renames that give a package the part names ExcelJS 4.4 reads. */
export interface ExcelJsPlan {
  /** Part name (as stored, without a leading "/") -> the name ExcelJS reads the part under. */
  readonly renames: ReadonlyMap<string, string>;
}

/** ExcelJS loads a part as a worksheet when its name matches this (xlsx.js, unanchored). */
const WORKSHEET_PART = /xl\/worksheets\/sheet(\d+)[.]xml/;
/** A worksheet part name ExcelJS reads as it is. */
const EXCELJS_WORKSHEET = /^xl\/worksheets\/sheet(\d+)\.xml$/;
/** A theme part name ExcelJS reads as it is. */
const EXCELJS_THEME = /^xl\/theme\/[a-zA-Z0-9]+\.xml$/;

/** Parts that carry a number in ExcelJS's name for them: `name(n)`, and `number` reads `n` back. */
interface NumberedKind {
  readonly name: (n: string) => string;
  readonly number: RegExp;
}

const WORKSHEET_KIND: NumberedKind = { name: (n) => `xl/worksheets/sheet${n}.xml`, number: /^xl\/worksheets\/sheet(\d+)\.xml$/i };

/** A kind of part that a worksheet's relationships reach and ExcelJS 4.4 looks up while it loads the sheet. */
interface SheetLink extends NumberedKind {
  /** The end of the relationship type, the same in the transitional and strict namespaces. */
  readonly type: string;
  /** ExcelJS files a part whose name matches `loads` (unanchored, case-sensitive) under `key` of the first group. */
  readonly loads: RegExp;
  readonly key: (name: string) => string;
  /** ExcelJS looks a target up by the first group of `lookup`, or by the target text itself when there is no `lookup`. */
  readonly lookup?: RegExp;
}

/**
 * Parts a worksheet's relationships reach that ExcelJS 4.4 looks up while it
 * loads the sheet (xlsx.js `load` files them, worksheet-xform.js `reconcile`
 * looks them up): comments, the VML drawing that shows them, tables, and
 * drawings. ExcelJS throws when the key it looks a target up by is not the
 * key it filed the part under: a part under another name, or a target written
 * another way, such as the absolute targets openpyxl writes. Such a package
 * gets a plan, and these parts are renamed with the worksheets.
 */
const SHEET_LINKS: readonly SheetLink[] = [
  {
    type: "/comments",
    name: (n) => `xl/comments${n}.xml`,
    number: /^xl\/comments(\d+)\.xml$/i,
    loads: /xl\/(comments\d+)[.]xml/,
    key: (name) => `../${name}.xml`,
  },
  {
    type: "/vmlDrawing",
    name: (n) => `xl/drawings/vmlDrawing${n}.vml`,
    number: /^xl\/drawings\/vmlDrawing(\d+)\.vml$/i,
    loads: /xl\/drawings\/(vmlDrawing\d+)[.]vml/,
    key: (name) => `../drawings/${name}.vml`,
  },
  {
    type: "/table",
    name: (n) => `xl/tables/table${n}.xml`,
    number: /^xl\/tables\/table(\d+)\.xml$/i,
    loads: /xl\/tables\/(table\d+)[.]xml/,
    key: (name) => `../tables/${name}.xml`,
  },
  {
    type: "/drawing",
    name: (n) => `xl/drawings/drawing${n}.xml`,
    number: /^xl\/drawings\/drawing(\d+)\.xml$/i,
    loads: /xl\/drawings\/([a-zA-Z0-9]+)[.]xml/,
    key: (name) => name,
    lookup: /\/drawings\/([a-zA-Z0-9]+)[.][a-zA-Z]{3,4}$/,
  },
];

/** ExcelJS 4.4 files a drawing's relationships under the drawing's file name, from a name that matches this. */
const EXCELJS_DRAWING_RELS = /xl\/drawings\/_rels\/([a-zA-Z0-9]+)[.]xml[.]rels/;

const SHEET_ELEMENT = /<sheet\b([^>]*)>/g;
const RELATIONSHIP_ELEMENT = /<Relationship\b([^>]*)>/g;
// XML allows either quote around an attribute value (P2-9): `ref='A1:B2'` and `r='C7'` count as well.
const MERGE_ELEMENT = /<mergeCell\b[^>]*?\bref\s*=\s*(["'])([^"']+)\1/g;
const NON_EMPTY_VALUE = /<v(?:\s[^>]*)?>[^<]/;
const CELL_ADDRESS = /(?:^|\s)r\s*=\s*(["'])\$?([A-Za-z]{1,3})\$?(\d+)\1/;
const RANGE_TEXT = /^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/;

/** An attribute's value, in double or single quotes (XML allows both). */
export function attribute(attributes: string, name: string): string | undefined {
  const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const match = new RegExp(`(?:^|\\s)${escaped}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(attributes);
  return match === null ? undefined : (match[1] ?? match[2]);
}

function columnNumber(letters: string): number {
  let col = 0;
  for (const ch of letters.toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64);
  return col;
}

function stripSlash(name: string): string {
  return name.startsWith("/") ? name.slice(1) : name;
}

/**
 * The parts of a zip by name. OPC part names match without regard to case,
 * and ExcelJS strips a leading "/", so a name matches exactly first and then
 * case-insensitively. Names are returned as stored, without a leading "/".
 */
export class PartIndex {
  private readonly exact = new Map<string, string>();
  private readonly folded = new Map<string, string>();

  constructor(readonly zip: JSZip) {
    for (const stored of Object.keys(zip.files)) {
      if (zip.files[stored].dir) continue;
      const name = stripSlash(stored);
      if (!this.exact.has(name)) this.exact.set(name, stored);
      if (!this.folded.has(name.toLowerCase())) this.folded.set(name.toLowerCase(), name);
    }
  }

  /** Every part name, without a leading "/". */
  names(): string[] {
    return [...this.exact.keys()];
  }

  /** The stored name (without a leading "/") of the part called `name`, in any case. */
  find(name: string): string | undefined {
    return this.exact.has(name) ? name : this.folded.get(name.toLowerCase());
  }

  /** The jszip entry of a name from `names` or `find`. */
  entry(name: string): JSZip.JSZipObject | null {
    const stored = this.exact.get(name);
    return stored === undefined ? null : this.zip.file(stored);
  }

  async text(name: string): Promise<string | undefined> {
    const found = this.find(name);
    const file = found === undefined ? null : this.entry(found);
    // Inflated with the running byte counter of zip-limits.ts: a part past its limit throws ExpansionLimitError.
    return file === null ? undefined : readPartText(file, compressedSizeOf(file));
  }
}

export interface Relationship {
  readonly id: string;
  readonly type: string;
  readonly target: string;
  readonly external: boolean;
}

export function relationships(xml: string): Relationship[] {
  const found: Relationship[] = [];
  for (const [, attributes] of xml.matchAll(RELATIONSHIP_ELEMENT)) {
    const id = attribute(attributes, "Id");
    const target = attribute(attributes, "Target");
    if (id === undefined || target === undefined) continue;
    const external = (attribute(attributes, "TargetMode") ?? "").toLowerCase() === "external";
    found.push({ id, type: attribute(attributes, "Type") ?? "", target, external });
  }
  return found;
}

/** Relationship types end the same way in the transitional and strict namespaces. */
export function isType(relationship: Relationship, suffix: string): boolean {
  return !relationship.external && relationship.type.endsWith(suffix);
}

/**
 * The part a relationship target names: a path relative to the folder of its
 * source part, or to the package root when it starts with "/". `source` is
 * "" for the package's own relationships (`_rels/.rels`).
 */
export function resolveTarget(source: string, target: string): string {
  const trimmed = target.trim();
  const segments = trimmed.startsWith("/") ? [] : source.split("/").slice(0, -1);
  for (const segment of trimmed.split("/")) {
    if (segment === "" || segment === ".") continue;
    if (segment === "..") segments.pop();
    else segments.push(segment);
  }
  return segments.join("/");
}

/** `xl/workbook.xml` -> `xl/_rels/workbook.xml.rels`; "" (the package) -> `_rels/.rels`. */
export function relsPartOf(part: string): string {
  const slash = part.lastIndexOf("/");
  return `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`;
}

/** The part whose relationships `rels` holds (the inverse of `relsPartOf`), or `undefined`. */
function sourceOfRels(rels: string): string | undefined {
  const match = /^(.*?)_rels\/([^/]*)\.rels$/i.exec(rels);
  return match === null ? undefined : `${match[1]}${match[2]}`;
}

/** `to` as a target in the relationships of `from`: relative to `from`'s folder, as Excel writes it. */
function relativeTarget(from: string, to: string): string {
  const base = from.split("/").slice(0, -1);
  const path = to.split("/");
  let shared = 0;
  while (shared < base.length && shared < path.length - 1 && base[shared] === path[shared]) shared++;
  return [...base.slice(shared).map(() => ".."), ...path.slice(shared)].join("/");
}

/** Where ExcelJS 4.4 looks for a worksheet relationship's part (workbook-xform.js, `reconcile`). */
function excelJsWorksheetPath(target: string): string {
  return `xl/${target.replace(/^(\s|\/xl\/)+/, "")}`;
}

/** Local name of the document element (`workbook` for `<x:workbook ...>`); linear, no backtracking. */
function rootElement(xml: string): string | undefined {
  let at = 0;
  for (;;) {
    const open = xml.indexOf("<", at);
    if (open < 0) return undefined;
    const close = xml.startsWith("<?", open) ? "?>" : xml.startsWith("<!--", open) ? "-->" : xml.startsWith("<!", open) ? ">" : undefined;
    if (close === undefined) {
      const name = /^[A-Za-z_][\w.:-]*/.exec(xml.slice(open + 1, open + 256))?.[0];
      return name?.slice(name.lastIndexOf(":") + 1);
    }
    const end = xml.indexOf(close, open + 2);
    if (end < 0) return undefined;
    at = end + close.length;
  }
}

/**
 * The workbook part: the officeDocument target of `_rels/.rels` when that
 * part is a SpreadsheetML workbook, else `xl/workbook.xml` in any case.
 */
export async function findWorkbook(parts: PartIndex, rootRels: readonly Relationship[]): Promise<{ part: string; xml: string } | undefined> {
  for (const relationship of rootRels) {
    if (!isType(relationship, "/officeDocument")) continue;
    const part = parts.find(resolveTarget("", relationship.target));
    const xml = part === undefined ? undefined : await parts.text(part);
    if (part !== undefined && xml !== undefined && rootElement(xml) === "workbook") return { part, xml };
  }
  const part = parts.find("xl/workbook.xml");
  const xml = part === undefined ? undefined : await parts.text(part);
  return part === undefined || xml === undefined ? undefined : { part, xml };
}

interface SheetPart {
  /** Part name as stored, without a leading "/". */
  readonly part: string;
  readonly relationship: Relationship;
}

/**
 * ExcelJS names of one kind for `found` parts: a part keeps the number its
 * name already has, and every other part gets the lowest number that no part
 * of the package uses.
 */
function numberedNames(parts: PartIndex, found: Iterable<string>, kind: NumberedKind): Map<string, string> {
  const names = new Map<string, string>();
  const used = new Set<string>();
  const unnumbered = new Set<string>();
  for (const part of found) {
    if (names.has(part) || unnumbered.has(part)) continue;
    const number = kind.number.exec(part)?.[1];
    if (number === undefined || used.has(number)) {
      unnumbered.add(part);
      continue;
    }
    used.add(number);
    names.set(part, kind.name(number));
  }
  let next = 1;
  for (const part of unnumbered) {
    while (used.has(String(next)) || parts.find(kind.name(String(next))) !== undefined) next++;
    used.add(String(next));
    names.set(part, kind.name(String(next)));
  }
  return names;
}

/** A relationship of a worksheet, with the worksheet part it belongs to. */
interface SheetRelationship {
  readonly source: string;
  readonly relationship: Relationship;
}

/**
 * Whether ExcelJS 4.4 finds every part of `SHEET_LINKS` the worksheets link
 * to, and each drawing's relationships, in the package as it is: the key it
 * looks a target up by must be the key it files the part under. It reads a
 * sheet's VML drawing only for the sheet's notes. A link to a part the
 * package does not hold is left to ExcelJS, since no rename can supply it.
 */
function excelJsFindsLinks(parts: PartIndex, links: readonly SheetRelationship[]): boolean {
  const withNotes = new Set(links.filter(({ relationship }) => isType(relationship, "/comments")).map(({ source }) => source));
  for (const { source, relationship } of links) {
    const kind = SHEET_LINKS.find((candidate) => isType(relationship, candidate.type));
    if (kind === undefined || (kind.type === "/vmlDrawing" && !withNotes.has(source))) continue;
    const part = parts.find(resolveTarget(source, relationship.target));
    if (part === undefined) continue;
    const filed = kind.loads.exec(part)?.[1];
    const key = filed === undefined ? undefined : kind.key(filed);
    const wanted = kind.lookup === undefined ? relationship.target : kind.lookup.exec(relationship.target)?.[1];
    if (key === undefined || key !== wanted) return false;
    const rels = kind.type === "/drawing" ? parts.find(relsPartOf(part)) : undefined;
    if (rels !== undefined && EXCELJS_DRAWING_RELS.exec(rels)?.[1] !== key) return false;
  }
  return true;
}

/**
 * The renames that let ExcelJS read every part DreadSheet needs (the
 * workbook, its worksheets with their relationships, shared strings, styles,
 * theme, document properties, and the parts of `SHEET_LINKS` the worksheets
 * link to), or `undefined` when it reads the package as it is: those parts
 * already carry ExcelJS's names, ExcelJS's own resolution of every worksheet
 * target reaches the worksheet's part, and it finds every linked part
 * (`excelJsFindsLinks`). A plan may rename nothing, as for a package that
 * names its parts by absolute targets; `excelJsBytes` still rewrites every
 * relationship target the way ExcelJS looks it up.
 */
async function excelJsPlan(
  parts: PartIndex,
  rootRels: readonly Relationship[],
  workbook: string,
  workbookRels: readonly Relationship[],
  sheets: readonly SheetPart[],
): Promise<ExcelJsPlan | undefined> {
  const renames = new Map<string, string>();
  const rename = (from: string | undefined, to: string) => {
    if (from !== undefined && from !== to && !renames.has(from)) renames.set(from, to);
  };
  rename(parts.find("_rels/.rels"), "_rels/.rels");
  rename(workbook, "xl/workbook.xml");
  rename(parts.find(relsPartOf(workbook)), "xl/_rels/workbook.xml.rels");
  // A worksheet keeps its sheetN number when it has one; any other name gets the next free number.
  for (const [part, name] of numberedNames(parts, sheets.map(({ part }) => part), WORKSHEET_KIND)) {
    rename(part, name);
    rename(parts.find(relsPartOf(part)), relsPartOf(name));
  }

  const target = (source: string, relationship: Relationship) => parts.find(resolveTarget(source, relationship.target));
  for (const relationship of workbookRels) {
    if (isType(relationship, "/sharedStrings")) rename(target(workbook, relationship), "xl/sharedStrings.xml");
    if (isType(relationship, "/styles")) rename(target(workbook, relationship), "xl/styles.xml");
    const theme = isType(relationship, "/theme") ? target(workbook, relationship) : undefined;
    if (theme !== undefined && !EXCELJS_THEME.test(theme)) rename(theme, "xl/theme/theme1.xml");
  }
  for (const relationship of rootRels) {
    if (isType(relationship, "/core-properties")) rename(target("", relationship), "docProps/core.xml");
    if (isType(relationship, "/extended-properties")) rename(target("", relationship), "docProps/app.xml");
  }

  // Every worksheet's relationships, a few hundred bytes each, are read on every load.
  const links: SheetRelationship[] = [];
  for (const { part } of sheets) {
    const rels = parts.find(relsPartOf(part));
    const xml = rels === undefined ? undefined : await parts.text(rels);
    for (const relationship of relationships(xml ?? "")) links.push({ source: part, relationship });
  }
  const readable = sheets.every(({ part, relationship }) => excelJsWorksheetPath(relationship.target) === part && EXCELJS_WORKSHEET.test(part));
  if (renames.size === 0 && readable && excelJsFindsLinks(parts, links)) return undefined;

  for (const kind of SHEET_LINKS) {
    const linked: string[] = [];
    for (const { source, relationship } of links) {
      const part = isType(relationship, kind.type) ? target(source, relationship) : undefined;
      if (part !== undefined) linked.push(part);
    }
    for (const [part, name] of numberedNames(parts, linked, kind)) {
      rename(part, name);
      // A drawing's relationships (its images and charts) move with it.
      if (kind.type === "/drawing") rename(parts.find(relsPartOf(part)), relsPartOf(name));
    }
  }
  return { renames };
}

/**
 * Opens the package and lists its worksheet parts the way ExcelJS reconciles
 * them (after `excelJsBytes`). `undefined` when jszip cannot read the bytes
 * or a part is unreadable.
 */
export async function openPackage(bytes: Uint8Array): Promise<PackageIndex | undefined> {
  try {
    const zip = await JSZip.loadAsync(bytes);
    const parts = new PartIndex(zip);
    const lower = parts.names().map((name) => name.toLowerCase());
    const vba = lower.some((name) => /(?:^|\/)vbaproject\.bin$/.test(name));
    const pivot = lower.some((name) => /(?:^|\/)pivottables\//.test(name));

    const rootRels = relationships((await parts.text("_rels/.rels")) ?? "");
    const workbook = await findWorkbook(parts, rootRels);
    if (workbook === undefined) {
      const kind: PackageKind = lower.includes("xl/workbook.bin")
        ? "xlsb"
        : lower.includes("word/document.xml")
          ? "docx"
          : lower.includes("ppt/presentation.xml")
            ? "pptx"
            : "other";
      return { zip, worksheetParts: [], hasWorkbookPart: false, vba, pivot, kind, excelJsPlan: undefined, omitted: [] };
    }

    const workbookRels = relationships((await parts.text(relsPartOf(workbook.part))) ?? "");
    const byId = new Map<string, Relationship>();
    for (const relationship of workbookRels) if (!byId.has(relationship.id)) byId.set(relationship.id, relationship);

    // ExcelJS stores worksheets by numeric sheetId from 1 up, so a repeated id keeps one sheet.
    const sheets: SheetPart[] = [];
    const seenIds = new Set<number>();
    for (const [, attributes] of workbook.xml.matchAll(SHEET_ELEMENT)) {
      const relationship = byId.get(attribute(attributes, "r:id") ?? "");
      if (relationship === undefined || relationship.external) continue;
      const part = parts.find(resolveTarget(workbook.part, relationship.target));
      if (part === undefined || !(isType(relationship, "/worksheet") || WORKSHEET_PART.test(part.toLowerCase()))) continue;
      const id = Number.parseInt(attribute(attributes, "sheetId") ?? "", 10);
      if (!(id >= 1) || seenIds.has(id)) continue;
      seenIds.add(id);
      sheets.push({ part, relationship });
    }
    return {
      zip,
      worksheetParts: sheets.map(({ part }) => parts.entry(part)?.name ?? part),
      hasWorkbookPart: true,
      vba,
      pivot,
      kind: "xlsx",
      excelJsPlan: await excelJsPlan(parts, rootRels, workbook.part, workbookRels, sheets),
      omitted: await omittedParts(parts),
    };
  } catch {
    return undefined;
  }
}

function escapeAttribute(value: string): string {
  return value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;");
}

/** A `.rels` part moved from `from` to `to`, its targets pointing at the parts' names in `names`. */
function rewriteTargets(xml: string, from: string, to: string, parts: PartIndex, names: ReadonlyMap<string, string>): string {
  const oldSource = sourceOfRels(from);
  const newSource = sourceOfRels(to);
  if (oldSource === undefined || newSource === undefined) return xml;
  return xml.replace(RELATIONSHIP_ELEMENT, (element: string, attributes: string) => {
    const target = attribute(attributes, "Target");
    if (target === undefined || (attribute(attributes, "TargetMode") ?? "").toLowerCase() === "external") return element;
    const part = parts.find(resolveTarget(oldSource, target));
    const name = part === undefined ? undefined : names.get(part);
    if (name === undefined) return element;
    const value = escapeAttribute(relativeTarget(newSource, name));
    return element.replace(/(\sTarget\s*=\s*)(?:"[^"]*"|'[^']*')/, (_match: string, prefix: string) => `${prefix}"${value}"`);
  });
}

/**
 * The bytes ExcelJS should parse for the package `index` was opened from: a
 * private copy of `bytes` when ExcelJS reads it as it is, else a copy with
 * the part names of `index.excelJsPlan` and every relationship target
 * rewritten to match. A renamed part wins over another part of that name.
 * Never mutates `bytes`.
 */
export async function excelJsBytes(index: PackageIndex, bytes: Uint8Array): Promise<Uint8Array> {
  const plan = index.excelJsPlan;
  if (plan === undefined) return bytes.slice();
  const parts = new PartIndex(index.zip);
  const names = new Map(parts.names().map((name) => [name, plan.renames.get(name) ?? name]));
  const order = [...names].sort(([a], [b]) => Number(plan.renames.has(b)) - Number(plan.renames.has(a)));
  const out = new JSZip();
  const taken = new Set<string>();
  for (const [from, to] of order) {
    const file = parts.entry(from);
    if (file === null || taken.has(to.toLowerCase())) continue;
    taken.add(to.toLowerCase());
    if (/\.rels$/i.test(from)) out.file(to, rewriteTargets(await readPartText(file, compressedSizeOf(file)), from, to, parts, names));
    else out.file(to, await readPartBytes(file, compressedSizeOf(file)));
  }
  // ExcelJS inflates every part anyway, so the copy is stored uncompressed.
  return out.generateAsync({ type: "uint8array", compression: "STORE" });
}

/** `excelJsBytes` for bytes whose package is not open yet (the exporter re-reads the original). */
export async function excelJsBytesOf(bytes: Uint8Array): Promise<Uint8Array> {
  const index = await openPackage(bytes.slice());
  return index === undefined ? bytes.slice() : excelJsBytes(index, bytes);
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
  for (const [, , ref] of xml.slice(end).matchAll(MERGE_ELEMENT)) {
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
    rows.push(Number(address[3]));
    cols.push(columnNumber(address[2]));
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
      total += countSheetCells(await readPartText(file, compressedSizeOf(file)));
      if (total > stopAbove) return total;
    }
  } catch {
    return undefined;
  }
  return total;
}
