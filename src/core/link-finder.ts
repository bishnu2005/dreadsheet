/**
 * Phantom links: every link from a workbook to another workbook, and every place that uses it.
 *
 * Excel asks to "update links" for files whose links nobody can find, because a link can hide where Find does not
 * look: a hidden defined name, a chart series, a drop-down list, a conditional format. This reads all of them from
 * the package itself, so it also sees what ExcelJS drops:
 *
 * - cell formulas, with the copies of a shared formula (which the file stores without text) and array formulas
 * - defined names, hidden ones included
 * - charts: series, categories, titles, and a chart's own link to a source file
 * - data validation and conditional formatting, in the classic elements and in the x14 extension
 * - "other": sparklines, pivot tables fed by another file, shapes and controls linked to a cell or a macro, and
 *   table column formulas
 *
 * A link with no place is listed too: that is the one Excel keeps asking about. Hyperlinks are not links in this
 * sense (Excel never updates them), and a reference built as text (`INDIRECT("[Book.xlsx]...")`) is not found.
 *
 * Pure and read-only: package bytes in, a report out. Nothing is opened, followed, or changed.
 */
import JSZip from "jszip";
import type { CellKey } from "./contracts";
import { decodedAttribute, decodeXml, eachElement, elements, elementTexts, readDefinedNames, readSheetEntries } from "./package-xml";
import { relativeFormula, translateFormula } from "./patch-family";
import { attribute, findWorkbook, isType, PartIndex, type Relationship, relationships, relsPartOf, resolveTarget } from "./workbook-census";

export type LinkPlaceKind = "formula" | "definedName" | "chart" | "dataValidation" | "conditionalFormat" | "other";

/** One place that uses a link. */
export interface LinkPlace {
  readonly kind: LinkPlaceKind;
  /** Where it is, as the analyst finds it: `Summary!C2:C40`, a name, or `Chart "Revenue" on Dashboard`. */
  readonly where: string;
  /** The formula, or the part of the workbook that points at the other file. */
  readonly text: string;
  /** Cells it stands for: copies of one formula in a column are one place. */
  readonly cells: number;
  /** The first cell, for "show in the grid". */
  readonly cell?: CellKey;
  /** A hidden name, or a place on a hidden sheet. */
  readonly hidden?: boolean;
}

/** One link to another file. */
export interface LinkedFile {
  /** The file name alone, such as `FX Rates 2024.xlsx`. */
  readonly fileName: string;
  /** The path as the workbook stores it. */
  readonly target: string;
  readonly kind: "workbook" | "dde" | "ole";
  /** Excel lists it under Data, Edit Links. `false` for a chart's own source file, or a reference to a file the workbook does not list. */
  readonly listed: boolean;
  readonly places: readonly LinkPlace[];
}

export interface LinkReport {
  readonly links: readonly LinkedFile[];
  /** Places over all links; a place that uses two files counts for both. */
  readonly placeCount: number;
}

// ---------------------------------------------------------------------------
// References to other workbooks in one formula
// ---------------------------------------------------------------------------

/** A character that ends an unquoted sheet name. */
const NAME_END = String.raw`\s!'"()\[\]{},;:=+\-*/^&<>`;
/** What follows `[1]` in an unquoted reference: an optional sheet (or 3D sheet range), then "!". */
const UNQUOTED_SHEET = new RegExp(String.raw`[^${NAME_END}]*(?::[^${NAME_END}]+)?!`, "y");
/** The cell, range, or name after the "!" (shown to the analyst; quoted for a DDE item). */
const TAIL = /'(?:[^']|'')*'|[$\p{L}\p{N}_.:\\#?]*/uy;

/** One reference to another workbook inside a formula. */
export interface ExternalReference {
  /** What stands in the brackets: "1" for the first listed link, or a file name. */
  readonly book: string;
  /** The reference as written, such as `[1]Rates!$B$2`. */
  readonly text: string;
}

function quotedEnd(text: string, start: number): number {
  const quote = text[start];
  for (let i = start + 1; i < text.length; i++) {
    if (text[i] !== quote) continue;
    if (text[i + 1] !== quote) return i + 1;
    i++;
  }
  return text.length;
}

/** Every reference to another workbook in `formula` (no leading "="), in order. Text in "..." is never a reference. */
export function externalReferences(formula: string): ExternalReference[] {
  const found: ExternalReference[] = [];
  const tailEnd = (bang: number): number => {
    TAIL.lastIndex = bang + 1;
    return TAIL.test(formula) ? TAIL.lastIndex : bang + 1;
  };
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"') {
      i = quotedEnd(formula, i);
    } else if (ch === "'") {
      const end = quotedEnd(formula, i);
      if (formula[end] !== "!") {
        i = end;
        continue;
      }
      const name = formula.slice(i + 1, end - 1).replace(/''/g, "'");
      // `'C:\Plans\[Budget.xlsx]Sheet 1'!A1`, `'[1]Sheet 1'!A1`, or `'C:\Plans\Budget.xlsx'!Total` (a name of that file).
      const bracketed = /^(.*)\[([^[\]]+)\]/.exec(name);
      const book = bracketed !== null ? `${bracketed[1]}${bracketed[2]}` : /[\\/]|\.xl\w{1,3}$/i.test(name) ? name : undefined;
      const stop = tailEnd(end);
      if (book !== undefined) found.push({ book, text: formula.slice(i, stop) });
      i = stop;
    } else if (ch === "[") {
      const close = formula.indexOf("]", i);
      if (close < 0) break;
      UNQUOTED_SHEET.lastIndex = close + 1;
      const opensReference = i === 0 || !/[\p{L}\p{N}_.\]]/u.test(formula[i - 1]);
      if (opensReference && UNQUOTED_SHEET.test(formula)) {
        const stop = tailEnd(UNQUOTED_SHEET.lastIndex - 1);
        found.push({ book: formula.slice(i + 1, close), text: formula.slice(i, stop) });
        i = stop;
      } else {
        i++;
      }
    } else {
      i++;
    }
  }
  // `[0]` is this workbook.
  return found.filter((reference) => reference.book !== "0");
}

// ---------------------------------------------------------------------------
// The links themselves
// ---------------------------------------------------------------------------

interface MutableLink {
  readonly fileName: string;
  readonly target: string;
  readonly kind: LinkedFile["kind"];
  readonly listed: boolean;
  readonly places: MutablePlace[];
}

interface MutablePlace {
  readonly kind: LinkPlaceKind;
  where: string;
  readonly text: string;
  cells: number;
  readonly cell?: CellKey;
  readonly hidden?: boolean;
}

/** A stored target as the analyst knows it: percent-encoding decoded, without `file:///`. */
function readableTarget(target: string): string {
  let decoded = target;
  try {
    decoded = decodeURIComponent(target);
  } catch {
    // A literal "%" in a file name: keep the text as stored.
  }
  return decoded.replace(/^file:\/{2,3}/i, "");
}

function fileNameOf(target: string): string {
  return target.split(/[\\/]/).pop() ?? target;
}

/** The links of one workbook, with lookups by `[N]` and by file name. */
class LinkTable {
  readonly links: MutableLink[] = [];
  /** Chart parts already read: a chart is read once, with the first sheet that shows it. */
  readonly chartsRead = new Set<string>();
  /** Position in `<externalReferences>` (0-based) -> link. */
  private readonly listed: MutableLink[] = [];

  add(target: string, kind: LinkedFile["kind"], listed: boolean, fileName: string = fileNameOf(target)): MutableLink {
    const link: MutableLink = { fileName, target, kind, listed, places: [] };
    this.links.push(link);
    if (listed) this.listed.push(link);
    return link;
  }

  /** The link a file name or path names, added when the workbook lists none. */
  byFile(target: string): MutableLink {
    const wanted = fileNameOf(target).toLowerCase();
    return this.links.find((link) => link.fileName.toLowerCase() === wanted) ?? this.add(target, "workbook", false);
  }

  byBook(book: string): MutableLink {
    if (!/^\d+$/.test(book)) return this.byFile(readableTarget(book));
    const name = `[${book}]`;
    return (
      this.listed[Number(book) - 1] ??
      this.links.find((link) => link.fileName === name) ??
      this.add(`${name} (the workbook does not say which file this is)`, "workbook", false, name)
    );
  }

  /** Every distinct link `formula` uses. */
  usedBy(formula: string): MutableLink[] {
    if (!formula.includes("[") && !/\.xl\w{1,3}'!/i.test(formula)) return [];
    return [...new Set(externalReferences(formula).map((reference) => this.byBook(reference.book)))];
  }
}

// ---------------------------------------------------------------------------
// Reading the package
// ---------------------------------------------------------------------------

const ADDRESS = /^\$?([A-Z]{1,3})\$?(\d+)$/;

interface Position {
  readonly row: number;
  readonly col: number;
}

function positionOf(address: string): Position | undefined {
  const match = ADDRESS.exec(address.toUpperCase());
  if (match === null) return undefined;
  let col = 0;
  for (const letter of match[1]) col = col * 26 + (letter.charCodeAt(0) - 64);
  return { row: Number(match[2]), col };
}

/** The first cell of a `sqref` such as `B2:B10 D4`. */
function firstCell(sqref: string): string | undefined {
  const address = /^[^\s:]+/.exec(sqref.trim())?.[0].replace(/\$/g, "").toUpperCase();
  return address !== undefined && ADDRESS.test(address) ? address : undefined;
}

/** A part of the package, with its relationships resolved to part names. */
class PackageReader {
  constructor(readonly parts: PartIndex) {}

  async relationshipsOf(part: string): Promise<Relationship[]> {
    return relationships((await this.parts.text(relsPartOf(part))) ?? "");
  }

  /** The parts `part` points at through relationships whose type ends with one of `types`. */
  async linked(part: string, types: readonly string[]): Promise<string[]> {
    const found: string[] = [];
    for (const relationship of await this.relationshipsOf(part)) {
      if (!types.some((type) => isType(relationship, type))) continue;
      const target = this.parts.find(resolveTarget(part, relationship.target));
      if (target !== undefined) found.push(target);
    }
    return found;
  }

  /** Files outside the package that `part` points at through a relationship whose type contains `type`. */
  async outside(part: string, type: RegExp): Promise<string[]> {
    return (await this.relationshipsOf(part)).filter((relationship) => relationship.external && type.test(relationship.type)).map((relationship) => decodeXml(relationship.target));
  }
}

async function readLinkParts(reader: PackageReader, workbookPart: string, workbookXml: string, table: LinkTable): Promise<void> {
  const byId = new Map((await reader.relationshipsOf(workbookPart)).map((relationship) => [relationship.id, relationship]));
  const listedParts = new Set<string>();
  const read = async (part: string | undefined, listed: boolean): Promise<void> => {
    const xml = part === undefined ? undefined : await reader.parts.text(part);
    const dde = xml === undefined ? undefined : elements(xml, "ddeLink")[0];
    if (part === undefined || xml === undefined) {
      if (listed) table.add("The workbook lists this link but does not hold it", "workbook", true, "Missing link");
      return;
    }
    if (dde !== undefined) {
      const target = `${decodedAttribute(dde.attributes, "ddeService") ?? ""}|${decodedAttribute(dde.attributes, "ddeTopic") ?? ""}`;
      table.add(target, "dde", listed, target);
      return;
    }
    const target = readableTarget((await reader.outside(part, /./))[0] ?? "");
    const kind = elements(xml, "oleLink").length > 0 ? "ole" : "workbook";
    if (target === "") table.add("The link does not say which file it points at", kind, listed, "Unnamed file");
    else table.add(target, kind, listed);
  };
  for (const { attributes } of elements(workbookXml, "externalReference")) {
    const id = attribute(attributes, "r:id") ?? /\s\w+:id\s*=\s*["']([^"']*)["']/.exec(attributes)?.[1];
    const relationship = id === undefined ? undefined : byId.get(id);
    const part = relationship === undefined ? undefined : reader.parts.find(resolveTarget(workbookPart, relationship.target));
    if (part !== undefined) listedParts.add(part);
    await read(part, true);
  }
  // A link part the workbook no longer lists is a leftover, and still names another file.
  for (const part of reader.parts.names()) {
    if (/(?:^|\/)externallinks\/[^/]+\.xml$/i.test(part) && !listedParts.has(part)) await read(part, false);
  }
}

/** The last place recorded for a formula column, which the next row may extend. */
interface FormulaRun {
  readonly place: MutablePlace;
  readonly relative: string;
  readonly from: string;
  lastRow: number;
}

function readFormulas(xml: string, sheet: string, hidden: boolean, table: LinkTable): void {
  /** Shared formulas with a link, by `si`: the cell that holds the text. */
  const shared = new Map<string, { readonly text: string; readonly at: Position }>();
  const runs = new Map<string, FormulaRun>();
  for (const cell of eachElement(xml, "c")) {
    if (!cell.body.includes("<")) continue;
    const formula = elements(cell.body, "f")[0];
    const address = attribute(cell.attributes, "r")?.toUpperCase();
    const at = address === undefined ? undefined : positionOf(address);
    if (formula === undefined || address === undefined || at === undefined) continue;
    const si = attribute(formula.attributes, "t") === "shared" ? attribute(formula.attributes, "si") : undefined;
    let text = decodeXml(formula.body).trim();
    if (text === "" && si !== undefined) {
      const master = shared.get(si);
      if (master === undefined) continue;
      text = translateFormula(master.text, at.row - master.at.row, at.col - master.at.col) ?? master.text;
    }
    const used = table.usedBy(text);
    if (used.length === 0) continue;
    if (si !== undefined && !shared.has(si)) shared.set(si, { text, at });
    const array = attribute(formula.attributes, "t") === "array" ? attribute(formula.attributes, "ref") : undefined;
    const relative = relativeFormula(text, at.row, at.col);
    for (const link of used) {
      const runKey = `${table.links.indexOf(link)}:${at.col}`;
      const run = runs.get(runKey);
      if (array === undefined && run !== undefined && run.relative === relative && run.lastRow === at.row - 1) {
        run.lastRow = at.row;
        run.place.cells++;
        run.place.where = `${sheet}!${run.from}:${address}`;
        continue;
      }
      const place: MutablePlace = {
        kind: "formula",
        where: `${sheet}!${array ?? address}`,
        text,
        cells: 1,
        cell: `${sheet}!${address}`,
        ...(hidden ? { hidden } : {}),
      };
      link.places.push(place);
      if (array === undefined) runs.set(runKey, { place, relative, from: address, lastRow: at.row });
    }
  }
}

function note(table: LinkTable, formula: string, place: Omit<MutablePlace, "cells" | "text">): void {
  for (const link of table.usedBy(formula)) {
    const repeat = link.places.some((other) => other.kind === place.kind && other.where === place.where && other.text === formula);
    if (!repeat) link.places.push({ ...place, text: formula, cells: 1 });
  }
}

/** Drop-down lists, conditional formats, and sparklines of one worksheet. */
function readSheetRules(xml: string, sheet: string, hidden: boolean, table: LinkTable): void {
  const add = (kind: LinkPlaceKind, label: string, sqref: string, formulas: readonly string[]): void => {
    const first = firstCell(sqref);
    for (const formula of formulas) {
      note(table, formula, {
        kind,
        where: `${label}${sheet}!${sqref.trim()}`,
        ...(first === undefined ? {} : { cell: `${sheet}!${first}` as CellKey }),
        ...(hidden ? { hidden } : {}),
      });
    }
  };
  // The x14 form keeps its range in <xm:sqref> and its formulas in <xm:f>; the classic one in `sqref` and <formulaN>.
  const rangeOf = (attributes: string, body: string): string => decodedAttribute(attributes, "sqref") ?? elementTexts(body, "sqref")[0] ?? "";
  for (const { attributes, body } of elements(xml, "dataValidation")) {
    const formulas = [...elements(body, "formula1"), ...elements(body, "formula2")].map((formula) => elementTexts(formula.body, "f")[0] ?? decodeXml(formula.body));
    add("dataValidation", "", rangeOf(attributes, body), formulas);
  }
  for (const { attributes, body } of elements(xml, "conditionalFormatting")) {
    const scales = elements(body, "cfvo").flatMap((scale) => decodedAttribute(scale.attributes, "val") ?? []);
    add("conditionalFormat", "", rangeOf(attributes, body), [...elementTexts(body, "formula"), ...elementTexts(body, "f"), ...scales]);
  }
  for (const { body } of elements(xml, "sparkline")) add("other", "Sparkline in ", rangeOf("", body), elementTexts(body, "f"));
}

/** Formulas in the parts a sheet's drawings, tables, and controls are stored in. */
const LINKED_ATTRIBUTES = ["textlink", "macro", "fmlaLink", "fmlaRange", "fmlaMacro", "fmlaTxbx"] as const;
const LINKED_ELEMENTS = ["calculatedColumnFormula", "totalsRowFormula", "FmlaMacro", "FmlaLink", "FmlaRange", "FmlaPict"] as const;

function linkedFormulas(xml: string): string[] {
  const formulas = LINKED_ELEMENTS.flatMap((name) => elementTexts(xml, name));
  for (const name of LINKED_ATTRIBUTES) {
    for (const match of xml.matchAll(new RegExp(`\\s${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`, "g"))) formulas.push(decodeXml(match[1] ?? match[2]));
  }
  return formulas;
}

async function readSheet(reader: PackageReader, part: string, sheet: string, hidden: boolean, table: LinkTable): Promise<void> {
  const xml = (await reader.parts.text(part)) ?? "";
  // Every reference to another workbook has a bracket or a quoted path in it.
  if (xml.includes("[") || /\.xl\w{1,3}(?:'|&apos;|&#39;)!/i.test(xml)) {
    readFormulas(xml, sheet, hidden, table);
    readSheetRules(xml, sheet, hidden, table);
  }
  const flag = hidden ? { hidden } : {};
  for (const drawing of await reader.linked(part, ["/drawing", "/vmlDrawing"])) {
    for (const formula of linkedFormulas((await reader.parts.text(drawing)) ?? "")) note(table, formula, { kind: "other", where: `Shape on ${sheet}`, ...flag });
    for (const chart of await reader.linked(drawing, ["/chart", "/chartEx"])) await readChart(reader, chart, ` on ${sheet}`, hidden, table);
  }
  for (const other of await reader.linked(part, ["/table", "/ctrlProp"])) {
    const label = /tables\//i.test(other) ? "Table column on" : "Control on";
    for (const formula of linkedFormulas((await reader.parts.text(other)) ?? "")) note(table, formula, { kind: "other", where: `${label} ${sheet}`, ...flag });
  }
}

async function readChart(reader: PackageReader, part: string, on: string, hidden: boolean, table: LinkTable): Promise<void> {
  if (table.chartsRead.has(part)) return;
  table.chartsRead.add(part);
  const xml = (await reader.parts.text(part)) ?? "";
  // The chart's own title comes before its plot area; the titles after it belong to the axes.
  const title = elements(xml.split(/<(?:\w+:)?plotArea\b/)[0], "title")
    .slice(0, 1)
    .map((element) => elementTexts(element.body, "t").join("").trim())[0];
  const name = `Chart${title === undefined || title === "" ? "" : ` “${title}”`}${on === "" ? ` (${part.split("/").pop() ?? part})` : on}`;
  const place = { kind: "chart", where: name, ...(hidden ? { hidden } : {}) } as const;
  for (const formula of elementTexts(xml, "f")) note(table, formula, place);
  // A chart copied from another workbook keeps its own link to that file.
  for (const target of await reader.outside(part, /./)) {
    const readable = readableTarget(target);
    table.byFile(readable).places.push({ ...place, text: `Source file: ${readable}`, cells: 1 });
  }
}

/**
 * Every link to another workbook in an `.xlsx` package, with every place that uses it. Links come in the order the
 * workbook lists them (`[1]` first), then files named without being listed. Rejects when the bytes are not a zip.
 */
export async function findExternalLinks(bytes: Uint8Array): Promise<LinkReport> {
  const reader = new PackageReader(new PartIndex(await JSZip.loadAsync(bytes)));
  const workbook = await findWorkbook(reader.parts, relationships((await reader.parts.text("_rels/.rels")) ?? ""));
  if (workbook === undefined) return { links: [], placeCount: 0 };
  const table = new LinkTable();
  await readLinkParts(reader, workbook.part, workbook.xml, table);

  const byId = new Map((await reader.relationshipsOf(workbook.part)).map((relationship) => [relationship.id, relationship]));
  for (const { name, relationshipId, hidden } of readSheetEntries(workbook.xml)) {
    const relationship = relationshipId === undefined ? undefined : byId.get(relationshipId);
    const part = relationship === undefined || relationship.external ? undefined : reader.parts.find(resolveTarget(workbook.part, relationship.target));
    if (part !== undefined) await readSheet(reader, part, name, hidden, table);
  }
  for (const { name, text, hidden, sheet } of readDefinedNames(workbook.xml)) {
    note(table, text, { kind: "definedName", where: sheet === undefined ? name : `${name} (on ${sheet})`, ...(hidden ? { hidden } : {}) });
  }
  // Charts no sheet reaches, and pivot tables fed by another file.
  for (const part of reader.parts.names()) {
    if (/(?:^|\/)charts\/chart(?:ex)?\d*\.xml$/i.test(part)) await readChart(reader, part, "", false, table);
    if (!/(?:^|\/)pivotcache\/pivotcachedefinition\d*\.xml$/i.test(part)) continue;
    for (const target of await reader.outside(part, /externalLinkPath/i)) {
      const readable = readableTarget(target);
      table.byFile(readable).places.push({ kind: "other", where: "Pivot table source", text: readable, cells: 1 });
    }
  }
  return {
    links: table.links.map((link) => ({ ...link, places: [...link.places] })),
    placeCount: table.links.reduce((sum, link) => sum + link.places.length, 0),
  };
}
