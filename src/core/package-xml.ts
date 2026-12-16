/**
 * Small readers over the XML of an `.xlsx` package, for checks that need what ExcelJS does not load: elements by
 * local name, text with its entities decoded, and the workbook's defined names as stored.
 *
 * Pure text processing: no DOM, no I/O.
 */
import type JSZip from "jszip";
import { attribute, findWorkbook, PartIndex, relationships } from "./workbook-census";

const NAMED_ENTITIES: Readonly<Record<string, string>> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };

/** `text` with XML character references and the five predefined entities decoded. */
export function decodeXml(text: string): string {
  if (!text.includes("&")) return text;
  return text.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(\w+));/gi, (whole, hex: string | undefined, decimal: string | undefined, name: string | undefined) => {
    if (name !== undefined) return NAMED_ENTITIES[name] ?? whole;
    const code = hex !== undefined ? Number.parseInt(hex, 16) : Number(decimal);
    return code <= 0x10ffff ? String.fromCodePoint(code) : whole;
  });
}

export interface XmlElement {
  /** The text between the tag name and the tag's end. */
  readonly attributes: string;
  /** Everything inside the element; "" when it is empty or self-closed. */
  readonly body: string;
}

/** Every element called `name`, with or without a namespace prefix, in document order. An element never nests in one of its own name here. */
export function* eachElement(xml: string, name: string): Generator<XmlElement> {
  const pattern = new RegExp(`<((?:\\w+:)?${name})(?=[\\s/>])([^>]*?)(?:/>|>([\\s\\S]*?)</\\1\\s*>)`, "g");
  for (const match of xml.matchAll(pattern)) yield { attributes: match[2], body: match[3] ?? "" };
}

export function elements(xml: string, name: string): XmlElement[] {
  return [...eachElement(xml, name)];
}

/** The decoded text of every element called `name`. */
export function elementTexts(xml: string, name: string): string[] {
  return elements(xml, name).map((element) => decodeXml(element.body));
}

/** A decoded attribute value. */
export function decodedAttribute(attributes: string, name: string): string | undefined {
  const value = attribute(attributes, name);
  return value === undefined ? undefined : decodeXml(value);
}

/** An XML boolean attribute ("1" or "true"). */
export function isSet(attributes: string, name: string): boolean {
  const value = attribute(attributes, name);
  return value === "1" || value === "true";
}

/** A worksheet, chart sheet, or other sheet of the workbook part, in tab order. */
export interface SheetEntry {
  readonly name: string;
  /** The `r:id` of its relationship, under whichever prefix the file uses. */
  readonly relationshipId: string | undefined;
  /** Hidden or very hidden. */
  readonly hidden: boolean;
}

export function readSheetEntries(workbookXml: string): SheetEntry[] {
  return elements(workbookXml, "sheet").map(({ attributes }) => ({
    name: decodedAttribute(attributes, "name") ?? "",
    relationshipId: attribute(attributes, "r:id") ?? /\s\w+:id\s*=\s*["']([^"']*)["']/.exec(attributes)?.[1],
    hidden: /^(?:hidden|veryHidden)$/.test(attribute(attributes, "state") ?? ""),
  }));
}

/** A defined name as the workbook stores it: a range, a constant, or a formula, without a leading "=". */
export interface DefinedName {
  readonly name: string;
  readonly text: string;
  /** Hidden names do not show in Excel's Name Manager. */
  readonly hidden: boolean;
  /** The sheet the name is local to; absent for a name of the whole workbook. */
  readonly sheet?: string;
}

export function readDefinedNames(workbookXml: string): DefinedName[] {
  const sheets = readSheetEntries(workbookXml);
  return elements(workbookXml, "definedName").map(({ attributes, body }) => {
    const local = attribute(attributes, "localSheetId");
    const sheet = local === undefined ? undefined : sheets[Number(local)]?.name;
    return {
      name: decodedAttribute(attributes, "name") ?? "",
      text: decodeXml(body).trim().replace(/^=/, ""),
      hidden: isSet(attributes, "hidden"),
      ...(sheet === undefined ? {} : { sheet }),
    };
  });
}

/** The defined names of the package's workbook part; none when it has no workbook part. */
export async function definedNamesOf(zip: JSZip): Promise<DefinedName[]> {
  const parts = new PartIndex(zip);
  const workbook = await findWorkbook(parts, relationships((await parts.text("_rels/.rels")) ?? ""));
  return workbook === undefined ? [] : readDefinedNames(workbook.xml);
}
