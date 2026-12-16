/**
 * Links to other workbooks (`xl/externalLinks/externalLinkN.xml`) survive an export.
 *
 * ExcelJS 4.4 drops the external link parts and the workbook's `<externalReferences>` list when it
 * writes a package, but keeps every formula and defined name that points through them (`[1]Rates!B2`).
 * Such a copy points at links it no longer has. The exporter reads the links from the source package
 * here and puts them back into the written one: the same parts, their relationships and content types,
 * and the `<externalReferences>` list in the same order, so `[1]` still names the same workbook.
 *
 * Pure text processing over the package's XML. The cached values a link part holds are kept as they are.
 * The relationship type and the namespace of the `r:id` attributes are copied from the source package
 * rather than spelled out here, so a package keeps whichever OOXML flavor it was saved in.
 */
import type JSZip from "jszip";

const EXTERNAL_LINK_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml";

/** One link to another workbook, as stored in the source package. */
export interface ExternalLink {
  /** Package path such as `xl/externalLinks/externalLink1.xml`. */
  readonly part: string;
  readonly xml: string;
  /** The part's own relationships (the linked file's path), when it has any. */
  readonly rels?: string;
  readonly contentType: string;
  /** `Type` of the workbook relationship that points at the part, as the source package has it. */
  readonly relationshipType: string;
  /** Namespace the source binds to the prefix of `<externalReference r:id>`, the relationships namespace. */
  readonly relationshipsNamespace: string;
}

function relsPathOf(part: string): string {
  const slash = part.lastIndexOf("/");
  return `${part.slice(0, slash)}/_rels/${part.slice(slash + 1)}.rels`;
}

/** A relationship target resolved against `xl/`, as a package path without a leading slash. */
function resolveTarget(target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  const parts = ["xl"];
  for (const segment of target.split("/")) {
    if (segment === "..") parts.pop();
    else if (segment !== "." && segment !== "") parts.push(segment);
  }
  return parts.join("/");
}

function attribute(tag: string, name: string): string | undefined {
  return new RegExp(`\\s${name}\\s*=\\s*(["'])(.*?)\\1`).exec(tag)?.[2];
}

async function text(zip: JSZip, name: string): Promise<string | undefined> {
  return zip.file(name)?.async("string");
}

/** The source package's links to other workbooks, in `<externalReferences>` order (`[1]` first). */
export async function readExternalLinks(zip: JSZip): Promise<ExternalLink[]> {
  const workbook = await text(zip, "xl/workbook.xml");
  const list = workbook === undefined ? undefined : /<(?:\w+:)?externalReferences\b[^>]*>([\s\S]*?)<\/(?:\w+:)?externalReferences>/.exec(workbook)?.[1];
  if (workbook === undefined || list === undefined) return [];
  const references = [...list.matchAll(/<(?:\w+:)?externalReference\b[^>]*>/g)].map((match) => /\s(?:(\w+):)?id\s*=\s*(["'])(.*?)\2/.exec(match[0]));
  // The prefix on `r:id` and the namespace the workbook binds to it (on the root or on the list).
  const prefix = references[0]?.[1];
  const namespace = prefix === undefined ? undefined : attribute(workbook, `xmlns:${prefix}`);
  if (namespace === undefined) return [];

  const rels = (await text(zip, "xl/_rels/workbook.xml.rels")) ?? "";
  const targets = new Map<string, { readonly part: string; readonly type: string }>();
  for (const match of rels.matchAll(/<(?:\w+:)?Relationship\b[^>]*>/g)) {
    const id = attribute(match[0], "Id");
    const target = attribute(match[0], "Target");
    const type = attribute(match[0], "Type");
    if (id !== undefined && target !== undefined && type !== undefined && attribute(match[0], "TargetMode") !== "External") targets.set(id, { part: resolveTarget(target), type });
  }

  const types = (await text(zip, "[Content_Types].xml")) ?? "";
  const links: ExternalLink[] = [];
  for (const reference of references) {
    const id = reference?.[3];
    const target = id === undefined ? undefined : targets.get(id);
    const xml = target === undefined ? undefined : await text(zip, target.part);
    // A list this package cannot resolve is left alone: putting back only some links would renumber the rest.
    if (target === undefined || xml === undefined) return [];
    const { part, type } = target;
    const override = [...types.matchAll(/<(?:\w+:)?Override\b[^>]*>/g)].find((match) => attribute(match[0], "PartName")?.toLowerCase() === `/${part}`.toLowerCase());
    const partRels = await text(zip, relsPathOf(part));
    links.push({
      part,
      xml,
      ...(partRels === undefined ? {} : { rels: partRels }),
      contentType: (override && attribute(override[0], "ContentType")) ?? EXTERNAL_LINK_TYPE,
      relationshipType: type,
      relationshipsNamespace: namespace,
    });
  }
  return links;
}

function escapeAttribute(value: string): string {
  return value.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");
}

/**
 * Puts `links` back into a package written without them: the parts, the workbook relationships,
 * the content types, and `<externalReferences>` right after `</sheets>`. Leaves a package that
 * already lists external references, or one whose workbook part it cannot read, unchanged.
 */
export async function restoreExternalLinks(zip: JSZip, links: readonly ExternalLink[]): Promise<void> {
  if (links.length === 0) return;
  const workbook = await text(zip, "xl/workbook.xml");
  const rels = await text(zip, "xl/_rels/workbook.xml.rels");
  const types = await text(zip, "[Content_Types].xml");
  if (workbook === undefined || rels === undefined || types === undefined) return;
  if (/<(?:\w+:)?externalReferences\b/.test(workbook) || !workbook.includes("</sheets>")) return;
  if (links.some((link) => zip.file(link.part) !== null)) return;

  const used = new Set([...rels.matchAll(/\sId\s*=\s*(["'])(.*?)\1/g)].map((match) => match[2]));
  const ids: string[] = [];
  let next = 1;
  for (let i = 0; i < links.length; i++) {
    while (used.has(`rIdXl${next}`)) next++;
    ids.push(`rIdXl${next}`);
    used.add(`rIdXl${next}`);
  }

  const relationships = links
    .map((link, i) => `<Relationship Id="${ids[i]}" Type="${escapeAttribute(link.relationshipType)}" Target="${escapeAttribute(link.part.replace(/^xl\//, ""))}"/>`)
    .join("");
  const overrides = links
    .filter((link) => !types.toLowerCase().includes(`partname="/${link.part.toLowerCase()}"`))
    .map((link) => `<Override PartName="/${escapeAttribute(link.part)}" ContentType="${escapeAttribute(link.contentType)}"/>`)
    .join("");
  // The `r` prefix is declared on the list itself unless the workbook root already binds it to the same namespace.
  const namespace = links[0].relationshipsNamespace;
  const root = workbook.slice(workbook.indexOf("<workbook"), workbook.indexOf(">", workbook.indexOf("<workbook")) + 1);
  const bindsR = attribute(root, "xmlns:r") === namespace;
  const references = `<externalReferences${bindsR ? "" : ` xmlns:r="${escapeAttribute(namespace)}"`}>${ids.map((id) => `<externalReference r:id="${id}"/>`).join("")}</externalReferences>`;

  zip.file("xl/workbook.xml", workbook.replace("</sheets>", `</sheets>${references}`));
  zip.file("xl/_rels/workbook.xml.rels", rels.replace(/<\/(\w+:)?Relationships>\s*$/, (close) => `${relationships}${close}`));
  zip.file("[Content_Types].xml", types.replace(/<\/(\w+:)?Types>\s*$/, (close) => `${overrides}${close}`));
  // No folder entries: Excel's own packages list files only.
  for (const link of links) {
    zip.file(link.part, link.xml, { createFolders: false });
    if (link.rels !== undefined) zip.file(relsPathOf(link.part), link.rels, { createFolders: false });
  }
}
