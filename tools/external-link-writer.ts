/**
 * Adds links to other workbooks to an `.xlsx` package written by ExcelJS (which cannot write them):
 * one `xl/externalLinks/externalLinkN.xml` part per link with the linked file's path and cached
 * values, the `<externalReferences>` list, and defined names that point through the links.
 * Used by tools/generate-demo-workbook.ts and the export tests.
 */
import JSZip from "jszip";

export interface LinkedCell {
  /** Address in the linked sheet, such as "B2". */
  readonly address: string;
  readonly value: number;
}

export interface LinkSpec {
  /** File name of the linked workbook as Excel stores it, such as "FX Rates 2024.xlsx". */
  readonly file: string;
  readonly sheet: string;
  /** The values Excel cached from the linked workbook. */
  readonly cells: readonly LinkedCell[];
}

export interface LinkedName {
  readonly name: string;
  /** Formula text without `=`, using `[n]` for the nth link, such as "[1]Rates!$B$2". */
  readonly formula: string;
}

/** A zip entry date that never changes, so the same input gives the same bytes. */
export const FIXED_DATE = new Date(Date.UTC(2026, 0, 1));

function escapeXml(text: string): string {
  return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

function rowOf(address: string): number {
  return Number(/\d+$/.exec(address)?.[0] ?? "1");
}

function linkXml(link: LinkSpec): string {
  const rows = new Map<number, LinkedCell[]>();
  for (const cell of link.cells) rows.set(rowOf(cell.address), [...(rows.get(rowOf(cell.address)) ?? []), cell]);
  const sheetData = [...rows.entries()]
    .sort(([a], [b]) => a - b)
    .map(([row, cells]) => `<row r="${row}">${cells.map((cell) => `<cell r="${cell.address}"><v>${cell.value}</v></cell>`).join("")}</row>`)
    .join("");
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    `<externalBook r:id="rId1"><sheetNames><sheetName val="${escapeXml(link.sheet)}"/></sheetNames>` +
    `<sheetDataSet><sheetData sheetId="0">${sheetData}</sheetData></sheetDataSet></externalBook></externalLink>`
  );
}

function linkRels(link: LinkSpec): string {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="${escapeXml(encodeURI(link.file))}" TargetMode="External"/>` +
    "</Relationships>"
  );
}

/** `written` with `links` and `names` added; every entry dated FIXED_DATE. */
export async function withExternalLinks(written: Uint8Array, links: readonly LinkSpec[], names: readonly LinkedName[]): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(written);
  const read = async (name: string): Promise<string> => {
    const file = zip.file(name);
    if (file === null) throw new Error(`${name} is missing from the written package`);
    return file.async("string");
  };
  let workbook = await read("xl/workbook.xml");
  let rels = await read("xl/_rels/workbook.xml.rels");
  let types = await read("[Content_Types].xml");

  const ids = links.map((_, i) => `rIdLink${i + 1}`);
  rels = rels.replace(
    "</Relationships>",
    `${links.map((_, i) => `<Relationship Id="${ids[i]}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink${i + 1}.xml"/>`).join("")}</Relationships>`,
  );
  types = types.replace(
    "</Types>",
    `${links.map((_, i) => `<Override PartName="/xl/externalLinks/externalLink${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>`).join("")}</Types>`,
  );
  const references = `<externalReferences>${ids.map((id) => `<externalReference r:id="${id}"/>`).join("")}</externalReferences>`;
  const definedNames = names.map((name) => `<definedName name="${escapeXml(name.name)}">${escapeXml(name.formula)}</definedName>`).join("");
  workbook = workbook.includes("<definedNames>")
    ? workbook.replace("</sheets>", `</sheets>${references}`).replace("<definedNames>", `<definedNames>${definedNames}`)
    : workbook.replace("</sheets>", `</sheets>${references}${definedNames === "" ? "" : `<definedNames>${definedNames}</definedNames>`}`);

  zip.file("xl/workbook.xml", workbook);
  zip.file("xl/_rels/workbook.xml.rels", rels);
  zip.file("[Content_Types].xml", types);
  links.forEach((link, i) => {
    zip.file(`xl/externalLinks/externalLink${i + 1}.xml`, linkXml(link), { createFolders: false });
    zip.file(`xl/externalLinks/_rels/externalLink${i + 1}.xml.rels`, linkRels(link), { createFolders: false });
  });
  for (const entry of Object.values(zip.files)) entry.date = FIXED_DATE;
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 9 } });
}
