/**
 * A whole `.xlsx` package written part by part, for tests that need exactly what Excel stores and ExcelJS cannot
 * write: hidden defined names, charts, x14 validations, shared formulas, and links to other workbooks.
 *
 * Not a test file itself.
 */
import JSZip from "jszip";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS = "http://schemas.openxmlformats.org/package/2006/relationships";
const C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const LINK_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml";

export interface RawSheet {
  readonly name: string;
  readonly state?: "hidden" | "veryHidden";
  /** Rows inside `<sheetData>`. */
  readonly rows: string;
  /** What follows `<sheetData>`: validations, conditional formats, the x14 extension. */
  readonly after?: string;
  /** Chart XML (inside `<c:chartSpace>`), each on this sheet. */
  readonly charts?: readonly RawChart[];
  /** Extra drawing XML, such as a shape with `textlink`. */
  readonly shapes?: string;
}

export interface RawChart {
  readonly xml: string;
  /** The chart's own link to a source file. */
  readonly source?: string;
}

export interface RawLink {
  /** The part's XML inside `<externalLink>`; a workbook link when absent. */
  readonly xml?: string;
  readonly target?: string;
  /** Left out of `<externalReferences>`: a leftover part. */
  readonly unlisted?: boolean;
}

export interface RawPackage {
  readonly sheets: readonly RawSheet[];
  /** `<definedName>` elements. */
  readonly names?: string;
  readonly links?: readonly RawLink[];
  /** A pivot cache fed by this file. */
  readonly pivotSource?: string;
}

function relsXml(entries: readonly { id: string; type: string; target: string; external?: boolean }[]): string {
  const rows = entries.map(({ id, type, target, external }) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"${external === true ? ' TargetMode="External"' : ""}/>`);
  return `${HEAD}<Relationships xmlns="${RELS}">${rows.join("")}</Relationships>`;
}

export async function rawPackage(spec: RawPackage): Promise<Uint8Array> {
  const zip = new JSZip();
  const links = spec.links ?? [];
  const overrides: string[] = [];
  const override = (part: string, type: string) => overrides.push(`<Override PartName="/${part}" ContentType="${type}"/>`);
  override("xl/workbook.xml", `${LINK_TYPE}.sheet.main+xml`);

  let chartNumber = 0;
  spec.sheets.forEach((sheet, i) => {
    const n = i + 1;
    const charts = sheet.charts ?? [];
    const drawn = charts.length > 0 || sheet.shapes !== undefined;
    override(`xl/worksheets/sheet${n}.xml`, `${LINK_TYPE}.worksheet+xml`);
    zip.file(
      `xl/worksheets/sheet${n}.xml`,
      `${HEAD}<worksheet xmlns="${MAIN}" xmlns:r="${R}"><sheetData>${sheet.rows}</sheetData>${sheet.after ?? ""}${drawn ? '<drawing r:id="rId1"/>' : ""}</worksheet>`,
    );
    if (!drawn) return;
    zip.file(`xl/worksheets/_rels/sheet${n}.xml.rels`, relsXml([{ id: "rId1", type: "drawing", target: `../drawings/drawing${n}.xml` }]));
    override(`xl/drawings/drawing${n}.xml`, "application/vnd.openxmlformats-officedocument.drawing+xml");
    const frames: string[] = [];
    const rels: { id: string; type: string; target: string }[] = [];
    charts.forEach((chart, c) => {
      chartNumber++;
      frames.push(
        `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="1" cy="1"/><xdr:graphicFrame macro=""><a:graphic><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" r:id="rId${c + 1}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor>`,
      );
      rels.push({ id: `rId${c + 1}`, type: "chart", target: `../charts/chart${chartNumber}.xml` });
      override(`xl/charts/chart${chartNumber}.xml`, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");
      zip.file(`xl/charts/chart${chartNumber}.xml`, `${HEAD}<c:chartSpace xmlns:c="${C}" xmlns:a="${A}" xmlns:r="${R}">${chart.xml}</c:chartSpace>`);
      if (chart.source !== undefined) {
        zip.file(`xl/charts/_rels/chart${chartNumber}.xml.rels`, relsXml([{ id: "rId1", type: "oleObject", target: chart.source, external: true }]));
      }
    });
    zip.file(`xl/drawings/drawing${n}.xml`, `${HEAD}<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}" xmlns:r="${R}">${frames.join("")}${sheet.shapes ?? ""}</xdr:wsDr>`);
    zip.file(`xl/drawings/_rels/drawing${n}.xml.rels`, relsXml(rels));
  });

  links.forEach((link, i) => {
    const part = `xl/externalLinks/externalLink${i + 1}.xml`;
    override(part, `${LINK_TYPE}.externalLink+xml`);
    zip.file(part, `${HEAD}<externalLink xmlns="${MAIN}" xmlns:r="${R}">${link.xml ?? '<externalBook r:id="rId1"><sheetNames><sheetName val="Rates"/></sheetNames></externalBook>'}</externalLink>`);
    if (link.target !== undefined) {
      zip.file(`xl/externalLinks/_rels/externalLink${i + 1}.xml.rels`, relsXml([{ id: "rId1", type: "externalLinkPath", target: link.target, external: true }]));
    }
  });
  if (spec.pivotSource !== undefined) {
    zip.file("xl/pivotCache/pivotCacheDefinition1.xml", `${HEAD}<pivotCacheDefinition xmlns="${MAIN}" xmlns:r="${R}"><cacheSource type="worksheet"><worksheetSource ref="A1:C9" sheet="Data" r:id="rId1"/></cacheSource></pivotCacheDefinition>`);
    zip.file("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels", relsXml([{ id: "rId1", type: "externalLinkPath", target: spec.pivotSource, external: true }]));
  }

  const sheetList = spec.sheets.map((sheet, i) => `<sheet name="${sheet.name}" sheetId="${i + 1}"${sheet.state === undefined ? "" : ` state="${sheet.state}"`} r:id="rId${i + 1}"/>`).join("");
  const references = links.flatMap((link, i) => (link.unlisted === true ? [] : [`<externalReference r:id="rIdLink${i + 1}"/>`])).join("");
  zip.file(
    "xl/workbook.xml",
    `${HEAD}<workbook xmlns="${MAIN}" xmlns:r="${R}"><sheets>${sheetList}</sheets>${references === "" ? "" : `<externalReferences>${references}</externalReferences>`}${spec.names === undefined ? "" : `<definedNames>${spec.names}</definedNames>`}</workbook>`,
  );
  zip.file(
    "xl/_rels/workbook.xml.rels",
    relsXml([
      ...spec.sheets.map((_, i) => ({ id: `rId${i + 1}`, type: "worksheet", target: `worksheets/sheet${i + 1}.xml` })),
      ...links.flatMap((link, i) => (link.unlisted === true ? [] : [{ id: `rIdLink${i + 1}`, type: "externalLink", target: `externalLinks/externalLink${i + 1}.xml` }])),
    ]),
  );
  zip.file("_rels/.rels", relsXml([{ id: "rId1", type: "officeDocument", target: "xl/workbook.xml" }]));
  zip.file(
    "[Content_Types].xml",
    `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${overrides.join("")}</Types>`,
  );
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}
