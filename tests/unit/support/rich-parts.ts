/**
 * Office parts that ExcelJS 4.4 cannot write back, injected into an
 * ExcelJS-saved workbook for the P0-1 tests: charts, drawing shapes,
 * pictures, pivot tables and their caches, slicers, timelines, threaded
 * comments, form controls, and a VBA project. Each part is the smallest
 * well-formed version Excel's own files use; nothing here is a binary file.
 *
 * Not a test file itself.
 */
import * as ExcelJS from "exceljs";
import JSZip from "jszip";

export type RichFeature = "chart" | "shape" | "picture" | "pivot" | "slicer" | "timeline" | "threadedComment" | "formControl" | "vba" | "note";

const NS = {
  main: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  rels: "http://schemas.openxmlformats.org/package/2006/relationships",
  xdr: "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
  rel: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
} as const;

/** A 1x1 transparent PNG. */
const PNG = Uint8Array.from(
  atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=="),
  (ch) => ch.charCodeAt(0),
);

function anchor(from: number, body: string): string {
  return (
    `<xdr:twoCellAnchor><xdr:from><xdr:col>${from}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
    `<xdr:to><xdr:col>${from + 3}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>${body}<xdr:clientData/></xdr:twoCellAnchor>`
  );
}

function chartFrame(id: number, relId: string): string {
  return anchor(
    3 + id * 4,
    `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id + 1}" name="Chart ${id}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
      `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${NS.c}">` +
      `<c:chart xmlns:c="${NS.c}" r:id="${relId}"/></a:graphicData></a:graphic></xdr:graphicFrame>`,
  );
}

function chartPart(): string {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="${NS.c}" xmlns:a="${NS.a}" xmlns:r="${NS.r}">` +
    `<c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>` +
    `<c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Plan!$A$1:$A$2</c:f></c:numRef></c:val></c:ser>` +
    `<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>` +
    `<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`
  );
}

const SHAPE = anchor(
  20,
  `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="40" name="TextBox 1"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>` +
    `<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>Note to reviewers</a:t></a:r></a:p></xdr:txBody></xdr:sp>`,
);

const PICTURE_BODY =
  `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="50" name="Picture 1"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>` +
  `<xdr:blipFill><a:blip r:embed="rIdImg1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`;

/** A picture in a cell-anchored (two-cell or one-cell) or an absolute anchor. */
function picture(anchoring: PictureAnchor): string {
  if (anchoring === "twoCell") return anchor(26, PICTURE_BODY);
  if (anchoring === "oneCell") {
    return `<xdr:oneCellAnchor><xdr:from><xdr:col>26</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="952500" cy="952500"/>${PICTURE_BODY}<xdr:clientData/></xdr:oneCellAnchor>`;
  }
  return `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="952500" cy="952500"/>${PICTURE_BODY}<xdr:clientData/></xdr:absoluteAnchor>`;
}

export type PictureAnchor = "twoCell" | "oneCell" | "absolute";

function relationship(id: string, type: string, target: string): string {
  return `<Relationship Id="${id}" Type="${NS.rel}/${type}" Target="${target}"/>`;
}

function relsPart(items: readonly string[]): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS.rels}">${items.join("")}</Relationships>`;
}

/** Adds `<Override>`s to `[Content_Types].xml` (and a `Default` for png). */
function contentTypes(xml: string, overrides: readonly [string, string][], png: boolean): string {
  const extra = overrides.map(([part, type]) => `<Override PartName="${part}" ContentType="${type}"/>`).join("");
  const defaults = png && !/Extension="png"/i.test(xml) ? '<Default Extension="png" ContentType="image/png"/>' : "";
  return xml.replace("</Types>", `${defaults}${extra}</Types>`);
}

/** Adds relationships to a `.rels` part (creating it when missing). */
function withRels(xml: string | undefined, items: readonly string[]): string {
  if (xml === undefined) return relsPart(items);
  return xml.replace("</Relationships>", `${items.join("")}</Relationships>`);
}

/** Inserts `elements` into a worksheet part where the schema puts them: before `</worksheet>`, after everything else. */
function withSheetElements(xml: string, elements: string): string {
  const withNs = /xmlns:r=/.test(xml) ? xml : xml.replace("<worksheet ", `<worksheet xmlns:r="${NS.r}" `);
  return withNs.replace("</worksheet>", `${elements}</worksheet>`);
}

export interface RichOptions {
  /** How many chart parts to add (each with its own frame in the sheet's drawing). Default 1 when "chart" is in `features`. */
  readonly charts?: number;
  /** How a "picture" is anchored. Default "twoCell", as Excel inserts one. */
  readonly pictureAnchor?: PictureAnchor;
  /** Also writes B1 =A3/A1 on "Plan": a division a stress test breaks and DreadSheet can fix. */
  readonly division?: boolean;
}

/**
 * An ExcelJS-saved workbook (sheet "Plan": A1 10, A2 20, A3 =A1+A2) with the
 * given features added as Excel writes them.
 */
export async function richWorkbook(features: readonly RichFeature[], options: RichOptions = {}): Promise<Uint8Array> {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Plan");
  sheet.getCell("A1").value = 10;
  sheet.getCell("A2").value = 20;
  sheet.getCell("A3").value = { formula: "A1+A2" };
  if (options.division === true) sheet.getCell("B1").value = { formula: "A3/A1", result: 3 };
  if (features.includes("note")) sheet.getCell("A1").note = "Checked by finance";
  const zip = await JSZip.loadAsync(new Uint8Array(await workbook.xlsx.writeBuffer()));

  const has = (feature: RichFeature) => features.includes(feature);
  const overrides: [string, string][] = [];
  const sheetRels: string[] = [];
  const workbookRels: string[] = [];
  let sheetElements = "";
  let workbookElements = "";

  // One drawing part holds the sheet's charts, shapes, and pictures, as in Excel.
  const charts = has("chart") ? (options.charts ?? 1) : 0;
  if (charts > 0 || has("shape") || has("picture")) {
    const frames: string[] = [];
    const drawingRels: string[] = [];
    for (let i = 1; i <= charts; i++) {
      frames.push(chartFrame(i, `rIdChart${i}`));
      drawingRels.push(relationship(`rIdChart${i}`, "chart", `../charts/chart${i}.xml`));
      zip.file(`xl/charts/chart${i}.xml`, chartPart());
      overrides.push([`/xl/charts/chart${i}.xml`, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"]);
    }
    if (has("shape")) frames.push(SHAPE);
    if (has("picture")) {
      frames.push(picture(options.pictureAnchor ?? "twoCell"));
      drawingRels.push(relationship("rIdImg1", "image", "../media/image1.png"));
      zip.file("xl/media/image1.png", PNG);
    }
    zip.file(
      "xl/drawings/drawing1.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="${NS.xdr}" xmlns:a="${NS.a}" xmlns:r="${NS.r}">${frames.join("")}</xdr:wsDr>`,
    );
    zip.file("xl/drawings/_rels/drawing1.xml.rels", relsPart(drawingRels));
    overrides.push(["/xl/drawings/drawing1.xml", "application/vnd.openxmlformats-officedocument.drawing+xml"]);
    sheetRels.push(relationship("rIdDrawing1", "drawing", "../drawings/drawing1.xml"));
    sheetElements += '<drawing r:id="rIdDrawing1"/>';
  }

  if (has("pivot")) {
    zip.file(
      "xl/pivotCache/pivotCacheDefinition1.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pivotCacheDefinition xmlns="${NS.main}" xmlns:r="${NS.r}" r:id="rId1" recordCount="2">` +
        `<cacheSource type="worksheet"><worksheetSource ref="A1:A2" sheet="Plan"/></cacheSource><cacheFields count="1"><cacheField name="Amount" numFmtId="0"><sharedItems containsNumber="1" minValue="10" maxValue="20"/></cacheField></cacheFields></pivotCacheDefinition>`,
    );
    zip.file("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels", relsPart([relationship("rId1", "pivotCacheRecords", "pivotCacheRecords1.xml")]));
    zip.file(
      "xl/pivotCache/pivotCacheRecords1.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pivotCacheRecords xmlns="${NS.main}" count="2"><r><n v="10"/></r><r><n v="20"/></r></pivotCacheRecords>`,
    );
    zip.file(
      "xl/pivotTables/pivotTable1.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pivotTableDefinition xmlns="${NS.main}" name="PivotTable1" cacheId="1" dataCaption="Values">` +
        `<location ref="C1:C2" firstHeaderRow="1" firstDataRow="1" firstDataCol="0"/><pivotFields count="1"><pivotField dataField="1" showAll="0"/></pivotFields>` +
        `<dataFields count="1"><dataField name="Sum of Amount" fld="0" baseField="0" baseItem="0"/></dataFields></pivotTableDefinition>`,
    );
    zip.file("xl/pivotTables/_rels/pivotTable1.xml.rels", relsPart([relationship("rId1", "pivotCacheDefinition", "../pivotCache/pivotCacheDefinition1.xml")]));
    overrides.push(
      ["/xl/pivotCache/pivotCacheDefinition1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"],
      ["/xl/pivotCache/pivotCacheRecords1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"],
      ["/xl/pivotTables/pivotTable1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"],
    );
    sheetRels.push(relationship("rIdPivot1", "pivotTable", "../pivotTables/pivotTable1.xml"));
    workbookRels.push(relationship("rIdPivotCache1", "pivotCacheDefinition", "pivotCache/pivotCacheDefinition1.xml"));
    workbookElements += '<pivotCaches><pivotCache cacheId="1" r:id="rIdPivotCache1"/></pivotCaches>';
  }

  if (has("slicer")) {
    zip.file("xl/slicers/slicer1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><slicers xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><slicer name="Amount" cache="Slicer_Amount" caption="Amount" rowHeight="241300"/></slicers>`);
    zip.file("xl/slicerCaches/slicerCache1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><slicerCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" name="Slicer_Amount" sourceName="Amount"/>`);
    overrides.push(
      ["/xl/slicers/slicer1.xml", "application/vnd.ms-excel.slicer+xml"],
      ["/xl/slicerCaches/slicerCache1.xml", "application/vnd.ms-excel.slicerCache+xml"],
    );
    sheetRels.push('<Relationship Id="rIdSlicer1" Type="http://schemas.microsoft.com/office/2007/relationships/slicer" Target="../slicers/slicer1.xml"/>');
    workbookRels.push('<Relationship Id="rIdSlicerCache1" Type="http://schemas.microsoft.com/office/2007/relationships/slicerCache" Target="slicerCaches/slicerCache1.xml"/>');
  }

  if (has("timeline")) {
    zip.file("xl/timelines/timeline1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><timelines xmlns="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><timeline name="Date" cache="NativeTimeline_Date" caption="Date"/></timelines>`);
    zip.file("xl/timelineCaches/timelineCache1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><timelineCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main" name="NativeTimeline_Date" sourceName="Date"/>`);
    overrides.push(
      ["/xl/timelines/timeline1.xml", "application/vnd.ms-excel.timeline+xml"],
      ["/xl/timelineCaches/timelineCache1.xml", "application/vnd.ms-excel.timelineCache+xml"],
    );
    sheetRels.push('<Relationship Id="rIdTimeline1" Type="http://schemas.microsoft.com/office/2011/relationships/timeline" Target="../timelines/timeline1.xml"/>');
    workbookRels.push('<Relationship Id="rIdTimelineCache1" Type="http://schemas.microsoft.com/office/2011/relationships/timelineCache" Target="timelineCaches/timelineCache1.xml"/>');
  }

  if (has("threadedComment")) {
    zip.file(
      "xl/threadedComments/threadedComment1.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">` +
        `<threadedComment ref="A2" dT="2026-01-05T10:00:00.00" personId="{00000000-0000-0000-0000-000000000001}" id="{00000000-0000-0000-0000-0000000000A1}"><text>Is this the Q3 number?</text></threadedComment>` +
        `<threadedComment ref="A2" dT="2026-01-05T11:00:00.00" personId="{00000000-0000-0000-0000-000000000001}" id="{00000000-0000-0000-0000-0000000000A2}" parentId="{00000000-0000-0000-0000-0000000000A1}"><text>Yes.</text></threadedComment></ThreadedComments>`,
    );
    zip.file(
      "xl/persons/person.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><person displayName="Analyst" id="{00000000-0000-0000-0000-000000000001}" providerId="None"/></personList>`,
    );
    overrides.push(
      ["/xl/threadedComments/threadedComment1.xml", "application/vnd.ms-excel.threadedcomments+xml"],
      ["/xl/persons/person.xml", "application/vnd.ms-excel.person+xml"],
    );
    sheetRels.push('<Relationship Id="rIdThreaded1" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/>');
    workbookRels.push('<Relationship Id="rIdPersons" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml"/>');
  }

  if (has("formControl")) {
    zip.file("xl/ctrlProps/ctrlProp1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" objectType="CheckBox" fmlaLink="$B$1" lockText="1" noThreeD="1"/>`);
    zip.file("xl/ctrlProps/ctrlProp2.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" objectType="Button" lockText="1"/>`);
    overrides.push(
      ["/xl/ctrlProps/ctrlProp1.xml", "application/vnd.ms-excel.controlproperties+xml"],
      ["/xl/ctrlProps/ctrlProp2.xml", "application/vnd.ms-excel.controlproperties+xml"],
    );
    sheetRels.push(
      relationship("rIdCtrl1", "ctrlProp", "../ctrlProps/ctrlProp1.xml"),
      relationship("rIdCtrl2", "ctrlProp", "../ctrlProps/ctrlProp2.xml"),
    );
  }

  if (has("vba")) {
    zip.file("xl/vbaProject.bin", new Uint8Array([0xcc, 0x61, 0xff, 0xff, 0x00, 0x00, 0x00]));
    workbookRels.push('<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>');
    overrides.push(["/xl/vbaProject.bin", "application/vnd.ms-office.vbaProject"]);
  }

  const sheetPart = "xl/worksheets/sheet1.xml";
  const sheetRelsPart = "xl/worksheets/_rels/sheet1.xml.rels";
  if (sheetElements !== "") zip.file(sheetPart, withSheetElements(await (zip.file(sheetPart) as JSZip.JSZipObject).async("string"), sheetElements));
  if (sheetRels.length > 0) zip.file(sheetRelsPart, withRels(await zip.file(sheetRelsPart)?.async("string"), sheetRels));
  if (workbookRels.length > 0) {
    const part = "xl/_rels/workbook.xml.rels";
    zip.file(part, withRels(await zip.file(part)?.async("string"), workbookRels));
  }
  if (workbookElements !== "") {
    const part = "xl/workbook.xml";
    const xml = await (zip.file(part) as JSZip.JSZipObject).async("string");
    const withNs = /xmlns:r=/.test(xml) ? xml : xml.replace("<workbook ", `<workbook xmlns:r="${NS.r}" `);
    zip.file(part, withNs.replace("</workbook>", `${workbookElements}</workbook>`));
  }
  const types = "[Content_Types].xml";
  zip.file(types, contentTypes(await (zip.file(types) as JSZip.JSZipObject).async("string"), overrides, has("picture")));
  return new Uint8Array(await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" }));
}

/** Every part name of a package. */
export async function partNames(bytes: Uint8Array): Promise<string[]> {
  const zip = await JSZip.loadAsync(bytes);
  return Object.keys(zip.files).filter((name) => !zip.files[name].dir).sort();
}
