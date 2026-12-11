/**
 * Links to other workbooks survive a DreadSheet download (src/core/external-links.ts).
 *
 * ExcelJS 4.4 drops `xl/externalLinks/*` and the workbook's `<externalReferences>` list but keeps
 * the formulas and defined names that point through them, so without the exporter's fix a downloaded
 * copy named `[1]` with no first link. Found while building the Try Demo workbook (Phase 1A).
 */
import * as ExcelJS from "exceljs";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import type { CellKey } from "../../src/core/contracts";
import { readExternalLinks } from "../../src/core/external-links";
import { Session } from "../../src/worker/session";
import { withExternalLinks } from "../../tools/external-link-writer";

const LINKS = [
  { file: "FX Rates 2024.xlsx", sheet: "Rates", cells: [{ address: "B2", value: 1.08 }] },
  { file: "Budget & Plan.xlsx", sheet: "Plan", cells: [{ address: "C4", value: 250 }] },
];

async function linkedWorkbook(): Promise<ArrayBuffer> {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Plan");
  sheet.getCell("A1").value = 10;
  sheet.getCell("A2").value = { formula: "A1*2", result: 20 };
  // A formula through the second link, with the value Excel cached for it.
  sheet.getCell("A3").value = { formula: "[2]Plan!$C$4+A1", result: 260 };
  const written = new Uint8Array(await workbook.xlsx.writeBuffer());
  const bytes = await withExternalLinks(written, LINKS, [{ name: "FX_2024", formula: "[1]Rates!$B$2" }]);
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}

async function exportedPackage(bytes: ArrayBuffer): Promise<JSZip> {
  const session = new Session();
  try {
    await session.load("linked.xlsx", bytes.slice(0));
    session.setCells([{ key: "Plan!A1" as CellKey, text: "11" }]);
    const exported = await session.exportEdits();
    return JSZip.loadAsync(exported.bytes);
  } finally {
    session.dispose();
  }
}

async function text(zip: JSZip, name: string): Promise<string> {
  const file = zip.file(name);
  if (file === null) throw new Error(`${name} is missing`);
  return file.async("string");
}

describe("links to other workbooks in a downloaded copy", () => {
  it("are read from the source in workbook order", async () => {
    const links = await readExternalLinks(await JSZip.loadAsync(await linkedWorkbook()));
    expect(links.map((link) => link.part)).toEqual(["xl/externalLinks/externalLink1.xml", "xl/externalLinks/externalLink2.xml"]);
    expect(links[0].rels).toContain('Target="FX%20Rates%202024.xlsx" TargetMode="External"');
    expect(links[1].rels).toContain('Target="Budget%20&amp;%20Plan.xlsx"');
    expect(links.every((link) => link.contentType === "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml")).toBe(true);
  });

  it("keep every link part, its relationships, its content type, and their order", async () => {
    const source = await JSZip.loadAsync(await linkedWorkbook());
    const out = await exportedPackage(await linkedWorkbook());
    for (const part of ["xl/externalLinks/externalLink1.xml", "xl/externalLinks/externalLink2.xml"]) {
      expect(await text(out, part)).toBe(await text(source, part));
      const rels = part.replace("externalLinks/", "externalLinks/_rels/") + ".rels";
      expect(await text(out, rels)).toBe(await text(source, rels));
    }
    // The restore adds files only (ExcelJS writes folder entries of its own, such as docProps/).
    expect(Object.values(out.files).filter((entry) => entry.dir && entry.name.startsWith("xl/externalLinks"))).toEqual([]);

    const workbook = await text(out, "xl/workbook.xml");
    const rels = await text(out, "xl/_rels/workbook.xml.rels");
    const types = await text(out, "[Content_Types].xml");
    // `[1]` and `[2]` still name the same files: the list keeps the source order.
    const ids = [...(/<externalReferences[^>]*>([\s\S]*?)<\/externalReferences>/.exec(workbook)?.[1] ?? "").matchAll(/r:id="([^"]+)"/g)].map((match) => match[1]);
    const targets = ids.map((id) => new RegExp(`Id="${id}"[^>]*Target="([^"]+)"`).exec(rels)?.[1]);
    expect(targets).toEqual(["externalLinks/externalLink1.xml", "externalLinks/externalLink2.xml"]);
    // The list sits between the sheets and the defined names, as the schema orders them.
    expect(workbook.indexOf("</sheets>")).toBeLessThan(workbook.indexOf("<externalReferences"));
    expect(workbook.indexOf("</externalReferences>")).toBeLessThan(workbook.indexOf("<definedNames>"));
    expect(workbook).toMatch(/xmlns:r="http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships"/);
    expect(types.match(/PartName="\/xl\/externalLinks\/externalLink\d\.xml"/g)).toHaveLength(2);
    // The formula and the defined name that point through the links are unchanged.
    expect(await text(out, "xl/worksheets/sheet1.xml")).toContain("[2]Plan!$C$4+A1");
    expect(workbook).toMatch(/<definedName name="FX_2024">(?:&apos;|')?\[1\]Rates(?:&apos;|')?!\$B\$2<\/definedName>/);
  });

  it("open again in DreadSheet, links included", async () => {
    const out = await exportedPackage(await linkedWorkbook());
    const bytes = await out.generateAsync({ type: "arraybuffer" });
    const session = new Session();
    try {
      const loaded = await session.load("linked.edited.xlsx", bytes);
      expect(loaded.model.namedRanges.map((named) => named.name)).toContain("FX_2024");
      expect((await readExternalLinks(await JSZip.loadAsync(bytes))).length).toBe(2);
    } finally {
      session.dispose();
    }
  });

  it("leave a workbook without links as it was", async () => {
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet("Plan").getCell("A1").value = 10;
    const written = await workbook.xlsx.writeBuffer();
    const out = await exportedPackage(written as ArrayBuffer);
    expect(Object.keys(out.files).some((name) => name.includes("externalLink"))).toBe(false);
    expect(await text(out, "xl/workbook.xml")).not.toContain("externalReferences");
  });
});
