/**
 * Export honesty (Phase 0 P0-1): the parts a download cannot keep are listed
 * at load, the list matches what an ExcelJS export actually drops, the
 * download waits for "Download anyway", and the receipt records the list.
 */
import JSZip from "jszip";
import { createElement } from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { afterEach, describe, expect, it } from "vitest";
import { type CellKey, CONTRACTS_VERSION, DEMO_SEED, type OmittedPart, type OmittedPartKind } from "../../src/core/contracts";
import { OMITTED_KINDS, omittedParts, omittedPartsText, omittedPartsWarning } from "../../src/core/export-loss";
import { isLoadError, loadWorkbook } from "../../src/core/workbook-adapter";
import { exportEdited, isExportError } from "../../src/core/xlsx-exporter";
import { downloadStep, omittedItems, omittedSentence } from "../../src/components/download-gate";
import { DownloadAnyway, OmittedPartsList } from "../../src/components/OmittedParts";
import type { RuleSpec } from "../../src/worker/protocol";
import { Session } from "../../src/worker/session";
import { type PictureAnchor, type RichFeature, type RichOptions, partNames, richWorkbook } from "./support/rich-parts";

const A1 = { sheet: "Plan", address: "A1", row: 1, col: 1 } as const;

async function inventory(features: readonly RichFeature[], options: RichOptions = {}) {
  const bytes = await richWorkbook(features, options);
  const loaded = await loadWorkbook(bytes, "rich.xlsx");
  if (isLoadError(loaded)) throw new Error(loaded.message);
  loaded.hf.destroy();
  return { bytes, model: loaded.model };
}

function kinds(parts: readonly OmittedPart[] | undefined): Partial<Record<OmittedPartKind, number>> {
  return Object.fromEntries((parts ?? []).map((part) => [part.kind, part.count]));
}

/** Parts of `before` that `after` no longer holds, without relationship parts and folders. */
function dropped(before: readonly string[], after: readonly string[]): string[] {
  const kept = new Set(after);
  return before.filter((name) => !kept.has(name) && !name.endsWith("/") && !name.endsWith(".rels")).sort();
}

/** Anchors of each kind left in a drawing part. */
function anchorsIn(xml: string | undefined): { readonly pictures: number; readonly shapes: number; readonly frames: number } {
  const text = xml ?? "";
  return { pictures: text.match(/<xdr:pic>/g)?.length ?? 0, shapes: text.match(/<xdr:sp\b/g)?.length ?? 0, frames: text.match(/<xdr:graphicFrame\b/g)?.length ?? 0 };
}

const sessions: Session[] = [];
afterEach(() => {
  for (const session of sessions.splice(0)) session.dispose();
});

function toBuffer(bytes: Uint8Array): ArrayBuffer {
  const buffer = new ArrayBuffer(bytes.byteLength);
  new Uint8Array(buffer).set(bytes);
  return buffer;
}

describe("inventory at load (contracts 1.6.0)", () => {
  it("is contracts 1.6.0", () => {
    expect(CONTRACTS_VERSION).toBe("1.6.0");
  });

  it("lists 1 chart for a workbook with one chart, and says so in a load warning", async () => {
    const { model } = await inventory(["chart"]);
    expect(model.omittedParts).toEqual([{ kind: "chart", count: 1, parts: ["xl/charts/chart1.xml", "xl/drawings/drawing1.xml"] }]);
    const warning = model.warnings.find((entry) => entry.code === "EXPORT_OMITS_PARTS");
    expect(warning?.message).toBe(
      "A copy downloaded from DreadSheet will not include: 1 chart. DreadSheet writes the workbook again with ExcelJS, which cannot keep them. Your original file is never changed.",
    );
  });

  it("lists nothing for a plain workbook", async () => {
    const { model } = await inventory([]);
    expect(model.omittedParts).toBeUndefined();
    expect(model.warnings.map((entry) => entry.code)).not.toContain("EXPORT_OMITS_PARTS");
  });

  it("counts every chart", async () => {
    const { model } = await inventory(["chart"], { charts: 3 });
    expect(kinds(model.omittedParts)).toEqual({ chart: 3 });
  });

  it.each<[RichFeature, Partial<Record<OmittedPartKind, number>>]>([
    ["shape", { shape: 1 }],
    ["pivot", { pivotTable: 1, pivotCache: 1 }],
    ["slicer", { slicer: 1 }],
    ["timeline", { timeline: 1 }],
    ["threadedComment", { threadedComment: 1 }],
    ["formControl", { formControl: 2 }],
    ["vba", { vbaProject: 1 }],
    ["note", {}],
  ])("%s: %o", async (feature, expected) => {
    const { model } = await inventory([feature]);
    expect(kinds(model.omittedParts)).toEqual(expected);
  });

  it.each<[PictureAnchor, Partial<Record<OmittedPartKind, number>>]>([
    ["twoCell", {}],
    ["oneCell", {}],
    ["absolute", { image: 1 }],
  ])("a picture in a %s anchor: %o", async (pictureAnchor, expected) => {
    const { model } = await inventory(["picture"], { pictureAnchor });
    expect(kinds(model.omittedParts)).toEqual(expected);
  });

  it("lists kinds in one fixed order, with their parts sorted", async () => {
    const { model } = await inventory(["vba", "formControl", "threadedComment", "timeline", "slicer", "pivot", "shape", "chart"]);
    const listed = model.omittedParts ?? [];
    expect(listed.map((part) => part.kind)).toEqual(OMITTED_KINDS.filter((kind) => kind !== "image"));
    for (const part of listed) expect(part.parts).toEqual([...part.parts].sort());
  });

  it("reads part names case-insensitively and ignores parts it does not know", async () => {
    const texts = new Map([["xl/drawings/drawing1.xml", "<xdr:wsDr><xdr:absoluteAnchor><xdr:pic/></xdr:absoluteAnchor></xdr:wsDr>"]]);
    const found = await omittedParts({
      names: () => ["XL/Charts/Chart1.xml", "xl/drawings/drawing1.xml", "xl/vbaProject.bin", "xl/custom/thing.xml"],
      text: async (name) => texts.get(name),
    });
    expect(kinds(found)).toEqual({ chart: 1, image: 1, vbaProject: 1 });
  });
});

describe("the list matches what an export drops", () => {
  it("every listed part is dropped, and every dropped part is listed", async () => {
    const features: RichFeature[] = ["chart", "pivot", "slicer", "timeline", "threadedComment", "formControl", "vba", "note"];
    const { bytes, model } = await inventory(features, { charts: 2 });
    const loaded = await loadWorkbook(bytes, "rich.xlsx");
    if (isLoadError(loaded)) throw new Error(loaded.message);
    loaded.hf.destroy();
    const written = await exportEdited(bytes, loaded.model, [{ ref: A1, value: 11 }]);
    if (isExportError(written)) throw new Error(written.message);

    const listed = (model.omittedParts ?? []).flatMap((part) => part.parts).sort();
    expect(dropped(await partNames(bytes), await partNames(written.bytes))).toEqual(listed);
    expect(written.omittedParts).toEqual(model.omittedParts);
  });

  it("a drawing keeps its cell-anchored picture and loses its chart frames and shapes", async () => {
    const { bytes, model } = await inventory(["chart", "shape", "picture"]);
    expect(kinds(model.omittedParts)).toEqual({ chart: 1, shape: 1 });
    const before = anchorsIn(await (await JSZip.loadAsync(bytes)).file("xl/drawings/drawing1.xml")?.async("string"));
    expect(before).toEqual({ pictures: 1, shapes: 1, frames: 1 });

    const loaded = await loadWorkbook(bytes, "rich.xlsx");
    if (isLoadError(loaded)) throw new Error(loaded.message);
    loaded.hf.destroy();
    const written = await exportEdited(bytes, loaded.model, [{ ref: A1, value: 11 }]);
    if (isExportError(written)) throw new Error(written.message);
    const after = anchorsIn(await (await JSZip.loadAsync(written.bytes)).file("xl/drawings/drawing1.xml")?.async("string"));
    expect(after).toEqual({ pictures: 1, shapes: 0, frames: 0 });
  });

  it("an absolutely anchored picture is not written back", async () => {
    const { bytes } = await inventory(["picture"], { pictureAnchor: "absolute" });
    const loaded = await loadWorkbook(bytes, "rich.xlsx");
    if (isLoadError(loaded)) throw new Error(loaded.message);
    loaded.hf.destroy();
    const written = await exportEdited(bytes, loaded.model, [{ ref: A1, value: 11 }]);
    if (isExportError(written)) throw new Error(written.message);
    const drawing = await (await JSZip.loadAsync(written.bytes)).file("xl/drawings/drawing1.xml")?.async("string");
    expect(anchorsIn(drawing).pictures).toBe(0);
  });

  it("cell-anchored pictures and notes survive, so a workbook with only those lists nothing", async () => {
    const { bytes, model } = await inventory(["picture", "note"]);
    expect(model.omittedParts).toBeUndefined();
    const loaded = await loadWorkbook(bytes, "rich.xlsx");
    if (isLoadError(loaded)) throw new Error(loaded.message);
    loaded.hf.destroy();
    const written = await exportEdited(bytes, loaded.model, [{ ref: A1, value: 11 }]);
    if (isExportError(written)) throw new Error(written.message);
    expect(dropped(await partNames(bytes), await partNames(written.bytes))).toEqual([]);
    expect(written.omittedParts).toEqual([]);
  });
});

describe("words", () => {
  it("names each kind with its count", () => {
    const parts: OmittedPart[] = [
      { kind: "chart", count: 1, parts: [] },
      { kind: "shape", count: 2, parts: [] },
      { kind: "slicer", count: 1_200, parts: [] },
      { kind: "vbaProject", count: 1, parts: [] },
    ];
    expect(omittedItems(parts)).toEqual(["1 chart", "2 shapes or text boxes", "1,200 slicers", "the macro project (VBA)"]);
    expect(omittedPartsText(parts)).toBe("1 chart, 2 shapes or text boxes, 1,200 slicers, and the macro project (VBA)");
    expect(omittedPartsText(parts.slice(0, 2))).toBe("1 chart and 2 shapes or text boxes");
    expect(omittedSentence(parts.slice(0, 1))).toBe("This copy will not include: 1 chart.");
    expect(omittedSentence(parts.slice(0, 1), "after")).toBe("This copy does not include: 1 chart.");
    expect(omittedSentence([])).toBeUndefined();
    expect(omittedPartsWarning(parts.slice(0, 1))).toContain("will not include: 1 chart.");
  });
});

describe("Download anyway", () => {
  const CHART: OmittedPart[] = [{ kind: "chart", count: 1, parts: ["xl/charts/chart1.xml"] }];

  it("a download that omits parts asks first; a plain one downloads at once", () => {
    expect(downloadStep(CHART)).toBe("confirm");
    expect(downloadStep([])).toBe("download");
  });

  it("the export panel lists 1 chart before the download, and a plain workbook shows no list", () => {
    const html = renderToStaticMarkup(createElement(OmittedPartsList, { parts: CHART }));
    expect(html).toContain("This copy will not include:");
    expect(html).toContain("<li>1 chart</li>");
    expect(renderToStaticMarkup(createElement(OmittedPartsList, { parts: [] }))).toBe("");
  });

  it("the confirmation names the list and offers Download anyway and Cancel", () => {
    let confirmed = 0;
    const element = DownloadAnyway({ parts: CHART, what: "plan.verified.xlsx", onConfirm: () => confirmed++, onCancel: () => undefined });
    const html = renderToStaticMarkup(element);
    expect(html).toContain("Download plan.verified.xlsx anyway?");
    expect(html).toContain("<li>1 chart</li>");
    expect(html).toMatch(/<button[^>]*>.*Download anyway<\/button>/);
    expect(html).toContain(">Cancel</button>");
    expect(html).toContain('role="alertdialog"');
    expect(confirmed).toBe(0);
  });

  it("Download anyway waits while another job runs", () => {
    const html = renderToStaticMarkup(
      createElement(DownloadAnyway, { parts: CHART, what: "your edited copy", onConfirm: () => undefined, onCancel: () => undefined, busyReason: "Wait: an audit is running." }),
    );
    expect(html).toMatch(/<button[^>]*disabled=""[^>]*title="Wait: an audit is running."/);
  });
});

describe("worker session: snapshot, edited copy, and receipts", () => {
  it("the snapshot carries the list, the edited copy reports it, and a plain workbook has none", async () => {
    const session = new Session();
    sessions.push(session);
    const loaded = await session.load("rich.xlsx", toBuffer(await richWorkbook(["chart"])));
    expect(loaded.snapshot.omittedParts).toEqual([{ kind: "chart", count: 1, parts: ["xl/charts/chart1.xml", "xl/drawings/drawing1.xml"] }]);
    session.setCells([{ key: "Plan!A1" as CellKey, text: "11" }]);
    const edited = await session.exportEdits();
    expect(edited.omittedParts).toEqual(loaded.snapshot.omittedParts);

    const plain = new Session();
    sessions.push(plain);
    const plainLoad = await plain.load("plain.xlsx", toBuffer(await richWorkbook([])));
    expect(plainLoad.snapshot.omittedParts).toEqual([]);
    plain.setCells([{ key: "Plan!A1" as CellKey, text: "11" }]);
    expect((await plain.exportEdits()).omittedParts).toEqual([]);
  });

  it("the verified export's receipts record the same list", async () => {
    const session = new Session();
    sessions.push(session);
    await session.load("rich.xlsx", toBuffer(await richWorkbook(["chart", "vba"], { division: true })));
    const specs: RuleSpec[] = [{ id: "R1", text: "THE Plan!B1 SHALL have no errors", origin: "analyst" }];
    const done = await session.runFuzz(DEMO_SEED, 1_000, specs);
    const [candidate] = done.candidates;
    if (candidate?.patch === undefined) throw new Error(candidate?.reason ?? "no candidate");
    const verified = await session.verify(candidate.patch, candidate.verifyConfig);
    expect(verified.receipt.passed).toBe(true);
    expect(verified.receipt.omittedParts).toBeUndefined();

    const exported = await session.exportXlsx([candidate.patch.patchId]);
    const expected = [
      { kind: "chart", count: 1, parts: ["xl/charts/chart1.xml", "xl/drawings/drawing1.xml"] },
      { kind: "vbaProject", count: 1, parts: ["xl/vbaProject.bin"] },
    ];
    expect(exported.omittedParts).toEqual(expected);
    expect(exported.receipts.length).toBeGreaterThan(0);
    for (const receipt of exported.receipts) expect(receipt.omittedParts).toEqual(expected);
  });
});
