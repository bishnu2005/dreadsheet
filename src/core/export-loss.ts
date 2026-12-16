/**
 * Export-loss inventory (Phase 0 P0-1): what a copy written by DreadSheet
 * will not include, read from the package at load.
 *
 * Every download is written by ExcelJS 4.4, which loads the workbook into its
 * own model and writes a new package from it. Parts that model has no place
 * for are dropped without an error. Found by exporting workbooks that hold
 * each kind (tests/unit/export-loss.test.ts checks the list against what an
 * export actually drops):
 *
 * - charts (`xl/charts/chartN.xml`, `chartExN.xml`)
 * - drawing shapes: text boxes, shapes, connectors, groups, SmartArt
 * - pictures in absolute anchors (cell-anchored pictures are kept)
 * - pivot tables, and the pivot caches that feed them
 * - slicers and timelines, with their caches
 * - threaded comments (legacy notes are kept)
 * - form controls and ActiveX controls
 * - the VBA project (macros)
 *
 * Pure: part names and text in, `OmittedPart`s out.
 */
import type { OmittedPart, OmittedPartKind } from "./contracts";

/** The order kinds are listed in, everywhere. */
export const OMITTED_KINDS: readonly OmittedPartKind[] = Object.freeze([
  "chart",
  "shape",
  "image",
  "pivotTable",
  "pivotCache",
  "slicer",
  "timeline",
  "threadedComment",
  "formControl",
  "vbaProject",
]);

/** Reads parts of a package by name (without a leading "/"); the census's part index. */
export interface PartSource {
  names(): string[];
  text(name: string): Promise<string | undefined>;
}

const CHART_PART = /(?:^|\/)charts\/chart(?:ex)?\d+\.xml$/i;
/** A chart's style and colour parts, and chart sheets: they go with the chart. */
const CHART_EXTRA_PART = /(?:^|\/)(?:charts\/(?:style|colors)\d+\.xml|chartsheets\/sheet\d+\.xml)$/i;
const DRAWING_PART = /(?:^|\/)drawings\/drawing\d+\.xml$/i;
const PIVOT_TABLE_PART = /(?:^|\/)pivottables\/pivottable\d+\.xml$/i;
const PIVOT_CACHE_PART = /(?:^|\/)pivotcache\/pivotcachedefinition\d+\.xml$/i;
const PIVOT_RECORDS_PART = /(?:^|\/)pivotcache\/pivotcacherecords\d+\.xml$/i;
const SLICER_PART = /(?:^|\/)slicers\/slicer\d+\.xml$/i;
const SLICER_CACHE_PART = /(?:^|\/)slicercaches\/slicercache\d+\.xml$/i;
const TIMELINE_PART = /(?:^|\/)timelines\/timeline\d+\.xml$/i;
const TIMELINE_CACHE_PART = /(?:^|\/)timelinecaches\/timelinecache\d+\.xml$/i;
const THREADED_PART = /(?:^|\/)threadedcomments\/threadedcomment\d+\.xml$/i;
const PERSONS_PART = /(?:^|\/)persons\/person\d*\.xml$/i;
const CONTROL_PART = /(?:^|\/)(?:ctrlprops\/ctrlprop\d+\.xml|activex\/activex\d+\.xml)$/i;
const VBA_PART = /(?:^|\/)(?:vbaproject\.bin|vbaprojectsignature\w*\.bin|vbadata\.xml)$/i;
const VBA_PROJECT = /(?:^|\/)vbaproject\.bin$/i;

const ANCHOR = /<(?:\w+:)?(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b[\s\S]*?<\/(?:\w+:)?\1>/g;

/** What one drawing anchor holds, as ExcelJS treats it. */
type AnchorContent = "keptPicture" | "lostPicture" | "chart" | "slicer" | "shape";

function anchorContent(kind: string, xml: string): AnchorContent {
  if (/slicer|timeslicer/i.test(xml)) return "slicer";
  if (/<(?:\w+:)?grpSp\b/.test(xml)) return "shape";
  if (/<(?:\w+:)?graphicFrame\b/.test(xml)) return /drawingml\/2006\/chart|chartex|<(?:\w+:)?chart\b/i.test(xml) ? "chart" : "shape";
  if (/<(?:\w+:)?pic\b/.test(xml)) return kind === "absoluteAnchor" ? "lostPicture" : "keptPicture";
  return "shape";
}

/** How many times `pattern` (global) matches `xml`. */
function count(xml: string, pattern: RegExp): number {
  return xml.match(pattern)?.length ?? 0;
}

/**
 * The content of the package that a copy written by DreadSheet will not
 * include, one entry per kind that is present, in OMITTED_KINDS order.
 * Empty when ExcelJS writes back everything the package holds.
 */
export async function omittedParts(source: PartSource): Promise<OmittedPart[]> {
  const names = source.names().slice().sort();
  const matching = (pattern: RegExp) => names.filter((name) => pattern.test(name));
  const found = new Map<OmittedPartKind, { count: number; parts: Set<string> }>();
  const add = (kind: OmittedPartKind, amount: number, parts: readonly string[]) => {
    if (amount <= 0) return;
    const entry = found.get(kind) ?? { count: 0, parts: new Set<string>() };
    entry.count += amount;
    for (const part of parts) entry.parts.add(part);
    found.set(kind, entry);
  };

  // Drawings first: a drawing that holds chart frames is listed with the charts.
  const chartDrawings: string[] = [];
  for (const part of matching(DRAWING_PART)) {
    const xml = (await source.text(part)) ?? "";
    let shapes = 0;
    let pictures = 0;
    let chartFrames = 0;
    for (const match of xml.matchAll(ANCHOR)) {
      const content = anchorContent(match[1], match[0]);
      if (content === "shape") shapes++;
      else if (content === "lostPicture") pictures++;
      else if (content === "chart") chartFrames++;
    }
    if (chartFrames > 0) chartDrawings.push(part);
    add("shape", shapes, [part]);
    add("image", pictures, [part]);
  }

  const charts = matching(CHART_PART);
  add("chart", charts.length, [...charts, ...matching(CHART_EXTRA_PART), ...chartDrawings]);

  const pivotTables = matching(PIVOT_TABLE_PART);
  add("pivotTable", pivotTables.length, pivotTables);
  const pivotCaches = matching(PIVOT_CACHE_PART);
  add("pivotCache", pivotCaches.length, [...pivotCaches, ...matching(PIVOT_RECORDS_PART)]);

  for (const [kind, partPattern, cachePattern, element] of [
    ["slicer", SLICER_PART, SLICER_CACHE_PART, /<(?:\w+:)?slicer\b/g],
    ["timeline", TIMELINE_PART, TIMELINE_CACHE_PART, /<(?:\w+:)?timeline\b/g],
  ] as const) {
    const parts = matching(partPattern);
    let total = 0;
    for (const part of parts) total += Math.max(1, count((await source.text(part)) ?? "", element));
    add(kind, total, [...parts, ...matching(cachePattern)]);
  }

  const threaded = matching(THREADED_PART);
  let threads = 0;
  for (const part of threaded) {
    const xml = (await source.text(part)) ?? "";
    const comments = xml.match(/<(?:\w+:)?threadedComment\b[^>]*>/g) ?? [];
    threads += comments.filter((tag) => !/\sparentId\s*=/.test(tag)).length;
  }
  add("threadedComment", threads, [...threaded, ...matching(PERSONS_PART)]);

  const controls = matching(CONTROL_PART);
  add("formControl", controls.length, controls);

  if (names.some((name) => VBA_PROJECT.test(name))) add("vbaProject", 1, matching(VBA_PART));

  return OMITTED_KINDS.flatMap((kind) => {
    const entry = found.get(kind);
    return entry === undefined ? [] : [{ kind, count: entry.count, parts: [...entry.parts].sort() }];
  });
}

const NOUNS: Readonly<Record<OmittedPartKind, readonly [string, string]>> = {
  chart: ["chart", "charts"],
  shape: ["shape or text box", "shapes or text boxes"],
  image: ["picture placed outside the cells", "pictures placed outside the cells"],
  pivotTable: ["pivot table", "pivot tables"],
  pivotCache: ["pivot table data cache", "pivot table data caches"],
  slicer: ["slicer", "slicers"],
  timeline: ["timeline", "timelines"],
  threadedComment: ["threaded comment", "threaded comments"],
  formControl: ["form control", "form controls"],
  vbaProject: ["macro project (VBA)", "macro projects (VBA)"],
};

/** "1 chart", "3 slicers", "the macro project (VBA)". */
export function omittedPartText(part: OmittedPart): string {
  if (part.kind === "vbaProject") return "the macro project (VBA)";
  const [one, many] = NOUNS[part.kind];
  return `${part.count.toLocaleString("en-US")} ${part.count === 1 ? one : many}`;
}

/** "1 chart, 2 shapes or text boxes, and the macro project (VBA)". */
export function omittedPartsText(parts: readonly OmittedPart[]): string {
  const items = parts.map(omittedPartText);
  if (items.length <= 1) return items.join("");
  if (items.length === 2) return `${items[0]} and ${items[1]}`;
  return `${items.slice(0, -1).join(", ")}, and ${items[items.length - 1]}`;
}

/** The EXPORT_OMITS_PARTS load warning for `parts` (non-empty). */
export function omittedPartsWarning(parts: readonly OmittedPart[]): string {
  return (
    `A copy downloaded from DreadSheet will not include: ${omittedPartsText(parts)}. ` +
    "DreadSheet writes the workbook again with ExcelJS, which cannot keep them. Your original file is never changed."
  );
}
