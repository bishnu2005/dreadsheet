/**
 * Workbook_Census and the loader on valid packages whose part names are not Excel's, and on the
 * workbook from the bug report (spec 02-loader-and-landing-fixes, Requirements 1 to 6).
 *
 * One ExcelJS workbook is rewritten into the variants the spec lists: a leading "/", other letter
 * case, a workbook part named in `_rels/.rels`, a relocated `xl/` folder, single-quoted attribute
 * values, and links named the way openpyxl writes them. Each must load into the same model and
 * Trust Ledger as the bytes ExcelJS wrote, with the census counting the cells ExcelJS loads. Also
 * covered: the Regression_Workbook with and without Web Crypto, zips that hold no workbook part,
 * which cause a load error names, and edited copies of renamed packages.
 */
import { createHash } from "node:crypto";
import { readdirSync } from "node:fs";
import { readFile } from "node:fs/promises";
import path from "node:path";
import * as ExcelJS from "exceljs";
import * as fc from "fast-check";
import JSZip from "jszip";
import { describe, expect, it, vi } from "vitest";
import { type CellRef, CONTRACTS_VERSION, MAX_CELLS, type WorkbookCell, type WorkbookModel } from "../../src/core/contracts";
import { isLoadError, type LoadError, type LoadResult, loadWorkbook } from "../../src/core/workbook-adapter";
import { countNonEmptyCells, excelJsBytes, openPackage } from "../../src/core/workbook-census";
import { LOAD_MESSAGES } from "../../src/core/workbook-signature";
import { type ExportResult, exportEdited, isExportError } from "../../src/core/xlsx-exporter";
import { Session } from "../../src/worker/session";
import { bytesOf } from "./support/flow";
import { withoutWebCrypto } from "./support/web-crypto";

const SLOW = 120_000;
const FILE_NAME = "plan.xlsx";
const NOTE = "Plan figure for FY26";
const HYPERLINK = "https://example.com/plan";
/** Library and runtime text a user must never see (as in hostile-files.test.ts). */
const RAW_INTERNALS = /jszip|central directory|corrupted zip|date1904|typeerror|cannot read properties/i;

const REGRESSION_NAME = "05-global-budget-85k.partially-patched.xlsx";
const REGRESSION_PATH = path.resolve(process.cwd(), "tests/regression-workbooks", REGRESSION_NAME);
const REGRESSION_SHA256 = "a7c8957becb31d8237ec23a11a99dbac58d2df001cefb5cbe16f1807655529d4";
const REGRESSION_SHEETS = ["APAC", "EMEA", "AMER", "LATAM", "FX_Rates", "Consolidated_HQ"];
const HOSTILE_DIR = path.resolve(process.cwd(), "tests/stress-workbooks/08-hostile-and-security-suite");

/** A 1x1 PNG, as ExcelJS takes an image in base64. */
const PNG = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==";

/**
 * The test workbook as ExcelJS writes it: text (shared strings), number formats (styles), a
 * formula on each sheet with cross-sheet references, a defined name, a merged range, a note, a
 * table, an image, and a hyperlink. Fixed dates keep the bytes independent of the clock.
 */
async function buildWorkbook(): Promise<Uint8Array> {
  const workbook = new ExcelJS.Workbook();
  workbook.created = new Date(Date.UTC(2026, 0, 1));
  workbook.modified = new Date(Date.UTC(2026, 0, 1));
  const inputs = workbook.addWorksheet("Inputs");
  inputs.getCell("A1").value = "Revenue";
  inputs.getCell("A1").note = NOTE;
  inputs.getCell("B1").value = 1200;
  inputs.getCell("A2").value = "Cost";
  inputs.getCell("B2").value = 700;
  for (const address of ["B1", "B2"]) inputs.getCell(address).numFmt = "#,##0.00";
  inputs.getCell("A3").value = "Margin";
  inputs.getCell("B3").value = { formula: "B1-B2", result: 500 };
  inputs.getCell("D1").value = "Summary";
  inputs.mergeCells("D1:E1");
  inputs.getCell("A5").value = { text: "Plan notes", hyperlink: HYPERLINK };
  inputs.addTable({
    name: "Rates",
    ref: "G1",
    columns: [{ name: "Region" }, { name: "Rate" }],
    rows: [
      ["EU", 0.2],
      ["US", 0.1],
    ],
  });
  inputs.addImage(workbook.addImage({ base64: PNG, extension: "png" }), "D3:E5");
  const model = workbook.addWorksheet("Model");
  model.getCell("A1").value = "Margin x2";
  model.getCell("B1").value = { formula: "Inputs!B3*2", result: 1000 };
  model.getCell("A2").value = "Margin share";
  model.getCell("B2").value = { formula: "Margin/Inputs!B1", result: 500 / 1200 };
  model.getCell("A3").value = "Revenue and cost";
  model.getCell("B3").value = { formula: "SUM(Inputs!B1:B2)", result: 1900 };
  workbook.definedNames.add("Inputs!$B$3", "Margin");
  return new Uint8Array(await workbook.xlsx.writeBuffer());
}

let built: Promise<Uint8Array> | undefined;

/** The test workbook's bytes, built once; every caller gets a private copy. */
async function baseBytes(): Promise<Uint8Array> {
  built ??= buildWorkbook();
  return (await built).slice();
}

function loaded(result: LoadResult | LoadError): LoadResult {
  if (isLoadError(result)) throw new Error(`unexpected ${result.code}: ${result.message}`);
  return result;
}

/** `loadWorkbook` must resolve (never throw) with a LoadError. */
async function loadError(bytes: Uint8Array, fileName = FILE_NAME): Promise<LoadError> {
  const result = await loadWorkbook(bytes, fileName);
  if (!isLoadError(result)) {
    result.hf.destroy();
    throw new Error("expected a LoadError");
  }
  return result;
}

/** What part names must not change: the whole model but the bytes' length and digest, and every ledger entry. */
function comparable(result: LoadResult): { readonly model: WorkbookModel; readonly ledger: LoadResult["ledger"] } {
  return { model: { ...result.model, byteLength: 0, sha256: "" }, ledger: result.ledger };
}

type Comparable = ReturnType<typeof comparable>;

/** Loads `bytes`, checks that the census counts the cells ExcelJS loaded (Requirement 1.6), and keeps what `comparable` keeps. */
async function loadComparable(bytes: Uint8Array): Promise<Comparable> {
  const pkg = await openPackage(bytes.slice());
  if (pkg === undefined) throw new Error("jszip could not open the package");
  const result = loaded(await loadWorkbook(bytes, FILE_NAME));
  try {
    expect(await countNonEmptyCells(pkg, MAX_CELLS)).toBe(result.model.nonEmptyCellCount);
    return comparable(result);
  } finally {
    result.hf.destroy();
  }
}

let reference: Promise<Comparable> | undefined;

/** The model and ledger of the bytes ExcelJS wrote, loaded once. */
function referenceModel(): Promise<Comparable> {
  reference ??= baseBytes().then(loadComparable);
  return reference;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null;
}

function noteText(note: unknown): string | undefined {
  if (typeof note === "string") return note;
  if (!isRecord(note) || !Array.isArray(note.texts)) return undefined;
  return note.texts.map((text: unknown) => (isRecord(text) && typeof text.text === "string" ? text.text : "")).join("");
}

interface ExcelJsView {
  readonly sheets: readonly string[];
  readonly note: string | undefined;
  readonly tables: readonly string[];
  readonly images: number;
  readonly hyperlink: string | undefined;
}

/** What ExcelJS reads from the bytes the adapter hands it: the sheets, and the note, table, image, and hyperlink on Inputs. */
async function excelJsView(bytes: Uint8Array): Promise<ExcelJsView> {
  const pkg = await openPackage(bytes.slice());
  if (pkg === undefined) throw new Error("jszip could not open the package");
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load((await excelJsBytes(pkg, bytes)) as unknown as Parameters<ExcelJS.Xlsx["load"]>[0]);
  const sheet = workbook.getWorksheet("Inputs");
  if (sheet === undefined) throw new Error("ExcelJS has no Inputs sheet");
  // ExcelJS 4.4 returns an array of tables, whatever its typings say.
  const tables: unknown = sheet.getTables();
  const hyperlink: unknown = sheet.getCell("A5").hyperlink;
  return {
    sheets: workbook.worksheets.map((worksheet) => worksheet.name),
    note: noteText(sheet.getCell("A1").note),
    tables: Array.isArray(tables) ? tables.map((table: unknown) => (isRecord(table) && typeof table.name === "string" ? table.name : "?")) : [],
    images: sheet.getImages().length,
    hyperlink: typeof hyperlink === "string" ? hyperlink : undefined,
  };
}

const BASE_VIEW: ExcelJsView = { sheets: ["Inputs", "Model"], note: NOTE, tables: ["Rates"], images: 1, hyperlink: HYPERLINK };

/** Parts whose text a rewrite may change. */
const TEXT_PART = /\.(?:xml|rels|vml)$/i;

interface Rewrite {
  /** New entry name for a stored name. */
  readonly rename?: (name: string) => string;
  /** New text of an XML, `.rels`, or VML part, by its stored name. */
  readonly text?: (name: string, xml: string) => string;
  /** Leaves out the entries it returns true for. */
  readonly drop?: (name: string) => boolean;
  /** Entries to add, by name. */
  readonly add?: Readonly<Record<string, string>>;
}

/** `bytes` with entries renamed, XML rewritten, and entries dropped or added. Folder entries are left out. */
async function rewritePackage(bytes: Uint8Array, rewrite: Rewrite): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  const out = new JSZip();
  for (const entry of Object.values(zip.files)) {
    if (entry.dir || rewrite.drop?.(entry.name) === true) continue;
    const name = rewrite.rename?.(entry.name) ?? entry.name;
    const content =
      rewrite.text !== undefined && TEXT_PART.test(entry.name)
        ? rewrite.text(entry.name, await entry.async("string"))
        : await entry.async("uint8array");
    out.file(name, content, { createFolders: false });
  }
  for (const [name, text] of Object.entries(rewrite.add ?? {})) out.file(name, text, { createFolders: false });
  return out.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/** Entry names as stored, folders left out. */
async function entryNames(bytes: Uint8Array): Promise<string[]> {
  const zip = await JSZip.loadAsync(bytes);
  return Object.keys(zip.files).filter((name) => !zip.files[name].dir);
}

async function partText(bytes: Uint8Array, name: string): Promise<string> {
  const file = (await JSZip.loadAsync(bytes)).file(name);
  if (file === null) throw new Error(`the package has no part ${name}`);
  return file.async("string");
}

async function zipOf(files: Readonly<Record<string, string>>): Promise<Uint8Array> {
  const zip = new JSZip();
  for (const [name, text] of Object.entries(files)) zip.file(name, text, { createFolders: false });
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/** `xml` with each internal relationship target replaced by `map(target)`; external targets stay. */
function retarget(xml: string, map: (target: string) => string): string {
  return xml.replace(/<Relationship\b[^>]*>/g, (element) =>
    /\bTargetMode\s*=\s*["']External["']/.test(element)
      ? element
      : element.replace(/\bTarget="([^"]*)"/, (_match: string, target: string) => `Target="${map(target)}"`),
  );
}

/** A `text` rewrite that maps the targets of the listed `.rels` parts and leaves every other part alone. */
function retargetParts(targets: Readonly<Record<string, Readonly<Record<string, string>>>>): (name: string, xml: string) => string {
  return (name, xml) => {
    const map = targets[name];
    return map === undefined ? xml : retarget(xml, (target) => map[target] ?? target);
  };
}

/** A `rename` from a fixed map; any other name is kept. */
function renames(map: Readonly<Record<string, string>>): (name: string) => string {
  return (name) => map[name] ?? name;
}

/** `xl/worksheets/sheet1.xml` -> `xl/Worksheets/Sheet1.xml`: a capital first letter on every path segment but `xl`, `.`, `..`, `_rels`, and `[Content_Types].xml`. */
function mixedCase(name: string): string {
  return name
    .split("/")
    .map((segment) => (segment === "xl" || /^[._[]/.test(segment) ? segment : segment.charAt(0).toUpperCase() + segment.slice(1)))
    .join("/");
}

/** The `xl/` folder as `spreadsheet/`, the workbook part as `main.xml`, and worksheet N as `pageN.xml`. */
function relocated(name: string): string {
  if (name === "xl/workbook.xml") return "spreadsheet/main.xml";
  if (name === "xl/_rels/workbook.xml.rels") return "spreadsheet/_rels/main.xml.rels";
  return name.replace(/^xl\/worksheets\/(_rels\/)?sheet(\d+)\.xml/, "xl/worksheets/$1page$2.xml").replace(/^xl\//, "spreadsheet/");
}

/** Every double-quoted attribute value in single quotes. */
function singleQuoted(xml: string): string {
  return xml.replace(/(\s[\w:.-]+\s*=\s*)"([^"']*)"/g, "$1'$2'");
}

const SHEET1_RELS = "xl/worksheets/_rels/sheet1.xml.rels";

interface Variant {
  readonly name: string;
  readonly rewrite: Rewrite;
  /** Entries the rewrite must have produced, and text one of them must hold, so a variant is never the original by mistake. */
  readonly expect: readonly (readonly [part: string, text: string])[];
  /** ExcelJS gets a renamed copy (`excelJsPlan` is defined). */
  readonly plan: boolean;
  /** The image's media part keeps a name ExcelJS reads; media keep their names (design.md, Decision 3). */
  readonly image: boolean;
}

const LEADING_SLASH: Variant = {
  name: "a leading / on every entry",
  rewrite: { rename: (name) => `/${name}` },
  expect: [
    ["/_rels/.rels", "xl/workbook.xml"],
    ["/xl/workbook.xml", "<sheet "],
    ["/xl/worksheets/sheet2.xml", "<sheetData"],
  ],
  plan: false,
  image: true,
};

const UPPER_FOLDER: Variant = {
  name: "an XL/ folder with lower-case relationship targets",
  rewrite: { rename: (name) => name.replace(/^xl\//, "XL/") },
  expect: [
    ["XL/workbook.xml", "<sheet "],
    ["XL/_rels/workbook.xml.rels", 'Target="worksheets/sheet1.xml"'],
    ["XL/worksheets/_rels/sheet1.xml.rels", 'Target="../comments1.xml"'],
  ],
  plan: true,
  image: false,
};

const MIXED_CASE: Variant = {
  name: "mixed-case part names with matching targets",
  rewrite: { rename: mixedCase, text: (name, xml) => (name.endsWith(".rels") ? retarget(xml, mixedCase) : xml) },
  expect: [
    ["_rels/.rels", 'Target="xl/Workbook.xml"'],
    ["xl/_rels/Workbook.xml.rels", 'Target="Worksheets/Sheet1.xml"'],
    ["xl/Worksheets/_rels/Sheet1.xml.rels", 'Target="../Comments1.xml"'],
    ["xl/SharedStrings.xml", "Revenue"],
    ["xl/Tables/Table1.xml", "Rates"],
  ],
  plan: true,
  image: false,
};

const WORKBOOK_ELSEWHERE: Variant = {
  name: "the workbook part at xl/book.xml, named in _rels/.rels",
  rewrite: {
    rename: renames({ "xl/workbook.xml": "xl/book.xml", "xl/_rels/workbook.xml.rels": "xl/_rels/book.xml.rels" }),
    text: retargetParts({ "_rels/.rels": { "xl/workbook.xml": "xl/book.xml" } }),
  },
  expect: [
    ["_rels/.rels", 'Target="xl/book.xml"'],
    ["xl/book.xml", "<sheet "],
    ["xl/_rels/book.xml.rels", 'Target="worksheets/sheet1.xml"'],
  ],
  plan: true,
  image: true,
};

const RELOCATED: Variant = {
  name: "the xl/ folder moved to spreadsheet/ with main.xml and page1.xml",
  rewrite: {
    rename: relocated,
    text: retargetParts({
      "_rels/.rels": { "xl/workbook.xml": "spreadsheet/main.xml" },
      "xl/_rels/workbook.xml.rels": { "worksheets/sheet1.xml": "worksheets/page1.xml", "worksheets/sheet2.xml": "worksheets/page2.xml" },
    }),
  },
  expect: [
    ["_rels/.rels", 'Target="spreadsheet/main.xml"'],
    ["spreadsheet/_rels/main.xml.rels", 'Target="worksheets/page2.xml"'],
    ["spreadsheet/worksheets/page1.xml", "<sheetData"],
    ["spreadsheet/worksheets/_rels/page1.xml.rels", 'Target="../tables/table1.xml"'],
    ["spreadsheet/comments1.xml", NOTE],
  ],
  plan: true,
  image: false,
};

const SINGLE_QUOTED: Variant = {
  name: "single-quoted attribute values in the workbook and relationship XML",
  rewrite: { text: (name, xml) => (name === "xl/workbook.xml" || name.endsWith(".rels") ? singleQuoted(xml) : xml) },
  expect: [
    ["xl/workbook.xml", "<sheet sheetId='1' name='Inputs'"],
    ["xl/_rels/workbook.xml.rels", "Target='worksheets/sheet1.xml'"],
    [SHEET1_RELS, "Target='../comments1.xml'"],
  ],
  plan: false,
  image: true,
};

const OPENPYXL_LINKS: Variant = {
  name: "the note and the table named as openpyxl writes them",
  rewrite: {
    rename: renames({ "xl/comments1.xml": "xl/comments/comment1.xml", "xl/drawings/vmlDrawing1.vml": "xl/drawings/commentsDrawing1.vml" }),
    text: retargetParts({
      [SHEET1_RELS]: {
        "../comments1.xml": "/xl/comments/comment1.xml",
        "../drawings/vmlDrawing1.vml": "/xl/drawings/commentsDrawing1.vml",
        "../tables/table1.xml": "/xl/tables/table1.xml",
      },
    }),
  },
  expect: [
    [SHEET1_RELS, 'Target="/xl/comments/comment1.xml"'],
    [SHEET1_RELS, 'Target="/xl/drawings/commentsDrawing1.vml"'],
    [SHEET1_RELS, 'Target="/xl/tables/table1.xml"'],
    ["xl/comments/comment1.xml", NOTE],
    ["xl/drawings/commentsDrawing1.vml", "<v:shape"],
  ],
  plan: true,
  image: true,
};

const VARIANTS: readonly Variant[] = [LEADING_SLASH, UPPER_FOLDER, MIXED_CASE, WORKBOOK_ELSEWHERE, RELOCATED, SINGLE_QUOTED, OPENPYXL_LINKS];

/** A variant's bytes, after checking that the rewrite produced what the variant says. */
async function variantBytes(variant: Variant): Promise<Uint8Array> {
  const bytes = await rewritePackage(await baseBytes(), variant.rewrite);
  for (const [part, text] of variant.expect) expect(await partText(bytes, part), part).toContain(text);
  return bytes;
}

/** One entry's new name: a leading "/" or not, and each letter in upper or lower case. */
function renamedEntry(name: string): fc.Arbitrary<string> {
  return fc
    .tuple(fc.boolean(), fc.array(fc.boolean(), { minLength: name.length, maxLength: name.length }))
    .map(([slash, upper]) => `${slash ? "/" : ""}${[...name].map((ch, i) => (upper[i] ? ch.toUpperCase() : ch.toLowerCase())).join("")}`);
}

/** `bytes` with entry `names[i]` stored as `renamed[i]`. */
function renameEntries(bytes: Uint8Array, names: readonly string[], renamed: readonly string[]): Promise<Uint8Array> {
  const map = new Map(names.map((name, i) => [name, renamed[i]]));
  return rewritePackage(bytes, { rename: (name) => map.get(name) ?? name });
}

describe("an ExcelJS workbook and its renamed variants (Requirements 1.3, 1.4, 1.6, 1.7, 6.1)", () => {
  it("reads the bytes ExcelJS wrote as they are, with the note, table, image, and hyperlink", async () => {
    const bytes = await baseBytes();
    const pkg = await openPackage(bytes.slice());
    expect(pkg?.excelJsPlan).toBeUndefined();
    const { model, ledger } = await referenceModel();
    expect(model.sheets.map((sheet) => sheet.name)).toEqual(["Inputs", "Model"]);
    expect(model.sheets[0].merges).toEqual(["D1:E1"]);
    expect(model.namedRanges).toEqual([{ name: "Margin", range: "Inputs!$B$3" }]);
    expect(model.sheets[0].cells.find((cell) => cell.ref.address === "B1")?.numFmt).toBe("#,##0.00");
    expect([model.formulaCount, model.warnings]).toEqual([4, []]);
    expect(ledger.map((entry) => `${entry.ref.sheet}!${entry.ref.address} ${entry.label}`)).toEqual([
      "Inputs!B3 Verified",
      "Model!B1 Verified",
      "Model!B2 Verified",
      "Model!B3 Verified",
    ]);
    expect(await excelJsView(bytes)).toEqual(BASE_VIEW);
  });

  it.each(VARIANTS)(
    "loads $name into the same model and Trust Ledger",
    async (variant) => {
      const bytes = await variantBytes(variant);
      const pkg = await openPackage(bytes.slice());
      expect(pkg?.hasWorkbookPart).toBe(true);
      expect(pkg?.excelJsPlan !== undefined).toBe(variant.plan);
      expect(await loadComparable(bytes)).toEqual(await referenceModel());
      // The note, the table, and the hyperlink reach ExcelJS in every variant; the image where its media name is ExcelJS's.
      const { images, ...view } = await excelJsView(bytes);
      const { images: baseImages, ...base } = BASE_VIEW;
      expect(view).toEqual(base);
      if (variant.image) expect(images).toBe(baseImages);
    },
    SLOW,
  );

  it("uses xl/workbook.xml in any case when _rels/.rels is missing or names no workbook part (Requirement 1.5)", async () => {
    const base = await baseBytes();
    expect(await loadComparable(await rewritePackage(base, { drop: (name) => name === "_rels/.rels" }))).toEqual(await referenceModel());
    // The relationship names a part that is missing, then one that is a Word document.
    const extras: readonly Readonly<Record<string, string>>[] = [{}, { "word/document.xml": WORD_DOCUMENT }];
    for (const add of extras) {
      const bytes = await rewritePackage(base, {
        rename: (name) => name.replace(/^xl\//, "XL/"),
        text: retargetParts({ "_rels/.rels": { "xl/workbook.xml": "word/document.xml" } }),
        add,
      });
      expect(await partText(bytes, "_rels/.rels")).toContain('Target="word/document.xml"');
      expect(await loadComparable(bytes)).toEqual(await referenceModel());
    }
  });

  // Feature: 02-loader-and-landing-fixes, Property 1: Part names do not change the model.
  // Requirement 1.3: WHEN a Name_Variant_Package is loaded, THE Workbook_Adapter SHALL return the same sheets, cells,
  // cached values, formulas, defined names, and Trust Ledger labels as for the same package with Excel_Part_Names.
  // Requirement 1.6: THE Workbook_Census SHALL count the same worksheets and non-empty cells that ExcelJS loads from it.
  it(
    "Property 1: a leading / or other letter case on any entries gives the same model, counts, warnings, and ledger",
    async () => {
      const base = await baseBytes();
      const expected = await referenceModel();
      const names = await entryNames(base);
      await fc.assert(
        fc.asyncProperty(fc.tuple(...names.map(renamedEntry)), async (renamed) => {
          expect(await loadComparable(await renameEntries(base, names, renamed))).toEqual(expected);
        }),
        { seed: 4242, numRuns: 25 },
      );
    },
    SLOW,
  );
});

interface LinkCase {
  readonly name: string;
  readonly rewrite: Rewrite;
  /** ExcelJS 4.4 would miss the part in the package as it is, so it must get a renamed copy. */
  readonly plan: boolean;
}

const LINK_CASES: readonly LinkCase[] = [
  {
    name: "the note's comments named by an absolute target",
    rewrite: { text: retargetParts({ [SHEET1_RELS]: { "../comments1.xml": "/xl/comments1.xml" } }) },
    plan: true,
  },
  {
    name: "the note's VML drawing named by an absolute target",
    rewrite: { text: retargetParts({ [SHEET1_RELS]: { "../drawings/vmlDrawing1.vml": "/xl/drawings/vmlDrawing1.vml" } }) },
    plan: true,
  },
  {
    name: "the table named by an absolute target",
    rewrite: { text: retargetParts({ [SHEET1_RELS]: { "../tables/table1.xml": "/xl/tables/table1.xml" } }) },
    plan: true,
  },
  {
    name: "the drawing named by an absolute target, which ExcelJS finds by its file name",
    rewrite: { text: retargetParts({ [SHEET1_RELS]: { "../drawings/drawing1.xml": "/xl/drawings/drawing1.xml" } }) },
    plan: false,
  },
  { name: "the comments part in other letter case", rewrite: { rename: renames({ "xl/comments1.xml": "xl/Comments1.xml" }) }, plan: true },
  { name: "the VML drawing in other letter case", rewrite: { rename: renames({ "xl/drawings/vmlDrawing1.vml": "xl/drawings/VMLDrawing1.vml" }) }, plan: true },
  { name: "the table part in other letter case", rewrite: { rename: renames({ "xl/tables/table1.xml": "xl/tables/Table1.xml" }) }, plan: true },
  { name: "the drawing part in other letter case", rewrite: { rename: renames({ "xl/drawings/drawing1.xml": "xl/drawings/Drawing1.xml" }) }, plan: true },
  {
    name: "the drawing's relationships in other letter case",
    rewrite: { rename: renames({ "xl/drawings/_rels/drawing1.xml.rels": "xl/drawings/_rels/Drawing1.xml.rels" }) },
    plan: true,
  },
];

describe("links ExcelJS 4.4 looks up by its own names (Requirements 1.7, 1.8)", () => {
  it.each(LINK_CASES)(
    "loads $name with the note, table, image, and hyperlink",
    async ({ rewrite, plan }) => {
      const bytes = await rewritePackage(await baseBytes(), rewrite);
      const pkg = await openPackage(bytes.slice());
      expect(pkg?.excelJsPlan !== undefined).toBe(plan);
      expect(await loadComparable(bytes)).toEqual(await referenceModel());
      expect(await excelJsView(bytes)).toEqual(BASE_VIEW);
    },
    SLOW,
  );

  it(
    "gives no plan to any workbook in fixtures/, tests/stress-workbooks/, or tests/regression-workbooks/",
    async () => {
      const dirs = ["fixtures", "tests/stress-workbooks", "tests/stress-workbooks/08-hostile-and-security-suite", "tests/regression-workbooks"];
      let packages = 0;
      for (const dir of dirs) {
        const full = path.resolve(process.cwd(), dir);
        for (const name of readdirSync(full).filter((file) => /\.xls[xm]$/i.test(file))) {
          const bytes = new Uint8Array(await readFile(path.join(full, name)));
          const pkg = await openPackage(bytes.slice());
          if (pkg?.hasWorkbookPart !== true) continue;
          packages++;
          expect(pkg.excelJsPlan, `${dir}/${name}`).toBeUndefined();
          expect(Buffer.from(await excelJsBytes(pkg, bytes)).equals(Buffer.from(bytes)), `${dir}/${name}`).toBe(true);
        }
      }
      // 5 fixtures, 8 stress workbooks, 4 hostile files with a workbook part, and the Regression_Workbook.
      expect(packages).toBeGreaterThanOrEqual(18);
    },
    SLOW,
  );
});

function labelCounts(ledger: LoadResult["ledger"]): Record<string, number> {
  const counts: Record<string, number> = {};
  for (const entry of ledger) counts[entry.label] = (counts[entry.label] ?? 0) + 1;
  return counts;
}

describe("the Regression_Workbook (Requirements 1.2, 2.3, 6.2)", () => {
  it("is the reported file, byte for byte", async () => {
    const bytes = new Uint8Array(await readFile(REGRESSION_PATH));
    expect(bytes.byteLength).toBe(756_321);
    expect(createHash("sha256").update(bytes).digest("hex")).toBe(REGRESSION_SHA256);
  });

  it(
    "loads with its six sheets, 84,858 cells, 4,686 formulas, no warnings, and every formula Verified, with and without Web Crypto",
    async () => {
      const bytes = new Uint8Array(await readFile(REGRESSION_PATH));
      const withCrypto = loaded(await loadWorkbook(bytes, REGRESSION_NAME));
      try {
        const { model, ledger } = withCrypto;
        expect(model.sheets.map((sheet) => sheet.name)).toEqual(REGRESSION_SHEETS);
        expect([model.nonEmptyCellCount, model.formulaCount, model.warnings]).toEqual([84_858, 4_686, []]);
        expect([model.byteLength, model.sha256]).toEqual([756_321, REGRESSION_SHA256]);
        expect(labelCounts(ledger)).toEqual({ Verified: 4_686 });
        const pkg = await openPackage(bytes.slice());
        if (pkg === undefined) throw new Error("jszip could not open the Regression_Workbook");
        expect(await countNonEmptyCells(pkg, MAX_CELLS)).toBe(84_858);

        const without = loaded(await withoutWebCrypto(() => loadWorkbook(bytes, REGRESSION_NAME)));
        try {
          expect(without.model).toEqual(model);
          expect(without.ledger).toEqual(ledger);
        } finally {
          without.hf.destroy();
        }
      } finally {
        withCrypto.hf.destroy();
      }
    },
    SLOW,
  );

  it(
    "opens in a worker Session without Web Crypto, as on a page served over plain http",
    async () => {
      const session = new Session();
      try {
        const load = await withoutWebCrypto(async () => session.load(REGRESSION_NAME, await bytesOf(REGRESSION_PATH)));
        expect(load.model.sheets.map((sheet) => sheet.name)).toEqual(REGRESSION_SHEETS);
        expect([load.model.nonEmptyCellCount, load.model.formulaCount, load.model.sha256]).toEqual([84_858, 4_686, REGRESSION_SHA256]);
        expect(labelCounts(load.ledger)).toEqual({ Verified: 4_686 });
      } finally {
        session.dispose();
      }
    },
    SLOW,
  );
});

const CONTENT_TYPES = '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>';
const WORD_DOCUMENT = '<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>';
const PRESENTATION = '<?xml version="1.0"?><p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>';

/** A `_rels/.rels` whose officeDocument relationship names `target`. */
function rootRels(target: string): string {
  return (
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="${target}"/>` +
    "</Relationships>"
  );
}

interface Refusal {
  readonly name: string;
  readonly bytes: Uint8Array;
  readonly names: readonly string[];
  readonly message: string;
}

/** The hostile suite's Word, PowerPoint, and `.xlsb` zips, and the same kinds with a `_rels/.rels` that names their main part. */
async function refusalShapes(): Promise<Refusal[]> {
  const shape = async (name: string, bytes: Uint8Array, message: string): Promise<Refusal> => ({ name, bytes, names: await entryNames(bytes), message });
  const hostile = async (file: string) => new Uint8Array(await readFile(path.join(HOSTILE_DIR, file)));
  return [
    await shape("docx-renamed.xlsx", await hostile("docx-renamed.xlsx"), LOAD_MESSAGES.docx),
    await shape("pptx-renamed.xlsx", await hostile("pptx-renamed.xlsx"), LOAD_MESSAGES.pptx),
    await shape("xlsb-renamed.xlsx", await hostile("xlsb-renamed.xlsx"), LOAD_MESSAGES.xlsb),
    await shape(
      "a .docx with _rels/.rels",
      await zipOf({ "[Content_Types].xml": CONTENT_TYPES, "_rels/.rels": rootRels("word/document.xml"), "word/document.xml": WORD_DOCUMENT }),
      LOAD_MESSAGES.docx,
    ),
    await shape(
      "a .pptx with _rels/.rels",
      await zipOf({ "[Content_Types].xml": CONTENT_TYPES, "_rels/.rels": rootRels("ppt/presentation.xml"), "ppt/presentation.xml": PRESENTATION }),
      LOAD_MESSAGES.pptx,
    ),
    await shape(
      "an .xlsb with _rels/.rels",
      await zipOf({
        "[Content_Types].xml": CONTENT_TYPES,
        "_rels/.rels": rootRels("xl/workbook.bin"),
        "xl/workbook.bin": "\u0083\u0001",
        "xl/_rels/workbook.bin.rels": "<Relationships/>",
        "xl/worksheets/sheet1.bin": "\u0081\u0001",
      }),
      LOAD_MESSAGES.xlsb,
    ),
  ];
}

describe("zips that hold no workbook part (Requirements 3.3, 3.4, 3.8, 3.9, 6.3)", () => {
  it.each([
    [
      "a .docx with a leading / and upper-case names",
      { "/[CONTENT_TYPES].XML": CONTENT_TYPES, "/_RELS/.RELS": rootRels("WORD/DOCUMENT.XML"), "/WORD/DOCUMENT.XML": WORD_DOCUMENT },
      LOAD_MESSAGES.docx,
    ],
    ["an upper-case .pptx", { "[CONTENT_TYPES].XML": CONTENT_TYPES, "PPT/PRESENTATION.XML": PRESENTATION }, LOAD_MESSAGES.pptx],
    [
      "an .xlsb stored as XL/Workbook.bin",
      { "[Content_Types].xml": CONTENT_TYPES, "XL/Workbook.bin": "\u0083\u0001", "XL/Worksheets/Sheet1.bin": "\u0081\u0001" },
      LOAD_MESSAGES.xlsb,
    ],
    ["an empty zip", {}, LOAD_MESSAGES.zipNotWorkbook],
    [
      "a zip whose _rels/.rels names word/document.xml",
      { "[Content_Types].xml": CONTENT_TYPES, "_rels/.rels": rootRels("word/document.xml"), "word/document.xml": WORD_DOCUMENT },
      LOAD_MESSAGES.docx,
    ],
    [
      "a zip whose _rels/.rels names a word/document.xml it does not hold",
      { "[Content_Types].xml": CONTENT_TYPES, "_rels/.rels": rootRels("word/document.xml") },
      LOAD_MESSAGES.zipNotWorkbook,
    ],
  ] as const)("refuses %s with its message and no zip-library text", async (_what, files, message) => {
    const bytes = await zipOf(files);
    const names = await entryNames(bytes);
    expect(names).toEqual(Object.keys(files));
    const error = await loadError(bytes, "renamed.xlsx");
    expect(error).toEqual({ code: "PARSE_FAILED", message });
    expect(error.message).not.toMatch(RAW_INTERNALS);
  });

  // Feature: 02-loader-and-landing-fixes, Property 2: Part names do not change a refusal.
  // Requirement 3.4: IF the file is a zip that holds a Word document, a PowerPoint presentation, or an Excel Binary
  // Workbook and no SpreadsheetML workbook part, THEN THE Workbook_Adapter SHALL return PARSE_FAILED with the docx,
  // pptx, or xlsb Load_Message, whatever the letter case of its entry names and with or without a leading "/".
  it("Property 2: a leading / or other letter case on any entries gives the same Load_Message", async () => {
    const shapes = await refusalShapes();
    await fc.assert(
      fc.asyncProperty(
        fc.integer({ min: 0, max: shapes.length - 1 }).chain((index) => fc.tuple(fc.constant(index), fc.tuple(...shapes[index].names.map(renamedEntry)))),
        async ([index, renamed]) => {
          const shape = shapes[index];
          const error = await loadError(await renameEntries(shape.bytes, shape.names, renamed), "renamed.xlsx");
          expect(error, shape.name).toEqual({ code: "PARSE_FAILED", message: shape.message });
          expect(error.message).not.toMatch(RAW_INTERNALS);
        },
      ),
      { seed: 4242, numRuns: 50 },
    );
  });
});

describe("load errors name the right cause (Requirements 4.1, 4.2, 4.4, 6.4)", () => {
  it("returns PARSE_FAILED naming the damaged sheet part and the reason for a worksheet part with unclosed XML", async () => {
    const bytes = await rewritePackage(await baseBytes(), {
      // Drops the first cell's closing tag, so its row closes while the cell is still open.
      text: (name, xml) => (name === "xl/worksheets/sheet2.xml" ? xml.replace("</c>", "") : xml),
    });
    expect(await partText(bytes, "xl/worksheets/sheet2.xml")).not.toBe(await partText(await baseBytes(), "xl/worksheets/sheet2.xml"));
    // P0-3: the plain reason, not "not a valid .xlsx workbook".
    const error = await loadError(bytes);
    expect(error.code).toBe("PARSE_FAILED");
    expect(error.message).toMatch(/^This file is damaged: the part that holds sheet 2's cells \(xl\/worksheets\/sheet2\.xml\) closes <row> while <c> is still open\./);
    expect(error.message).not.toMatch(RAW_INTERNALS);
  });

  it("returns PARSE_FAILED with the unreadableWorkbook message when reading the workbook ExcelJS parsed throws", async () => {
    // Only the adapter reads `definedNames` (the last read of its read boundary); ExcelJS's load does not.
    const definedNames = vi.spyOn(ExcelJS.Workbook.prototype, "definedNames", "get").mockImplementation(() => {
      throw new TypeError("Cannot read properties of undefined (reading 'model')");
    });
    try {
      const error = await loadError(await baseBytes());
      expect(definedNames).toHaveBeenCalled();
      expect(error).toEqual({ code: "PARSE_FAILED", message: LOAD_MESSAGES.unreadableWorkbook });
      expect(error.message).not.toMatch(RAW_INTERNALS);
    } finally {
      definedNames.mockRestore();
    }
  });

  it("returns INTERNAL with the file name and the reason, and no Load_Message, when the SHA-256 digest is rejected", async () => {
    const digest = vi.spyOn(globalThis.crypto.subtle, "digest").mockRejectedValueOnce(new Error("the digest was refused"));
    try {
      const error = await loadError(await baseBytes(), "budget.xlsx");
      expect(digest).toHaveBeenCalledTimes(1);
      // P0-3: DreadSheet's own fault, said so, with one line to copy into a bug report.
      expect(error).toEqual({
        code: "INTERNAL",
        message:
          "DreadSheet read budget.xlsx but could not finish checking it. This is a fault in DreadSheet, not in your file. " +
          `To report it, copy this line: DS-LOAD-CHECK Error: the digest was refused [contracts ${CONTRACTS_VERSION}]`,
      });
      expect(Object.values(LOAD_MESSAGES)).not.toContain(error.message);
      expect(error.message).not.toMatch(/not a valid \.xlsx/);
    } finally {
      digest.mockRestore();
    }
    // The digest is computed again on the next load, which succeeds.
    loaded(await loadWorkbook(await baseBytes(), "budget.xlsx")).hf.destroy();
  });
});

const EDITED: CellRef = { sheet: "Inputs", address: "B2", row: 2, col: 2 };

function isEdited(cell: WorkbookCell): boolean {
  return cell.ref.sheet === EDITED.sheet && cell.ref.address === EDITED.address;
}

function cellsOf(model: WorkbookModel): WorkbookCell[] {
  return model.sheets.flatMap((sheet) => sheet.cells);
}

/** Loads `bytes` and saves a copy with Inputs!B2 set to 650, as "save a copy" of an edited workbook does. */
async function editedCopy(bytes: Uint8Array): Promise<ExportResult> {
  const result = loaded(await loadWorkbook(bytes, FILE_NAME));
  try {
    const written = await exportEdited(bytes, result.model, [{ ref: EDITED, value: 650 }]);
    if (isExportError(written)) throw new Error(`${written.code}: ${written.message}`);
    return written;
  } finally {
    result.hf.destroy();
  }
}

describe("edited copies of renamed packages (Requirements 5.1, 5.2, 6.6)", () => {
  it.each([MIXED_CASE, RELOCATED])(
    "saves a copy of $name with every sheet, the same bytes with and without Web Crypto",
    async (variant) => {
      const bytes = await variantBytes(variant);
      const withCrypto = await editedCopy(bytes);
      const withoutCrypto = await withoutWebCrypto(() => editedCopy(bytes));
      expect(Buffer.from(withoutCrypto.bytes).equals(Buffer.from(withCrypto.bytes))).toBe(true);
      expect(withoutCrypto.receipts).toEqual(withCrypto.receipts);

      // ExcelJS writes Excel's part names, so the copy opens as it is.
      expect((await openPackage(withCrypto.bytes.slice()))?.excelJsPlan).toBeUndefined();
      const { model: original } = await referenceModel();
      const copy = loaded(await loadWorkbook(withCrypto.bytes, "plan.edited.xlsx"));
      try {
        expect(copy.model.sheets.map((sheet) => sheet.name)).toEqual(["Inputs", "Model"]);
        expect(cellsOf(copy.model).find(isEdited)).toEqual({ ref: EDITED, cached: 650, numFmt: "#,##0.00" });
        expect(cellsOf(copy.model).filter((cell) => !isEdited(cell))).toEqual(cellsOf(original).filter((cell) => !isEdited(cell)));
        expect(copy.model.namedRanges).toEqual(original.namedRanges);
      } finally {
        copy.hf.destroy();
      }
      // The note, the table, and the hyperlink are written back; the image is not checked (media keep their names).
      expect(await excelJsView(withCrypto.bytes)).toMatchObject({ sheets: ["Inputs", "Model"], note: NOTE, tables: ["Rates"], hyperlink: HYPERLINK });
    },
    SLOW,
  );
});
