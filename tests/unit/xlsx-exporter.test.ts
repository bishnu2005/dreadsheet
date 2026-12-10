import { createHash } from "node:crypto";
import { readFile } from "node:fs/promises";
import path from "node:path";
import * as ExcelJS from "exceljs";
import JSZip from "jszip";
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  type CellKey,
  type CellRef,
  type CellScalar,
  type CellTrustEntry,
  DEMO_SEED,
  type FuzzDomain,
  type FuzzJobConfig,
  type PatchProposal,
  type VerificationReceipt,
  type WorkbookCell,
  type WorkbookModel,
} from "../../src/core/contracts";
import { compileRules, FIXTURE_RULE_SETS } from "../../src/core/ears-compiler";
import { DETERMINISTIC_TIME_LIMIT_MS, isFuzzPreError, runFuzzJob } from "../../src/core/fuzz-engine";
import { toScalar } from "../../src/core/hf-parity";
import { ENGINE_VERSIONS, isPatchVerifyError, synthesizePatch, verifyPatch } from "../../src/core/patch-verifier";
import { scalarEqual } from "../../src/core/scalar";
import { sha256Hex } from "../../src/core/sha256";
import { isLoadError, type LoadResult, loadWorkbook } from "../../src/core/workbook-adapter";
import {
  type ExportError,
  type ExportPatch,
  type ExportResult,
  exportPatched,
  isExportError,
} from "../../src/core/xlsx-exporter";
import { withoutWebCrypto } from "./support/web-crypto";

const FIXTURES_DIR = path.resolve(process.cwd(), "fixtures");
const CLOCK_TIME = "1970-01-01T00:00:00.000Z";
const clock = () => CLOCK_TIME;

afterEach(() => {
  vi.restoreAllMocks();
  vi.useRealTimers();
});

interface Loaded extends LoadResult {
  readonly bytes: Uint8Array;
}

type VerifiedPatch = Required<ExportPatch>;

async function loadBytes(bytes: Uint8Array, fileName: string): Promise<Loaded> {
  const result = await loadWorkbook(bytes, fileName);
  if (isLoadError(result)) throw new Error(`${fileName}: ${result.code} ${result.message}`);
  return { ...result, bytes };
}

async function loadFixture(fileName: string): Promise<Loaded> {
  return loadBytes(new Uint8Array(await readFile(path.join(FIXTURES_DIR, fileName))), fileName);
}

type BuiltCell = { address: string; value?: number; formula?: string; result?: number };

/** A one-sheet workbook "S" written by ExcelJS without calcProperties. */
async function loadBuilt(cells: readonly BuiltCell[]): Promise<Loaded> {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("S");
  for (const cell of cells) {
    sheet.getCell(cell.address).value =
      cell.formula !== undefined ? { formula: cell.formula, result: cell.result } : cell.value;
  }
  return loadBytes(new Uint8Array(await workbook.xlsx.writeBuffer()), "built.xlsx");
}

function cellsByKey(model: WorkbookModel): Map<CellKey, WorkbookCell> {
  const cells = new Map<CellKey, WorkbookCell>();
  for (const sheet of model.sheets) for (const cell of sheet.cells) cells.set(`${sheet.name}!${cell.ref.address}`, cell);
  return cells;
}

/** CellRef of a model cell given `Sheet!A1` or a defined name. */
function refOf(model: WorkbookModel, target: string): CellRef {
  const range = model.namedRanges.find((n) => n.name === target)?.range;
  const key = range === undefined ? target : range.replace(/\$/g, "");
  const cell = cellsByKey(model).get(key as CellKey);
  if (cell === undefined) throw new Error(`no model cell ${target}`);
  return cell.ref;
}

function entryOf(loaded: LoadResult, key: string): CellTrustEntry {
  const found = loaded.ledger.find((e) => `${e.ref.sheet}!${e.ref.address}` === key);
  if (found === undefined) throw new Error(`no ledger entry for ${key}`);
  return found;
}

const cents = (minCents: number, maxCents: number): FuzzDomain => ({ kind: "cents", minCents, maxCents });
const integer = (min: number, max: number): FuzzDomain => ({ kind: "integer", min, max });
type Domains = readonly (readonly [string, FuzzDomain])[];

const RUNWAY = "saas-runway.xlsx";
const RUNWAY_DOMAINS: Domains = [
  ["Revenue", cents(0, 100_000_000)],
  ["OpEx", cents(0, 100_000_000)],
];
const MARGIN = "unit-margin.xlsx";
const MARGIN_DOMAINS: Domains = [
  ["UnitsSold", integer(0, 1000)],
  ["Returns", integer(0, 1000)],
];
const LOAN = "loan-irr.xlsx";
// Whole-percent AnnualRate: HyperFormula 3.5 PMT returns #NUM! for tiny positive rates (task 8 finding).
const LOAN_DOMAINS: Domains = [
  ["Principal", cents(100_000, 100_000_000)],
  ["AnnualRate", cents(0, 25)],
  ["TermMonths", integer(0, 360)],
];
const EDGE = "ugly-edge-cases.xlsx";

function jobConfig(loaded: Loaded, texts: readonly string[], domains: Domains, jobId: string): FuzzJobConfig {
  const compiled = compileRules(texts, loaded.model, loaded.ledger);
  if ("error" in compiled) throw new Error(`${compiled.error.source}: ${compiled.error.message}`);
  return {
    jobId,
    mode: "explore",
    seed: DEMO_SEED,
    numRuns: 200,
    timeLimitMs: DETERMINISTIC_TIME_LIMIT_MS,
    inputs: domains.map(([target, domain]) => ({ ref: refOf(loaded.model, target), domain })),
    rules: compiled.asts,
  };
}

/** Fuzz, synthesize, and verify: the real pipeline that produces a `passed: true` receipt. */
async function verified(loaded: Loaded, texts: readonly string[], domains: Domains, jobId = "job-1"): Promise<VerifiedPatch> {
  const cfg = jobConfig(loaded, texts, domains, jobId);
  const summary = runFuzzJob(loaded.model, loaded.hf, loaded.ledger, cfg, clock);
  if (isFuzzPreError(summary)) throw new Error(`${summary.code}: ${summary.message}`);
  const synthesized = synthesizePatch(loaded.model, loaded.ledger, summary.failures, cfg.rules);
  if ("reason" in synthesized) throw new Error(`no patch: ${synthesized.reason}`);
  const receipt = await verifyPatch(loaded.model, synthesized.patch, cfg, clock);
  if (isPatchVerifyError(receipt)) throw new Error(`${receipt.code}: ${receipt.message}`);
  expect(receipt.passed).toBe(true);
  return { patch: synthesized.patch, receipt };
}

/** A patch for `target` that never went through the Patch_Verifier. */
function handPatch(model: WorkbookModel, target: string, afterFormula: string): PatchProposal {
  const ref = refOf(model, target);
  const before = cellsByKey(model).get(`${ref.sheet}!${ref.address}`)?.formula;
  if (before === undefined) throw new Error(`${target} holds no formula`);
  return {
    patchId: `patch:hand:${ref.sheet}!${ref.address}`,
    ruleId: "R1",
    target: ref,
    beforeFormula: before,
    afterFormula,
    rationale: "Hand-built patch for an exporter test.",
  };
}

/** A receipt the exporter accepts, written by hand: the exporter cannot tell it from a real one. */
function handReceipt(model: WorkbookModel, patch: PatchProposal): VerificationReceipt {
  return {
    patchId: patch.patchId,
    sourceSha256: model.sha256,
    seed: DEMO_SEED,
    numRuns: 200,
    ruleIdsChecked: ["R1"],
    passed: true,
    ledgerChanges: [],
    engines: { ...ENGINE_VERSIONS },
    createdAt: CLOCK_TIME,
  };
}

function exported(result: ExportResult | ExportError): ExportResult {
  if (isExportError(result)) throw new Error(`${result.code}: ${result.message}`);
  return result;
}

/** HyperFormula's value for `formula` on `sheet` of the workbook as loaded. */
function hfValueOf(loaded: Loaded, sheet: string, formula: string): CellScalar {
  const id = loaded.hf.getSheetId(sheet);
  if (id === undefined) throw new Error(sheet);
  const value = loaded.hf.calculateFormula(`=${formula}`, id);
  if (Array.isArray(value)) throw new Error(`${formula} returned an array`);
  return toScalar(value);
}

function expectSameCached(actual: CellScalar | undefined, expected: CellScalar | undefined, label: string): void {
  if (expected === undefined) {
    expect(actual, label).toBeUndefined();
    return;
  }
  expect(actual, label).toBeDefined();
  if (actual === undefined) return;
  expect(scalarEqual(actual, expected), `${label}: ${JSON.stringify(actual)} vs ${JSON.stringify(expected)}`).toBe(true);
}

/** Requirement 15.7: every non-patched cell, named range, and sheet name as in the original. */
function expectOnlyPatchedChanged(original: WorkbookModel, reloaded: WorkbookModel, patched: ReadonlySet<string>): void {
  const before = cellsByKey(original);
  const after = cellsByKey(reloaded);
  expect([...after.keys()].sort()).toEqual([...before.keys()].sort());
  for (const [key, cell] of before) {
    if (patched.has(key)) continue;
    const now = after.get(key);
    expect(now?.formula, key).toBe(cell.formula);
    expectSameCached(now?.cached, cell.cached, key);
  }
  expect(reloaded.namedRanges).toStrictEqual(original.namedRanges);
  expect(reloaded.sheets.map((s) => s.name)).toEqual(original.sheets.map((s) => s.name));
}

async function partText(zip: JSZip, name: string): Promise<string> {
  const file = zip.file(name);
  if (file === null) throw new Error(`package has no part ${name}`);
  return file.async("string");
}

function unescapeXml(text: string): string {
  return text
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

/** `<f>` and `<v>` text of one `<c r="...">` element in a worksheet part. */
function cellXml(sheetXml: string, address: string): { formula?: string; value?: string } {
  const match = new RegExp(`<c r="${address}"[^>]*>(.*?)</c>`).exec(sheetXml);
  if (match === null) throw new Error(`no <c r="${address}"> element`);
  const f = /<f(?:\s[^>]*)?>(.*?)<\/f>/.exec(match[1]);
  const v = /<v>(.*?)<\/v>/.exec(match[1]);
  return { formula: f === null ? undefined : unescapeXml(f[1]), value: v === null ? undefined : unescapeXml(v[1]) };
}

const FULL_CALC_ON_LOAD = /<calcPr\b[^>]*\bfullCalcOnLoad="1"/;

/** Spy (calling through) on ExcelJS's `Xlsx.prototype.writeBuffer`, the exporter's only write path. */
function spyOnXlsxWrite() {
  const prototype = Object.getPrototypeOf(new ExcelJS.Workbook().xlsx) as ExcelJS.Xlsx;
  return vi.spyOn(prototype, "writeBuffer");
}

describe("exportPatched refuses unverified patches with PATCH_NOT_VERIFIED (Req 15.2)", () => {
  interface RunwayCase {
    readonly loaded: Loaded;
    readonly verified: VerifiedPatch;
  }
  let pending: Promise<RunwayCase> | undefined;
  const runway = (): Promise<RunwayCase> =>
    (pending ??= (async () => {
      const loaded = await loadFixture(RUNWAY);
      return { loaded, verified: await verified(loaded, FIXTURE_RULE_SETS.get(RUNWAY) ?? [], RUNWAY_DOMAINS) };
    })());

  interface Refusal {
    readonly bytes?: Uint8Array;
    readonly patches: readonly ExportPatch[];
    readonly patchId?: string;
  }

  const CASES: readonly (readonly [string, (c: RunwayCase) => Promise<Refusal> | Refusal, string])[] = [
    [
      "a receipt with passed: false",
      ({ verified: { patch, receipt } }) => ({
        patches: [{ patch, receipt: { ...receipt, passed: false } }],
        patchId: patch.patchId,
      }),
      "did not pass verification",
    ],
    [
      "no receipt",
      ({ verified: { patch } }) => ({ patches: [{ patch }], patchId: patch.patchId }),
      "has no verification receipt",
    ],
    [
      "one unverified patch after a verified one",
      ({ loaded, verified: good }) => {
        const burn = handPatch(loaded.model, "MonthlyBurn", "MAX(0,OpEx-Revenue)");
        const failed = { ...handReceipt(loaded.model, burn), passed: false };
        return { patches: [good, { patch: burn, receipt: failed }], patchId: burn.patchId };
      },
      "did not pass verification",
    ],
    [
      "the receipt of another patch",
      ({ verified: { patch, receipt } }) => ({
        patches: [{ patch, receipt: { ...receipt, patchId: "patch:other" } }],
        patchId: patch.patchId,
      }),
      "carries the receipt of patch patch:other",
    ],
    [
      "a receipt issued for another workbook",
      ({ verified: { patch, receipt } }) => ({
        patches: [{ patch, receipt: { ...receipt, sourceSha256: "0".repeat(64) } }],
        patchId: patch.patchId,
      }),
      "verified against a different workbook",
    ],
    [
      "bytes other than the ones the model was loaded from",
      async ({ verified: good }) => ({ bytes: (await loadFixture(MARGIN)).bytes, patches: [good] }),
      "are not saas-runway.xlsx as loaded",
    ],
    ["an empty patch list", () => ({ patches: [] }), "No patch was supplied"],
    [
      "a beforeFormula the workbook does not hold",
      ({ verified: { patch, receipt } }) => ({
        patches: [{ patch: { ...patch, beforeFormula: "Cash/OpEx" }, receipt }],
        patchId: patch.patchId,
      }),
      "expects Runway!B5 to hold Cash/OpEx, but it holds Cash/MonthlyBurn",
    ],
    [
      "an afterFormula with a leading =",
      ({ verified: { patch, receipt } }) => ({
        patches: [{ patch: { ...patch, afterFormula: `=${patch.afterFormula}` }, receipt }],
        patchId: patch.patchId,
      }),
      'without a leading "="',
    ],
    [
      "two patches for one cell",
      ({ verified: good }) => ({ patches: [good, good], patchId: good.patch.patchId }),
      "both target Runway!B5",
    ],
  ];

  it.each(CASES)("refuses %s and writes zero bytes", async (_, build, message) => {
    const c = await runway();
    const refusal = await build(c);
    const write = spyOnXlsxWrite();
    const result = await exportPatched(refusal.bytes ?? c.loaded.bytes, c.loaded.model, refusal.patches);
    expect(result).toStrictEqual({
      code: "PATCH_NOT_VERIFIED",
      message: expect.stringContaining(message),
      ...(refusal.patchId === undefined ? {} : { patchId: refusal.patchId }),
    });
    expect(write).not.toHaveBeenCalled();
  });
});

const FIXTURE_CASES = [
  [RUNWAY, RUNWAY_DOMAINS, "Runway!B5"],
  [MARGIN, MARGIN_DOMAINS, "Margin!B6"],
  [LOAN, LOAN_DOMAINS, "Loan!B4"],
] as const;

interface FixtureExport {
  readonly loaded: Loaded;
  readonly patch: PatchProposal;
  readonly receipt: VerificationReceipt;
  readonly result: ExportResult;
}

const fixtureExports = new Map<string, Promise<FixtureExport>>();

/** Loads, fuzzes, patches, verifies, and exports one fixture once per test file. */
function exportFixture(fileName: string, domains: Domains): Promise<FixtureExport> {
  let pending = fixtureExports.get(fileName);
  if (pending === undefined) {
    pending = (async () => {
      const loaded = await loadFixture(fileName);
      const { patch, receipt } = await verified(loaded, FIXTURE_RULE_SETS.get(fileName) ?? [], domains);
      const result = exported(await exportPatched(loaded.bytes, loaded.model, [{ patch, receipt }]));
      return { loaded, patch, receipt, result };
    })();
    fixtureExports.set(fileName, pending);
  }
  return pending;
}

describe("exportPatched on the Fixture_Set (Req 15.1, 15.6-15.8)", () => {
  it.each(FIXTURE_CASES)(
    "%s: the reloaded workbook holds afterFormula with the HyperFormula value, and nothing else changed",
    async (fileName, domains, key) => {
      const { loaded, patch, receipt, result } = await exportFixture(fileName, domains);
      expect(`${patch.target.sheet}!${patch.target.address}`).toBe(key);

      // Req 15.1 and 1.2: a plain Uint8Array.
      expect(Object.getPrototypeOf(result.bytes)).toBe(Uint8Array.prototype);
      // Req 15.8: the receipt carries the SHA-256 of the returned bytes.
      expect(result.receipts).toStrictEqual([{ ...receipt, patchedSha256: await sha256Hex(result.bytes) }]);

      // Req 15.6
      const reloaded = await loadBytes(result.bytes, fileName);
      const cell = cellsByKey(reloaded.model).get(key);
      expect(cell?.formula).toBe(patch.afterFormula);
      expect(cell?.formulaKind).toBe("single");
      expectSameCached(cell?.cached, hfValueOf(loaded, patch.target.sheet, patch.afterFormula), key);
      expect(entryOf(reloaded, key).label).toBe("Verified");

      // Req 15.7
      expectOnlyPatchedChanged(loaded.model, reloaded.model, new Set([key]));
    },
  );
});

describe("exported package contents (Req 15.3, 15.5, 15.9)", () => {
  it.each(FIXTURE_CASES)(
    "%s: an .xlsx package with fullCalcOnLoad and the patched cell as <f>afterFormula</f><v>value</v>",
    async (fileName, domains) => {
      const { loaded, patch, result } = await exportFixture(fileName, domains);
      const zip = await JSZip.loadAsync(result.bytes);

      // Req 15.9: an OOXML spreadsheet package (zip local file header), never CSV.
      expect([...result.bytes.subarray(0, 4)]).toEqual([0x50, 0x4b, 0x03, 0x04]);
      expect(await partText(zip, "[Content_Types].xml")).toContain(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
      );
      // Req 15.5. ExcelJS does not read calcPr back, so this comes from the exporter, not the original.
      expect(await partText(zip, "xl/workbook.xml")).toMatch(FULL_CALC_ON_LOAD);

      // Req 15.3: the formula exactly as afterFormula (no leading "=", comma separators) and its HF value.
      const index = loaded.model.sheets.findIndex((s) => s.name === patch.target.sheet);
      const xml = cellXml(await partText(zip, `xl/worksheets/sheet${index + 1}.xml`), patch.target.address);
      expect(xml.formula).toBe(patch.afterFormula);
      expect(xml.value).toBeDefined();
      expect(Number(xml.value)).toBe(hfValueOf(loaded, patch.target.sheet, patch.afterFormula));
    },
  );

  it("sets fullCalcOnLoad even when the original workbook does not have it", async () => {
    const loaded = await loadBuilt([
      { address: "A1", value: 4 },
      { address: "B1", formula: "A1*2", result: 8 },
    ]);
    expect(await partText(await JSZip.loadAsync(loaded.bytes), "xl/workbook.xml")).not.toMatch(/fullCalcOnLoad/);
    const patch = handPatch(loaded.model, "S!B1", "MAX(0,A1*2)");
    const result = exported(await exportPatched(loaded.bytes, loaded.model, [{ patch, receipt: handReceipt(loaded.model, patch) }]));
    expect(await partText(await JSZip.loadAsync(result.bytes), "xl/workbook.xml")).toMatch(FULL_CALC_ON_LOAD);
  });
});

describe("cached result of every value kind (Req 15.3, 15.6; hand-built receipts)", () => {
  it.each([
    ["A1-4", 0],
    ["A1>3", true],
    ["A1>5", false],
    ['"x"&A1', "x4"],
    ["1/0", { kind: "error", code: "#DIV/0!" }],
    ["B1+1", { kind: "error", code: "#CALC!" }], // a cycle: HyperFormula CYCLE maps to #CALC! (open decision 2)
  ] as const)("%s is written with cached result %j", async (afterFormula, expected) => {
    const loaded = await loadBuilt([
      { address: "A1", value: 4 },
      { address: "B1", formula: "A1*2", result: 8 },
    ]);
    const patch = handPatch(loaded.model, "S!B1", afterFormula);
    const result = exported(await exportPatched(loaded.bytes, loaded.model, [{ patch, receipt: handReceipt(loaded.model, patch) }]));
    const reloaded = await loadBytes(result.bytes, "built.xlsx");
    const cell = cellsByKey(reloaded.model).get("S!B1");
    expect(cell?.formula).toBe(afterFormula);
    expect(cell?.cached).toStrictEqual(expected);
    expect(entryOf(reloaded, "S!B1").label).toBe("Verified");
  });
});

describe("shared formula groups (Req 15.4)", () => {
  const GROUP = ["Edge!C3", "Edge!C4", "Edge!C5", "Edge!C6"];

  /** A real verified clamp `MAX(0,B<row>*2)` for `Edge!C<row>`, a member of the C3:C6 group `B3*2`. */
  function groupPatch(loaded: Loaded, row: number): Promise<VerifiedPatch> {
    return verified(loaded, [`THE Edge!C${row} SHALL be >= 0`], [[`Edge!B${row}`, cents(-100_000, 100_000)]], `job-C${row}`);
  }

  it.each([
    ["the master", [3]],
    ["a child", [5]],
    ["the master and a child in one export", [3, 5]],
  ] as const)(
    "patching %s writes single formulas and keeps every other member's formula and value",
    async (_, rows) => {
      const loaded = await loadFixture(EDGE);
      const original = cellsByKey(loaded.model);
      expect(original.get("Edge!C3")?.formulaKind).toBe("sharedMaster");
      for (const key of GROUP.slice(1)) {
        expect(original.get(key as CellKey)).toMatchObject({ formulaKind: "sharedChild", sharedMaster: "C3" });
      }

      const patches: VerifiedPatch[] = [];
      for (const row of rows) patches.push(await groupPatch(loaded, row));
      expect(patches.map((p) => p.patch.afterFormula)).toEqual(rows.map((row) => `MAX(0,B${row}*2)`));

      const result = exported(await exportPatched(loaded.bytes, loaded.model, patches));
      const sha = await sha256Hex(result.bytes);
      expect(result.receipts.map((r) => r.patchedSha256)).toEqual(rows.map(() => sha));

      const reloaded = await loadBytes(result.bytes, EDGE);
      const cells = cellsByKey(reloaded.model);
      for (const row of rows) {
        const key = `Edge!C${row}`;
        expect(cells.get(key as CellKey)?.formula).toBe(`MAX(0,B${row}*2)`);
        expectSameCached(cells.get(key as CellKey)?.cached, hfValueOf(loaded, "Edge", `MAX(0,B${row}*2)`), key);
      }
      for (const key of GROUP) {
        expect(cells.get(key as CellKey)?.formulaKind, key).toBe("single");
        expect(entryOf(reloaded, key).label, key).toBe("Verified");
      }
      // Unpatched members keep their own B<row>*2, not a translation of the patched master.
      expectOnlyPatchedChanged(loaded.model, reloaded.model, new Set(rows.map((row) => `Edge!C${row}`)));
    },
  );
});

describe("exportPatched inputs and determinism (Req 1.2, 1.8)", () => {
  it("leaves the input bytes, WorkbookModel, and receipts unchanged, and accepts an ArrayBuffer", async () => {
    const loaded = await loadFixture(RUNWAY);
    const good = await verified(loaded, FIXTURE_RULE_SETS.get(RUNWAY) ?? [], RUNWAY_DOMAINS);
    const bytesSha = await sha256Hex(loaded.bytes);
    const modelBefore = structuredClone(loaded.model);
    const receiptBefore = structuredClone(good.receipt);

    const result = exported(await exportPatched(loaded.bytes, loaded.model, [good]));
    expect(await sha256Hex(loaded.bytes)).toBe(bytesSha);
    expect(loaded.model).toStrictEqual(modelBefore);
    expect(good.receipt).toStrictEqual(receiptBefore);
    expect("patchedSha256" in good.receipt).toBe(false);

    const buffer = loaded.bytes.slice().buffer;
    const fromBuffer = exported(await exportPatched(buffer, loaded.model, [good]));
    expect(fromBuffer.bytes).toEqual(result.bytes);
  });

  it("writes identical bytes whatever the wall clock says, dating every zip entry 1980-01-01", async () => {
    // Without docProps/core.xml dates ExcelJS would also write the current time there.
    const fixture = await loadFixture(RUNWAY);
    const source = await JSZip.loadAsync(fixture.bytes);
    const core = await partText(source, "docProps/core.xml");
    const undated = core.replace(/<dcterms:(created|modified)\b[^>]*>[^<]*<\/dcterms:\1>/g, "");
    expect(undated).not.toContain("dcterms:created");
    source.file("docProps/core.xml", undated);
    const loaded = await loadBytes(await source.generateAsync({ type: "uint8array", compression: "DEFLATE" }), RUNWAY);
    const patch = handPatch(loaded.model, "RunwayMonths", "IF(MonthlyBurn<=0,0,Cash/MonthlyBurn)");
    const patches = [{ patch, receipt: handReceipt(loaded.model, patch) }];

    vi.useFakeTimers({ toFake: ["Date"] });
    vi.setSystemTime(new Date("2031-05-06T07:08:09.000Z"));
    const first = exported(await exportPatched(loaded.bytes, loaded.model, patches));
    vi.setSystemTime(new Date("2042-11-12T13:14:15.000Z"));
    const second = exported(await exportPatched(loaded.bytes, loaded.model, patches));
    vi.useRealTimers();

    expect(second.bytes).toEqual(first.bytes);
    expect(second.receipts[0].patchedSha256).toBe(first.receipts[0].patchedSha256);
    const zip = await JSZip.loadAsync(first.bytes);
    expect(new Set(Object.values(zip.files).map((f) => f.date.toISOString()))).toEqual(
      new Set(["1980-01-01T00:00:00.000Z"]),
    );
    expect(await partText(zip, "docProps/core.xml")).toMatch(/<dcterms:created\b[^>]*>1980-01-01T00:00:00Z</);
  });
});

// Spec 02-loader-and-landing-fixes, Requirement 5.3: WHILE crypto.subtle is unavailable, THE Xlsx_Exporter SHALL write
// the same bytes and receipts as when it is available. (The "Req 15.x" numbers above belong to spec 01-engine-core.)
describe("exportPatched without Web Crypto (02-loader-and-landing-fixes, Requirement 5.3)", () => {
  it("Requirement 5.3: a verified saas-runway.xlsx patch exports to the same bytes and receipts without crypto.subtle", async () => {
    const loaded = await loadFixture(RUNWAY);
    // One verified patch for both exports. Its receipt is dated by the fixed clock, so the receipts can be compared.
    const good = await verified(loaded, FIXTURE_RULE_SETS.get(RUNWAY) ?? [], RUNWAY_DOMAINS);

    const withCrypto = exported(await exportPatched(loaded.bytes, loaded.model, [good]));
    // Without Web Crypto the exporter hashes the input in JavaScript and refuses the export unless that digest equals
    // `model.sha256`, which the loader computed with Web Crypto.
    const withoutCrypto = exported(await withoutWebCrypto(() => exportPatched(loaded.bytes, loaded.model, [good])));

    expect(Buffer.from(withoutCrypto.bytes).equals(Buffer.from(withCrypto.bytes)), "the bytes written without Web Crypto").toBe(true);
    expect(withoutCrypto.receipts).toStrictEqual(withCrypto.receipts);
    expect(withCrypto.receipts).toHaveLength(1);
    expect(withCrypto.receipts[0].patchedSha256).toBe(createHash("sha256").update(withCrypto.bytes).digest("hex"));
  });
});
