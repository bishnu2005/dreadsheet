import { readFile } from "node:fs/promises";
import path from "node:path";
import * as ExcelJS from "exceljs";
import * as fc from "fast-check";
import { type CellValue, DetailedCellError, ErrorType, HyperFormula, type RawCellContent } from "hyperformula";
import { describe, expect, it } from "vitest";
import {
  type CellKey,
  type CellRef,
  type CellScalar,
  DEMO_SEED,
  type EarsRuleAst,
  type FuzzAssignment,
  type FuzzDomain,
  type FuzzFailureReport,
  type FuzzInput,
  type FuzzJobConfig,
  type FuzzJobSummary,
  type PatchProposal,
  type VerificationReceipt,
  type WorkbookModel,
} from "../../src/core/contracts";
import { compileRules, FIXTURE_RULE_SETS } from "../../src/core/ears-compiler";
import {
  assignmentChecker,
  DETERMINISTIC_TIME_LIMIT_MS,
  isFuzzPreError,
  runFuzzJob,
} from "../../src/core/fuzz-engine";
import { type HfInstance, toScalar } from "../../src/core/hf-parity";
import { setRunBudget } from "../../src/core/run-budget";
import {
  ENGINE_VERSIONS,
  EXCELJS_VERSION,
  isPatchVerifyError,
  NO_AUTOMATIC_GUARD,
  type PatchVerifyError,
  synthesizePatch,
  type SynthesisResult,
  VERIFY_NUM_RUNS,
  verifyPatch,
} from "../../src/core/patch-verifier";
import { scalarEqual } from "../../src/core/scalar";
import { isLoadError, type LoadResult, loadWorkbook } from "../../src/core/workbook-adapter";

const FIXTURES_DIR = path.resolve(process.cwd(), "fixtures");
const CLOCK_TIME = "1970-01-01T00:00:00.000Z";
const clock = () => CLOCK_TIME;
/** Engine jargon that must not reach the user in a reason or a message. */
const JARGON = /counterexample|precedent|guard template|No_Errors|fuzz|fresh runs|HF_Instance|clamp/i;

async function loadFixture(fileName: string): Promise<LoadResult> {
  const bytes = await readFile(path.join(FIXTURES_DIR, fileName));
  const result = await loadWorkbook(bytes, fileName);
  if (isLoadError(result)) throw new Error(`${fileName}: ${result.code} ${result.message}`);
  return result;
}

type CellSpec = { address: string; value?: number | string; formula?: string; result?: number | string };

async function loadBuilt(sheets: Record<string, readonly CellSpec[]>): Promise<LoadResult> {
  const workbook = new ExcelJS.Workbook();
  for (const [name, cells] of Object.entries(sheets)) {
    const sheet = workbook.addWorksheet(name);
    for (const cell of cells) {
      if (cell.formula !== undefined) sheet.getCell(cell.address).value = { formula: cell.formula, result: cell.result };
      else if (cell.value !== undefined) sheet.getCell(cell.address).value = cell.value;
    }
  }
  const result = await loadWorkbook(new Uint8Array(await workbook.xlsx.writeBuffer()), "built.xlsx");
  if (isLoadError(result)) throw new Error(`${result.code} ${result.message}`);
  return result;
}

/** CellRef of a model cell given `Sheet!A1` or a defined name. */
function refOf(model: WorkbookModel, target: string): CellRef {
  const range = model.namedRanges.find((n) => n.name === target)?.range;
  const key = range === undefined ? target : range.replace(/\$/g, "");
  for (const sheet of model.sheets) {
    for (const cell of sheet.cells) if (`${sheet.name}!${cell.ref.address}` === key) return cell.ref;
  }
  throw new Error(`no model cell ${target}`);
}

function inputs(model: WorkbookModel, domains: readonly (readonly [string, FuzzDomain])[]): FuzzInput[] {
  return domains.map(([target, domain]) => ({ ref: refOf(model, target), domain }));
}

function rules(loaded: LoadResult, texts: readonly string[]): readonly EarsRuleAst[] {
  const compiled = compileRules(texts, loaded.model, loaded.ledger);
  if ("error" in compiled) throw new Error(`${compiled.error.source}: ${compiled.error.message}`);
  return compiled.asts;
}

function config(fields: Pick<FuzzJobConfig, "inputs" | "rules"> & Partial<FuzzJobConfig>): FuzzJobConfig {
  return {
    jobId: "job-1",
    mode: "explore",
    seed: DEMO_SEED,
    numRuns: 200,
    timeLimitMs: DETERMINISTIC_TIME_LIMIT_MS,
    ...fields,
  };
}

function run(loaded: LoadResult, cfg: FuzzJobConfig): FuzzJobSummary {
  const summary = runFuzzJob(loaded.model, loaded.hf, loaded.ledger, cfg, clock);
  if (isFuzzPreError(summary)) throw new Error(`${summary.code}: ${summary.message}`);
  return summary;
}

function patchOf(result: SynthesisResult): PatchProposal {
  if ("reason" in result) throw new Error(`no patch: ${result.reason}`);
  return result.patch;
}

function reasonOf(result: SynthesisResult): string {
  if ("patch" in result) throw new Error(`unexpected patch: ${result.patch.afterFormula}`);
  return result.reason;
}

async function receiptOf(loaded: LoadResult, patch: PatchProposal, cfg: FuzzJobConfig): Promise<VerificationReceipt> {
  const result = await verifyPatch(loaded.model, patch, cfg, clock);
  if (isPatchVerifyError(result)) throw new Error(`${result.code}: ${result.message}`);
  return result;
}

async function verifyError(loaded: LoadResult, patch: PatchProposal, cfg: FuzzJobConfig): Promise<PatchVerifyError> {
  const result = await verifyPatch(loaded.model, patch, cfg, clock);
  if (!isPatchVerifyError(result)) throw new Error(`expected a PatchVerifyError, got passed=${result.passed}`);
  return result;
}

/** Serialized content and value of every model cell, to compare before and after a call. */
function snapshot(loaded: LoadResult): Record<string, { content: unknown; value: CellScalar }> {
  const out: Record<string, { content: unknown; value: CellScalar }> = {};
  for (const sheet of loaded.model.sheets) {
    const id = loaded.hf.getSheetId(sheet.name);
    if (id === undefined) throw new Error(sheet.name);
    for (const cell of sheet.cells) {
      const address = { sheet: id, row: cell.ref.row - 1, col: cell.ref.col - 1 };
      out[`${sheet.name}!${cell.ref.address}`] = {
        content: loaded.hf.getCellSerialized(address),
        value: toScalar(loaded.hf.getCellValue(address)),
      };
    }
  }
  return out;
}

function sheetId(hf: HfInstance, name: string): number {
  const id = hf.getSheetId(name);
  if (id === undefined) throw new Error(name);
  return id;
}

/** A hand-built failure report: only `ruleId` and `counterexample` matter to the synthesizer. */
function report(ruleId: string, counterexample: FuzzAssignment): FuzzFailureReport {
  return {
    jobId: "job-1",
    ruleId,
    seed: DEMO_SEED,
    path: "0",
    numRuns: 1,
    numShrinks: 0,
    counterexample,
    observed: {},
    shrinkTrace: [{ depth: 0, assignment: counterexample, failed: true }],
    precedents: [],
    errorMessage: `Rule ${ruleId} failed.`,
  };
}

const cents = (minCents: number, maxCents: number): FuzzDomain => ({ kind: "cents", minCents, maxCents });
const integer = (min: number, max: number): FuzzDomain => ({ kind: "integer", min, max });

const RUNWAY = "saas-runway.xlsx";
const RUNWAY_DOMAINS = [
  ["Revenue", cents(0, 100_000_000)],
  ["OpEx", cents(0, 100_000_000)],
] as const;
const MARGIN = "unit-margin.xlsx";
// With seed 4242, [0, 1000] draws Returns = UnitsSold at run 16.
const MARGIN_DOMAINS = [
  ["UnitsSold", integer(0, 1000)],
  ["Returns", integer(0, 1000)],
] as const;
const LOAN = "loan-irr.xlsx";
// AnnualRate in whole percent (0.00 to 0.25). A `rate` double domain also draws tiny positive rates,
// where HyperFormula 3.5 PMT returns #NUM! (see the finding test below).
const LOAN_DOMAINS = [
  ["Principal", cents(100_000, 100_000_000)],
  ["AnnualRate", cents(0, 25)],
  ["TermMonths", integer(0, 360)],
] as const;

interface FixtureCase {
  readonly loaded: LoadResult;
  readonly cfg: FuzzJobConfig;
  readonly summary: FuzzJobSummary;
}

async function fixtureCase(
  fileName: string,
  domains: readonly (readonly [string, FuzzDomain])[],
  fields: Partial<FuzzJobConfig> = {},
): Promise<FixtureCase> {
  const loaded = await loadFixture(fileName);
  const texts = FIXTURE_RULE_SETS.get(fileName) ?? [];
  const cfg = config({ inputs: inputs(loaded.model, domains), rules: rules(loaded, texts), ...fields });
  return { loaded, cfg, summary: run(loaded, cfg) };
}

function synthesize(c: FixtureCase, guardFallback?: number, failures = c.summary.failures): SynthesisResult {
  return synthesizePatch(c.loaded.model, c.loaded.ledger, failures, c.cfg.rules, guardFallback);
}

const BLANKET_WRAPPER = /\b(?:IFERROR|IFNA|ISERROR)\s*\(/i;

describe("Patch_Synthesizer templates (Req 13.1-13.4, 13.7)", () => {
  it("saas-runway: one IF(MonthlyBurn<=0,...) guard addresses both the No_Errors and the >= 0 rule", async () => {
    const c = await fixtureCase(RUNWAY, RUNWAY_DOMAINS);
    expect(c.summary.failures.map((f) => f.ruleId)).toEqual(["R1", "R2"]);
    expect(patchOf(synthesize(c))).toStrictEqual({
      patchId: "patch:job-1:Runway!B5:R1+R2",
      ruleId: "R1",
      target: refOf(c.loaded.model, "RunwayMonths"),
      beforeFormula: "Cash/MonthlyBurn",
      afterFormula: "IF(MonthlyBurn<=0,0,Cash/MonthlyBurn)",
      rationale: "Return 0 when MonthlyBurn<=0 instead of dividing by a zero or negative MonthlyBurn (rules R1 and R2).",
    });
  });

  it.each(["R1", "R2"])(
    "saas-runway: %s alone gets the <=0 guard, since RunwayMonths is a Non_Negative_Division_Subject",
    async (ruleId) => {
      const c = await fixtureCase(RUNWAY, RUNWAY_DOMAINS);
      const only = c.summary.failures.filter((f) => f.ruleId === ruleId);
      const patch = patchOf(synthesize(c, undefined, only));
      expect(patch.afterFormula).toBe("IF(MonthlyBurn<=0,0,Cash/MonthlyBurn)");
      expect(patch.ruleId).toBe(ruleId);
      expect(patch.rationale).toContain(`(rule ${ruleId})`);
    },
  );

  it("unit-margin: IF(<denominator>=0,...) when only a No_Errors rule constrains the division", async () => {
    const c = await fixtureCase(MARGIN, MARGIN_DOMAINS);
    const [failure] = c.summary.failures;
    expect(failure.counterexample["Margin!B2"]).toBe(failure.counterexample["Margin!B1"]);
    const patch = patchOf(synthesize(c));
    expect(patch.afterFormula).toBe("IF((UnitsSold-Returns)=0,0,GrossProfit/(UnitsSold-Returns))");
    expect(patch.rationale).toBe("Return 0 when (UnitsSold-Returns)=0 instead of dividing by zero (rule R1).");
  });

  it("loan-irr: IF(TermMonths<=0,...) guards the PMT argument that causes #NUM!, not -Principal", async () => {
    const c = await fixtureCase(LOAN, LOAN_DOMAINS);
    const [failure] = c.summary.failures;
    expect(failure.counterexample["Loan!B3"]).toBe(0);
    // -Principal is <= 0 under every assignment, so picking any argument <= 0 would guard the wrong one.
    expect(failure.counterexample["Loan!B1"]).toBeGreaterThan(0);
    const patch = patchOf(synthesize(c));
    expect(patch.afterFormula).toBe("IF(TermMonths<=0,0,PMT(AnnualRate/12,TermMonths,-Principal))");
    expect(patch.rationale).toBe("Return 0 when TermMonths<=0 instead of letting PMT return #NUM! (rule R1).");
  });

  it("loan-irr: skips an argument that is <= 0 under the counterexample but does not cause the #NUM!", async () => {
    const loaded = await loadFixture(LOAN);
    const ruleSet = rules(loaded, ["THE Payment SHALL have no errors"]);
    // AnnualRate/12 and TermMonths are both 0; only TermMonths clears the error when given its loaded value.
    const failures = [report("R1", { "Loan!B1": 1000, "Loan!B2": 0, "Loan!B3": 0 })];
    const patch = patchOf(synthesizePatch(loaded.model, loaded.ledger, failures, ruleSet));
    expect(patch.afterFormula).toBe("IF(TermMonths<=0,0,PMT(AnnualRate/12,TermMonths,-Principal))");
  });
});

describe("Patch_Synthesizer bound clamps (Req 13.6)", () => {
  async function clampWorkbook(): Promise<LoadResult> {
    return loadBuilt({
      S: [
        { address: "A1", value: 5 },
        { address: "A2", value: 1 },
        { address: "B1", formula: "10/A1-A2", result: 1 },
        { address: "C1", formula: "A2-10", result: -9 },
      ],
    });
  }

  it("clamps a lower bound with MAX", async () => {
    const loaded = await clampWorkbook();
    const ruleSet = rules(loaded, ["THE S!C1 SHALL be >= -5"]);
    const patch = patchOf(synthesizePatch(loaded.model, loaded.ledger, [report("R1", { "S!A2": 0 })], ruleSet));
    expect(patch.afterFormula).toBe("MAX(-5,A2-10)");
    expect(patch.rationale).toBe("Keep S!C1 at or above -5 with MAX (rule R1).");
  });

  it("nests MAX and MIN inside the IF guard another failing rule needs on the same cell", async () => {
    const loaded = await clampWorkbook();
    const ruleSet = rules(loaded, [
      "THE S!B1 SHALL have no errors",
      "THE S!B1 SHALL be >= 0",
      "THE S!B1 SHALL be <= 5",
    ]);
    const failures = [
      report("R1", { "S!A1": 0, "S!A2": 0 }), // 10/0 -> #DIV/0!
      report("R2", { "S!A1": 1, "S!A2": 20 }), // -10
      report("R3", { "S!A1": 1, "S!A2": 0 }), // 10
    ];
    const patch = patchOf(synthesizePatch(loaded.model, loaded.ledger, failures, ruleSet));
    // B1 = 10/A1-A2 is not a Non_Negative_Division_Subject: its top-level operator is "-".
    expect(patch.afterFormula).toBe("IF(A1=0,0,MIN(5,MAX(0,10/A1-A2)))");
    expect(patch.rationale).toBe(
      "Return 0 when A1=0 instead of dividing by zero (rule R1), " +
        "keep S!B1 at or above 0 with MAX (rule R2), and keep S!B1 at or below 5 with MIN (rule R3).",
    );

    // The nested patch verifies end to end on a real fuzz job.
    const cfg = config({
      inputs: inputs(loaded.model, [
        ["S!A1", integer(0, 10)],
        ["S!A2", integer(0, 20)],
      ]),
      rules: ruleSet,
    });
    const receipt = await receiptOf(loaded, patch, cfg);
    expect(receipt.passed).toBe(true);
  });
});

describe("Guard_Fallback (Req 13.7, 13.8)", () => {
  it.each([
    [undefined, "IF(MonthlyBurn<=0,0,Cash/MonthlyBurn)", "Return 0 when"],
    [-1, "IF(MonthlyBurn<=0,-1,Cash/MonthlyBurn)", "Return -1 when"],
    [2.5, "IF(MonthlyBurn<=0,2.5,Cash/MonthlyBurn)", "Return 2.5 when"],
    [-0, "IF(MonthlyBurn<=0,0,Cash/MonthlyBurn)", "Return 0 when"],
  ])("fallback %s -> %s", async (fallback, afterFormula, opening) => {
    const c = await fixtureCase(RUNWAY, RUNWAY_DOMAINS);
    const patch = patchOf(synthesize(c, fallback));
    expect(patch.afterFormula).toBe(afterFormula);
    expect(patch.rationale.startsWith(opening)).toBe(true);
  });

  it("uses the supplied fallback in every IF guard", async () => {
    const loaded = await loadBuilt({
      S: [
        { address: "A1", value: 5 },
        { address: "A2", value: 1 },
        { address: "B1", formula: "10/A1+SQRT(A2)", result: 3 },
      ],
    });
    const ruleSet = rules(loaded, ["THE S!B1 SHALL have no errors", "WHEN S!A1 > 0 THE S!B1 SHALL have no errors"]);
    const failures = [report("R1", { "S!A1": 0, "S!A2": 1 }), report("R2", { "S!A1": 1, "S!A2": -4 })];
    const patch = patchOf(synthesizePatch(loaded.model, loaded.ledger, failures, ruleSet, 7));
    expect(patch.afterFormula).toBe("IF(A1=0,7,IF(A2<=0,7,10/A1+SQRT(A2)))");
  });

  it.each([Number.NaN, Number.POSITIVE_INFINITY])("returns a reason for the non-finite fallback %s", async (fallback) => {
    const c = await fixtureCase(RUNWAY, RUNWAY_DOMAINS);
    const reason = reasonOf(synthesize(c, fallback));
    expect(reason).toContain("rules R1 and R2");
    expect(reason).toContain("finite number");
  });
});

describe("Patch_Synthesizer output shape (Req 13.9-13.12)", () => {
  it.each([
    [RUNWAY, RUNWAY_DOMAINS, "MonthlyBurn<=0"],
    [MARGIN, MARGIN_DOMAINS, "(UnitsSold-Returns)=0"],
    [LOAN, LOAN_DOMAINS, "TermMonths<=0"],
  ] as const)("%s: explicit guards only, as written, accepted by HyperFormula", async (fileName, domains, condition) => {
    const c = await fixtureCase(fileName, domains);
    const patch = patchOf(synthesize(c));
    const { afterFormula, beforeFormula, rationale } = patch;

    expect(afterFormula).not.toMatch(BLANKET_WRAPPER);
    expect(afterFormula.startsWith("=")).toBe(false);
    expect(afterFormula).not.toContain(";");
    // The original expression and the guarded operands appear exactly as written in beforeFormula.
    expect(afterFormula).toBe(`IF(${condition},0,${beforeFormula})`);
    expect(beforeFormula).toContain(condition.replace(/(<=|=)0$/, ""));

    const hf = c.loaded.hf;
    expect(hf.validateFormula(`=${afterFormula}`)).toBe(true);
    const value = hf.calculateFormula(`=${afterFormula}`, sheetId(hf, patch.target.sheet));
    expect(value instanceof DetailedCellError && value.type === ErrorType.NAME).toBe(false);

    // One sentence naming the guarded condition and every failing rule id.
    expect(rationale.endsWith(".")).toBe(true);
    // Excel error codes such as #NUM! end in "!" without ending the sentence.
    expect(rationale.slice(0, -1).replace(/#[A-Z0-9/]+[!?]?/g, "#ERR")).not.toMatch(/[.!?]\s/);
    expect(rationale).toContain(condition);
    for (const failure of c.summary.failures) expect(rationale).toContain(failure.ruleId);
  });
});

describe("Patch_Synthesizer misses (Req 13.13)", () => {
  async function missWorkbook(): Promise<LoadResult> {
    return loadBuilt({
      S: [
        { address: "A1", value: 4 },
        { address: "A2", value: "x" },
        { address: "B1", formula: "A1*2", result: 8 },
        { address: "B2", formula: "-A1", result: -4 },
        { address: "B3", formula: "A1&A2", result: "4x" },
        { address: "B4", formula: "A1-10", result: -6 },
        { address: "B5", formula: "1/A1", result: 0.25 },
        { address: "B6", formula: "B5+1", result: 1.25 },
        { address: "B7", formula: "A1+A2", result: 0 },
      ],
    });
  }

  it.each([
    ["THE S!B1 SHALL equal the sum of S!A1", { "S!A1": 1 }, "automatic fixes cover only"],
    ["THE S!B2 SHALL be non-decreasing in S!A1", { "S!A1": 1 }, "automatic fixes cover only"],
    ["THE S!B7 SHALL have no errors", { "S!A1": 1 }, "#VALUE!"],
    ["THE S!B4 SHALL be > 0", { "S!A1": 3 }, "strictly"],
    ["THE S!B4 SHALL be = 0", { "S!A1": 3 }, "not a lower or upper bound"],
    ["THE S!B3 SHALL be >= 0", { "S!A1": 3 }, "not a number"],
    ["THE S!B6 SHALL have no errors", { "S!A1": 0 }, "a cell this formula reads"],
  ] as const)("%s has no template, and the reason names the rule in plain words", async (text, counterexample, why) => {
    const loaded = await missWorkbook();
    const ruleSet = rules(loaded, [text]);
    const result = synthesizePatch(loaded.model, loaded.ledger, [report("R1", counterexample)], ruleSet);
    const reason = reasonOf(result);
    expect(reason).toContain("rule R1");
    expect(reason).toContain(why);
    expect(reason).not.toMatch(JARGON);
    expect(reason.endsWith(".")).toBe(true);
  });

  it("returns a reason for a real Conservation failure found by the fuzz engine", async () => {
    const loaded = await missWorkbook();
    const cfg = config({
      inputs: inputs(loaded.model, [["S!A1", integer(-100, 100)]]),
      rules: rules(loaded, ["THE S!B1 SHALL equal the sum of S!A1"]),
    });
    const summary = run(loaded, cfg);
    expect(summary.failures.map((f) => f.ruleId)).toEqual(["R1"]);
    const reason = reasonOf(synthesizePatch(loaded.model, loaded.ledger, summary.failures, cfg.rules));
    expect(reason).toBe(
      "DreadSheet has no automatic fix for rule R1 because automatic fixes cover only “never shows an error” rules and rules that keep an output above or below a number.",
    );
  });

  it("returns a reason when failures are on more than one cell, or a rule is missing", async () => {
    const loaded = await missWorkbook();
    const ruleSet = rules(loaded, ["THE S!B4 SHALL be >= 0", "THE S!B1 SHALL be >= 0"]);
    const two = [report("R1", { "S!A1": 3 }), report("R2", { "S!A1": -1 })];
    expect(reasonOf(synthesizePatch(loaded.model, loaded.ledger, two, ruleSet))).toContain("more than one cell");
    const missing = [report("R9", { "S!A1": 3 })];
    expect(reasonOf(synthesizePatch(loaded.model, loaded.ledger, missing, ruleSet))).toContain("rule R9");
  });
});

describe("Non_Negative_Division_Subject with a positive denominator (Req 13.5)", () => {
  it("returns the value of beforeFormula whenever MonthlyBurn > 0", async () => {
    const c = await fixtureCase(RUNWAY, RUNWAY_DOMAINS);
    const patch = patchOf(synthesize(c));
    const { hf, model } = c.loaded;
    const sheet = sheetId(hf, "Runway");
    const revenue = refOf(model, "Revenue");
    const opEx = refOf(model, "OpEx");
    const at = (ref: CellRef) => ({ sheet, row: ref.row - 1, col: ref.col - 1 });
    const before = snapshot(c.loaded);
    try {
      fc.assert(
        fc.property(fc.integer({ min: 0, max: 100_000_000 }), fc.integer({ min: 1, max: 100_000_000 }), (r, burn) => {
          hf.batch(() => {
            hf.setCellContents(at(revenue), r / 100);
            hf.setCellContents(at(opEx), (r + burn) / 100);
          });
          const original = toScalar(hf.calculateFormula(`=${patch.beforeFormula}`, sheet) as CellValue);
          const patched = toScalar(hf.calculateFormula(`=${patch.afterFormula}`, sheet) as CellValue);
          expect(typeof original).toBe("number");
          expect(scalarEqual(patched, original)).toBe(true);
        }),
        { seed: DEMO_SEED, numRuns: 200 },
      );
    } finally {
      hf.batch(() => {
        hf.setCellContents(at(revenue), before["Runway!B2"].content as RawCellContent);
        hf.setCellContents(at(opEx), before["Runway!B3"].content as RawCellContent);
      });
    }
    expect(snapshot(c.loaded)).toStrictEqual(before);
  });
});

describe("Patch_Verifier receipts (Req 14.1-14.4, 14.7)", () => {
  it.each([
    [RUNWAY, RUNWAY_DOMAINS],
    [MARGIN, MARGIN_DOMAINS],
    [LOAN, LOAN_DOMAINS],
  ] as const)("%s: the synthesized patch passes Fix and Preservation", async (fileName, domains) => {
    const c = await fixtureCase(fileName, domains);
    const patch = patchOf(synthesize(c));
    const modelBefore = structuredClone(c.loaded.model);
    const hfBefore = snapshot(c.loaded);

    const receipt = await receiptOf(c.loaded, patch, c.cfg);
    expect(receipt).toStrictEqual({
      patchId: patch.patchId,
      sourceSha256: c.loaded.model.sha256,
      seed: DEMO_SEED,
      numRuns: VERIFY_NUM_RUNS,
      ruleIdsChecked: c.cfg.rules.map((rule) => rule.id),
      passed: true,
      ledgerChanges: [],
      engines: ENGINE_VERSIONS,
      createdAt: CLOCK_TIME,
    });
    expect(VERIFY_NUM_RUNS).toBe(200);

    // Req 14.1: separate HF_Instances; the caller's instance and the model are untouched.
    expect(c.loaded.model).toStrictEqual(modelBefore);
    expect(snapshot(c.loaded)).toStrictEqual(hfBefore);
  });

  it("uses the job seed, and DEMO_SEED in demo mode", async () => {
    const explore = await fixtureCase(RUNWAY, RUNWAY_DOMAINS, { seed: 7 });
    const patch = patchOf(synthesize(explore));
    expect((await receiptOf(explore.loaded, patch, explore.cfg)).seed).toBe(7);
    const demo = { ...explore.cfg, mode: "demo" as const };
    expect((await receiptOf(explore.loaded, patch, demo)).seed).toBe(DEMO_SEED);
  });

  it("reports the engine versions in use", async () => {
    const exceljsPackage: unknown = JSON.parse(
      await readFile(path.resolve(process.cwd(), "node_modules/exceljs/package.json"), "utf8"),
    );
    expect(exceljsPackage).toMatchObject({ version: EXCELJS_VERSION });
    expect(ENGINE_VERSIONS).toStrictEqual({
      hyperformula: HyperFormula.version,
      exceljs: EXCELJS_VERSION,
      fastCheck: fc.__version,
    });
  });
});

describe("Patch_Verifier failures (Req 14.5-14.8)", () => {
  it("returns passed: false with the new failure when the patch misses a cause (Fix_Property)", async () => {
    const c = await fixtureCase(RUNWAY, RUNWAY_DOMAINS);
    const good = patchOf(synthesize(c));
    // Deliberately bad: guards a zero burn but not a negative one, so R2 still fails.
    const bad = { ...good, afterFormula: "IF(MonthlyBurn=0,0,Cash/MonthlyBurn)" };
    const receipt = await receiptOf(c.loaded, bad, c.cfg);
    expect(receipt.passed).toBe(false);
    const remaining = receipt.remainingFailure;
    expect(remaining?.ruleId).toBe("R2");
    expect(remaining?.counterexample["Runway!B2"]).toBeGreaterThan(remaining?.counterexample["Runway!B3"] ?? Infinity);
    expect(remaining?.observed["Runway!B5"]).toBeLessThan(0);
    expect(receipt).toMatchObject({ numRuns: 200, seed: DEMO_SEED, ruleIdsChecked: ["R1", "R2"], createdAt: CLOCK_TIME });
  });

  it("returns the first assignment with a changed value when the patch alters a passing output (Preservation_Property)", async () => {
    const c = await fixtureCase(RUNWAY, RUNWAY_DOMAINS);
    const good = patchOf(synthesize(c));
    // Fixes both rules, but adds 1 wherever the original was already correct.
    const bad = { ...good, afterFormula: "IF(MonthlyBurn<=0,0,Cash/MonthlyBurn)+1" };
    const receipt = await receiptOf(c.loaded, bad, c.cfg);
    expect(receipt.passed).toBe(false);
    const remaining = receipt.remainingFailure;
    if (remaining === undefined) throw new Error("expected remainingFailure");

    // The first generated assignment on which both rules pass on the original (OpEx > Revenue).
    const checker = assignmentChecker(c.loaded.model, c.loaded.hf, c.loaded.ledger, { ...c.cfg, numRuns: 200 });
    if (isFuzzPreError(checker)) throw new Error(checker.message);
    const first = fc
      .sample(checker.assignments, { seed: DEMO_SEED, numRuns: 200 })
      .find((a) => a["Runway!B3"] > a["Runway!B2"]);
    expect(remaining.counterexample).toStrictEqual(first);
    expect(remaining).toMatchObject({ ruleId: "R1", numShrinks: 0, precedents: [] });
    expect(remaining.shrinkTrace).toStrictEqual([{ depth: 0, assignment: first, failed: true }]);
    const burn = (first?.["Runway!B3"] ?? 0) - (first?.["Runway!B2"] ?? 0);
    expect(scalarEqual(remaining.observed["Runway!B5"], 1_200_000 / burn + 1)).toBe(true);
    expect(remaining.errorMessage).toContain("Runway!B5 from");

    // Req 14.7: the patch changes RunwayMonths at the loaded inputs, so its label becomes Divergent.
    expect(receipt.ledgerChanges).toHaveLength(1);
    expect(receipt.ledgerChanges[0]).toMatchObject({
      ref: refOf(c.loaded.model, "RunwayMonths"),
      label: "Divergent",
      formula: bad.afterFormula,
    });
  });

  it("derives passed only from the two properties, ignoring any flag on the proposal (Req 14.8)", async () => {
    const c = await fixtureCase(RUNWAY, RUNWAY_DOMAINS);
    const good = patchOf(synthesize(c));
    const flaggedGood = { ...good, verified: false, passed: false } as PatchProposal;
    const flaggedBad = { ...good, afterFormula: "IF(MonthlyBurn=0,0,Cash/MonthlyBurn)", verified: true, passed: true };
    expect((await receiptOf(c.loaded, flaggedGood, c.cfg)).passed).toBe(true);
    expect((await receiptOf(c.loaded, flaggedBad as PatchProposal, c.cfg)).passed).toBe(false);
  });

  it("finding: the TermMonths guard does not verify with a rate domain, since HyperFormula PMT returns #NUM! for tiny rates", async () => {
    const domains = [
      ["Principal", cents(100_000, 100_000_000)],
      ["AnnualRate", { kind: "rate", min: 0, max: 0.25 }],
      ["TermMonths", integer(0, 360)],
    ] as const;
    const c = await fixtureCase(LOAN, domains);
    const patch = patchOf(synthesize(c));
    expect(patch.afterFormula).toBe("IF(TermMonths<=0,0,PMT(AnnualRate/12,TermMonths,-Principal))");
    const receipt = await receiptOf(c.loaded, patch, c.cfg);
    expect(receipt.passed).toBe(false);
    const counterexample = receipt.remainingFailure?.counterexample ?? {};
    expect(counterexample["Loan!B3"]).toBeGreaterThan(0);
    expect(counterexample["Loan!B2"]).toBeGreaterThan(0);
    expect(counterexample["Loan!B2"]).toBeLessThan(1e-12);
    expect(receipt.remainingFailure?.observed["Loan!B4"]).toEqual({ kind: "error", code: "#NUM!" });
  });
});

describe("Patch_Verifier rejections", () => {
  it.each([
    ["a stale beforeFormula", { beforeFormula: "Cash/OpEx" }, "expects"],
    ["a leading =", { afterFormula: "=IF(MonthlyBurn<=0,0,Cash/MonthlyBurn)" }, 'leading "="'],
    ["an Unsupported construct", { afterFormula: 'IF(MonthlyBurn<=0,INDIRECT("B1"),Cash/MonthlyBurn)' }, "does not evaluate"],
    ["an unparsable formula", { afterFormula: "IF(MonthlyBurn<=0,0," }, "cannot parse"],
    ["a value cell target", { target: { sheet: "Runway", address: "B1", row: 1, col: 2 } }, "no readable formula"],
  ] as const)("rejects a patch with %s as INVALID_PATCH", async (_what, change, message) => {
    const c = await fixtureCase(RUNWAY, RUNWAY_DOMAINS);
    const patch = { ...patchOf(synthesize(c)), ...change };
    const error = await verifyError(c.loaded, patch, c.cfg);
    expect(error.code).toBe("INVALID_PATCH");
    expect(error.patchId).toBe(patch.patchId);
    expect(error.message).toContain(message);
  });

  it("passes fuzz-engine pre-run rejections through with the patch id", async () => {
    const c = await fixtureCase(RUNWAY, RUNWAY_DOMAINS);
    const patch = patchOf(synthesize(c));
    const cfg = { ...c.cfg, inputs: [...c.cfg.inputs, { ref: refOf(c.loaded.model, "Runway!B4"), domain: cents(0, 1) }] };
    const error = await verifyError(c.loaded, patch, cfg);
    expect(error).toMatchObject({ code: "INPUT_IS_FORMULA", cell: "Runway!B4" as CellKey, patchId: patch.patchId });
  });

  it("issues no receipt when the time limit interrupts verification", async () => {
    const c = await fixtureCase(RUNWAY, RUNWAY_DOMAINS);
    const patch = patchOf(synthesize(c));
    // The wall-clock budget the browser UI uses; tests otherwise run under the run-count budget (Req 11.13).
    const previous = setRunBudget("wallClock");
    let error: PatchVerifyError;
    try {
      error = await verifyError(c.loaded, patch, { ...c.cfg, timeLimitMs: 0 });
    } finally {
      setRunBudget(previous);
    }
    expect(error.code).toBe("INTERRUPTED");
    expect(error.patchId).toBe(patch.patchId);
    // Shown to the user as is: plain words, no internal patch id.
    expect(error.message).toMatch(/^Verification stopped at the .+ time limit while .+, so the fix is not verified\./);
    expect(error.message).not.toContain(patch.patchId);
    expect(error.message).not.toMatch(JARGON);
  });
});

describe("IRR(range) guard template", () => {
  // Domains as the worker infers them from the loaded cash flows (-100,000 then 25,000 to 40,000).
  const IRR_DOMAINS = [
    ["Cashflows!B2", integer(-200_000, 200_000)],
    ["Cashflows!B3", integer(0, 50_000)],
    ["Cashflows!B4", integer(0, 60_000)],
    ["Cashflows!B5", integer(0, 70_000)],
    ["Cashflows!B6", integer(0, 80_000)],
    ["Cashflows!B7", integer(0, 40_000)],
  ] as const;
  const IRR_GUARD = "IF(AND(MIN(B2:B7)<0,MAX(B2:B7)>0),IFERROR(IRR(B2:B7),0),0)";

  async function irrCase(numRuns = 200): Promise<FixtureCase> {
    const loaded = await loadFixture(LOAN);
    const cfg = config({
      inputs: inputs(loaded.model, IRR_DOMAINS),
      rules: rules(loaded, ["THE Cashflows!E2 SHALL have no errors"]),
      numRuns,
    });
    return { loaded, cfg, summary: run(loaded, cfg) };
  }

  it("loan-irr: guards the sign change, catches only IRR's non-convergence, and verifies", async () => {
    const c = await irrCase();
    const [failure] = c.summary.failures;
    expect(failure.observed["Cashflows!E2"]).toEqual({ kind: "error", code: "#NUM!" });
    const patch = patchOf(synthesize(c));
    expect(patch.beforeFormula).toBe("IRR(B2:B7)");
    expect(patch.afterFormula).toBe(IRR_GUARD);
    expect(patch.rationale).toBe(
      "Return 0 when the cash flows in B2:B7 have no sign change or IRR does not converge, instead of letting IRR return #NUM! (rule R1).",
    );
    const receipt = await receiptOf(c.loaded, patch, c.cfg);
    expect(receipt).toMatchObject({ passed: true, seed: DEMO_SEED, numRuns: VERIFY_NUM_RUNS, ledgerChanges: [] });
  });

  it("re-fuzzes with every run of the job, so a 10,000-run re-audit with the same seed finds no break", async () => {
    const c = await irrCase(10_000);
    const receipt = await receiptOf(c.loaded, patchOf(synthesize(c)), c.cfg);
    expect(receipt.passed).toBe(true);
    expect(receipt.numRuns).toBe(10_000);
  });

  it("keeps a literal guess and wraps only the IRR call inside a larger expression", async () => {
    const loaded = await loadBuilt({
      S: [
        { address: "A1", value: -100 },
        { address: "A2", value: 30 },
        { address: "A3", value: 40 },
        { address: "A4", value: 50 },
        { address: "B1", formula: "ROUND(IRR(A1:A4,0.1),4)*100", result: 8.9 },
      ],
    });
    const ruleSet = rules(loaded, ["THE S!B1 SHALL have no errors"]);
    const failures = [report("R1", { "S!A1": 0, "S!A2": 30, "S!A3": 40, "S!A4": 50 })];
    const patch = patchOf(synthesizePatch(loaded.model, loaded.ledger, failures, ruleSet));
    expect(patch.afterFormula).toBe("IF(AND(MIN(A1:A4)<0,MAX(A1:A4)>0),ROUND(IFERROR(IRR(A1:A4,0.1),0),4)*100,0)");
  });

  it("gives the convergence fallback when the flows change sign but Newton-Raphson finds no rate", async () => {
    const loaded = await loadBuilt({
      S: [
        { address: "A1", value: -100 },
        { address: "A2", value: 60 },
        { address: "A3", value: 60 },
        { address: "B1", formula: "IRR(A1:A3)", result: 0.13 },
      ],
    });
    const sheet = sheetId(loaded.hf, "S");
    // 1 - x + x^2 = 0 has no real root, so IRR has no rate although the signs change.
    const counterexample = { "S!A1": 1, "S!A2": -1, "S!A3": 1 };
    const failures = [report("R1", counterexample)];
    const patch = patchOf(synthesizePatch(loaded.model, loaded.ledger, failures, rules(loaded, ["THE S!B1 SHALL have no errors"])));
    expect(patch.afterFormula).toBe("IF(AND(MIN(A1:A3)<0,MAX(A1:A3)>0),IFERROR(IRR(A1:A3),0),0)");
    const before = snapshot(loaded);
    try {
      loaded.hf.batch(() => {
        loaded.hf.setCellContents({ sheet, row: 0, col: 0 }, 1);
        loaded.hf.setCellContents({ sheet, row: 1, col: 0 }, -1);
        loaded.hf.setCellContents({ sheet, row: 2, col: 0 }, 1);
      });
      expect(toScalar(loaded.hf.calculateFormula("=IRR(A1:A3)", sheet) as CellValue)).toEqual({ kind: "error", code: "#NUM!" });
      expect(toScalar(loaded.hf.calculateFormula(`=${patch.afterFormula}`, sheet) as CellValue)).toBe(0);
    } finally {
      loaded.hf.batch(() => {
        for (const [i, key] of ["S!A1", "S!A2", "S!A3"].entries()) {
          loaded.hf.setCellContents({ sheet, row: i, col: 0 }, before[key].content as RawCellContent);
        }
      });
    }
  });

  it("returns the plain reason when no guard clears a #NUM!", async () => {
    const loaded = await loadBuilt({
      S: [
        { address: "A1", value: 5 },
        { address: "A2", value: -50 },
        { address: "A3", value: 20 },
        { address: "A4", value: 0.1 },
        { address: "B1", formula: "FACT(A1)", result: 120 },
        { address: "B2", formula: "IRR(A2:A3,A4)", result: -0.6 },
      ],
    });
    const fact = synthesizePatch(loaded.model, loaded.ledger, [report("R1", { "S!A1": 500 })], rules(loaded, ["THE S!B1 SHALL have no errors"]));
    expect(reasonOf(fact)).toBe(NO_AUTOMATIC_GUARD);
    // A guess read from a cell could hide a bad guess behind the convergence fallback, so no template.
    const guessed = synthesizePatch(loaded.model, loaded.ledger, [report("R1", { "S!A2": 0 })], rules(loaded, ["THE S!B2 SHALL have no errors"]));
    expect(reasonOf(guessed)).toBe(
      "No automatic fix available: no simple condition prevented the failing example while keeping your current results.",
    );
  });

  it("evaluates in a supplied HF_Instance and gives every input back", async () => {
    const c = await irrCase();
    const before = snapshot(c.loaded);
    const patch = patchOf(synthesizePatch(c.loaded.model, c.loaded.ledger, c.summary.failures, c.cfg.rules, undefined, { hf: c.loaded.hf }));
    expect(patch.afterFormula).toBe(IRR_GUARD);
    expect(snapshot(c.loaded)).toStrictEqual(before);
  });
});

describe("Preservation_Property in the workbook as loaded", () => {
  it("fails a patch that changes only the loaded output, which no seeded assignment reaches", async () => {
    const domains = [
      ["Principal", cents(100_000, 100_000_000)],
      ["AnnualRate", cents(0, 25)],
      ["TermMonths", integer(61, 360)], // the loaded 60 months is outside the fuzzed domain
    ] as const;
    const c = await fixtureCase(LOAN, domains);
    expect(c.summary.failures).toEqual([]);
    const sneaky: PatchProposal = {
      patchId: "patch:job-1:Loan!B4:R1",
      ruleId: "R1",
      target: refOf(c.loaded.model, "Payment"),
      beforeFormula: "PMT(AnnualRate/12,TermMonths,-Principal)",
      afterFormula: "IF(OR(TermMonths<=0,TermMonths=60),0,PMT(AnnualRate/12,TermMonths,-Principal))",
      rationale: "Changes the loaded payment.",
    };
    const receipt = await receiptOf(c.loaded, sneaky, c.cfg);
    expect(receipt.passed).toBe(false);
    expect(receipt.remainingFailure?.errorMessage).toContain("in the workbook as loaded");
    expect(receipt.remainingFailure?.errorMessage).toContain("Loan!B4 from");
    expect(receipt.remainingFailure?.counterexample["Loan!B3"]).toBe(60);
  });
});
