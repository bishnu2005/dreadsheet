import { readFile } from "node:fs/promises";
import path from "node:path";
import * as ExcelJS from "exceljs";
import * as fc from "fast-check";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
  type CellKey,
  type CellRef,
  type CellScalar,
  DEMO_SEED,
  type EarsRuleAst,
  type FuzzDomain,
  type FuzzFailureReport,
  type FuzzInput,
  type FuzzJobConfig,
  type FuzzJobSummary,
  type WorkbookModel,
} from "../../src/core/contracts";
import { compileRules, FIXTURE_RULE_SETS, printRule } from "../../src/core/ears-compiler";
import {
  DETERMINISTIC_TIME_LIMIT_MS,
  type FuzzPreError,
  INTERACTIVE_TIME_LIMIT_MS,
  isFuzzPreError,
  isReplayMiss,
  replayRule,
  runFuzzJob,
} from "../../src/core/fuzz-engine";
import { type HfInstance, toScalar } from "../../src/core/hf-parity";
import { type RunBudget, runBudget, setRunBudget } from "../../src/core/run-budget";
import { isLoadError, type LoadResult, loadWorkbook } from "../../src/core/workbook-adapter";

// Pass-through wrappers around fast-check so tests can see how the engine calls it
// (Req 11.1) and shorten one rule's time budget (Req 11.14, 11.15).
const spy = vi.hoisted(() => ({
  checkParams: [] as unknown[],
  limits: [] as { ms: number; options: unknown }[],
  limitOverride: undefined as ((call: number, requested: number) => number) | undefined,
}));

vi.mock("fast-check", async (importOriginal) => {
  const actual = await importOriginal<typeof import("fast-check")>();
  const check = (...args: Parameters<typeof actual.check>) => {
    spy.checkParams.push(args[1]);
    return actual.check(...args);
  };
  const interruptAfterTimeLimit = (...args: Parameters<typeof actual.interruptAfterTimeLimit>) => {
    const [ms, options] = args;
    const call = spy.limits.length;
    spy.limits.push({ ms, options });
    return actual.interruptAfterTimeLimit(spy.limitOverride?.(call, ms) ?? ms, options);
  };
  return { ...actual, check, interruptAfterTimeLimit, default: { ...actual.default, check, interruptAfterTimeLimit } };
});

beforeEach(() => {
  spy.checkParams.length = 0;
  spy.limits.length = 0;
  spy.limitOverride = undefined;
});

/**
 * tests/setup/run-budget.ts runs every test under the run-count budget (Requirement 11.13); the tests of the
 * time-limit mechanics themselves select the wall-clock budget the browser UI uses.
 */
function underWallClock(): void {
  let previous: RunBudget = "runCount";
  beforeEach(() => {
    previous = setRunBudget("wallClock");
  });
  afterEach(() => {
    setRunBudget(previous);
  });
}

const FIXTURES_DIR = path.resolve(process.cwd(), "fixtures");
const clock = () => "1970-01-01T00:00:00.000Z";

async function loadFixture(fileName: string): Promise<LoadResult> {
  const bytes = await readFile(path.join(FIXTURES_DIR, fileName));
  const result = await loadWorkbook(bytes, fileName);
  if (isLoadError(result)) throw new Error(`${fileName}: ${result.code} ${result.message}`);
  return result;
}

type CellSpec = { address: string; value?: number | string; formula?: string; result?: number | string };

async function loadBuilt(
  sheets: Record<string, readonly CellSpec[]>,
  names: readonly { name: string; range: string }[] = [],
): Promise<LoadResult> {
  const workbook = new ExcelJS.Workbook();
  for (const [name, cells] of Object.entries(sheets)) {
    const sheet = workbook.addWorksheet(name);
    for (const cell of cells) {
      if (cell.formula !== undefined) sheet.getCell(cell.address).value = { formula: cell.formula, result: cell.result };
      else if (cell.value !== undefined) sheet.getCell(cell.address).value = cell.value;
    }
  }
  for (const named of names) workbook.definedNames.add(named.range, named.name);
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

function rejection(loaded: LoadResult, cfg: FuzzJobConfig): FuzzPreError {
  const result = runFuzzJob(loaded.model, loaded.hf, loaded.ledger, cfg, clock);
  if (!isFuzzPreError(result)) throw new Error("expected a FuzzPreError");
  return result;
}

function failure(summary: FuzzJobSummary, ruleId: string): FuzzFailureReport {
  const found = summary.failures.find((f) => f.ruleId === ruleId);
  if (found === undefined) throw new Error(`no failure for ${ruleId}`);
  return found;
}

/** Shrink_Spine shape (Req 12.2-12.4). */
function expectSpine(report: FuzzFailureReport): void {
  expect(report.shrinkTrace.length).toBeGreaterThan(0);
  report.shrinkTrace.forEach((step, i) => {
    expect(step.depth).toBe(i);
    expect(step.failed).toBe(true);
  });
  expect(report.shrinkTrace[report.shrinkTrace.length - 1].assignment).toStrictEqual(report.counterexample);
  expect(report.numShrinks).toBe(report.shrinkTrace.length - 1);
}

/** Serialized content and value of every model cell, to compare before and after a job. */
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

const cents = (minCents: number, maxCents: number): FuzzDomain => ({ kind: "cents", minCents, maxCents });
const integer = (min: number, max: number): FuzzDomain => ({ kind: "integer", min, max });

const RUNWAY = "saas-runway.xlsx";
const RUNWAY_DOMAINS = [
  ["Revenue", cents(0, 100_000_000)],
  ["OpEx", cents(0, 100_000_000)],
] as const;
const MARGIN = "unit-margin.xlsx";
// With seed 4242, [0, 1000] draws Returns = UnitsSold at run 16; [0, 5000] needs about 211 runs.
const MARGIN_DOMAINS = [
  ["UnitsSold", integer(0, 1000)],
  ["Returns", integer(0, 1000)],
] as const;
const LOAN = "loan-irr.xlsx";
const LOAN_DOMAINS = [
  ["Principal", cents(100_000, 100_000_000)],
  ["AnnualRate", { kind: "rate", min: 0, max: 0.25 }],
  ["TermMonths", integer(0, 360)],
] as const;
const EDGE = "ugly-edge-cases.xlsx";
// Cents, not doubles: HyperFormula 3.5 reads back NaN for |x| < 1e-295 (Exporter.cellValueRounding).
const EDGE_DOMAINS = ["Edge!B3", "Edge!B4", "Edge!B5", "Edge!B6"].map((key) => [key, cents(-100_000, 100_000)] as const);

async function fixtureJob(
  fileName: string,
  domains: readonly (readonly [string, FuzzDomain])[],
  texts: readonly string[] = FIXTURE_RULE_SETS.get(fileName) ?? [],
  fields: Partial<FuzzJobConfig> = {},
): Promise<{ loaded: LoadResult; cfg: FuzzJobConfig }> {
  const loaded = await loadFixture(fileName);
  return { loaded, cfg: config({ inputs: inputs(loaded.model, domains), rules: rules(loaded, texts), ...fields }) };
}

describe("time limits (Req 11.12, 11.13)", () => {
  it("exports the Interactive and Deterministic time limits", () => {
    expect(INTERACTIVE_TIME_LIMIT_MS).toBe(2500);
    expect(DETERMINISTIC_TIME_LIMIT_MS).toBe(10000);
  });
});

describe("fc.check calls (Req 11.1)", () => {
  underWallClock();

  it("calls fc.check once per rule with seed, numRuns, VeryVerbose, and the time-limit plugin", async () => {
    const { loaded, cfg } = await fixtureJob(RUNWAY, RUNWAY_DOMAINS, undefined, { seed: 99, numRuns: 50 });
    run(loaded, cfg);
    expect(spy.checkParams).toHaveLength(2);
    for (const params of spy.checkParams) {
      expect(params).toStrictEqual({
        seed: 99,
        numRuns: 50,
        verbose: fc.VerbosityLevel.VeryVerbose,
        plugins: [expect.any(Function)],
      });
    }
    // v4 plugin form, failOnInterrupt left at its default false; one budget per rule.
    expect(spy.limits).toStrictEqual([
      { ms: DETERMINISTIC_TIME_LIMIT_MS, options: undefined },
      { ms: DETERMINISTIC_TIME_LIMIT_MS, options: undefined },
    ]);
  });
});

describe("seed (Req 11.2, 11.3)", () => {
  it("forces DEMO_SEED in demo mode even when another seed is supplied", async () => {
    const { loaded, cfg } = await fixtureJob(RUNWAY, RUNWAY_DOMAINS, undefined, { mode: "demo", seed: 99 });
    const summary = run(loaded, cfg);
    expect(summary.seed).toBe(DEMO_SEED);
    expect(spy.checkParams.map((p) => (p as { seed: number }).seed)).toEqual([DEMO_SEED, DEMO_SEED]);
    expect(summary.failures.map((f) => f.seed)).toEqual([DEMO_SEED, DEMO_SEED]);
  });

  it("uses the supplied seed in explore mode and DEMO_SEED when none is supplied", async () => {
    const { loaded, cfg } = await fixtureJob(RUNWAY, RUNWAY_DOMAINS, undefined, { seed: 99 });
    expect(run(loaded, cfg).seed).toBe(99);
    const { seed: _omitted, ...withoutSeed } = cfg;
    expect(_omitted).toBe(99);
    const unseeded = withoutSeed as unknown as FuzzJobConfig; // a JS caller that passes no seed
    expect(run(loaded, unseeded).seed).toBe(DEMO_SEED);
    expect(spy.checkParams.slice(2).map((p) => (p as { seed: number }).seed)).toEqual([DEMO_SEED, DEMO_SEED]);
  });
});

describe("pre-run rejections (Req 11.7, 11.8)", () => {
  async function unsupportedWorkbook(): Promise<LoadResult> {
    return loadBuilt(
      {
        S: [
          { address: "A1", value: 1 },
          { address: "B1", formula: 'INDIRECT("A1")', result: 1 },
          { address: "C1", formula: "B1*2", result: 2 },
          { address: "C2", formula: "Flag+1", result: 2 },
          { address: "D1", formula: "A1*3", result: 3 },
        ],
      },
      [{ name: "Flag", range: "S!$B$1" }],
    );
  }

  it.each([
    ["a formula cell", "Runway!B4", "INPUT_IS_FORMULA"],
    ["an empty cell", "Runway!B9", "INPUT_NOT_FOUND"],
  ] as const)("rejects a FuzzInput on %s before any run, naming the cell", async (_what, key, code) => {
    const loaded = await loadFixture(RUNWAY);
    const before = snapshot(loaded);
    const [sheet, address] = key.split("!");
    const ref: CellRef = { sheet, address, row: Number(address.slice(1)), col: 2 };
    const cfg = config({
      inputs: [...inputs(loaded.model, RUNWAY_DOMAINS), { ref, domain: cents(0, 100) }],
      rules: rules(loaded, FIXTURE_RULE_SETS.get(RUNWAY) ?? []),
    });
    const error = rejection(loaded, cfg);
    expect(error.code).toBe(code);
    expect(error.cell).toBe(key);
    expect(error.message).toContain(key);
    expect(spy.checkParams).toEqual([]);
    expect(snapshot(loaded)).toStrictEqual(before);
  });

  it("rejects a FuzzInput on a sheet the workbook does not have", async () => {
    const loaded = await loadFixture(RUNWAY);
    const ref: CellRef = { sheet: "Nowhere", address: "A1", row: 1, col: 1 };
    const error = rejection(loaded, config({ inputs: [{ ref, domain: cents(0, 1) }], rules: [] }));
    expect(error.code).toBe("INPUT_NOT_FOUND");
    expect(error.message).toContain("Nowhere!A1");
  });

  it.each([
    ["directly", "S!C1"],
    ["through a defined name", "S!C2"],
  ])("rejects a rule whose subject reads an Unsupported cell %s, naming the rule and the cell", async (_how, subject) => {
    const loaded = await unsupportedWorkbook();
    const before = snapshot(loaded);
    // R1 is fine; R2 must still stop the whole job before any run.
    const cfg = config({
      inputs: inputs(loaded.model, [["S!A1", integer(0, 10)]]),
      rules: rules(loaded, ["THE S!D1 SHALL have no errors", `THE ${subject} SHALL have no errors`]),
    });
    const error = rejection(loaded, cfg);
    expect(error).toMatchObject({ code: "UNSUPPORTED_PRECEDENT", ruleId: "R2", cell: "S!B1" });
    expect(error.message).toContain("R2");
    expect(error.message).toContain("S!B1");
    expect(error.message).toContain(subject);
    // The message reaches the Logic Rules list as is: plain words.
    expect(error.message).toContain("cannot be tested");
    expect(error.message).not.toMatch(/fuzz/i);
    expect(spy.checkParams).toEqual([]);
    expect(snapshot(loaded)).toStrictEqual(before);
  });

  it("rejects a hand-built rule whose subject is itself Unsupported", async () => {
    const loaded = await unsupportedWorkbook();
    const subject = { kind: "cell", ref: refOf(loaded.model, "S!B1") } as const;
    const ast: EarsRuleAst = {
      id: "R1",
      source: "THE S!B1 SHALL have no errors",
      pattern: "ubiquitous",
      subject,
      assertion: { kind: "not", clause: { kind: "isError", operand: subject } },
    };
    const error = rejection(loaded, config({ inputs: inputs(loaded.model, [["S!A1", integer(0, 10)]]), rules: [ast] }));
    expect(error).toMatchObject({ code: "UNSUPPORTED_PRECEDENT", ruleId: "R1", cell: "S!B1" });
    expect(error.message).toContain("labeled Unsupported");
  });

  it("runs a rule whose subject has no Unsupported precedent", async () => {
    const loaded = await unsupportedWorkbook();
    const cfg = config({
      inputs: inputs(loaded.model, [["S!A1", integer(0, 10)]]),
      rules: rules(loaded, ["THE S!D1 SHALL have no errors"]),
    });
    expect(run(loaded, cfg).passedRuleIds).toEqual(["R1"]);
  });

  it("rejects an invalid domain, naming the cell and the field", async () => {
    const loaded = await loadFixture(RUNWAY);
    const cfg = config({ inputs: inputs(loaded.model, [["Revenue", integer(10, 1)]]), rules: [] });
    const error = rejection(loaded, cfg);
    expect(error).toMatchObject({ code: "INVALID_DOMAIN", cell: "Runway!B2" });
    expect(error.message).toContain('"min"');
  });

  it("rejects a monotonic rule whose varied operand is not a fuzz input", async () => {
    const { loaded, cfg } = await fixtureJob(EDGE, [["Edge!B4", cents(0, 100)]]);
    const error = rejection(loaded, cfg);
    expect(error).toMatchObject({ code: "INVALID_RULE", ruleId: "R2" });
    expect(error.message).toContain("Edge!B3");
  });
});

describe("planted fixture failures (Req 12.1-12.8; CLI checks 16.4-16.6)", () => {
  it("saas-runway: RunwayMonths fails with Revenue = OpEx", async () => {
    const { loaded, cfg } = await fixtureJob(RUNWAY, RUNWAY_DOMAINS);
    const summary = run(loaded, cfg);
    expect(summary.interrupted).toBe(false);
    expect(summary.passedRuleIds).toEqual([]);
    expect(summary.failures.map((f) => f.ruleId)).toEqual(["R1", "R2"]);

    const noErrors = failure(summary, "R1");
    expect(noErrors.counterexample["Runway!B2"]).toBe(noErrors.counterexample["Runway!B3"]);
    expect(noErrors.precedents).toEqual(["Runway!B2", "Runway!B3", "Runway!B4"]);
    expect(Object.keys(noErrors.observed)).toEqual(["Runway!B2", "Runway!B3", "Runway!B4", "Runway!B5"]);
    expect(noErrors.observed["Runway!B4"]).toBe(0);
    expect(noErrors.observed["Runway!B5"]).toEqual({ kind: "error", code: "#DIV/0!" });

    const bound = failure(summary, "R2");
    expect(bound.counterexample["Runway!B2"]).toBeGreaterThanOrEqual(bound.counterexample["Runway!B3"]);
    for (const report of summary.failures) {
      expect(report).toMatchObject({ jobId: "job-1", seed: DEMO_SEED, numRuns: expect.any(Number) });
      expect(report.path).not.toBe("");
      expectSpine(report);
    }
  });

  it("unit-margin: MarginPerNetUnit fails with Returns = UnitsSold", async () => {
    const { loaded, cfg } = await fixtureJob(MARGIN, MARGIN_DOMAINS);
    const report = failure(run(loaded, cfg), "R1");
    expect(report.counterexample["Margin!B2"]).toBe(report.counterexample["Margin!B1"]);
    // GrossProfit does not depend on a fuzz input, so it is not on the chain.
    expect(report.precedents).toEqual(["Margin!B1", "Margin!B2"]);
    expect(report.observed["Margin!B6"]).toEqual({ kind: "error", code: "#DIV/0!" });
    expectSpine(report);
  });

  it("loan-irr: Payment fails with TermMonths = 0", async () => {
    const { loaded, cfg } = await fixtureJob(LOAN, LOAN_DOMAINS);
    const report = failure(run(loaded, cfg), "R1");
    expect(report.counterexample["Loan!B3"]).toBe(0);
    expect(report.precedents).toEqual(["Loan!B1", "Loan!B2", "Loan!B3"]);
    expect(report.observed["Loan!B4"]).toEqual({ kind: "error", code: "#NUM!" });
    expectSpine(report);
  });
});

describe("precedent chain order (Req 12.7)", () => {
  it("lists inputs first, then cells by distance from the inputs, and leaves out non-input branches", async () => {
    const loaded = await loadBuilt({
      S: [
        { address: "A1", value: 2 },
        { address: "A2", value: 3 },
        { address: "B1", formula: "A1*2", result: 4 },
        { address: "C1", formula: "B1+A2", result: 7 },
        { address: "E1", value: 7 },
        { address: "D1", formula: "C1/A1+E1", result: 10.5 },
      ],
    });
    const cfg = config({
      inputs: inputs(loaded.model, [
        ["S!A2", integer(-5, 5)],
        ["S!A1", integer(-5, 5)],
      ]),
      rules: rules(loaded, ["THE S!D1 SHALL have no errors"]),
    });
    const report = failure(run(loaded, cfg), "R1");
    expect(report.counterexample["S!A1"]).toBe(0);
    expect(report.precedents).toEqual(["S!A1", "S!A2", "S!B1", "S!C1"]);
    expect(Object.keys(report.observed)).toEqual(["S!A1", "S!A2", "S!B1", "S!C1", "S!D1"]);
  });
});

describe("assertion kinds (Req 7.11, 7.13, 11.9)", () => {
  it("passes the ugly-edge-cases Conservation and Monotonic rules and fails a wrong sum", async () => {
    const texts = [...(FIXTURE_RULE_SETS.get(EDGE) ?? []), "THE Edge!D1 SHALL equal the sum of Edge!B3, Edge!B4"];
    const { loaded, cfg } = await fixtureJob(EDGE, EDGE_DOMAINS, texts);
    const summary = run(loaded, cfg);
    expect(summary.passedRuleIds).toEqual(["R1", "R2"]);
    const wrongSum = failure(summary, "R3");
    const { counterexample: x } = wrongSum;
    expect(x["Edge!B5"] + x["Edge!B6"]).not.toBe(0);
    expectSpine(wrongSum);
  });

  it("fails a decreasing subject with two assignments that differ only in the input, the second greater", async () => {
    const loaded = await loadBuilt({
      S: [
        { address: "A1", value: 5 },
        { address: "A2", value: 3 },
        { address: "B1", formula: "A2-A1", result: -2 },
        { address: "B2", formula: "A1*2+A2", result: 13 },
      ],
    });
    const cfg = config({
      inputs: inputs(loaded.model, [
        ["S!A1", integer(-100, 100)],
        ["S!A2", integer(-100, 100)],
      ]),
      rules: rules(loaded, ["THE S!B1 SHALL be non-decreasing in S!A1", "THE S!B2 SHALL be non-decreasing in S!A1"]),
    });
    const summary = run(loaded, cfg);
    expect(summary.passedRuleIds).toEqual(["R2"]);
    const report = failure(summary, "R1");
    expectSpine(report);
    const match = /S!B1 went from (\S+) to (\S+) when S!A1 went from (\S+) to (\S+)\.$/.exec(report.errorMessage ?? "");
    if (match === null) throw new Error(`unexpected message: ${report.errorMessage}`);
    const [, before, after, low, high] = match.map(Number);
    const { counterexample } = report;
    expect(low).toBe(counterexample["S!A1"]);
    expect(high).toBeGreaterThan(low);
    expect(before).toBe(counterexample["S!A2"] - low);
    expect(after).toBe(counterexample["S!A2"] - high);
    expect(report.errorMessage?.startsWith('Rule R1 failed: "THE S!B1 SHALL be non-decreasing in S!A1".')).toBe(true);
  });

  it("checks the assertion only when the trigger holds", async () => {
    const texts = [
      "WHEN OpEx > Revenue THE RunwayMonths SHALL be >= 0",
      "WHEN Revenue > OpEx THE RunwayMonths SHALL be >= 0",
    ];
    const { loaded, cfg } = await fixtureJob(RUNWAY, RUNWAY_DOMAINS, texts);
    const summary = run(loaded, cfg);
    expect(summary.passedRuleIds).toEqual(["R1"]);
    const report = failure(summary, "R2");
    expect(report.counterexample["Runway!B2"]).toBeGreaterThan(report.counterexample["Runway!B3"]);
  });
});

describe("errorMessage (Req 12.6, 12.10, 12.11)", () => {
  it("names the rule id and quotes the canonical EARS_Printer text", async () => {
    const { loaded, cfg } = await fixtureJob(RUNWAY, RUNWAY_DOMAINS, ["the runwaymonths shall HAVE NO ERRORS"]);
    const report = failure(run(loaded, cfg), "R1");
    expect(printRule(cfg.rules[0])).toBe("THE RunwayMonths SHALL have no errors");
    expect(report.errorMessage).toBe('Rule R1 failed: "THE RunwayMonths SHALL have no errors".');
  });
});

describe("determinism (Req 11.11)", () => {
  it("returns deep-equal summaries for identical model, config, and seed", async () => {
    const { loaded, cfg } = await fixtureJob(RUNWAY, RUNWAY_DOMAINS);
    const first = run(loaded, cfg);
    const second = run(loaded, cfg);
    expect(first.interrupted).toBe(false);
    expect(second).toStrictEqual(first);
  });
});

describe("run-count budget (Req 11.13)", () => {
  it("is the budget every test runs under", () => {
    expect(runBudget()).toBe("runCount");
  });

  it("calls fc.check without the time-limit plugin, so the run count alone bounds each rule", async () => {
    const { loaded, cfg } = await fixtureJob(RUNWAY, RUNWAY_DOMAINS, undefined, { seed: 99, numRuns: 50 });
    run(loaded, cfg);
    expect(spy.checkParams).toHaveLength(2);
    for (const params of spy.checkParams) {
      expect(params).toStrictEqual({ seed: 99, numRuns: 50, verbose: fc.VerbosityLevel.VeryVerbose, plugins: [] });
    }
    expect(spy.limits).toStrictEqual([]);
  });

  it("is never interrupted, even with a time limit of 0 ms", async () => {
    const { loaded, cfg } = await fixtureJob(EDGE, EDGE_DOMAINS, undefined, { timeLimitMs: 0 });
    const summary = run(loaded, cfg);
    expect(summary.interrupted).toBe(false);
    // Every configured rule finished: it either held for its runs or has a counterexample.
    const reported = new Set([...summary.passedRuleIds, ...summary.failures.map((f) => f.ruleId)]);
    expect(cfg.rules.map((r) => r.id).filter((id) => !reported.has(id))).toEqual([]);
  });
});

describe("interruption (Req 11.10, 11.14-11.18)", () => {
  underWallClock();

  const texts = [
    "THE RunwayMonths SHALL have no errors",
    "WHEN OpEx > Revenue THE RunwayMonths SHALL be >= 0",
    "THE RunwayMonths SHALL be >= 0",
  ];

  it("leaves every rule out of passedRuleIds and failures when each is interrupted before a counterexample", async () => {
    const { loaded, cfg } = await fixtureJob(RUNWAY, RUNWAY_DOMAINS, texts, { timeLimitMs: 0 });
    const summary = run(loaded, cfg);
    expect(summary).toMatchObject({ interrupted: true, passedRuleIds: [], failures: [], runsCompleted: 0 });
  });

  it("keeps running later rules with their own budget after one rule is interrupted", async () => {
    const { loaded, cfg } = await fixtureJob(RUNWAY, RUNWAY_DOMAINS, texts);
    spy.limitOverride = (call, requested) => (call === 0 ? 0 : requested);
    const summary = run(loaded, cfg);
    expect(summary.interrupted).toBe(true);
    expect(summary.passedRuleIds).toEqual(["R2"]);
    expect(summary.failures.map((f) => f.ruleId)).toEqual(["R3"]);
    // Interrupted rules are the configured ids in neither list (Req 16.16).
    const reported = new Set([...summary.passedRuleIds, ...summary.failures.map((f) => f.ruleId)]);
    expect(cfg.rules.map((r) => r.id).filter((id) => !reported.has(id))).toEqual(["R1"]);
    expect(spy.limits.map((l) => l.ms)).toEqual([cfg.timeLimitMs, cfg.timeLimitMs, cfg.timeLimitMs]);
  });

  it("reports interrupted: false when every rule finishes", async () => {
    const { loaded, cfg } = await fixtureJob(EDGE, EDGE_DOMAINS);
    expect(run(loaded, cfg).interrupted).toBe(false);
  });
});

describe("HF_Instance discipline and isolation (Req 11.4-11.6)", () => {
  it("writes only inside hf.batch(), reads only after it returns, and restores every input", async () => {
    const { loaded, cfg } = await fixtureJob(RUNWAY, RUNWAY_DOMAINS);
    const hf: HfInstance = loaded.hf;
    let insideBatch = false;
    hf.batch(() => {
      insideBatch = hf.isEvaluationSuspended();
    });
    expect(insideBatch).toBe(true); // the probe below can tell inside from outside

    const before = snapshot(loaded);
    const model = structuredClone(loaded.model);
    const violations: string[] = [];
    const writes: unknown[] = [];
    let batches = 0;
    const batch = hf.batch.bind(hf);
    const setCellContents = hf.setCellContents.bind(hf);
    const getCellValue = hf.getCellValue.bind(hf);
    vi.spyOn(hf, "batch").mockImplementation((operations) => {
      batches++;
      return batch(operations);
    });
    vi.spyOn(hf, "setCellContents").mockImplementation((address, content) => {
      if (!hf.isEvaluationSuspended()) violations.push("setCellContents outside a batch");
      writes.push(content);
      return setCellContents(address, content);
    });
    vi.spyOn(hf, "getCellValue").mockImplementation((address) => {
      if (hf.isEvaluationSuspended()) violations.push("getCellValue inside a batch");
      return getCellValue(address);
    });

    const summary = run(loaded, cfg);
    vi.restoreAllMocks();

    expect(summary.failures.length).toBeGreaterThan(0);
    expect(violations).toEqual([]);
    expect(batches).toBeGreaterThan(summary.runsCompleted);
    expect(writes.slice(-2)).toEqual([85_000, 235_000]); // the last batch restores Revenue and OpEx
    expect(snapshot(loaded)).toStrictEqual(before);
    expect(loaded.model).toStrictEqual(model);
  });
});

describe("replay (Req 12.5, 12.9)", () => {
  it("reproduces a deep-equal counterexample from { seed, path } and restores the inputs", async () => {
    const { loaded, cfg } = await fixtureJob(LOAN, LOAN_DOMAINS);
    const report = failure(run(loaded, cfg), "R1");
    const before = snapshot(loaded);
    const replayed = replayRule(loaded.model, loaded.hf, loaded.ledger, cfg, "R1", {
      seed: report.seed,
      path: report.path,
    });
    if (isFuzzPreError(replayed) || isReplayMiss(replayed)) throw new Error(replayed.message);
    expect(replayed.counterexample).toStrictEqual(report.counterexample);
    expect(replayed.errorMessage).toBe(report.errorMessage);
    expect(snapshot(loaded)).toStrictEqual(before);
    expect(spy.checkParams[spy.checkParams.length - 1]).toMatchObject({ seed: report.seed, path: report.path });
  });

  it("reports an unknown rule id and a path that no longer fails", async () => {
    const passing = ["WHEN OpEx > Revenue THE RunwayMonths SHALL be >= 0"];
    const { loaded, cfg } = await fixtureJob(RUNWAY, RUNWAY_DOMAINS, passing);
    const unknown = replayRule(loaded.model, loaded.hf, loaded.ledger, cfg, "R9", { seed: DEMO_SEED, path: "0" });
    expect(unknown).toMatchObject({ code: "RULE_NOT_FOUND", ruleId: "R9" });
    const miss = replayRule(loaded.model, loaded.hf, loaded.ledger, cfg, "R1", { seed: DEMO_SEED, path: "0" });
    expect(miss).toMatchObject({ reproduced: false, ruleId: "R1" });
  });

  it("rejects malformed or out-of-range paths before running and reports a stale shrink path as a miss", async () => {
    const { loaded, cfg } = await fixtureJob(RUNWAY, RUNWAY_DOMAINS, ["THE RunwayMonths SHALL have no errors"]);
    const before = snapshot(loaded);
    const replay = (path: string) =>
      replayRule(loaded.model, loaded.hf, loaded.ledger, cfg, "R1", { seed: DEMO_SEED, path });
    for (const path of ["", "abc", "-1", "1e9", "3:", "3::1"]) {
      expect(replay(path), path).toMatchObject({ code: "INVALID_CONFIG", ruleId: "R1" });
    }
    // A first index at or past numRuns would make fast-check generate that many runs first.
    expect(replay(String(cfg.numRuns))).toMatchObject({ code: "INVALID_CONFIG" });
    expect(spy.checkParams).toEqual([]);

    const report = failure(run(loaded, cfg), "R1");
    const stale = replay(`${report.path}:9:9:9:9`);
    expect(stale).toMatchObject({ reproduced: false, ruleId: "R1" });
    expect(isReplayMiss(stale) ? stale.message : "").toContain("Unable to replay");
    expect(snapshot(loaded)).toStrictEqual(before);
  });
});

describe("observed values (Req 12.8)", () => {
  it("records the subject and precedent values the HF_Instance computes under the counterexample", async () => {
    const { loaded, cfg } = await fixtureJob(RUNWAY, RUNWAY_DOMAINS, ["THE RunwayMonths SHALL be >= 0"]);
    const report = failure(run(loaded, cfg), "R1");
    const revenue = report.counterexample["Runway!B2"];
    const opEx = report.counterexample["Runway!B3"];
    const expected: Record<CellKey, CellScalar> = {
      "Runway!B2": revenue,
      "Runway!B3": opEx,
      "Runway!B4": opEx - revenue,
      "Runway!B5": opEx === revenue ? { kind: "error", code: "#DIV/0!" } : 1_200_000 / (opEx - revenue),
    };
    expect(Object.keys(report.observed)).toEqual(Object.keys(expected));
    for (const [key, value] of Object.entries(expected)) {
      const actual = report.observed[key as CellKey];
      if (typeof value === "number") expect(actual).toBeCloseTo(value, 6);
      else expect(actual).toEqual(value);
    }
  });
});
