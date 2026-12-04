import { readFile } from "node:fs/promises";
import path from "node:path";
import * as ExcelJS from "exceljs";
import fc from "fast-check";
import { afterEach, beforeAll, describe, expect, it, vi } from "vitest";
import type { EarsParseError, EarsRuleAst, FuzzDomain } from "../../src/core/contracts";
import {
  buildArbitrary,
  type CompileResult,
  compileRules,
  FIXTURE_RULE_SETS,
  isDomainError,
  printRule,
  type RuleTranslatorPort,
  stubTranslator,
  translateRules,
} from "../../src/core/ears-compiler";
import { isLoadError, type LoadResult, loadWorkbook } from "../../src/core/workbook-adapter";
import { FIXTURE_SPECS } from "../../tools/fixtures-spec";

const FIXTURES_DIR = path.resolve(process.cwd(), "fixtures");

async function loadFixture(fileName: string): Promise<LoadResult> {
  const bytes = await readFile(path.join(FIXTURES_DIR, fileName));
  const result = await loadWorkbook(bytes, fileName);
  if (isLoadError(result)) throw new Error(`${fileName}: ${result.code} ${result.message}`);
  return result;
}

const fixtures = new Map<string, LoadResult>();
beforeAll(async () => {
  for (const spec of FIXTURE_SPECS) fixtures.set(spec.fileName, await loadFixture(spec.fileName));
});

function fixture(fileName: string): LoadResult {
  const loaded = fixtures.get(fileName);
  if (loaded === undefined) throw new Error(`fixture ${fileName} not loaded`);
  return loaded;
}

function compileOn(fileName: string, texts: readonly string[]): CompileResult {
  const { model, ledger } = fixture(fileName);
  return compileRules(texts, model, ledger);
}

function compiled(fileName: string, texts: readonly string[]): readonly EarsRuleAst[] {
  const result = compileOn(fileName, texts);
  if ("error" in result) throw new Error(`${result.error.source}: ${result.error.offset} ${result.error.message}`);
  return result.asts;
}

function compileError(fileName: string, text: string): EarsParseError {
  const result = compileOn(fileName, [text]);
  if (!("error" in result)) throw new Error(`expected an EarsParseError for ${text}`);
  return result.error;
}

/** Every AST field except `source`, for round-trip comparisons (Req 8.2). */
function withoutSource(ast: EarsRuleAst): Record<string, unknown> {
  return Object.fromEntries(Object.entries(ast).filter(([key]) => key !== "source"));
}

const RUNWAY = "saas-runway.xlsx";
const EDGE = "ugly-edge-cases.xlsx";

const runwayMonths = { kind: "name", name: "RunwayMonths" } as const;
const edgeCell = (address: string, row: number, col: number) =>
  ({ kind: "cell", ref: { sheet: "Edge", address, row, col } }) as const;

describe("compileRules: Rule_Kinds and EarsPatterns", () => {
  it("compiles No_Errors to not(isError(subject)) (Req 7.8)", () => {
    const [ast] = compiled(RUNWAY, ["THE RunwayMonths SHALL have no errors"]);
    expect(ast).toStrictEqual({
      id: "R1",
      source: "THE RunwayMonths SHALL have no errors",
      pattern: "ubiquitous",
      subject: runwayMonths,
      assertion: { kind: "not", clause: { kind: "isError", operand: runwayMonths } },
    });
  });

  it("compiles Bound to compare(subject, number) for every operator (Req 7.9)", () => {
    for (const op of ["=", "<>", "<", "<=", ">", ">="] as const) {
      const [ast] = compiled(RUNWAY, [`THE RunwayMonths SHALL be ${op} -2.5`]);
      expect(ast.assertion).toStrictEqual({
        kind: "compare",
        op,
        left: runwayMonths,
        right: { kind: "number", value: -2.5 },
      });
    }
  });

  it("compiles Monotonic to a monotonic predicate (Req 7.10)", () => {
    const [ast] = compiled(RUNWAY, ["THE RunwayMonths SHALL be non-decreasing in Cash"]);
    expect(ast.assertion).toStrictEqual({
      kind: "monotonic",
      subject: runwayMonths,
      input: { kind: "name", name: "Cash" },
    });
  });

  it("compiles Conservation to a conservation_sum predicate (Req 7.12)", () => {
    const [ast] = compiled(EDGE, ["THE Edge!D1 SHALL equal the sum of Edge!B3, Edge!B4,Edge!B5 ,Edge!B6"]);
    expect(ast.subject).toStrictEqual(edgeCell("D1", 1, 4));
    expect(ast.assertion).toStrictEqual({
      kind: "conservation_sum",
      subject: edgeCell("D1", 1, 4),
      operands: [edgeCell("B3", 3, 2), edgeCell("B4", 4, 2), edgeCell("B5", 5, 2), edgeCell("B6", 6, 2)],
    });
  });

  it("compiles every EarsPattern with its trigger and keeps the source text (Req 7.1)", () => {
    const burnPositive = {
      kind: "compare",
      op: ">",
      left: { kind: "name", name: "MonthlyBurn" },
      right: { kind: "number", value: 0 },
    } as const;
    const cases = [
      ["THE RunwayMonths SHALL be >= 0", "ubiquitous"],
      ["WHEN MonthlyBurn > 0 THE RunwayMonths SHALL be >= 0", "event"],
      ["WHILE MonthlyBurn > 0 THE RunwayMonths SHALL be >= 0", "state"],
      ["IF MonthlyBurn > 0 THEN THE RunwayMonths SHALL be >= 0", "unwanted"],
      ["WHERE MonthlyBurn > 0 THE RunwayMonths SHALL be >= 0", "optional"],
    ] as const;
    const asts = compiled(
      RUNWAY,
      cases.map(([text]) => text),
    );
    cases.forEach(([text, pattern], i) => {
      expect(asts[i].source).toBe(text);
      expect(asts[i].pattern).toBe(pattern);
      if (pattern === "ubiquitous") expect("trigger" in asts[i]).toBe(false);
      else expect(asts[i].trigger).toStrictEqual(burnPositive);
    });
  });

  it("compiles AND/OR triggers into OR of ANDs, with operand and number right sides", () => {
    const [ast] = compiled(RUNWAY, [
      "WHEN MonthlyBurn > 0 AND Cash >= OpEx OR Revenue <> 1e3 THE RunwayMonths SHALL be >= 0",
    ]);
    expect(ast.trigger).toStrictEqual({
      kind: "or",
      clauses: [
        {
          kind: "and",
          clauses: [
            { kind: "compare", op: ">", left: { kind: "name", name: "MonthlyBurn" }, right: { kind: "number", value: 0 } },
            { kind: "compare", op: ">=", left: { kind: "name", name: "Cash" }, right: { kind: "name", name: "OpEx" } },
          ],
        },
        { kind: "compare", op: "<>", left: { kind: "name", name: "Revenue" }, right: { kind: "number", value: 1000 } },
      ],
    });
  });

  it("assigns ids R1, R2, ... in input order and compiles deterministically (Req 7.3, 7.4)", () => {
    const texts = FIXTURE_RULE_SETS.get(RUNWAY) ?? [];
    const first = compiled(RUNWAY, texts);
    const second = compiled(RUNWAY, texts);
    expect(first.map((ast) => ast.id)).toEqual(["R1", "R2"]);
    expect(first.map((ast) => ast.source)).toEqual(texts);
    expect(second).toStrictEqual(first);
    expect(compiled(RUNWAY, [])).toEqual([]);
  });

  it("normalizes -0 and accepts exponent forms in numbers", () => {
    const [negZero, exp] = compiled(RUNWAY, ["THE RunwayMonths SHALL be > -0", "THE RunwayMonths SHALL be < 1.5e-7"]);
    const bound = negZero.assertion.kind === "compare" ? negZero.assertion.right : undefined;
    expect(bound?.kind === "number" && Object.is(bound.value, 0)).toBe(true);
    expect(exp.assertion).toMatchObject({ right: { kind: "number", value: 1.5e-7 } });
  });
});

describe("compileRules: operand resolution", () => {
  it("resolves names and Sheet!A1 references case-insensitively to the model spelling (Req 7.14-7.16)", () => {
    const canonical = compiled(RUNWAY, ["WHEN MonthlyBurn > 0 THE Runway!B5 SHALL be non-decreasing in Cash"]);
    const variants = [
      "when monthlyburn > 0 the runway!b5 shall be non-decreasing in cash",
      "WHEN MONTHLYBURN>0 THE RUNWAY!$B$5 SHALL BE NON-DECREASING IN CASH",
      "  When   mOnThLyBuRn  >  0\tThe 'runway'!b$5 Shall Be Non-Decreasing In cAsH  ",
    ];
    for (const text of variants) {
      const [ast] = compiled(RUNWAY, [text]);
      expect(ast.source).toBe(text);
      expect(withoutSource(ast)).toStrictEqual(withoutSource(canonical[0]));
    }
    expect(canonical[0].subject).toStrictEqual({ kind: "cell", ref: { sheet: "Runway", address: "B5", row: 5, col: 2 } });
  });

  it("resolves quoted sheet names with spaces", () => {
    const [ast] = compiled(EDGE, ["THE Edge!D9 SHALL be non-decreasing in 'side sheet'!a1"]);
    expect(ast.assertion).toStrictEqual({
      kind: "monotonic",
      subject: edgeCell("D9", 9, 4),
      input: { kind: "cell", ref: { sheet: "Side Sheet", address: "A1", row: 1, col: 1 } },
    });
    expect(printRule(ast)).toBe("THE Edge!D9 SHALL be non-decreasing in 'Side Sheet'!A1");
  });

  it.each([
    ["THE Runwy SHALL be >= 0", "Runwy", 'Unknown defined name "Runwy"'],
    ["THE RunwayMonths SHALL be non-decreasing in Cassh", "Cassh", 'Unknown defined name "Cassh"'],
    ["WHEN Burn > 0 THE RunwayMonths SHALL be >= 0", "Burn", 'Unknown defined name "Burn"'],
    ["WHEN MonthlyBurn > Opex2 THE RunwayMonths SHALL be >= 0", "Opex2", 'Unknown defined name "Opex2"'],
    ["THE Runways!B5 SHALL be >= 0", "Runways!B5", 'Unknown sheet "Runways"'],
    ["THE 'Run way'!B5 SHALL be >= 0", "'Run way'!B5", 'Unknown sheet "Run way"'],
    ["THE Runway!Z99 SHALL be >= 0", "Runway!Z99", "Unknown cell Runway!Z99"],
    ["THE RunwayMonths SHALL equal the sum of Cash, Runway!C1", "Runway!C1", "Unknown cell Runway!C1"],
  ])("%s: offset points at the unknown operand %s (Req 7.6)", (text, operand, message) => {
    const error = compileError(RUNWAY, text);
    expect(error.source).toBe(text);
    expect(error.offset).toBe(text.indexOf(operand));
    expect(error.message).toContain(message);
  });

  it("rejects an Unsupported subject cell as not fuzzable (Req 7.7)", () => {
    expect(fixture(EDGE).ledger.find((e) => e.ref.address === "D2")?.label).toBe("Unsupported");
    const text = "WHEN Edge!B3 > 0 THE edge!d2 SHALL have no errors";
    const error = compileError(EDGE, text);
    expect(error.offset).toBe(text.indexOf("edge!d2"));
    expect(error.message).toBe("The output Edge!D2 cannot be tested because DreadSheet does not evaluate it (Unsupported).");
  });

  it("rejects a defined name whose cell is Unsupported, but allows Unsupported non-subject operands (Req 7.7)", async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Data");
    sheet.getCell("A1").value = 5;
    sheet.getCell("B1").value = { formula: 'INDIRECT("A1")', result: 5 };
    sheet.getCell("C1").value = { formula: "A1*2", result: 10 };
    workbook.definedNames.add("Data!$B$1", "Dynamic");
    const loaded = await loadWorkbook(new Uint8Array(await workbook.xlsx.writeBuffer()), "built.xlsx");
    if (isLoadError(loaded)) throw new Error(loaded.message);

    const text = "THE dynamic SHALL be >= 0";
    const result = compileRules([text], loaded.model, loaded.ledger);
    expect(result).toStrictEqual({
      error: {
        source: text,
        offset: 4,
        message: "The output Dynamic (Data!B1) cannot be tested because DreadSheet does not evaluate it (Unsupported).",
      },
    });
    const allowed = compileRules(["WHEN Dynamic > 0 THE Data!C1 SHALL be >= 0"], loaded.model, loaded.ledger);
    expect("asts" in allowed).toBe(true);
  });

  it("returns the first failing rule's error with that rule's source", () => {
    const texts = ["THE RunwayMonths SHALL be >= 0", "THE Nope SHALL be >= 0", "THE Also SHALL be >= 0"];
    expect(compileOn(RUNWAY, texts)).toStrictEqual({
      error: { source: texts[1], offset: 4, message: 'Unknown defined name "Nope": the workbook defines no such name.' },
    });
  });
});

describe("compileRules: grammar errors (Req 7.5)", () => {
  it.each([
    ["", 0, '"THE", "WHEN", "WHILE", "IF", or "WHERE"', "end of rule"],
    ["   ", 3, '"THE", "WHEN", "WHILE", "IF", or "WHERE"', "end of rule"],
    ["SHALL RunwayMonths", 0, '"THE", "WHEN", "WHILE", "IF", or "WHERE"', '"SHALL"'],
    ["THERunwayMonths SHALL have no errors", 0, '"THE", "WHEN", "WHILE", "IF", or "WHERE"', '"THERunwayMonths"'],
    ["THE RunwayMonths SHAL be >= 0", 17, '"SHALL"', '"SHAL"'],
    ["THE RunwayMonths SHALL", 22, '"have", "be", or "equal"', "end of rule"],
    ["THE RunwayMonths SHALL is >= 0", 23, '"have", "be", or "equal"', '"is"'],
    ["THE RunwayMonths SHALL have errors", 28, '"no"', '"errors"'],
    ["THE RunwayMonths SHALL have no error", 31, '"errors"', '"error"'],
    ["THE RunwayMonths SHALL be 0", 26, 'a comparison operator (=, <>, <, <=, >, >=) or "non-decreasing"', '"0"'],
    ["THE RunwayMonths SHALL be >= zero", 29, "a number", '"zero"'],
    ["THE RunwayMonths SHALL be >= 1e999", 29, "a finite number", '"1e999"'],
    ["THE RunwayMonths SHALL be >= 0.", 30, "end of rule", '"."'],
    ["THE RunwayMonths SHALL be >= 0 AND <= 10", 31, "end of rule", '"AND"'],
    ["THE RunwayMonths SHALL be non-decreasing Cash", 41, '"in"', '"Cash"'],
    ["THE RunwayMonths SHALL equal sum of Cash", 29, '"the"', '"sum"'],
    ["THE RunwayMonths SHALL equal the sum of Cash,", 45, "a defined name or Sheet!A1 cell reference", "end of rule"],
    ["THE RunwayMonths SHALL equal the sum of Cash Revenue", 45, '"," or end of rule', '"Revenue"'],
    ["THE >= 0 SHALL have no errors", 4, "a defined name or Sheet!A1 cell reference", '">="'],
    ["WHEN MonthlyBurn THE RunwayMonths SHALL be >= 0", 17, "a comparison operator (=, <>, <, <=, >, >=)", '"THE"'],
    ["WHEN MonthlyBurn > THE RunwayMonths SHALL be >= 0", 19, "", ""],
    ["WHEN MonthlyBurn > ) THE RunwayMonths SHALL be >= 0", 19, "a number, defined name, or Sheet!A1 cell reference", '")"'],
    ["WHEN MonthlyBurn > 0 THEN THE RunwayMonths SHALL be >= 0", 21, '"AND", "OR", or "THE"', '"THEN"'],
    ["IF MonthlyBurn > 0 THE RunwayMonths SHALL be >= 0", 19, '"AND", "OR", or "THEN"', '"THE"'],
    ["IF MonthlyBurn > 0 THEN RunwayMonths SHALL be >= 0", 24, '"THE"', '"RunwayMonths"'],
    ["THE Runway!5 SHALL be >= 0", 11, 'a cell address such as A1 after "!"', '"5"'],
    ["THE 'Runway SHALL be >= 0", 25, `"'" to close the sheet name`, "end of rule"],
    ["THE 'Runway' SHALL be >= 0", 12, '"!" after the sheet name', '" "'],
  ])("%j: offset %i, expected %s", (text, offset, expected, found) => {
    const error = compileError(RUNWAY, text);
    expect(error.source).toBe(text);
    expect(error.offset).toBe(offset);
    // "WHEN MonthlyBurn > THE ..." reads THE as a defined name, so it is an unknown-operand error.
    if (expected === "") expect(error.message).toBe('Unknown defined name "THE": the workbook defines no such name.');
    else expect(error.message).toBe(`Expected ${expected}, found ${found}.`);
  });
});

describe("printRule (Req 8.1-8.3)", () => {
  const RUNWAY_TEXTS = [
    "the runwaymonths shall have no errors",
    "THE RunwayMonths SHALL be>=-0",
    "THE RunwayMonths SHALL be < 1e21",
    "THE RunwayMonths SHALL be <> 0.000001",
    "when monthlyburn > 0 and cash >= opex or revenue = 5 the runway!b5 shall be non-decreasing in cash",
    "while Cash > 0 the RunwayMonths shall equal the sum of Cash,Revenue,  OpEx",
    "if Runway!$B$4 <= 0 then the RunwayMonths shall have no errors",
    "where Revenue < OpEx OR Cash < 0 OR OpEx > 1 the MonthlyBurn shall be > 0",
  ];

  it("prints canonical text that compiles back to the same AST and prints identically", () => {
    const asts = compiled(RUNWAY, RUNWAY_TEXTS);
    const printed = asts.map(printRule);
    expect(printed).toEqual([
      "THE RunwayMonths SHALL have no errors",
      "THE RunwayMonths SHALL be >= 0",
      "THE RunwayMonths SHALL be < 1e+21",
      "THE RunwayMonths SHALL be <> 0.000001",
      "WHEN MonthlyBurn > 0 AND Cash >= OpEx OR Revenue = 5 THE Runway!B5 SHALL be non-decreasing in Cash",
      "WHILE Cash > 0 THE RunwayMonths SHALL equal the sum of Cash, Revenue, OpEx",
      "IF Runway!B4 <= 0 THEN THE RunwayMonths SHALL have no errors",
      "WHERE Revenue < OpEx OR Cash < 0 OR OpEx > 1 THE MonthlyBurn SHALL be > 0",
    ]);
    const reparsed = compiled(RUNWAY, printed);
    expect(reparsed.map(withoutSource)).toStrictEqual(asts.map(withoutSource));
    expect(reparsed.map(printRule)).toEqual(printed);
  });

  it("quotes sheet names only when needed, escaping apostrophes", async () => {
    const workbook = new ExcelJS.Workbook();
    for (const name of ["Plain_1.x", "Q1 Data", "Bob's", "2024"]) workbook.addWorksheet(name).getCell("A1").value = 1;
    const loaded = await loadWorkbook(new Uint8Array(await workbook.xlsx.writeBuffer()), "built.xlsx");
    if (isLoadError(loaded)) throw new Error(loaded.message);
    const texts = [
      "THE plain_1.x!a1 SHALL be >= 0",
      "THE 'q1 data'!A1 SHALL be >= 0",
      "THE 'bob''s'!A1 SHALL be >= 0",
      "THE '2024'!A1 SHALL be >= 0",
    ];
    const result = compileRules(texts, loaded.model, loaded.ledger);
    if ("error" in result) throw new Error(result.error.message);
    const printed = result.asts.map(printRule);
    expect(printed).toEqual([
      "THE Plain_1.x!A1 SHALL be >= 0",
      "THE 'Q1 Data'!A1 SHALL be >= 0",
      "THE 'Bob''s'!A1 SHALL be >= 0",
      "THE '2024'!A1 SHALL be >= 0",
    ]);
    const again = compileRules(printed, loaded.model, loaded.ledger);
    if ("error" in again) throw new Error(again.error.message);
    expect(again.asts.map(withoutSource)).toStrictEqual(result.asts.map(withoutSource));
  });

  it("throws for AST shapes compileRules never produces", () => {
    const base: EarsRuleAst = {
      id: "R9",
      source: "",
      pattern: "ubiquitous",
      subject: runwayMonths,
      assertion: { kind: "isNumber", operand: runwayMonths },
    };
    expect(() => printRule(base)).toThrow(/R9 has a "isNumber" assertion/);
    expect(() =>
      printRule({ ...base, pattern: "event", assertion: { kind: "not", clause: { kind: "isError", operand: runwayMonths } } }),
    ).toThrow(/event rule R9 has no trigger/);
  });
});

describe("buildArbitrary (Req 10)", () => {
  const VALID: readonly FuzzDomain[] = [
    { kind: "cents", minCents: 0, maxCents: 100_000_000 },
    { kind: "cents", minCents: -5_000_000, maxCents: 5_000_000 },
    { kind: "cents", minCents: 1, maxCents: 1_000 },
    { kind: "integer", min: 0, max: 360 },
    { kind: "integer", min: -1_000, max: 1_000 },
    { kind: "integer", min: -600, max: -3 },
    { kind: "double", min: -1e6, max: 1e6 },
    { kind: "double", min: 1.5, max: 2.5 },
    { kind: "double", min: -Number.MAX_VALUE, max: Number.MAX_VALUE },
    { kind: "rate", min: 0, max: 0.25 },
    { kind: "rate", min: -0.05, max: 0.25 },
    { kind: "integer", min: 7, max: 7 },
  ];

  function bounds(domain: FuzzDomain): { min: number; max: number } {
    return domain.kind === "cents"
      ? { min: domain.minCents / 100, max: domain.maxCents / 100 }
      : { min: domain.min, max: domain.max };
  }

  it.each(VALID.map((domain) => [JSON.stringify(domain), domain] as const))(
    "%s: 1,000 samples with seed 4242 are in bounds, never -0, and include min, max, and 0 (Req 10.1-10.5)",
    (_label, domain) => {
      const arbitrary = buildArbitrary(domain);
      if (isDomainError(arbitrary)) throw new Error(arbitrary.message);
      const samples = fc.sample(arbitrary, { seed: 4242, numRuns: 1_000 });
      const { min, max } = bounds(domain);
      for (const value of samples) {
        expect(Number.isFinite(value)).toBe(true);
        expect(value).toBeGreaterThanOrEqual(min);
        expect(value).toBeLessThanOrEqual(max);
        expect(Object.is(value, -0)).toBe(false);
        if (domain.kind === "cents") expect(Math.round(value * 100) / 100).toBe(value);
        if (domain.kind === "integer") expect(Number.isInteger(value)).toBe(true);
      }
      expect(samples).toContain(min);
      expect(samples).toContain(max);
      if (min <= 0 && max >= 0) expect(samples).toContain(0);
    },
  );

  it("maps -0 to 0 even when a bound is -0 (Req 10.4)", () => {
    for (const domain of [
      { kind: "double", min: -0, max: -0 },
      { kind: "double", min: -1, max: -0 },
      { kind: "cents", minCents: -100, maxCents: 0 },
    ] satisfies FuzzDomain[]) {
      const arbitrary = buildArbitrary(domain);
      if (isDomainError(arbitrary)) throw new Error(arbitrary.message);
      const samples = fc.sample(arbitrary, { seed: 4242, numRuns: 1_000 });
      expect(samples.some((value) => Object.is(value, -0))).toBe(false);
      expect(samples).toContain(0);
    }
  });

  it.each([
    [{ kind: "cents", minCents: 5, maxCents: 4 }, "minCents", '"minCents" (5) must be less than or equal to "maxCents" (4)'],
    [{ kind: "integer", min: 1, max: 0 }, "min", '"min" (1) must be less than or equal to "max" (0)'],
    [{ kind: "double", min: 0.5, max: 0.25 }, "min", "must be less than or equal"],
    [{ kind: "cents", minCents: 0.5, maxCents: 10 }, "minCents", '"minCents" must be an integer, got 0.5'],
    [{ kind: "cents", minCents: 0, maxCents: 10.25 }, "maxCents", '"maxCents" must be an integer'],
    [{ kind: "integer", min: 0, max: 2.5 }, "max", '"max" must be an integer'],
    [{ kind: "integer", min: 0, max: 2 ** 60 }, "max", "safe integer"],
    [{ kind: "double", min: Number.NEGATIVE_INFINITY, max: 1 }, "min", '"min" must be a finite number, got -Infinity'],
    [{ kind: "rate", min: 0, max: Number.NaN }, "max", '"max" must be a finite number, got NaN'],
    [{ kind: "cents", minCents: 0, maxCents: Number.POSITIVE_INFINITY }, "maxCents", "finite number"],
  ] satisfies [FuzzDomain, string, string][])(
    "%j returns a DomainError naming %s (Req 10.6)",
    (domain, field, message) => {
      const result = buildArbitrary(domain);
      expect(isDomainError(result)).toBe(true);
      if (!isDomainError(result)) return;
      expect(result.field).toBe(field);
      expect(result.message).toContain(message);
    },
  );

  it("returns a DomainError, not a throw, for malformed runtime input", () => {
    const malformed: unknown[] = [null, { kind: "money", min: 0, max: 1 }, { kind: "integer", min: "0", max: 1 }];
    const fields = malformed.map((domain) => {
      const result = buildArbitrary(domain as FuzzDomain);
      return isDomainError(result) ? result.field : "arbitrary";
    });
    expect(fields).toEqual(["kind", "kind", "min"]);
  });
});

describe("Rule_Translator_Port and Stub_Translator (Req 9)", () => {
  afterEach(() => {
    vi.restoreAllMocks();
  });

  it("returns a fixed rule set for every Fixture_Set file name, and each compiles on its fixture in canonical form", () => {
    expect([...FIXTURE_RULE_SETS.keys()].sort()).toEqual(FIXTURE_SPECS.map((s) => s.fileName).sort());
    for (const spec of FIXTURE_SPECS) {
      const { model } = fixture(spec.fileName);
      const rules = stubTranslator.translate(spec.fileName, model);
      expect(rules).toEqual(FIXTURE_RULE_SETS.get(spec.fileName));
      expect(rules.length).toBeGreaterThan(0);
      const asts = compiled(spec.fileName, rules);
      expect(asts.map(printRule)).toEqual(rules);
    }
  });

  it("covers the planted failures for RunwayMonths, MarginPerNetUnit, and Payment", () => {
    const subjects = (fileName: string) =>
      compiled(fileName, FIXTURE_RULE_SETS.get(fileName) ?? []).map((ast) => [
        ast.subject.kind === "name" ? ast.subject.name : "",
        ast.assertion.kind,
      ]);
    expect(subjects(RUNWAY)).toEqual([
      ["RunwayMonths", "not"],
      ["RunwayMonths", "compare"],
    ]);
    expect(subjects("unit-margin.xlsx")).toEqual([["MarginPerNetUnit", "not"]]);
    expect(subjects("loan-irr.xlsx")).toEqual([["Payment", "not"]]);
  });

  it("matches fixture names after trimming, in any case", () => {
    const { model } = fixture(RUNWAY);
    expect(stubTranslator.translate("  SAAS-Runway.XLSX ", model)).toEqual(FIXTURE_RULE_SETS.get(RUNWAY));
  });

  it("returns EARS-valid text unchanged, and other text unchanged so compileRules can report it (Req 9.3)", () => {
    const { model } = fixture(RUNWAY);
    for (const text of ["WHEN MonthlyBurn > 0 THE RunwayMonths SHALL be >= 0", "  the runwaymonths shall have no errors  "]) {
      expect(stubTranslator.translate(text, model)).toEqual([text]);
      expect("asts" in compileOn(RUNWAY, [text])).toBe(true);
    }
    expect(stubTranslator.translate("runway should never be negative", model)).toEqual([
      "runway should never be negative",
    ]);
    expect(stubTranslator.translate("constructor", model)).toEqual(["constructor"]);
  });

  it("is deterministic and returns a fresh array each call (Req 9.5)", () => {
    const { model } = fixture(RUNWAY);
    const first = stubTranslator.translate(RUNWAY, model);
    const second = stubTranslator.translate(RUNWAY, model);
    expect(second).toEqual(first);
    expect(second).not.toBe(first);
  });

  it("issues zero network requests while translating and compiling (Req 9.6)", () => {
    const fetchSpy = vi.spyOn(globalThis, "fetch");
    for (const spec of FIXTURE_SPECS) {
      const { model, ledger } = fixture(spec.fileName);
      compileRules(translateRules(spec.fileName, model), model, ledger);
    }
    expect(fetchSpy).not.toHaveBeenCalled();
  });

  it("uses the Stub_Translator unless a translator is injected (Req 9.1, 9.2)", () => {
    const { model } = fixture(RUNWAY);
    expect(translateRules(RUNWAY, model)).toEqual(stubTranslator.translate(RUNWAY, model));
    const calls: [string, string][] = [];
    const injected: RuleTranslatorPort = {
      translate(text, workbook) {
        calls.push([text, workbook.fileName]);
        return ["THE RunwayMonths SHALL be >= 0"];
      },
    };
    expect(translateRules("keep runway positive", model, injected)).toEqual(["THE RunwayMonths SHALL be >= 0"]);
    expect(calls).toEqual([["keep runway positive", RUNWAY]]);
  });
});
