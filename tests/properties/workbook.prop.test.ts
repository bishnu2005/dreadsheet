/**
 * Property_Suite, workbook layer (01-engine-core task 11): P1, P3, P8.
 * Run with `npm run test:props`. Seed 4242, at least 100 runs (Req 17.2).
 */
import * as ExcelJS from "exceljs";
import { fc, test } from "@fast-check/vitest";
import { describe, expect } from "vitest";
import {
  type CellKey,
  type CellScalar,
  CONTRACTS_VERSION,
  type ExcelErrorCode,
  type TrustLabel,
  type WorkbookCell,
  type WorkbookModel,
} from "../../src/core/contracts";
import { buildParityInstance, toScalar } from "../../src/core/hf-parity";
import { synthesizePatch } from "../../src/core/patch-verifier";
import { type PreflightFinding, scanFormula } from "../../src/core/preflight-scanner";
import { sha256Hex } from "../../src/core/sha256";
import { buildLedger } from "../../src/core/trust-ledger";
import type { LoadResult } from "../../src/core/workbook-adapter";
import {
  fixtureJobArb,
  jobConfig,
  loadBytes,
  PROPERTY_TIMEOUT_MS,
  readFixture,
  runJob,
  scalarEqualSpec,
  SEED,
  verifyOrFail,
} from "./support";

const ERROR_CODES: readonly ExcelErrorCode[] = [
  "#NULL!",
  "#DIV/0!",
  "#VALUE!",
  "#REF!",
  "#NAME?",
  "#NUM!",
  "#N/A",
  "#SPILL!",
  "#CALC!",
];

function columnLetters(col: number): string {
  let letters = "";
  for (let n = col; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
  return letters;
}

// ---------------------------------------------------------------------------
// P1 generators: workbook specifications of literal values and formulas with cached results
// ---------------------------------------------------------------------------

/** Text pieces that stress XML escaping, whitespace, and non-ASCII handling. */
const textArb: fc.Arbitrary<string> = fc
  .array(
    fc.oneof(
      { arbitrary: fc.string({ maxLength: 8 }), weight: 4 },
      { arbitrary: fc.constantFrom(" ", "  ", "\t", "\n", "&", "<", ">", '"', "'", "ä", "€", "日本", "😀", "=A1"), weight: 1 },
    ),
    { maxLength: 4 },
  )
  .map((parts) => parts.join(""));

/** Finite numbers of every scale, including -0, subnormals, and the largest doubles. */
const numberArb: fc.Arbitrary<number> = fc.oneof(
  fc.double({ noNaN: true, noDefaultInfinity: true }),
  fc.integer(),
  fc.integer({ min: -1e9, max: 1e9 }).map((cents) => cents / 100),
);

/** Dates from 1900-03-01 (after Excel's fictitious 1900-02-29) with millisecond precision. */
const dateArb: fc.Arbitrary<Date> = fc.date({
  min: new Date(Date.UTC(1900, 2, 1)),
  max: new Date(Date.UTC(9999, 11, 31)),
  noInvalidDate: true,
});

type LiteralSpec =
  | { readonly kind: "number"; readonly value: number }
  | { readonly kind: "string"; readonly value: string }
  | { readonly kind: "boolean"; readonly value: boolean }
  | { readonly kind: "error"; readonly code: ExcelErrorCode }
  | { readonly kind: "date"; readonly value: Date }
  | { readonly kind: "richText"; readonly parts: readonly string[] };

/**
 * Cached formula results. The empty string is left out: ExcelJS 4.4 writes it as
 * `<v></v>` (as Excel does) but its reader drops it, so such a cell loads with
 * `cached: undefined`. Recorded as a known gap in `.kiro/notes/state.md` (task 11).
 */
type ResultSpec = Exclude<LiteralSpec, { kind: "date" } | { kind: "richText" }>;

const errorArb = fc.constantFrom(...ERROR_CODES);

const resultArb: fc.Arbitrary<ResultSpec> = fc.oneof(
  numberArb.map((value): ResultSpec => ({ kind: "number", value })),
  textArb.filter((value) => value !== "").map((value): ResultSpec => ({ kind: "string", value })),
  fc.boolean().map((value): ResultSpec => ({ kind: "boolean", value })),
  errorArb.map((code): ResultSpec => ({ kind: "error", code })),
);

const literalArb: fc.Arbitrary<LiteralSpec> = fc.oneof(
  resultArb,
  textArb.map((value): LiteralSpec => ({ kind: "string", value })),
  dateArb.map((value): LiteralSpec => ({ kind: "date", value })),
  fc
    .array(textArb.filter((part) => part !== ""), { minLength: 1, maxLength: 3 })
    .map((parts): LiteralSpec => ({ kind: "richText", parts })),
);

const SHEET_NAMES = ["Sheet1", "Data", "Side Sheet", "O'Brien", "Q1 2026", "Übersicht", "数据"] as const;

function quoteSheet(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

/** Formula text without a leading `=`: references, ranges, names, literals, calls, and operators. */
const formulaArb: fc.Arbitrary<string> = (() => {
  const cellRef = fc
    .tuple(fc.integer({ min: 1, max: 30 }), fc.integer({ min: 1, max: 12 }), fc.boolean(), fc.boolean())
    .map(([row, col, absCol, absRow]) => `${absCol ? "$" : ""}${columnLetters(col)}${absRow ? "$" : ""}${row}`);
  const atom = fc.oneof(
    cellRef,
    fc.tuple(cellRef, cellRef).map(([a, b]) => `SUM(${a}:${b})`),
    fc.tuple(fc.constantFrom(...SHEET_NAMES), cellRef).map(([sheet, ref]) => `${quoteSheet(sheet)}!${ref}`),
    fc.constantFrom("Cash", "MonthlyBurn", "TRUE", "FALSE", "PI()"),
    fc.integer({ min: -1000, max: 1000 }).map(String),
    fc.integer({ min: 0, max: 100_000 }).map((c) => String(c / 100)),
    fc.string({ maxLength: 6 }).map((s) => `"${s.replace(/"/g, '""')}"`),
  );
  const { formula } = fc.letrec<{ formula: string }>((tie) => ({
    formula: fc.oneof(
      { maxDepth: 3, depthIdentifier: "p1-formula" },
      atom,
      fc
        .tuple(tie("formula"), fc.constantFrom("+", "-", "*", "/", "&", "=", "<>", "<=", ">"), tie("formula"))
        .map(([a, op, b]) => `${a}${op}${b}`),
      fc
        .tuple(fc.constantFrom("SUM", "MIN", "MAX", "IF", "ROUND", "CONCAT", "IFERROR"), fc.array(tie("formula"), { minLength: 1, maxLength: 3 }), fc.boolean())
        .map(([fn, args, spaced]) => (spaced ? `${fn}( ${args.join(" , ")} )` : `${fn}(${args.join(",")})`)),
      tie("formula").map((inner) => `(${inner})`),
    ),
  }));
  return formula;
})();

type CellSpec =
  | { readonly address: string; readonly literal: LiteralSpec }
  | { readonly address: string; readonly formula: string; readonly result: ResultSpec };

interface SheetSpec {
  readonly name: string;
  readonly cells: readonly CellSpec[];
}

const addressArb = fc.tuple(fc.integer({ min: 1, max: 40 }), fc.integer({ min: 1, max: 12 }));

const sheetCellsArb: fc.Arbitrary<readonly CellSpec[]> = fc
  .uniqueArray(addressArb, { maxLength: 16, selector: ([row, col]) => `${row}:${col}` })
  .chain((addresses) =>
    fc.tuple(
      ...addresses.map(([row, col]) => {
        const address = `${columnLetters(col)}${row}`;
        return fc.oneof(
          literalArb.map((literal): CellSpec => ({ address, literal })),
          fc.record({ formula: formulaArb, result: resultArb }).map((f): CellSpec => ({ address, ...f })),
        );
      }),
    ),
  );

const workbookSpecArb: fc.Arbitrary<readonly SheetSpec[]> = fc
  .uniqueArray(fc.constantFrom(...SHEET_NAMES), { minLength: 1, maxLength: 3 })
  .chain((names) => fc.tuple(...names.map((name) => sheetCellsArb.map((cells): SheetSpec => ({ name, cells })))));

function excelValue(spec: LiteralSpec): ExcelJS.CellValue {
  switch (spec.kind) {
    case "number":
    case "string":
    case "boolean":
    case "date":
      return spec.value;
    case "error":
      // ExcelJS typings omit #SPILL! and #CALC!; the writer accepts any code.
      return { error: spec.code } as ExcelJS.CellErrorValue;
    case "richText":
      return { richText: spec.parts.map((text, i) => (i % 2 === 1 ? { text, font: { bold: true } } : { text })) };
  }
}

/** The CellScalar Requirement 3.7 says the adapter stores for a literal or cached result. */
function expectedScalar(spec: LiteralSpec): CellScalar {
  switch (spec.kind) {
    case "number":
      return spec.value === 0 ? 0 : spec.value;
    case "string":
    case "boolean":
      return spec.value;
    case "error":
      return { kind: "error", code: spec.code };
    case "date":
      // 1900-system serial: days since 1899-12-30 for dates after 1900-02-28.
      return 25569 + spec.value.getTime() / 86_400_000;
    case "richText":
      return spec.parts.join("");
  }
}

async function writeWorkbook(sheets: readonly SheetSpec[]): Promise<Uint8Array> {
  const workbook = new ExcelJS.Workbook();
  for (const sheet of sheets) {
    const worksheet = workbook.addWorksheet(sheet.name);
    for (const cell of sheet.cells) {
      worksheet.getCell(cell.address).value =
        "literal" in cell
          ? excelValue(cell.literal)
          : ({ formula: cell.formula, result: excelValue(cell.result) } as ExcelJS.CellFormulaValue);
    }
  }
  return new Uint8Array(await workbook.xlsx.writeBuffer());
}

// ---------------------------------------------------------------------------
// P3 generators: (cached value, engine value, unsupported flag) triples
// ---------------------------------------------------------------------------

type EngineSpec =
  | { readonly kind: "number"; readonly value: number }
  | { readonly kind: "string"; readonly value: string }
  | { readonly kind: "boolean"; readonly value: boolean }
  | { readonly kind: "error"; readonly code: ExcelErrorCode };

/**
 * Engine values with a formula that makes HyperFormula return exactly that value.
 * Numbers have at most 11 significant digits so HyperFormula's output rounding
 * keeps them exact. `#NULL!` and `#SPILL!` cannot come from HyperFormula 3.5.
 */
const engineArb: fc.Arbitrary<EngineSpec> = fc.oneof(
  fc.integer({ min: -1e9, max: 1e9 }).map((cents): EngineSpec => ({ kind: "number", value: cents / 100 })),
  fc.integer({ min: -1e9, max: 1e9 }).map((value): EngineSpec => ({ kind: "number", value })),
  fc.string({ maxLength: 8 }).filter((s) => !s.includes('"')).map((value): EngineSpec => ({ kind: "string", value })),
  fc.boolean().map((value): EngineSpec => ({ kind: "boolean", value })),
  fc
    .constantFrom<ExcelErrorCode>("#DIV/0!", "#N/A", "#NUM!", "#VALUE!", "#NAME?", "#REF!", "#CALC!")
    .map((code): EngineSpec => ({ kind: "error", code })),
);

function engineFormula(spec: EngineSpec, address: string): string {
  switch (spec.kind) {
    case "number":
      return String(spec.value);
    case "string":
      return `"${spec.value}"`;
    case "boolean":
      return spec.value ? "TRUE()" : "FALSE()";
    case "error":
      switch (spec.code) {
        case "#DIV/0!":
          return "1/0";
        case "#N/A":
          return "NA()";
        case "#NUM!":
          return "SQRT(-1)";
        case "#VALUE!":
          return '"a"*1';
        case "#NAME?":
          return "NO_SUCH_FUNCTION()";
        case "#REF!":
          return "#REF!";
        default:
          return address; // a cell that reads itself: HyperFormula CYCLE, mapped to #CALC!
      }
  }
}

function engineScalar(spec: EngineSpec): CellScalar {
  return spec.kind === "error" ? { kind: "error", code: spec.code } : spec.value;
}

/** Formulas the Preflight_Scanner flags: every Unsupported_Construct kind. */
const UNSUPPORTED_FORMULAS = [
  'INDIRECT("A1")',
  "OFFSET(A1,0,0)",
  'GETPIVOTDATA("Sales",A1)',
  'CUBEVALUE("Model")',
  'WEBSERVICE("https://example.invalid")',
  "SUM(Sheet1:Sheet3!A1)",
  "Table1[Amount]*2",
  "[1]Sheet1!A1+1",
  "'[Book.xlsx]Sheet1'!A1",
] as const;

const anyScalarArb: fc.Arbitrary<CellScalar> = fc.oneof(
  fc.double({ noNaN: true, noDefaultInfinity: true }).map((n) => (n === 0 ? 0 : n)),
  fc.string({ maxLength: 8 }),
  fc.boolean(),
  errorArb.map((code): CellScalar => ({ kind: "error", code })),
  fc.constant(null),
);

/** Cached values related to the engine value: equal, near the tolerance boundary, or of another kind. */
function cachedArb(engine: EngineSpec): fc.Arbitrary<CellScalar | undefined> {
  const options: fc.Arbitrary<CellScalar | undefined>[] = [
    fc.constant(undefined),
    fc.constant(engineScalar(engine)),
    anyScalarArb,
  ];
  if (engine.kind === "number") {
    const e = engine.value;
    options.push(
      fc
        .tuple(fc.constantFrom(0.5, 0.999, 1.001, 2, 1e6), fc.constantFrom(-1, 1))
        .map(([k, sign]) => e + sign * k * 1e-9 * Math.max(1, Math.abs(e))),
    );
  }
  if (engine.kind === "string") {
    options.push(fc.constant(engine.value.toUpperCase() === engine.value ? engine.value.toLowerCase() : engine.value.toUpperCase()));
    options.push(fc.constant(`${engine.value} `));
  }
  if (engine.kind === "boolean") options.push(fc.constant(!engine.value));
  if (engine.kind === "error") options.push(errorArb.map((code): CellScalar => ({ kind: "error", code })));
  return fc.oneof(...options);
}

interface Triple {
  readonly engine: EngineSpec;
  readonly cached: CellScalar | undefined;
  /** Index into UNSUPPORTED_FORMULAS, or `undefined` for a supported formula. */
  readonly unsupported: number | undefined;
}

const tripleArb: fc.Arbitrary<Triple> = engineArb.chain((engine) =>
  fc.record({
    engine: fc.constant(engine),
    cached: cachedArb(engine),
    unsupported: fc.option(fc.integer({ min: 0, max: UNSUPPORTED_FORMULAS.length - 1 }), { nil: undefined }),
  }),
);

/** Requirement 6 criteria 2 to 5, in priority order. */
function expectedLabel(triple: Triple): TrustLabel {
  if (triple.unsupported !== undefined) return "Unsupported";
  if (triple.cached === undefined) return "No oracle";
  return scalarEqualSpec(triple.cached, engineScalar(triple.engine)) ? "Verified" : "Divergent";
}

/** A one-sheet WorkbookModel with one formula cell per triple in column B; A1 holds a value. */
function ledgerModel(triples: readonly Triple[]): WorkbookModel {
  const cells: WorkbookCell[] = [{ ref: { sheet: "Ledger", address: "A1", row: 1, col: 1 }, cached: 7 }];
  triples.forEach((triple, i) => {
    const address = `B${i + 1}`;
    cells.push({
      ref: { sheet: "Ledger", address, row: i + 1, col: 2 },
      cached: triple.cached,
      formula: triple.unsupported === undefined ? engineFormula(triple.engine, address) : UNSUPPORTED_FORMULAS[triple.unsupported],
      formulaKind: "single",
    });
  });
  return {
    contractsVersion: CONTRACTS_VERSION,
    fileName: "p3.xlsx",
    byteLength: 0,
    sha256: "",
    sheets: [{ name: "Ledger", index: 0, rowCount: triples.length, columnCount: 2, cells, merges: [] }],
    namedRanges: [],
    nonEmptyCellCount: cells.length,
    formulaCount: triples.length,
    warnings: [],
  };
}

// ---------------------------------------------------------------------------
// P8 helpers
// ---------------------------------------------------------------------------

interface Snapshot {
  readonly model: WorkbookModel;
  readonly sheets: unknown;
  readonly names: unknown;
  readonly bytesSha256: string;
}

async function snapshot(loaded: LoadResult, bytes: Uint8Array): Promise<Snapshot> {
  return {
    model: structuredClone(loaded.model),
    sheets: loaded.hf.getAllSheetsSerialized(),
    names: loaded.hf.getAllNamedExpressionsSerialized(),
    bytesSha256: await sha256Hex(bytes),
  };
}

async function expectUnchanged(loaded: LoadResult, bytes: Uint8Array, before: Snapshot, after: string): Promise<void> {
  expect(loaded.model, `WorkbookModel changed by ${after}`).toStrictEqual(before.model);
  expect(await sha256Hex(bytes), `input bytes changed by ${after}`).toBe(before.bytesSha256);
  expect(loaded.hf.getAllSheetsSerialized(), `HF_Instance cells changed by ${after}`).toStrictEqual(before.sheets);
  expect(loaded.hf.getAllNamedExpressionsSerialized(), `HF named expressions changed by ${after}`).toStrictEqual(
    before.names,
  );
}

// ---------------------------------------------------------------------------
// Properties
// ---------------------------------------------------------------------------

describe("Property_Suite: workbook layer", () => {
  // EARS (Req 17.4, 3.1, 3.6, 3.7): FOR ALL generated workbook specifications of literal values and
  // formulas with cached results, writing with ExcelJS then loading with the Workbook_Adapter SHALL yield
  // formulas equal to the originals and cached values Scalar_Equal to the originals.
  // Feature: 01-engine-core, Property 1: ExcelJS round-trip
  test.prop([workbookSpecArb], { seed: SEED, numRuns: 200 })(
    "P1: an ExcelJS-written workbook loads with its formulas and Scalar_Equal cached values",
    async (sheets) => {
      const bytes = await writeWorkbook(sheets);
      const { model } = await loadBytes(bytes, "p1.xlsx");

      expect(model.contractsVersion).toBe(CONTRACTS_VERSION);
      expect(model.sheets.map((sheet) => sheet.name)).toStrictEqual(sheets.map((sheet) => sheet.name));
      sheets.forEach((sheet, i) => {
        const loaded = new Map(model.sheets[i].cells.map((cell) => [cell.ref.address, cell]));
        expect([...loaded.keys()].sort()).toStrictEqual(sheet.cells.map((cell) => cell.address).sort());
        for (const spec of sheet.cells) {
          const cell = loaded.get(spec.address);
          const where = `${sheet.name}!${spec.address}`;
          expect(cell?.readError, `${where} readError`).toBeUndefined();
          const expected = expectedScalar("literal" in spec ? spec.literal : spec.result);
          if ("literal" in spec) {
            expect(cell?.formula, `${where} formula`).toBeUndefined();
          } else {
            expect(cell?.formula, `${where} formula`).toBe(spec.formula);
          }
          const cached = cell?.cached;
          expect(
            cached !== undefined && scalarEqualSpec(cached, expected),
            `${where} cached ${JSON.stringify(cached)}, expected ${JSON.stringify(expected)}`,
          ).toBe(true);
        }
      });
    },
    PROPERTY_TIMEOUT_MS,
  );

  // EARS (Req 17.6, 6.2, 6.3, 6.4, 6.5): FOR ALL generated triples of cached value, engine value, and
  // unsupported flag, the Trust_Ledger SHALL assign exactly the label given by Requirement 6 criteria 2 to 5.
  // Feature: 01-engine-core, Property 3: Trust Ledger classification
  test.prop([fc.array(tripleArb, { minLength: 1, maxLength: 12 })], { seed: SEED, numRuns: 300 })(
    "P3: the Trust_Ledger label follows Unsupported, No oracle, Verified, Divergent",
    (triples) => {
      const model = ledgerModel(triples);
      const findings = new Map<CellKey, PreflightFinding>();
      for (const cell of model.sheets[0].cells) {
        if (cell.formula === undefined) continue;
        const finding = scanFormula(cell.formula);
        if (finding !== null) findings.set(`Ledger!${cell.ref.address}`, finding);
      }
      const hf = buildParityInstance(model, { cachedOnly: new Set(findings.keys()) });
      try {
        const ledger = buildLedger(model, hf, findings);
        expect(ledger.map((entry) => entry.ref.address)).toStrictEqual(triples.map((_, i) => `B${i + 1}`));
        triples.forEach((triple, i) => {
          const entry = ledger[i];
          const where = `Ledger!B${i + 1} (${entry.formula})`;
          if (triple.unsupported === undefined) {
            // Harness check: the formula really makes HyperFormula return the generated engine value.
            const engine = toScalar(hf.getCellValue({ sheet: 0, row: i, col: 1 }));
            expect(engine, `${where} harness engine value`).toStrictEqual(engineScalar(triple.engine));
          } else {
            expect(findings.has(`Ledger!B${i + 1}`), `${where} harness: scanner flags the formula`).toBe(true);
          }
          expect(entry.label, `${where} cached ${JSON.stringify(triple.cached)}`).toBe(expectedLabel(triple));
          if (entry.label === "Unsupported") expect(entry.engineValue, `${where} engineValue`).toBeUndefined();
          if (entry.label === "No oracle") expect(entry.excelValue, `${where} excelValue`).toBeUndefined();
        });
      } finally {
        hf.destroy();
      }
    },
    PROPERTY_TIMEOUT_MS,
  );

  // EARS (Req 17.11, 3.12, 11.6, 14.1): FOR ALL fuzz jobs and patch verifications, the WorkbookModel SHALL
  // deep-equal its pre-job snapshot, the input bytes SHALL keep the same SHA-256, and every HF_Instance cell
  // SHALL hold its pre-job content after the job.
  // Feature: 01-engine-core, Property 8: Workbook non-mutation isolation
  test.prop([fixtureJobArb], { seed: SEED, numRuns: 200 })(
    "P8: fuzz jobs and patch verifications leave the model, the bytes, and the HF_Instance unchanged",
    async (job) => {
      const bytes = await readFixture(job.file);
      const bytesSha256 = await sha256Hex(bytes);
      const loaded = await loadBytes(bytes, job.file);
      expect(await sha256Hex(bytes), "loadWorkbook changed the input bytes").toBe(bytesSha256);
      expect(loaded.model.sha256).toBe(bytesSha256);

      const config = jobConfig(loaded, job);
      const beforeJob = await snapshot(loaded, bytes);
      const summary = runJob(loaded, config);
      await expectUnchanged(loaded, bytes, beforeJob, "runFuzzJob");

      // Patch verification: whenever the job failed and a template matches its failures.
      if (summary.failures.length === 0) return;
      const synthesis = synthesizePatch(loaded.model, loaded.ledger, summary.failures, config.rules);
      if (!("patch" in synthesis)) return;
      const beforeVerify = await snapshot(loaded, bytes);
      await verifyOrFail(loaded.model, synthesis.patch, config);
      await expectUnchanged(loaded, bytes, beforeVerify, "verifyPatch");
    },
    PROPERTY_TIMEOUT_MS,
  );
});
