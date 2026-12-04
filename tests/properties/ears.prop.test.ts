/**
 * Property_Suite, EARS compiler and printer (01-engine-core task 11): P9.
 * Run with `npm run test:props`. Seed 4242, at least 100 runs (Req 17.2).
 */
import * as ExcelJS from "exceljs";
import { fc, test } from "@fast-check/vitest";
import { beforeAll, describe, expect } from "vitest";
import type { EarsPattern, EarsRuleAst } from "../../src/core/contracts";
import { compileRules, printRule } from "../../src/core/ears-compiler";
import type { LoadResult } from "../../src/core/workbook-adapter";
import { loadBytes, PROPERTY_PARAMS, PROPERTY_TIMEOUT_MS } from "./support";

// ---------------------------------------------------------------------------
// Workbook: plain, quoted (space), escaped-quote, and non-ASCII sheet names; single-cell
// and multi-cell defined names, including `.`, `_`, and non-ASCII characters.
// ---------------------------------------------------------------------------

const SHEETS: Readonly<Record<string, readonly string[]>> = {
  Model: ["A1", "A2", "A3", "B1", "B2", "C10", "AB7"],
  "Side Sheet": ["C2", "C3"],
  "O'Brien": ["A1", "B7"],
  Données: ["A1", "D4"],
};

const NAMES: readonly { readonly name: string; readonly range: string }[] = [
  { name: "Revenue", range: "Model!$A$1" },
  { name: "Cost_2026", range: "Model!$A$2" },
  { name: "net.margin", range: "Model!$B$1" },
  { name: "Umsätze", range: "'Données'!$A$1" },
  { name: "SideTotal", range: "'Side Sheet'!$C$3" },
  { name: "Costs", range: "Model!$A$1:$A$3" },
];

async function buildWorkbook(): Promise<LoadResult> {
  const workbook = new ExcelJS.Workbook();
  for (const [name, addresses] of Object.entries(SHEETS)) {
    const sheet = workbook.addWorksheet(name);
    addresses.forEach((address, i) => {
      sheet.getCell(address).value = i % 3 === 2 ? { formula: `${addresses[0]}*2`, result: 2 } : i + 1;
    });
  }
  for (const { name, range } of NAMES) workbook.definedNames.add(range, name);
  return loadBytes(new Uint8Array(await workbook.xlsx.writeBuffer()), "p9.xlsx");
}

// ---------------------------------------------------------------------------
// Rule-text generators. Texts vary keyword case, operand case, `$` anchors,
// whitespace, and number spelling; every text is one the compiler accepts.
// ---------------------------------------------------------------------------

/** Random per-character case. */
function anyCase(word: string): fc.Arbitrary<string> {
  return fc
    .array(fc.boolean(), { minLength: word.length, maxLength: word.length })
    .map((upper) => [...word].map((ch, i) => (upper[i] ? ch.toUpperCase() : ch.toLowerCase())).join(""));
}

/** Required whitespace between word tokens. */
const gap = fc.constantFrom(" ", "  ", "\t", "\n", " \n ");
/** Optional whitespace next to punctuation. */
const pad = fc.constantFrom("", "", " ", "  ", "\t");

function keyword(word: string): fc.Arbitrary<string> {
  return anyCase(word);
}

function quoteSheet(sheet: string, forceQuotes: boolean): string {
  const plain = /^[A-Za-z_\\\u00C0-\uFFFF][A-Za-z0-9_.\\\u00C0-\uFFFF]*$/.test(sheet);
  return plain && !forceQuotes ? sheet : `'${sheet.replace(/'/g, "''")}'`;
}

const cellOperand: fc.Arbitrary<string> = fc
  .constantFrom(...Object.entries(SHEETS).flatMap(([sheet, addresses]) => addresses.map((address) => [sheet, address] as const)))
  .chain(([sheet, address]) => {
    const [, letters, digits] = /^([A-Z]+)(\d+)$/.exec(address) ?? [];
    return fc
      .tuple(anyCase(sheet), fc.boolean(), anyCase(letters), fc.boolean(), fc.boolean())
      .map(
        ([sheetText, forceQuotes, col, absCol, absRow]) =>
          `${quoteSheet(sheetText, forceQuotes)}!${absCol ? "$" : ""}${col}${absRow ? "$" : ""}${digits}`,
      );
  });

const nameOperand: fc.Arbitrary<string> = fc.constantFrom(...NAMES.map((n) => n.name)).chain(anyCase);

const operand: fc.Arbitrary<string> = fc.oneof(cellOperand, nameOperand);

/** Finite numbers in several spellings the grammar accepts: `12`, `-0.5`, `1e+21`, `2.5E-3`, `007`. */
const numberText: fc.Arbitrary<string> = fc.oneof(
  fc.double({ noNaN: true, noDefaultInfinity: true }).map((n) => String(n)),
  fc.double({ noNaN: true, noDefaultInfinity: true }).map((n) => n.toExponential()),
  fc.double({ noNaN: true, noDefaultInfinity: true }).map((n) => n.toExponential().toUpperCase()),
  fc.integer({ min: -100_000, max: 100_000 }).map(String),
  fc.integer({ min: 0, max: 999 }).map((n) => String(n).padStart(3, "0")),
  fc.integer({ min: -1_000_000, max: 1_000_000 }).map((c) => (c / 100).toFixed(2)),
);

const comparisonOp = fc.constantFrom("=", "<>", "<", "<=", ">", ">=");

/** `operand op (number | operand)`. */
const comparison: fc.Arbitrary<string> = fc
  .tuple(operand, pad, comparisonOp, pad, fc.oneof(numberText, operand))
  .map((parts) => parts.join(""));

/** An OR of ANDs of comparisons. */
const trigger: fc.Arbitrary<string> = fc
  .array(
    fc.array(comparison, { minLength: 1, maxLength: 3 }).chain((clauses) =>
      fc
        .tuple(...clauses.slice(1).map(() => fc.tuple(gap, keyword("AND"), gap)))
        .map((joins) => clauses.reduce((text, clause, i) => (i === 0 ? clause : `${text}${joins[i - 1].join("")}${clause}`), "")),
    ),
    { minLength: 1, maxLength: 3 },
  )
  .chain((disjuncts) =>
    fc
      .tuple(...disjuncts.slice(1).map(() => fc.tuple(gap, keyword("OR"), gap)))
      .map((joins) => disjuncts.reduce((text, d, i) => (i === 0 ? d : `${text}${joins[i - 1].join("")}${d}`), "")),
  );

type RuleKind = "noErrors" | "bound" | "monotonic" | "conservation";

const RULE_KINDS: readonly RuleKind[] = ["noErrors", "bound", "monotonic", "conservation"];
const PATTERNS: readonly EarsPattern[] = ["ubiquitous", "event", "state", "unwanted", "optional"];

function assertionText(kind: RuleKind): fc.Arbitrary<string> {
  switch (kind) {
    case "noErrors":
      return fc.tuple(keyword("have"), gap, keyword("no"), gap, keyword("errors")).map((p) => p.join(""));
    case "bound":
      return fc.tuple(keyword("be"), gap, comparisonOp, pad, numberText).map((p) => p.join(""));
    case "monotonic":
      return fc
        .tuple(keyword("be"), gap, keyword("non-decreasing"), gap, keyword("in"), gap, operand)
        .map((p) => p.join(""));
    case "conservation":
      return fc
        .tuple(
          fc
            .tuple(keyword("equal"), gap, keyword("the"), gap, keyword("sum"), gap, keyword("of"), gap)
            .map((p) => p.join("")),
          fc.array(fc.tuple(pad, pad, operand), { minLength: 1, maxLength: 4 }),
        )
        .map(
          ([head, operands]) =>
            head + operands.map(([before, after, text], i) => (i === 0 ? text : `${before},${after}${text}`)).join(""),
        );
  }
}

function ruleText(pattern: EarsPattern, kind: RuleKind): fc.Arbitrary<string> {
  const body = fc
    .tuple(keyword("THE"), gap, operand, gap, keyword("SHALL"), gap, assertionText(kind))
    .map((p) => p.join(""));
  const prefix: fc.Arbitrary<string> =
    pattern === "ubiquitous"
      ? fc.constant("")
      : pattern === "unwanted"
        ? fc.tuple(keyword("IF"), gap, trigger, gap, keyword("THEN"), gap).map((p) => p.join(""))
        : fc
            .tuple(keyword(pattern === "event" ? "WHEN" : pattern === "state" ? "WHILE" : "WHERE"), gap, trigger, gap)
            .map((p) => p.join(""));
  return fc.tuple(pad, prefix, body, pad).map((p) => p.join(""));
}

/** One rule text for every (EarsPattern, Rule_Kind) pair, so every run covers all 20 combinations. */
const ruleSetArb: fc.Arbitrary<readonly string[]> = fc.tuple(
  ...PATTERNS.flatMap((pattern) => RULE_KINDS.map((kind) => ruleText(pattern, kind))),
);

function withoutSource(ast: EarsRuleAst): Omit<EarsRuleAst, "source"> {
  return Object.fromEntries(Object.entries(ast).filter(([key]) => key !== "source")) as Omit<EarsRuleAst, "source">;
}

describe("Property_Suite: EARS compiler and printer", () => {
  let workbook: LoadResult;
  beforeAll(async () => {
    workbook = await buildWorkbook();
  });

  // EARS (Req 17.12, 7.4, 8.2, 8.3, 8.4): FOR ALL EarsRuleAst values compiled from generated rule texts
  // covering every Rule_Kind and every EarsPattern, compiling the EARS_Printer output SHALL produce an AST
  // deep-equal to the original in every field except source, and printing that AST SHALL return the
  // identical canonical text.
  // Feature: 01-engine-core, Property 9: EARS print/parse round-trip
  test.prop([ruleSetArb], PROPERTY_PARAMS)(
    "P9: printing then compiling any compiled rule gives the same AST, and printing is idempotent",
    (texts) => {
      const { model, ledger } = workbook;
      const compiled = compileRules(texts, model, ledger);
      if ("error" in compiled) {
        throw new Error(`generated text rejected at ${compiled.error.offset}: ${compiled.error.message}\n${compiled.error.source}`);
      }
      // Requirement 7.4: identical text and model compile to deep-equal ASTs.
      expect(compileRules(texts, model, ledger)).toStrictEqual(compiled);

      const asts = compiled.asts;
      // Every EarsPattern and every Rule_Kind (No_Errors, Bound, Monotonic, Conservation) is covered.
      expect(new Set(asts.map((ast) => ast.pattern))).toStrictEqual(new Set(PATTERNS));
      expect(new Set(asts.map((ast) => ast.assertion.kind))).toStrictEqual(
        new Set(["not", "compare", "monotonic", "conservation_sum"]),
      );
      const printed = asts.map((ast) => printRule(ast));
      const recompiled = compileRules(printed, model, ledger);
      if ("error" in recompiled) {
        throw new Error(`printer output rejected at ${recompiled.error.offset}: ${recompiled.error.message}\n${recompiled.error.source}`);
      }
      asts.forEach((ast, i) => {
        const again = recompiled.asts[i];
        expect(withoutSource(again), `round trip of ${JSON.stringify(ast.source)}`).toStrictEqual(withoutSource(ast));
        expect(again.source).toBe(printed[i]);
        expect(printRule(again), `idempotence of ${JSON.stringify(printed[i])}`).toBe(printed[i]);
      });
    },
    PROPERTY_TIMEOUT_MS,
  );
});
