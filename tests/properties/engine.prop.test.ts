/**
 * Property_Suite, parity engine (01-engine-core task 11): P2.
 * Run with `npm run test:props`. Seed 4242, at least 100 runs (Req 17.2).
 */
import { fc, test } from "@fast-check/vitest";
import { describe, expect } from "vitest";
import type { WorkbookModel } from "../../src/core/contracts";
import { buildParityInstance, toScalar } from "../../src/core/hf-parity";
import { type Aggregate, type BinaryOp, evaluate, type Expr, rational, render } from "./reference-evaluator";
import { PROPERTY_TIMEOUT_MS, scalarEqualSpec, SEED } from "./support";

/**
 * Literals: integers and values with two decimals (money amounts), at most
 * 1,000 in magnitude, plus 0 and the halfway values 0.5 and -2.5. Three-decimal
 * literals are left out: HyperFormula 3.5 also misrounds literal ties such as
 * ROUND(4.975,2) (4.97; Excel 4.98), the same gap as Evaluation.computedRoundTie.
 */
const literalArb: fc.Arbitrary<Expr> = fc.oneof(
  fc.integer({ min: -1000, max: 1000 }).map((n): Expr => ({ kind: "num", value: rational(n) })),
  fc.integer({ min: -100_000, max: 100_000 }).map((c): Expr => ({ kind: "num", value: rational(c, 100) })),
  fc.constantFrom<Expr>(
    { kind: "num", value: rational(0) },
    { kind: "num", value: rational(5, 10) },
    { kind: "num", value: rational(-25, 10) },
  ),
);

const { expr: exprArb } = fc.letrec<{ expr: Expr }>((tie) => {
  const expr = tie("expr");
  const args = fc.array(expr, { minLength: 1, maxLength: 4 });
  return {
    expr: fc.oneof(
      { maxDepth: 4, depthIdentifier: "p2-expr" },
      literalArb,
      fc.record({ kind: fc.constant("neg" as const), arg: expr }),
      fc.record({
        kind: fc.constant("bin" as const),
        op: fc.constantFrom<BinaryOp>("+", "-", "*", "/"),
        left: expr,
        right: expr,
      }),
      fc.record({ kind: fc.constant("agg" as const), fn: fc.constantFrom<Aggregate>("SUM", "MIN", "MAX"), args }),
      fc.record({ kind: fc.constant("abs" as const), arg: expr }),
      fc.record({ kind: fc.constant("round" as const), arg: expr, digits: fc.integer({ min: -3, max: 4 }) }),
      fc.record({ kind: fc.constant("if" as const), cond: expr, then: expr, otherwise: expr }),
    ),
  };
});

/** A one-cell workbook whose cell holds `formula`, built exactly as the Workbook_Adapter builds every HF_Instance. */
function modelWith(formula: string): Pick<WorkbookModel, "sheets" | "namedRanges"> {
  return {
    sheets: [
      {
        name: "P2",
        index: 0,
        rowCount: 1,
        columnCount: 1,
        merges: [],
        cells: [
          {
            ref: { sheet: "P2", address: "A1", row: 1, col: 1 },
            cached: undefined,
            formula,
            formulaKind: "single",
          },
        ],
      },
    ],
    namedRanges: [],
  };
}

describe("Property_Suite: parity engine", () => {
  // EARS (Req 17.5, 4.1, 4.6): FOR ALL generated expressions over finite numbers built from +, -, *, /,
  // SUM, MIN, MAX, ABS, ROUND, and IF, the HF_Instance value SHALL be Scalar_Equal to the
  // Reference_Evaluator value.
  // Feature: 01-engine-core, Property 2: Differential reference evaluator
  test.prop([exprArb], { seed: SEED, numRuns: 1000 })(
    "P2: HyperFormula with the Parity_Config agrees with the Reference_Evaluator",
    (expr) => {
      const expected = evaluate(expr);
      // Known HyperFormula 3.5 gap, see Evaluation.computedRoundTie.
      fc.pre(!expected.computedRoundTie);
      const formula = render(expr);
      const hf = buildParityInstance(modelWith(formula));
      try {
        const sheet = hf.getSheetId("P2");
        if (sheet === undefined) throw new Error("buildParityInstance did not create sheet P2");
        const actual = toScalar(hf.getCellValue({ sheet, row: 0, col: 0 }));
        expect(
          scalarEqualSpec(actual, expected.value),
          `${formula}: HyperFormula ${JSON.stringify(actual)}, Reference_Evaluator ${JSON.stringify(expected.value)}`,
        ).toBe(true);
      } finally {
        hf.destroy();
      }
    },
    PROPERTY_TIMEOUT_MS,
  );
});
