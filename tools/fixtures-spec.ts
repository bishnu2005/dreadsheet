/**
 * Golden fixture specifications. Single source of truth for
 * `tools/generate-fixtures.ts` (writer) and `tests/unit/fixtures.test.ts` (reader).
 *
 * Conventions (see .kiro/steering/spreadsheet-engines.md):
 * - Formulas are stored WITHOUT a leading `=` and use comma separators.
 * - Every formula has a cached `result` unless it deliberately tests "No oracle".
 * - Cached results are computed in TypeScript here, not hardcoded by hand.
 */
import type { TrustLabel } from "../src/core/contracts";

export type FixtureErrorCode = "#N/A" | "#REF!" | "#NAME?" | "#DIV/0!" | "#NULL!" | "#VALUE!" | "#NUM!";

export type FixtureResult = number | string | boolean | { readonly error: FixtureErrorCode };

export interface FixtureCellSpec {
  readonly address: string;
  /** Literal value for input/label cells. */
  readonly value?: number | string | boolean;
  /** Formula text without leading `=`. */
  readonly formula?: string;
  /** Cached result written next to the formula. Omit only for "No oracle" cases. */
  readonly result?: FixtureResult;
  /** Label the Trust Ledger is expected to assign, when it is certain. */
  readonly expectedLabel?: TrustLabel;
  readonly note?: string;
}

export interface FixtureSharedFormulaSpec {
  /** Range such as "C3:C6"; the top-left cell is the master. */
  readonly range: string;
  readonly formula: string;
  readonly results: readonly number[];
}

export interface FixtureSheetSpec {
  readonly name: string;
  readonly cells: readonly FixtureCellSpec[];
  readonly sharedFormulas?: readonly FixtureSharedFormulaSpec[];
  readonly merges?: readonly string[];
}

export interface FixtureSpec {
  readonly fileName: string;
  readonly description: string;
  /** Defects a fuzzing session should find. */
  readonly plantedIssues: readonly string[];
  readonly definedNames: readonly { readonly name: string; readonly range: string }[];
  readonly sheets: readonly FixtureSheetSpec[];
}

// ---------------------------------------------------------------------------
// saas-runway.xlsx
// ---------------------------------------------------------------------------

const runwayCash = 1_200_000;
const runwayRevenue = 85_000;
const runwayOpEx = 235_000;
const runwayBurn = runwayOpEx - runwayRevenue;

const saasRunway: FixtureSpec = {
  fileName: "saas-runway.xlsx",
  description: "SaaS cash runway in months: RunwayMonths = Cash/MonthlyBurn.",
  plantedIssues: [
    "MonthlyBurn = 0 (revenue equals OpEx) makes RunwayMonths #DIV/0!.",
    "Revenue above OpEx gives negative MonthlyBurn and a negative runway.",
  ],
  definedNames: [
    { name: "Cash", range: "Runway!$B$1" },
    { name: "Revenue", range: "Runway!$B$2" },
    { name: "OpEx", range: "Runway!$B$3" },
    { name: "MonthlyBurn", range: "Runway!$B$4" },
    { name: "RunwayMonths", range: "Runway!$B$5" },
  ],
  sheets: [
    {
      name: "Runway",
      cells: [
        { address: "A1", value: "Cash" },
        { address: "B1", value: runwayCash },
        { address: "A2", value: "Revenue" },
        { address: "B2", value: runwayRevenue },
        { address: "A3", value: "OpEx" },
        { address: "B3", value: runwayOpEx },
        { address: "A4", value: "MonthlyBurn" },
        { address: "B4", formula: "OpEx-Revenue", result: runwayBurn, expectedLabel: "Verified" },
        { address: "A5", value: "RunwayMonths" },
        {
          address: "B5",
          formula: "Cash/MonthlyBurn",
          result: runwayCash / runwayBurn,
          expectedLabel: "Verified",
        },
      ],
    },
  ],
};

// ---------------------------------------------------------------------------
// unit-margin.xlsx
// ---------------------------------------------------------------------------

const unitsSold = 1_200;
const unitReturns = 50;
const marginRevenue = 60_000;
const marginCogs = 34_500;
const grossProfit = marginRevenue - marginCogs;

const unitMargin: FixtureSpec = {
  fileName: "unit-margin.xlsx",
  description: "Gross profit per net unit: GrossProfit/(UnitsSold-Returns).",
  plantedIssues: [
    "Returns = UnitsSold makes the margin #DIV/0!.",
    "Returns > UnitsSold flips the sign of the per-unit margin.",
  ],
  definedNames: [
    { name: "UnitsSold", range: "Margin!$B$1" },
    { name: "Returns", range: "Margin!$B$2" },
    { name: "Revenue", range: "Margin!$B$3" },
    { name: "COGS", range: "Margin!$B$4" },
    { name: "GrossProfit", range: "Margin!$B$5" },
    { name: "MarginPerNetUnit", range: "Margin!$B$6" },
  ],
  sheets: [
    {
      name: "Margin",
      cells: [
        { address: "A1", value: "UnitsSold" },
        { address: "B1", value: unitsSold },
        { address: "A2", value: "Returns" },
        { address: "B2", value: unitReturns },
        { address: "A3", value: "Revenue" },
        { address: "B3", value: marginRevenue },
        { address: "A4", value: "COGS" },
        { address: "B4", value: marginCogs },
        { address: "A5", value: "GrossProfit" },
        { address: "B5", formula: "Revenue-COGS", result: grossProfit, expectedLabel: "Verified" },
        { address: "A6", value: "MarginPerNetUnit" },
        {
          address: "B6",
          formula: "GrossProfit/(UnitsSold-Returns)",
          result: grossProfit / (unitsSold - unitReturns),
          expectedLabel: "Verified",
        },
      ],
    },
  ],
};

// ---------------------------------------------------------------------------
// loan-irr.xlsx
// ---------------------------------------------------------------------------

/** Excel PMT(rate, nper, pv) with fv = 0, type = 0. */
export function excelPmt(rate: number, nper: number, pv: number): number {
  if (rate === 0) return -pv / nper;
  const growth = Math.pow(1 + rate, nper);
  return (-pv * rate * growth) / (growth - 1);
}

/** Excel NPV(rate, flows...): first flow discounted one period. */
export function excelNpv(rate: number, flows: readonly number[]): number {
  return flows.reduce((acc, flow, i) => acc + flow / Math.pow(1 + rate, i + 1), 0);
}

/** IRR by bisection on [-0.99, 10]; flows must change sign once. */
export function irr(flows: readonly number[]): number {
  const npvAt = (r: number): number => flows.reduce((acc, f, i) => acc + f / Math.pow(1 + r, i), 0);
  let lo = -0.99;
  let hi = 10;
  if (npvAt(lo) * npvAt(hi) > 0) throw new Error("IRR: no sign change in bracket");
  for (let i = 0; i < 200; i++) {
    const mid = (lo + hi) / 2;
    if (npvAt(lo) * npvAt(mid) <= 0) hi = mid;
    else lo = mid;
  }
  return (lo + hi) / 2;
}

const loanPrincipal = 250_000;
const loanRate = 0.065;
const loanTerm = 60;
const loanPayment = excelPmt(loanRate / 12, loanTerm, -loanPrincipal);
const projectFlows = [-100_000, 25_000, 30_000, 35_000, 40_000, 20_000] as const;
const discountRate = 0.08;

const loanIrr: FixtureSpec = {
  fileName: "loan-irr.xlsx",
  description: "Loan payment (PMT), total interest, and project IRR/NPV over a cash-flow range.",
  plantedIssues: [
    "TermMonths = 0 makes PMT return #NUM!.",
    "Cash flows with no sign change make IRR return #NUM!.",
  ],
  definedNames: [
    { name: "Principal", range: "Loan!$B$1" },
    { name: "AnnualRate", range: "Loan!$B$2" },
    { name: "TermMonths", range: "Loan!$B$3" },
    { name: "Payment", range: "Loan!$B$4" },
    { name: "DiscountRate", range: "Cashflows!$E$1" },
  ],
  sheets: [
    {
      name: "Loan",
      cells: [
        { address: "A1", value: "Principal" },
        { address: "B1", value: loanPrincipal },
        { address: "A2", value: "AnnualRate" },
        { address: "B2", value: loanRate },
        { address: "A3", value: "TermMonths" },
        { address: "B3", value: loanTerm },
        { address: "A4", value: "Payment" },
        {
          address: "B4",
          formula: "PMT(AnnualRate/12,TermMonths,-Principal)",
          result: loanPayment,
          expectedLabel: "Verified",
        },
        { address: "A5", value: "TotalInterest" },
        {
          address: "B5",
          formula: "Payment*TermMonths-Principal",
          result: loanPayment * loanTerm - loanPrincipal,
          expectedLabel: "Verified",
        },
      ],
    },
    {
      name: "Cashflows",
      cells: [
        { address: "A1", value: "Period" },
        { address: "B1", value: "Flow" },
        ...projectFlows.flatMap((flow, i) => [
          { address: `A${i + 2}`, value: i },
          { address: `B${i + 2}`, value: flow },
        ]),
        { address: "D1", value: "DiscountRate" },
        { address: "E1", value: discountRate },
        { address: "D2", value: "IRR" },
        { address: "E2", formula: "IRR(B2:B7)", result: irr(projectFlows), expectedLabel: "Verified" },
        { address: "D3", value: "NPV" },
        {
          address: "E3",
          formula: "NPV(DiscountRate,B3:B7)+B2",
          result: excelNpv(discountRate, projectFlows.slice(1)) + projectFlows[0],
          expectedLabel: "Verified",
        },
      ],
    },
  ],
};

// ---------------------------------------------------------------------------
// ugly-edge-cases.xlsx
// ---------------------------------------------------------------------------

const edgeColumnB = [10, 20.5, 30, 40] as const;
const sideSheetValue = 21;

const demoArchiveCells: readonly FixtureCellSpec[] = Array.from({ length: 5_000 }, (_, index) => ({
  address: `A${index + 2}`,
  value: index + 1,
}));

/**
 * Large, deterministic presentation workbook for the Kiroween Frankenstein
 * demo. The two formula sheets exercise the local engine, fuzzing, shrinking,
 * targeted patch verification, and `.xlsx` export. The tall Archive sheet
 * exercises sheet switching and the virtualized grid without adding thousands
 * of formula inputs to the audit.
 */
const kiroDemoExcelSheet: FixtureSpec = {
  fileName: "kiro-demo-excelsheet.xlsx",
  description:
    "5,027-cell Kiroween demo: locally audit, shrink, patch, export, and re-audit PMT and IRR formula failures.",
  plantedIssues: [
    "TermMonths = 0 makes PMT return #NUM!.",
    "Cash flows with no sign change make IRR return #NUM!.",
  ],
  definedNames: [
    { name: "Principal", range: "Loan!$B$1" },
    { name: "AnnualRate", range: "Loan!$B$2" },
    { name: "TermMonths", range: "Loan!$B$3" },
    { name: "Payment", range: "Loan!$B$4" },
    { name: "IRRResult", range: "Cashflows!$E$2" },
  ],
  sheets: [
    {
      name: "Loan",
      cells: [
        { address: "A1", value: "Principal" },
        { address: "B1", value: loanPrincipal },
        { address: "A2", value: "AnnualRate" },
        { address: "B2", value: loanRate },
        { address: "A3", value: "TermMonths" },
        { address: "B3", value: loanTerm },
        { address: "A4", value: "Payment" },
        {
          address: "B4",
          formula: "PMT(AnnualRate/12,TermMonths,-Principal)",
          result: loanPayment,
          expectedLabel: "Verified",
        },
        { address: "A5", value: "TotalInterest" },
        {
          address: "B5",
          formula: "Payment*TermMonths-Principal",
          result: loanPayment * loanTerm - loanPrincipal,
          expectedLabel: "Verified",
        },
      ],
    },
    {
      name: "Cashflows",
      cells: [
        { address: "A1", value: "Period" },
        { address: "B1", value: "Cash flow" },
        ...projectFlows.flatMap((flow, index) => [
          { address: `A${index + 2}`, value: index },
          { address: `B${index + 2}`, value: flow },
        ]),
        { address: "D2", value: "IRR" },
        { address: "E2", formula: "IRR(B2:B7)", result: irr(projectFlows), expectedLabel: "Verified" },
      ],
    },
    {
      name: "Archive",
      cells: [{ address: "A1", value: "Archive value" }, ...demoArchiveCells],
    },
  ],
};

const uglyEdgeCases: FixtureSpec = {
  fileName: "ugly-edge-cases.xlsx",
  description:
    "Parser and parity edge cases: INDIRECT, shared formulas, whitespace, errors, empty refs, 1900 leap year, wildcards, quoted sheet names, missing cached value.",
  plantedIssues: [
    "INDIRECT(\"A1\") must be labeled Unsupported, never evaluated.",
    "B3+B4 in D10 has no cached result and must be labeled No oracle.",
    "C3:C6 is a shared formula; children carry only a master reference.",
    "Labels and numbers-as-text carry leading and trailing whitespace.",
  ],
  definedNames: [],
  sheets: [
    {
      name: "Edge",
      cells: [
        { address: "A1", value: "  Padded Label  ", note: "leading/trailing spaces" },
        { address: "A2", value: " 42 ", note: "number stored as padded text" },
        { address: "B2", value: "Value\u00A0", note: "trailing non-breaking space" },
        ...edgeColumnB.map((v, i) => ({ address: `B${i + 3}`, value: v })),
        { address: "D1", formula: "SUM( B3:B6 )", result: 100.5, expectedLabel: "Verified", note: "spaces inside call" },
        {
          address: "D2",
          formula: 'INDIRECT("A1")',
          result: "  Padded Label  ",
          expectedLabel: "Unsupported",
        },
        { address: "D3", formula: "1/0", result: { error: "#DIV/0!" }, expectedLabel: "Verified" },
        { address: "D4", formula: "IF(B3>0,TRUE,FALSE)", result: true, expectedLabel: "Verified" },
        { address: "D5", formula: "B20+1", result: 1, expectedLabel: "Verified", note: "empty ref evaluates to 0" },
        {
          address: "D6",
          formula: "DATE(1900,2,29)",
          result: 60,
          expectedLabel: "Verified",
          note: "Excel 1900 leap-year bug serial",
        },
        { address: "D7", formula: '"abc"="ABC"', result: true, expectedLabel: "Verified", note: "case-insensitive" },
        { address: "D8", formula: 'COUNTIF(A10:A12,"inv*")', result: 2, expectedLabel: "Verified" },
        { address: "D9", formula: "'Side Sheet'!A1*2", result: sideSheetValue * 2, expectedLabel: "Verified" },
        { address: "D10", formula: "B3+B4", expectedLabel: "No oracle", note: "no cached result" },
        { address: "D11", formula: "VALUE(A2)", result: 42, expectedLabel: "Verified", note: "VALUE trims spaces" },
        {
          address: "D12",
          formula: "0.1+0.2",
          result: 0.1 + 0.2,
          expectedLabel: "Verified",
          note: "HyperFormula smart rounding returns 0.3; equal within tolerance",
        },
        { address: "A10", value: "Invoice 1" },
        { address: "A11", value: "inventory" },
        { address: "A12", value: "Receipt" },
        { address: "A15", value: "Merged note" },
      ],
      sharedFormulas: [{ range: "C3:C6", formula: "B3*2", results: edgeColumnB.map((v) => v * 2) }],
      merges: ["A15:B15"],
    },
    {
      name: "Side Sheet",
      cells: [{ address: "A1", value: sideSheetValue }],
    },
  ],
};

export const FIXTURE_SPECS: readonly FixtureSpec[] = [saasRunway, unitMargin, loanIrr, kiroDemoExcelSheet, uglyEdgeCases];
