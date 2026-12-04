/**
 * Rule inference and compilation (worker side, not core).
 *
 * Every rule text goes through the core EARS_Compiler (`compileRules`); the
 * worker only proposes texts. A formula cell is a candidate when it is
 * evaluated by HyperFormula (not Unsupported, no read error), no Unsupported
 * cell feeds it, and at least one detected input reaches it. Candidates get:
 *
 * - "have no errors" when the formula divides or calls a function that
 *   raises errors on numeric inputs (PMT, IRR, LOG, lookups, ...)
 * - "equal the sum of" and "be non-decreasing in" when the formula is
 *   exactly SUM(<one range on its own sheet>) over existing cells
 *
 * Bounds such as "be >= 0" are not inferred: whether a ratio may go negative
 * is a business decision (a margin can), so the analyst adds them in the
 * builder. At most MAX_INFERRED_RULES rules, in workbook order.
 */
import type { CellKey, CellTrustEntry, EarsRuleAst, WorkbookCell, WorkbookModel } from "../core/contracts";
import { compileRules, printRule } from "../core/ears-compiler";
import { calledFunctions } from "../core/preflight-scanner";
import { columnLetters, keyOf, type WorkbookGraph } from "./graph";
import type { CompiledRule, DetectedInput, RuleSpec } from "./protocol";

export const MAX_INFERRED_RULES = 12;

/** Functions that return an error for some numeric arguments. */
const ERROR_PRONE_FUNCTIONS: ReadonlySet<string> = new Set([
  "PMT",
  "IPMT",
  "PPMT",
  "NPER",
  "RATE",
  "IRR",
  "XIRR",
  "MIRR",
  "NPV",
  "XNPV",
  "PV",
  "FV",
  "LN",
  "LOG",
  "LOG10",
  "SQRT",
  "POWER",
  "MOD",
  "QUOTIENT",
  "AVERAGE",
  "AVERAGEIF",
  "AVERAGEIFS",
  "VLOOKUP",
  "HLOOKUP",
  "XLOOKUP",
  "MATCH",
  "INDEX",
]);

const SUM_OF_RANGE = /^SUM\(\s*\$?([A-Z]{1,3})\$?(\d+)\s*:\s*\$?([A-Z]{1,3})\$?(\d+)\s*\)$/i;
const MAX_SUM_OPERANDS = 16;

/** Formula text with string literals and quoted sheet names blanked, so `/` inside them does not count. */
function masked(formula: string): string {
  return formula.replace(/"(?:[^"]|"")*"/g, '""').replace(/'(?:[^']|'')*'/g, "''");
}

function columnIndex(letters: string): number {
  let index = 0;
  for (const ch of letters.toUpperCase()) index = index * 26 + (ch.charCodeAt(0) - 64);
  return index - 1;
}

/** Same character classes as the EARS_Compiler: non-ASCII letters from U+00C0 count, whitespace never does. */
function isNameChar(ch: string, first: boolean): boolean {
  if (ch >= "\u00C0") return !/\s/.test(ch);
  return first ? /[A-Za-z_\\]/.test(ch) : /[A-Za-z0-9_.\\]/.test(ch);
}

function isPlainSheet(sheet: string): boolean {
  return sheet.length > 0 && [...sheet].every((ch, i) => isNameChar(ch, i === 0));
}

/** `Sheet!A1`, quoting the sheet only when the EARS grammar needs it. */
export function cellOperandText(sheet: string, address: string): string {
  const sheetText = isPlainSheet(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`;
  return `${sheetText}!${address}`;
}

function operandText(graph: WorkbookGraph, key: CellKey, cell: WorkbookCell): string {
  return graph.nameOf(key) ?? cellOperandText(cell.ref.sheet, cell.ref.address);
}

interface Proposal {
  readonly text: string;
  /** Fallback text with a Sheet!A1 subject, used if the name-based text does not compile. */
  readonly fallback: string;
  readonly basis: string;
}

function proposalsFor(graph: WorkbookGraph, key: CellKey, cell: WorkbookCell, inputKeys: ReadonlySet<CellKey>): Proposal[] {
  const formula = cell.formula ?? "";
  const subject = operandText(graph, key, cell);
  const plainSubject = cellOperandText(cell.ref.sheet, cell.ref.address);
  const proposals: Proposal[] = [];
  const add = (body: string, basis: string): void => {
    proposals.push({ text: `THE ${subject} SHALL ${body}`, fallback: `THE ${plainSubject} SHALL ${body}`, basis });
  };

  const divides = masked(formula).includes("/");
  const risky = calledFunctions(formula).filter((name) => ERROR_PRONE_FUNCTIONS.has(name));
  if (divides || risky.length > 0) {
    const why = [divides ? "divides" : "", risky.length > 0 ? `calls ${risky.join(", ")}` : ""].filter(Boolean);
    add("have no errors", `${key} ${why.join(" and ")}.`);
  }

  const sum = SUM_OF_RANGE.exec(formula.trim());
  if (sum !== null) {
    const [c1, r1, c2, r2] = [columnIndex(sum[1]), Number(sum[2]), columnIndex(sum[3]), Number(sum[4])];
    const operands: { key: CellKey; text: string }[] = [];
    for (let row = Math.min(r1, r2); row <= Math.max(r1, r2); row++) {
      for (let col = Math.min(c1, c2); col <= Math.max(c1, c2); col++) {
        const address = `${columnLetters(col)}${row}`;
        operands.push({ key: keyOf(cell.ref.sheet, address), text: cellOperandText(cell.ref.sheet, address) });
      }
    }
    const complete = operands.length >= 2 && operands.length <= MAX_SUM_OPERANDS && operands.every((o) => graph.cells.has(o.key));
    if (complete) {
      const range = sum[0].slice(sum[0].indexOf("(") + 1, -1).trim();
      add(`equal the sum of ${operands.map((o) => o.text).join(", ")}`, `${key} is SUM(${range}).`);
      const varied = operands.find((o) => inputKeys.has(o.key));
      if (varied !== undefined) {
        const variedText = graph.nameOf(varied.key) ?? varied.text;
        add(`be non-decreasing in ${variedText}`, `${key} sums ${varied.key}, an input.`);
      }
    }
  }
  return proposals;
}

/** Compiles one rule with the core compiler and gives the AST the rule's own id. */
export function compileOne(
  spec: RuleSpec,
  model: WorkbookModel,
  ledger: readonly CellTrustEntry[],
  graph: WorkbookGraph,
): CompiledRule {
  const result = compileRules([spec.text], model, ledger);
  if ("error" in result) return { ok: false, spec, error: result.error };
  const ast: EarsRuleAst = { ...result.asts[0], id: spec.id };
  const subjectKey = graph.operandKey(ast.subject);
  return { ok: true, spec, ast, canonical: printRule(ast), ...(subjectKey === undefined ? {} : { subjectKey }) };
}

/**
 * Inferred rules, compiled, with ids I1, I2, ... Cells fed by a circular
 * loop are skipped: HyperFormula returns a cycle error for them on every
 * input, which the structural scan already reports.
 */
export function inferRules(
  model: WorkbookModel,
  ledger: readonly CellTrustEntry[],
  graph: WorkbookGraph,
  inputs: readonly DetectedInput[],
  loopCells: ReadonlySet<CellKey>,
): CompiledRule[] {
  const labels = new Map<CellKey, CellTrustEntry>(ledger.map((entry) => [keyOf(entry.ref.sheet, entry.ref.address), entry]));
  const inputKeys = new Set(inputs.map((input) => input.key));
  const compiled: CompiledRule[] = [];
  for (const [key, cell] of graph.cells) {
    if (compiled.length >= MAX_INFERRED_RULES) break;
    if (cell.formula === undefined || cell.readError !== undefined) continue;
    const entry = labels.get(key);
    if (entry === undefined || entry.label === "Unsupported") continue;
    // Proposals are a text check; the precedent closure is walked only for cells that get one.
    const proposals = proposalsFor(graph, key, cell, inputKeys);
    if (proposals.length === 0) continue;
    const feeders = graph.closure([key]);
    if ([...feeders].some((feeder) => labels.get(feeder)?.label === "Unsupported" || loopCells.has(feeder))) continue;
    if (![...feeders].some((feeder) => inputKeys.has(feeder))) continue;

    for (const proposal of proposals) {
      if (compiled.length >= MAX_INFERRED_RULES) break;
      const id = `I${compiled.length + 1}`;
      let rule = compileOne({ id, text: proposal.text, origin: "inferred", basis: proposal.basis }, model, ledger, graph);
      if (!rule.ok && proposal.fallback !== proposal.text) {
        rule = compileOne({ id, text: proposal.fallback, origin: "inferred", basis: proposal.basis }, model, ledger, graph);
      }
      if (rule.ok) compiled.push(rule);
    }
  }
  return compiled;
}
