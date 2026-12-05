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
 * - "be non-decreasing in <input>" (at most MAX_CLIFF_RULES) for an output
 *   that rises with an input while a formula it reads tests a threshold the
 *   input feeds: a tax or discount cliff (see `cliffProposals`)
 *
 * Bounds such as "be >= 0" are not inferred: whether a ratio may go negative
 * is a business decision (a margin can), so the analyst adds them in the
 * builder.
 *
 * A division counts only when its divisor can be zero: `=K5/12` and
 * `=INT((E$2-1)/12)` cannot fail and get no rule. At most MAX_INFERRED_RULES
 * rules, chosen so the cap covers the workbook rather than one table: one
 * cell per distinct formula template (same sheet, same relative formula)
 * first, "no errors" templates before SUM templates, sheets taken in turn;
 * only then further rows of the same templates. Ids follow workbook order.
 */
import type { CellKey, CellScalar, CellTrustEntry, EarsRuleAst, WorkbookCell, WorkbookModel } from "../core/contracts";
import { compileRules, printRule } from "../core/ears-compiler";
import { relativeFormula } from "../core/patch-family";
import { calledFunctions } from "../core/preflight-scanner";
import { columnLetters, keyOf, type WorkbookGraph } from "./graph";
import type { CompiledRule, DetectedInput, RuleCoverage, RuleSpec } from "./protocol";

export const MAX_INFERRED_RULES = 16;

/** Cells of one formula shape that get a rule: one first, a second only after every shape has one. */
const MAX_CELLS_PER_TEMPLATE = 2;

/** Sheet names that hold outputs a reader looks at first. */
const SUMMARY_SHEET = /dashboard|summary|overview|report|kpi|consolidat|output|result/i;

/** "Never drops" suggestions: at most this many, and only for outputs whose closure holds a threshold test. */
const MAX_CLIFF_RULES = 3;
/** Outputs examined for a threshold test, in workbook order. */
const MAX_CLIFF_CANDIDATES = 400;

/**
 * Whether the number at `key` is part of an index axis: at least three
 * consecutive integers in its row or column, such as month numbers 1, 2, 3 or
 * years 2025, 2026, 2027 across a header row, or cohort start months down a
 * column. Such a cell is a position on the axis, never the amount a
 * "never decreases" rule varies.
 */
export function isIndexCell(graph: WorkbookGraph, key: CellKey): boolean {
  const cell = graph.cells.get(key);
  if (cell === undefined || cell.formula !== undefined || typeof cell.cached !== "number" || !Number.isInteger(cell.cached)) return false;
  const value = cell.cached;
  const { sheet, row, col } = cell.ref;
  const valueAt = (r: number, c: number): number | undefined => {
    if (r < 1 || c < 1) return undefined;
    const other = graph.cells.get(keyOf(sheet, `${columnLetters(c - 1)}${r}`));
    return other?.formula === undefined && typeof other?.cached === "number" ? other.cached : undefined;
  };
  for (const [dr, dc] of [
    [0, 1],
    [1, 0],
  ] as const) {
    let run = 1;
    for (let k = 1; k <= 2 && valueAt(row + dr * k, col + dc * k) === value + k; k++) run++;
    for (let k = 1; k <= 2 && valueAt(row - dr * k, col - dc * k) === value - k; k++) run++;
    if (run >= 3) return true;
  }
  return false;
}

/** Inputs probed per output for a "never drops" suggestion, nearest first. */
const MAX_CLIFF_PROBES = 6;
/** Rows of one formula shape examined for a "never drops" suggestion before the shape is given up on. */
const MAX_CLIFF_TRIES_PER_SHAPE = 3;

/**
 * Evaluates `subject` with `input` set to `value` and every other cell as
 * loaded, restoring the input afterward. Supplied by the session, which owns
 * the HF_Instance.
 */
export type Probe = (subject: CellKey, input: CellKey, value: number) => CellScalar | undefined;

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

const NUMBER_LITERAL = /^(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?%?/;

/** `formula` with the inside of every string and quoted sheet name blanked, keeping every position. */
function blanked(formula: string): string {
  const blank = (span: string): string => `${span[0]}${" ".repeat(Math.max(0, span.length - 2))}${span.length > 1 ? span[span.length - 1] : ""}`;
  return formula.replace(/"(?:[^"]|"")*"?/g, blank).replace(/'(?:[^']|'')*'?/g, blank);
}

/** Start and end (exclusive) of each top-level argument of the call whose `(` is at `open` in a blanked formula. */
function argumentSpans(text: string, open: number): [number, number][] {
  const spans: [number, number][] = [];
  let depth = 0;
  let start = open + 1;
  for (let i = open; i < text.length; i++) {
    const ch = text[i];
    if (ch === "(" || ch === "{") depth++;
    else if (ch === ")" || ch === "}") {
      depth--;
      if (depth === 0) {
        spans.push([start, i]);
        return spans;
      }
    } else if (ch === "," && depth === 1) {
      spans.push([start, i]);
      start = i + 1;
    }
  }
  spans.push([start, text.length]);
  return spans;
}

/** `<`, `<=`, `>`, `>=`; never `<>` (a "not equal" guard). */
const ORDER_COMPARISON = /<=|>=|<(?!>)|(?<!<)>/g;
const ZERO_LITERAL = /^[+-]?(?:0+(?:\.0*)?|\.0+)%?$/;

/** The operand text on each side of the comparison at `at` (length `width`) in a condition. */
function comparedSides(condition: string, at: number, width: number): [string, string] {
  const left = condition.slice(0, at).split(/[,(=&+*/^-]/).pop() ?? "";
  const right = condition.slice(at + width).split(/[,)=&+*/^<>]/)[0] ?? "";
  return [left.trim(), right.trim()];
}

/**
 * The conditions of every `IF(` and `IFS(` in `formula` that order two
 * values against each other (`I5>Tax_Brackets!$B$5`, `Units>=100`), as
 * spans of the formula. A comparison with a literal 0 is a guard or a sign
 * test (`TermMonths<=0`, `Profit>0`), not a threshold, and does not count.
 */
export function thresholdConditions(formula: string): string[] {
  const text = blanked(formula);
  const found: string[] = [];
  for (const call of text.matchAll(/\b(IFS?)\s*\(/gi)) {
    const open = (call.index ?? 0) + call[0].length - 1;
    const spans = argumentSpans(text, open);
    const conditions = call[1].toUpperCase() === "IFS" ? spans.filter((_, i) => i % 2 === 0) : spans.slice(0, 1);
    for (const [start, end] of conditions) {
      const condition = text.slice(start, end);
      const threshold = [...condition.matchAll(ORDER_COMPARISON)].some((match) => {
        const sides = comparedSides(condition, match.index ?? 0, match[0].length);
        return sides.every((side) => side !== "" && !ZERO_LITERAL.test(side));
      });
      if (threshold) found.push(formula.slice(start, end));
    }
  }
  return found;
}

/** Cell references and defined names in a condition: `Sheet!$B$5`, `'Tax Bands'!B5`, `B1`, `Threshold`. */
const CONDITION_REFERENCE =
  /(?:'((?:[^']|'')+)'|([A-Za-z_\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*))!\$?([A-Za-z]{1,3})\$?(\d+)|(?<![\w.$])\$?([A-Za-z]{1,3})\$?(\d+)(?![\w.(!])|(?<![\w.$!])([A-Za-z_\\][\w.\\]*)(?![\w.(!])/g;

/** Model cells the conditions name, resolved on `sheet` (the formula's own sheet). */
function conditionKeys(graph: WorkbookGraph, conditions: readonly string[], sheet: string): CellKey[] {
  const keys = new Set<CellKey>();
  for (const condition of conditions) {
    for (const match of condition.replace(/"(?:[^"]|"")*"/g, (span) => " ".repeat(span.length)).matchAll(CONDITION_REFERENCE)) {
      let key: CellKey | undefined;
      if (match[3] !== undefined && match[4] !== undefined) {
        const target = match[1] !== undefined ? match[1].replace(/''/g, "'") : (match[2] ?? sheet);
        key = keyOf(target, `${match[3].toUpperCase()}${match[4]}`);
      } else if (match[5] !== undefined && match[6] !== undefined) {
        key = keyOf(sheet, `${match[5].toUpperCase()}${match[6]}`);
      } else if (match[7] !== undefined) {
        key = graph.nameKey(match[7]);
      }
      if (key !== undefined && graph.cells.has(key)) keys.add(key);
    }
  }
  return [...keys];
}

/**
 * Whether the formula divides by something that can be zero: anything but a
 * non-zero number literal. `K5/12`, `(E$2-1)/12`, and `A1/100*3` cannot fail;
 * `Cash/Burn`, `A1/(B1-C1)`, and `A1/0` can. A literal followed by `^` or
 * another operand character counts as variable, to stay on the safe side.
 */
export function hasRiskyDivision(formula: string): boolean {
  const text = masked(formula);
  for (let slash = text.indexOf("/"); slash >= 0; slash = text.indexOf("/", slash + 1)) {
    let at = slash + 1;
    while (at < text.length && /[\s+-]/.test(text[at])) at++;
    const literal = NUMBER_LITERAL.exec(text.slice(at));
    if (literal === null) return true;
    const next = text.slice(at + literal[0].length).trimStart()[0];
    if (next !== undefined && /[A-Za-z0-9_.$(:!^[\\]/.test(next)) return true;
    if (Number.parseFloat(literal[0]) === 0) return true;
  }
  return false;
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

  const divides = hasRiskyDivision(formula);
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
interface Candidate {
  readonly key: CellKey;
  readonly order: number;
  readonly sheet: string;
  readonly proposals: readonly Proposal[];
}

/** Cells tried per template in the first round before the template is given up on (each try walks a closure). */
const FIRST_ROUND_TRIES = 3;

export interface InferredRules {
  readonly rules: CompiledRule[];
  readonly coverage: RuleCoverage;
}

/** Outputs first: a cell no formula reads, then one on a summary-like sheet. */
function outputScore(graph: WorkbookGraph, key: CellKey, sheet: string): number {
  return (graph.readers(key) === 0 ? 2 : 0) + (SUMMARY_SHEET.test(sheet) ? 1 : 0);
}

/**
 * "Never drops" proposals: an output that rises with an input at the file's
 * values, while a formula it depends on tests a threshold that the input
 * feeds (`IF(Gross>50000, ...)`, or `IF(Taxable>Brackets!$B$5, ...)` with
 * Taxable computed from Salary), so it may drop when the input crosses it,
 * as a tax or bulk-discount cliff does. One proposal per formula shape: the
 * 3,000 rows of a payroll share one cliff.
 */
function cliffProposals(
  graph: WorkbookGraph,
  labels: ReadonlyMap<CellKey, CellTrustEntry>,
  inputKeys: ReadonlySet<CellKey>,
  loopCells: ReadonlySet<CellKey>,
  probe: Probe,
): { readonly key: CellKey; readonly proposal: Proposal }[] {
  const found: { key: CellKey; proposal: Proposal }[] = [];
  /** Cells examined per formula shape; a shape with a proposal is done. */
  const tries = new Map<string, number>();
  const position = new Map<CellKey, number>();
  let examined = 0;
  for (const [key, cell] of graph.cells) {
    if (found.length >= MAX_CLIFF_RULES || examined >= MAX_CLIFF_CANDIDATES) break;
    if (cell.formula === undefined || cell.readError !== undefined || typeof cell.cached !== "number") continue;
    const label = labels.get(key)?.label;
    if (label === "Unsupported" || label === "Divergent" || graph.readers(key) !== 0 || loopCells.has(key)) continue;
    const shape = `${cell.ref.sheet}\u0000${relativeFormula(cell.formula, cell.ref.row, cell.ref.col)}`;
    const tried = tries.get(shape) ?? 0;
    if (tried >= MAX_CLIFF_TRIES_PER_SHAPE) continue;
    tries.set(shape, tried + 1);
    examined++;
    const closure = graph.closure([key]);
    if (closure.size > 5_000 || [...closure].some((feeder) => loopCells.has(feeder) || labels.get(feeder)?.label === "Unsupported")) continue;
    // The cells every threshold condition in the closure compares, then the inputs that feed them.
    const compared = new Set<CellKey>();
    for (const feeder of closure) {
      const feederCell = graph.cells.get(feeder);
      const formula = feederCell?.formula;
      if (feederCell === undefined || formula === undefined || !/\bIFS?\s*\(/i.test(formula)) continue;
      const conditions = thresholdConditions(formula);
      if (conditions.length === 0) continue;
      for (const compareKey of conditionKeys(graph, conditions, feederCell.ref.sheet)) compared.add(compareKey);
    }
    if (compared.size === 0) continue;
    if (position.size === 0) [...graph.cells.keys()].forEach((cellKey, i) => position.set(cellKey, i));
    const depth = graph.distances([key]);
    // Nearest to the output first, then in workbook order. Index cells (month 1, 2, 3, ...) are positions, not
    // amounts: a cohort that "drops" when its start month moves later is what a start month means.
    const tested = [...graph.closure(compared)]
      .filter((feeder) => inputKeys.has(feeder) && !isIndexCell(graph, feeder))
      .sort((a, b) => (depth.get(a) ?? Number.MAX_SAFE_INTEGER) - (depth.get(b) ?? Number.MAX_SAFE_INTEGER) || (position.get(a) ?? 0) - (position.get(b) ?? 0))
      .slice(0, MAX_CLIFF_PROBES);
    for (const input of tested) {
      const loaded = graph.cells.get(input)?.cached;
      if (typeof loaded !== "number") continue;
      const step = Math.max(1, Math.abs(loaded) * 0.01);
      const before = probe(key, input, loaded);
      const after = probe(key, input, loaded + step);
      if (typeof before !== "number" || typeof after !== "number" || !(after > before)) continue;
      const subject = graph.nameOf(key) ?? cellOperandText(cell.ref.sheet, cell.ref.address);
      const plain = cellOperandText(cell.ref.sheet, cell.ref.address);
      const inputCell = graph.cells.get(input);
      const inputText = graph.nameOf(input) ?? (inputCell === undefined ? input : cellOperandText(inputCell.ref.sheet, inputCell.ref.address));
      const body = `be non-decreasing in ${inputText}`;
      found.push({
        key,
        proposal: {
          text: `THE ${subject} SHALL ${body}`,
          fallback: `THE ${plain} SHALL ${body}`,
          basis: `${key} rises with ${input} at your values, and a formula it reads tests a threshold that ${input} feeds, so it may drop where ${input} crosses it.`,
        },
      });
      tries.set(shape, MAX_CLIFF_TRIES_PER_SHAPE);
      break;
    }
  }
  return found;
}

export function inferRules(
  model: WorkbookModel,
  ledger: readonly CellTrustEntry[],
  graph: WorkbookGraph,
  inputs: readonly DetectedInput[],
  loopCells: ReadonlySet<CellKey>,
  probe?: Probe,
): InferredRules {
  const labels = new Map<CellKey, CellTrustEntry>(ledger.map((entry) => [keyOf(entry.ref.sheet, entry.ref.address), entry]));
  const inputKeys = new Set(inputs.map((input) => input.key));

  // Templates in workbook order of their first cell, split by tier: 0 = may raise an error, 1 = SUM checks only.
  const tiers: Map<string, Candidate[]>[] = [new Map(), new Map()];
  const sheetOrder = new Map(model.sheets.map((sheet, i) => [sheet.name, i]));
  let order = 0;
  for (const [key, cell] of graph.cells) {
    order++;
    if (cell.formula === undefined || cell.readError !== undefined) continue;
    const entry = labels.get(key);
    if (entry === undefined || entry.label === "Unsupported") continue;
    // Proposals are a text check; the precedent closure is walked only for cells picked below.
    const proposals = proposalsFor(graph, key, cell, inputKeys);
    if (proposals.length === 0) continue;
    const tier = proposals.some((proposal) => proposal.text.endsWith("SHALL have no errors")) ? 0 : 1;
    const template = `${cell.ref.sheet}\u0000${relativeFormula(cell.formula, cell.ref.row, cell.ref.col)}`;
    const members = tiers[tier].get(template) ?? [];
    members.push({ key, order, sheet: cell.ref.sheet, proposals });
    tiers[tier].set(template, members);
  }

  const usable = (key: CellKey): boolean => {
    const feeders = graph.closure([key]);
    if ([...feeders].some((feeder) => labels.get(feeder)?.label === "Unsupported" || loopCells.has(feeder))) return false;
    return [...feeders].some((feeder) => inputKeys.has(feeder));
  };
  const picked: { readonly candidate: Candidate; readonly rules: CompiledRule[] }[] = [];
  let count = 0;
  const compileFor = (candidate: Candidate): CompiledRule[] => {
    const rules: CompiledRule[] = [];
    for (const proposal of candidate.proposals) {
      if (count + rules.length >= MAX_INFERRED_RULES) break;
      const spec = { id: "I0", text: proposal.text, origin: "inferred", basis: proposal.basis } as const;
      let rule = compileOne(spec, model, ledger, graph);
      if (!rule.ok && proposal.fallback !== proposal.text) rule = compileOne({ ...spec, text: proposal.fallback }, model, ledger, graph);
      if (rule.ok) rules.push(rule);
    }
    return rules;
  };

  // Round 0 takes one cell per template, round 1 a second one; sheets alternate within a round, and within a
  // sheet outputs (cells nothing reads, summary sheets) come first. A template's cells share one formula, so
  // one that tried FIRST_ROUND_TRIES cells without a rule is dropped.
  const cursor = new Map<string, number>();
  const live = new Set<string>([...tiers[0].keys(), ...tiers[1].keys()]);
  const covered = new Set<string>();
  const interleaved = (templates: Map<string, Candidate[]>): string[] => {
    const bySheet = new Map<string, { template: string; score: number; order: number }[]>();
    for (const [template, members] of templates) {
      const first = members[0];
      const list = bySheet.get(first.sheet) ?? [];
      const score = Math.max(...members.slice(0, 8).map((member) => outputScore(graph, member.key, member.sheet)));
      list.push({ template, score, order: first.order });
      bySheet.set(first.sheet, list);
    }
    for (const list of bySheet.values()) list.sort((a, b) => b.score - a.score || a.order - b.order);
    const best = (sheet: string): number => bySheet.get(sheet)?.[0]?.score ?? 0;
    const sheets = [...bySheet.keys()].sort((a, b) => best(b) - best(a) || (sheetOrder.get(a) ?? 0) - (sheetOrder.get(b) ?? 0));
    const out: string[] = [];
    for (let i = 0; sheets.some((sheet) => i < (bySheet.get(sheet) ?? []).length); i++) {
      for (const sheet of sheets) {
        const entry = bySheet.get(sheet)?.[i];
        if (entry !== undefined) out.push(entry.template);
      }
    }
    return out;
  };
  const sequence = tiers.map(interleaved);
  const takeRound = (tier: number, round: number): void => {
    for (const template of sequence[tier]) {
      if (count >= MAX_INFERRED_RULES || !live.has(template)) continue;
      const members = tiers[tier].get(template) ?? [];
      let found = false;
      for (let tries = round === 0 ? FIRST_ROUND_TRIES : 1; tries > 0 && !found; tries--) {
        const next = cursor.get(template) ?? 0;
        if (next >= members.length) break;
        cursor.set(template, next + 1);
        const candidate = members[next];
        if (!usable(candidate.key)) continue;
        const rules = compileFor(candidate);
        if (rules.length === 0) continue;
        picked.push({ candidate, rules });
        count += rules.length;
        covered.add(template);
        found = true;
      }
      if ((cursor.get(template) ?? 0) >= members.length || (round === 0 && !found)) live.delete(template);
    }
  };

  // Errors first, then "never drops" checks on threshold formulas, then SUM checks; second cells last.
  takeRound(0, 0);
  if (probe !== undefined && count < MAX_INFERRED_RULES) {
    const cliffs = cliffProposals(graph, labels, inputKeys, loopCells, probe);
    for (const { key, proposal } of cliffs) {
      if (count >= MAX_INFERRED_RULES) break;
      if (picked.some((entry) => entry.candidate.key === key)) continue;
      const cell = graph.cells.get(key);
      if (cell === undefined) continue;
      const position = [...graph.cells.keys()].indexOf(key) + 1;
      const candidate: Candidate = { key, order: position, sheet: cell.ref.sheet, proposals: [proposal] };
      const rules = compileFor(candidate);
      if (rules.length === 0) continue;
      picked.push({ candidate, rules });
      count += rules.length;
    }
  }
  takeRound(1, 0);
  for (let round = 1; round < MAX_CELLS_PER_TEMPLATE && count < MAX_INFERRED_RULES; round++) {
    takeRound(0, round);
    takeRound(1, round);
  }

  // Coverage of the formulas that can raise an error: shapes with no suggested rule, outputs first.
  const uncovered = [...tiers[0].entries()]
    .filter(([template]) => !covered.has(template))
    .map(([, members]) => members[0])
    .sort((a, b) => outputScore(graph, b.key, b.sheet) - outputScore(graph, a.key, a.sheet) || a.order - b.order);
  const coverage: RuleCoverage = {
    riskyTemplates: tiers[0].size,
    coveredTemplates: [...tiers[0].keys()].filter((template) => covered.has(template)).length,
    uncoveredExamples: uncovered.slice(0, 5).map((member) => member.key),
  };

  let next = 0;
  const rules = picked
    .sort((a, b) => a.candidate.order - b.candidate.order)
    .flatMap((entry) => entry.rules)
    .map((rule) => {
      if (!rule.ok) return rule;
      const id = `I${++next}`;
      return { ...rule, spec: { ...rule.spec, id }, ast: { ...rule.ast, id } };
    });
  return { rules, coverage };
}
