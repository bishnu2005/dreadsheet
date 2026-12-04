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
 * builder.
 *
 * A division counts only when its divisor can be zero: `=K5/12` and
 * `=INT((E$2-1)/12)` cannot fail and get no rule. At most MAX_INFERRED_RULES
 * rules, chosen so the cap covers the workbook rather than one table: one
 * cell per distinct formula template (same sheet, same relative formula)
 * first, "no errors" templates before SUM templates, sheets taken in turn;
 * only then further rows of the same templates. Ids follow workbook order.
 */
import type { CellKey, CellTrustEntry, EarsRuleAst, WorkbookCell, WorkbookModel } from "../core/contracts";
import { compileRules, printRule } from "../core/ears-compiler";
import { relativeFormula } from "../core/patch-family";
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

const NUMBER_LITERAL = /^(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?%?/;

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

export function inferRules(
  model: WorkbookModel,
  ledger: readonly CellTrustEntry[],
  graph: WorkbookGraph,
  inputs: readonly DetectedInput[],
  loopCells: ReadonlySet<CellKey>,
): CompiledRule[] {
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

  // Round 0 takes one cell per template, round 1 a second one, and so on; sheets alternate within a round.
  // A template's cells share one formula, so one that tried FIRST_ROUND_TRIES cells without a rule is dropped.
  const cursor = new Map<string, number>();
  const live = new Set<string>([...tiers[0].keys(), ...tiers[1].keys()]);
  const interleaved = (templates: Map<string, Candidate[]>): string[] => {
    const bySheet = new Map<string, string[]>();
    for (const [template, members] of templates) {
      const list = bySheet.get(members[0].sheet) ?? [];
      list.push(template);
      bySheet.set(members[0].sheet, list);
    }
    const sheets = [...bySheet.keys()].sort((a, b) => (sheetOrder.get(a) ?? 0) - (sheetOrder.get(b) ?? 0));
    const out: string[] = [];
    for (let i = 0; sheets.some((sheet) => i < (bySheet.get(sheet) ?? []).length); i++) {
      for (const sheet of sheets) {
        const template = bySheet.get(sheet)?.[i];
        if (template !== undefined) out.push(template);
      }
    }
    return out;
  };
  const sequence = tiers.map(interleaved);
  for (let round = 0; count < MAX_INFERRED_RULES && live.size > 0; round++) {
    sequence.forEach((templates, tier) => {
      for (const template of templates) {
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
          found = true;
        }
        if ((cursor.get(template) ?? 0) >= members.length || (round === 0 && !found)) live.delete(template);
      }
    });
  }

  let next = 0;
  return picked
    .sort((a, b) => a.candidate.order - b.candidate.order)
    .flatMap((entry) => entry.rules)
    .map((rule) => {
      if (!rule.ok) return rule;
      const id = `I${++next}`;
      return { ...rule, spec: { ...rule.spec, id }, ast: { ...rule.ast, id } };
    });
}
