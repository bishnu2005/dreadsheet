/**
 * Patch_Synthesizer and Patch_Verifier (Requirements 13 and 14).
 *
 * Synthesizer: turns the failures of one rule subject into one
 * `PatchProposal` built only from Explicit_Guards around the original
 * expression (no IFERROR, IFNA, or IF(ISERROR(...))). Each guard names a
 * cause found by evaluating parts of the subject's formula under the shrunk
 * counterexample in a private HF_Instance:
 * - `#DIV/0!`, subject not a Non_Negative_Division_Subject: the first divisor
 *   written in the formula that is 0 -> `IF(<divisor>=0,<fallback>,<expr>)`
 * - `#DIV/0!` or a failed `>= 0` Bound on a Non_Negative_Division_Subject:
 *   `IF(<divisor><=0,<fallback>,<expr>)`, one guard for both rules
 * - `#NUM!`: the function call written in the formula that raises it, and the
 *   argument that is `<= 0` under the counterexample, `> 0` in the workbook as
 *   loaded, and clears the error when given its loaded value back
 *   -> `IF(<argument><=0,<fallback>,<expr>)`
 * - `#NUM!` from `IRR(<values>)` over a range or name: IRR needs at least one
 *   negative and one positive cash flow, and its Newton-Raphson search can
 *   still fail to converge when they exist. The guard tests the sign change
 *   explicitly and gives only the IRR call a convergence fallback:
 *   `IF(AND(MIN(<values>)<0,MAX(<values>)>0),<expr with IFERROR(IRR(...),<fallback>)>,<fallback>)`.
 *   This is the one place an IFERROR appears. It wraps the IRR call alone,
 *   after the explicit guard, so an error inside the cash flows still shows
 *   (MIN and MAX return it first) and the rest of the expression is unmasked.
 *   The guard must clear the counterexample and give back the loaded value.
 * - a numeric bound crossing: `MAX(<lower>,<expr>)` for `>=`,
 *   `MIN(<upper>,<expr>)` for `<=`, nested inside every `IF` guard
 * A Bound failure whose subject is an error under the counterexample gets the
 * guard for that error. Guard operands are slices of `beforeFormula`, so they
 * are written exactly as the analyst wrote them.
 *
 * Verifier: rebuilds two private HF_Instances from the WorkbookModel (one
 * as loaded, one with `afterFormula`), so the caller's instance is never
 * touched. It reruns the job on the original to recover each shrunk
 * counterexample, replays every one on the patched workbook, runs fresh
 * seeded runs per rule there (the job's `numRuns`, at least 200), which is
 * the Fix_Property. The Preservation_Property then compares every formula
 * cell of both workbooks in the workbook as loaded and on 200 seeded
 * assignments, each time only where all rules pass on the original.
 *
 * Randomness comes only from seeded fast-check arbitraries; time only from
 * the injected clock.
 */
import * as fc from "fast-check";
import {
  type CellValue,
  DetailedCellError,
  ErrorType,
  HyperFormula,
  type RawCellContent,
  type SimpleCellAddress,
  type SimpleCellRange,
} from "hyperformula";
import type { Clock } from "./clock";
import type {
  CellError,
  CellKey,
  CellScalar,
  CellTrustEntry,
  ComparisonOp,
  EarsOperand,
  EarsRuleAst,
  EngineVersions,
  FuzzAssignment,
  FuzzFailureReport,
  FuzzJobConfig,
  PatchProposal,
  VerificationReceipt,
  WorkbookCell,
  WorkbookModel,
} from "./contracts";
import {
  assignmentChecker,
  type FuzzPreError,
  type FuzzPreErrorCode,
  isFuzzPreError,
  isReplayMiss,
  replayRule,
  runFuzzJob,
} from "./fuzz-engine";
import { buildEvaluatedInstance, cannotEvaluate, cellKey, engineFormula, type HfInstance, toScalar } from "./hf-parity";
import { scalarEqual } from "./scalar";
import { buildLedger } from "./trust-ledger";

/**
 * Least fresh runs per rule for the Fix_Property, and the seeded assignments
 * of the Preservation_Property (Requirement 14.2, 14.4). A job with a larger
 * `numRuns` gets that many fresh runs, so a verified patch has already seen
 * every run a re-audit with the same seed makes.
 */
export const VERIFY_NUM_RUNS = 200;

/** Reason when no guard template clears a failure (one sentence, shown as is). */
export const NO_AUTOMATIC_GUARD =
  "No automatic fix available: no simple condition prevented the failing example while keeping your current results.";

/**
 * ExcelJS 4.4 exposes no runtime version. `package.json` pins `exceljs` to
 * exactly this version; `tests/unit/patch-verifier.test.ts` checks it against
 * the installed package.
 */
export const EXCELJS_VERSION = "4.4.0";

/** `VerificationReceipt.engines` (Requirement 14.4). */
export const ENGINE_VERSIONS: EngineVersions = Object.freeze({
  hyperformula: HyperFormula.version,
  exceljs: EXCELJS_VERSION,
  fastCheck: fc.__version,
});

// ---------------------------------------------------------------------------
// Result shapes (internal to the core, not boundary contracts)
// ---------------------------------------------------------------------------

/** `reason` names the failing rule (Requirement 13.13). */
export type SynthesisResult = { readonly patch: PatchProposal } | { readonly reason: string };

export type PatchVerifyErrorCode = "INVALID_PATCH" | "ENGINE_FAILED" | "INTERRUPTED" | FuzzPreErrorCode;

/**
 * A verification that could not run to a result, so no receipt was issued:
 * the patch does not fit the workbook, the job config was rejected, or the
 * time limit stopped a run before both properties were decided.
 */
export interface PatchVerifyError {
  readonly code: PatchVerifyErrorCode;
  readonly message: string;
  readonly patchId: string;
  readonly ruleId?: string;
  readonly cell?: CellKey;
}

export function isPatchVerifyError(value: object): value is PatchVerifyError {
  return "code" in value;
}

// ---------------------------------------------------------------------------
// Shared helpers
// ---------------------------------------------------------------------------

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null;
}

function isCellError(value: CellScalar | undefined): value is CellError {
  return typeof value === "object" && value !== null;
}

/** Numbers as-is, an empty value as 0 (Parity_Config `evaluateNullToZero`), anything else `undefined`. */
function numeric(value: CellScalar | undefined): number | undefined {
  if (typeof value === "number") return value;
  return value === null ? 0 : undefined;
}

function formatScalar(value: CellScalar | undefined): string {
  if (value === undefined) return "not computable";
  if (value === null) return "empty";
  if (typeof value === "string") return JSON.stringify(value);
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "number") return String(value);
  return value.code;
}

/** Number text for a formula; `-0` prints as `0`. */
function formatNumber(value: number): string {
  return value === 0 ? "0" : String(value);
}

function joinList(items: readonly string[]): string {
  if (items.length <= 1) return items.join("");
  if (items.length === 2) return `${items[0]} and ${items[1]}`;
  return `${items.slice(0, -1).join(", ")}, and ${items[items.length - 1]}`;
}

function rulesPhrase(ruleIds: readonly string[]): string {
  return `${ruleIds.length === 1 ? "rule" : "rules"} ${joinList(ruleIds)}`;
}

function errorText(error: unknown): string {
  return error instanceof Error && error.message !== "" ? error.message : String(error);
}

function cellsByKey(model: WorkbookModel): Map<CellKey, WorkbookCell> {
  const cells = new Map<CellKey, WorkbookCell>();
  for (const sheet of model.sheets) for (const cell of sheet.cells) cells.set(cellKey(cell), cell);
  return cells;
}

function hfAddress(hf: HfInstance, cell: WorkbookCell): SimpleCellAddress | undefined {
  const sheet = hf.getSheetId(cell.ref.sheet);
  return sheet === undefined ? undefined : { sheet, row: cell.ref.row - 1, col: cell.ref.col - 1 };
}

/** Preflight findings for every formula cell, as `loadWorkbook` computes them. */
interface Rebuilt {
  readonly model: WorkbookModel;
  readonly hf: HfInstance;
  readonly ledger: readonly CellTrustEntry[];
}

/** A private HF_Instance and Trust_Ledger for `model`, built the way `loadWorkbook` builds them. */
function rebuild(model: WorkbookModel): Rebuilt {
  // The same cells load Excel's cache as in `loadWorkbook`, so both sides of a comparison agree with the ledger.
  const { hf, findings } = buildEvaluatedInstance(model);
  return { model, hf, ledger: buildLedger(model, hf, findings) };
}

const RANGE_CELL = /^(?:'((?:[^']|'')+)'|([^'!]+))!\$?([A-Za-z]{1,3})\$?(\d+)$/;

/** The model cell a rule operand names: a cell reference, or a defined name that refers to one cell. */
function operandKey(model: WorkbookModel, operand: EarsOperand): CellKey | undefined {
  let sheet: string;
  let address: string;
  if (operand.kind === "cell") {
    sheet = operand.ref.sheet;
    address = operand.ref.address;
  } else if (operand.kind === "name") {
    const lower = operand.name.toLowerCase();
    const range = model.namedRanges.find((named) => named.name.toLowerCase() === lower)?.range;
    const match = range === undefined ? null : RANGE_CELL.exec(range.trim());
    if (match === null) return undefined;
    sheet = match[1] !== undefined ? match[1].replace(/''/g, "'") : match[2];
    address = `${match[3]}${match[4]}`;
  } else {
    return undefined;
  }
  const lowerSheet = sheet.toLowerCase();
  const modelSheet = model.sheets.find((s) => s.name === sheet) ?? model.sheets.find((s) => s.name.toLowerCase() === lowerSheet);
  return modelSheet === undefined ? undefined : `${modelSheet.name}!${address.replace(/\$/g, "").toUpperCase()}`;
}

function operandLabel(operand: EarsOperand, key: CellKey): string {
  return operand.kind === "name" ? operand.name : key;
}

// ---------------------------------------------------------------------------
// Formula structure: a small Excel expression parser that keeps source spans
// ---------------------------------------------------------------------------

interface Span {
  readonly start: number;
  readonly end: number;
}

type FormulaNode =
  | (Span & { readonly kind: "leaf" })
  | (Span & { readonly kind: "empty" })
  | (Span & { readonly kind: "paren"; readonly inner: FormulaNode })
  | (Span & { readonly kind: "prefix"; readonly operand: FormulaNode })
  | (Span & { readonly kind: "percent"; readonly operand: FormulaNode })
  | (Span & { readonly kind: "binary"; readonly op: string; readonly left: FormulaNode; readonly right: FormulaNode })
  | (Span & { readonly kind: "call"; readonly name: string; readonly args: readonly FormulaNode[] });

interface Token extends Span {
  readonly kind: "operand" | "function" | "op";
  readonly text: string;
}

const WHITESPACE = /\s+/y;
const STRING_LITERAL = /"(?:[^"]|"")*"/y;
const ERROR_LITERAL = /#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!|GETTING_DATA)/iy;
const NUMBER_LITERAL = /(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/y;
const ARRAY_LITERAL = /\{(?:[^{}"]|"(?:[^"]|"")*")*\}/y;
/** Optional sheet prefix, then a name, cell, or range: `Cash`, `$B$5`, `'Side Sheet'!A1:B2`, `_xlfn.STDEV.S`. */
const REFERENCE =
  /(?:'(?:[^']|'')+'!|[A-Za-z_\\\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*!)?[A-Za-z_\\$\u00C0-\uFFFF][\w.$\u00C0-\uFFFF]*(?::[\w.$\u00C0-\uFFFF]+)?/y;
const OPERATOR = /<=|>=|<>|\/|[-+*^&=<>%(),]/y;

/** Binary operator precedence, Excel order: comparisons < `&` < `+ -` < `* /` < `^`. All left-associative. */
const PRECEDENCE: ReadonlyMap<string, number> = new Map([
  ["=", 1],
  ["<>", 1],
  ["<", 1],
  ["<=", 1],
  [">", 1],
  [">=", 1],
  ["&", 2],
  ["+", 3],
  ["-", 3],
  ["*", 4],
  ["/", 4],
  ["^", 5],
]);

function tokenize(source: string): Token[] | undefined {
  const tokens: Token[] = [];
  let pos = 0;
  const match = (pattern: RegExp): string | undefined => {
    pattern.lastIndex = pos;
    return pattern.exec(source)?.[0];
  };
  while (pos < source.length) {
    const space = match(WHITESPACE);
    if (space !== undefined) {
      pos += space.length;
      continue;
    }
    const literal = match(STRING_LITERAL) ?? match(ERROR_LITERAL) ?? match(NUMBER_LITERAL) ?? match(ARRAY_LITERAL);
    const reference = literal === undefined ? match(REFERENCE) : undefined;
    const text = literal ?? reference ?? match(OPERATOR);
    if (text === undefined || text === "") return undefined;
    const end = pos + text.length;
    let kind: Token["kind"] = literal !== undefined || reference !== undefined ? "operand" : "op";
    if (reference !== undefined && !reference.includes("!") && !reference.includes(":")) {
      let next = end;
      while (next < source.length && /\s/.test(source[next])) next++;
      if (source[next] === "(") kind = "function";
    }
    tokens.push({ kind, text, start: pos, end });
    pos = end;
  }
  return tokens;
}

class FormulaParser {
  private index = 0;

  constructor(private readonly tokens: readonly Token[]) {}

  parse(): FormulaNode {
    const node = this.expression(1);
    if (this.index !== this.tokens.length) throw new SyntaxError(`unexpected ${this.tokens[this.index].text}`);
    return node;
  }

  private peek(): Token | undefined {
    return this.tokens[this.index];
  }

  private next(): Token {
    const token = this.tokens[this.index];
    if (token === undefined) throw new SyntaxError("unexpected end of formula");
    this.index++;
    return token;
  }

  private static isOp(token: Token | undefined, text: string): boolean {
    return token?.kind === "op" && token.text === text;
  }

  private expression(minPrecedence: number): FormulaNode {
    let left = this.prefix();
    for (let token = this.peek(); token?.kind === "op"; token = this.peek()) {
      const precedence = PRECEDENCE.get(token.text);
      if (precedence === undefined || precedence < minPrecedence) break;
      this.index++;
      const right = this.expression(precedence + 1);
      left = { kind: "binary", op: token.text, left, right, start: left.start, end: right.end };
    }
    return left;
  }

  private prefix(): FormulaNode {
    const token = this.peek();
    if (token !== undefined && (FormulaParser.isOp(token, "+") || FormulaParser.isOp(token, "-"))) {
      this.index++;
      const operand = this.prefix();
      return { kind: "prefix", operand, start: token.start, end: operand.end };
    }
    let node = this.primary();
    while (FormulaParser.isOp(this.peek(), "%")) {
      const percent = this.next();
      node = { kind: "percent", operand: node, start: node.start, end: percent.end };
    }
    return node;
  }

  private primary(): FormulaNode {
    const token = this.next();
    if (token.kind === "operand") return { kind: "leaf", start: token.start, end: token.end };
    if (token.kind === "function") {
      if (!FormulaParser.isOp(this.next(), "(")) throw new SyntaxError(`expected ( after ${token.text}`);
      const args: FormulaNode[] = [];
      const first = this.peek();
      if (first !== undefined && FormulaParser.isOp(first, ")")) {
        this.index++;
        return { kind: "call", name: token.text, args, start: token.start, end: first.end };
      }
      for (;;) {
        const ahead = this.peek();
        const empty = FormulaParser.isOp(ahead, ",") || FormulaParser.isOp(ahead, ")");
        args.push(empty && ahead !== undefined ? { kind: "empty", start: ahead.start, end: ahead.start } : this.expression(1));
        const separator = this.next();
        if (FormulaParser.isOp(separator, ")")) {
          return { kind: "call", name: token.text, args, start: token.start, end: separator.end };
        }
        if (!FormulaParser.isOp(separator, ",")) throw new SyntaxError(`unexpected ${separator.text}`);
      }
    }
    if (FormulaParser.isOp(token, "(")) {
      const inner = this.expression(1);
      const close = this.next();
      if (!FormulaParser.isOp(close, ")")) throw new SyntaxError(`unexpected ${close.text}`);
      return { kind: "paren", inner, start: token.start, end: close.end };
    }
    throw new SyntaxError(`unexpected ${token.text}`);
  }
}

function parseFormula(source: string): FormulaNode | undefined {
  const tokens = tokenize(source);
  if (tokens === undefined || tokens.length === 0) return undefined;
  try {
    return new FormulaParser(tokens).parse();
  } catch (error) {
    if (error instanceof SyntaxError) return undefined;
    throw error;
  }
}

function childrenOf(node: FormulaNode): readonly FormulaNode[] {
  switch (node.kind) {
    case "paren":
      return [node.inner];
    case "prefix":
    case "percent":
      return [node.operand];
    case "binary":
      return [node.left, node.right];
    case "call":
      return node.args;
    default:
      return [];
  }
}

/** Every node, in source order of its start. */
function nodesOf(root: FormulaNode): FormulaNode[] {
  const nodes: FormulaNode[] = [];
  const pending = [root];
  for (let node = pending.pop(); node !== undefined; node = pending.pop()) {
    nodes.push(node);
    pending.push(...[...childrenOf(node)].reverse());
  }
  return nodes;
}

function unwrap(node: FormulaNode): FormulaNode {
  return node.kind === "paren" ? unwrap(node.inner) : node;
}

// ---------------------------------------------------------------------------
// Patch_Synthesizer (Requirement 13)
// ---------------------------------------------------------------------------

/** A private HF_Instance that can be put under a counterexample and back. */
class Scratch {
  private readonly written = new Map<CellKey, { readonly address: SimpleCellAddress; readonly original: RawCellContent }>();
  private current: FuzzAssignment | undefined;

  constructor(
    readonly hf: HfInstance,
    private readonly cells: ReadonlyMap<CellKey, WorkbookCell>,
  ) {}

  address(key: CellKey): SimpleCellAddress | undefined {
    const cell = this.cells.get(key);
    return cell === undefined ? undefined : hfAddress(this.hf, cell);
  }

  /** Puts the inputs of `assignment` in place, or the loaded values back for `undefined`. One batch. */
  use(assignment: FuzzAssignment | undefined): void {
    if (assignment === this.current) return;
    const entries = Object.entries(assignment ?? {}) as [CellKey, number][];
    for (const [key] of entries) {
      const address = this.address(key);
      if (address !== undefined && !this.written.has(key)) {
        this.written.set(key, { address, original: this.hf.getCellSerialized(address) });
      }
    }
    this.hf.batch(() => {
      for (const { address, original } of this.written.values()) this.hf.setCellContents(address, original);
      for (const [key, value] of entries) {
        const address = this.written.get(key)?.address;
        if (address !== undefined) this.hf.setCellContents(address, value);
      }
    });
    this.current = assignment;
  }

  value(key: CellKey): CellScalar | undefined {
    const address = this.address(key);
    return address === undefined ? undefined : toScalar(this.hf.getCellValue(address));
  }

  /** Value of formula text on `sheet`; `undefined` when it cannot be parsed or is a range. */
  evaluate(text: string, sheet: number): CellScalar | undefined {
    let raw: CellValue | CellValue[][];
    try {
      raw = this.hf.calculateFormula(`=${engineFormula(text)}`, sheet);
    } catch {
      return undefined;
    }
    return Array.isArray(raw) ? undefined : toScalar(raw);
  }
}

type Fix =
  | { readonly kind: "guard"; readonly condition: string; readonly because: string }
  | { readonly kind: "clamp"; readonly fn: "MAX" | "MIN"; readonly bound: number }
  /** `IRR(<values>)` at `start..end` of `beforeFormula`: sign-change guard plus a convergence fallback. */
  | { readonly kind: "irr"; readonly start: number; readonly end: number; readonly values: string };

/** `sentence`, when set, is the whole reason; otherwise the reason names the rule and `why`. */
type Outcome = Fix | { readonly kind: "miss"; readonly why: string; readonly sentence?: string };

const miss = (why: string): Outcome => ({ kind: "miss", why });

/** A cell, range, or defined-name reference; not a number, string, error, or array literal. */
const REFERENCE_TEXT = /^(?:'(?:[^']|'')+'!|[A-Za-z_\\\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*!)?[A-Za-z_\\$\u00C0-\uFFFF][\w.$\u00C0-\uFFFF]*(?::[\w.$\u00C0-\uFFFF]+)?$/;

const NUMBER_LITERAL_TEXT = /^(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;

/** An IRR guess the template keeps: absent, or a number literal (a cell guess could hide a bad guess). */
function isLiteralGuess(node: FormulaNode | undefined, source: string): boolean {
  if (node === undefined || node.kind === "empty") return true;
  const inner = node.kind === "prefix" ? node.operand : node;
  return inner.kind === "leaf" && NUMBER_LITERAL_TEXT.test(source.slice(inner.start, inner.end));
}

type RuleShape =
  | { readonly kind: "noErrors" }
  | { readonly kind: "bound"; readonly op: ComparisonOp; readonly value: number }
  | { readonly kind: "other" };

/** No_Errors compiles to `not(isError)`; Bound to `compare` with a number on the right (Requirement 7). */
function ruleShape(rule: EarsRuleAst): RuleShape {
  const assertion = rule.assertion;
  if (assertion.kind === "not" && assertion.clause.kind === "isError") return { kind: "noErrors" };
  if (assertion.kind === "compare" && assertion.right.kind === "number") {
    return { kind: "bound", op: assertion.op, value: assertion.right.value };
  }
  return { kind: "other" };
}

interface Subject {
  readonly key: CellKey;
  readonly label: string;
  readonly cell: WorkbookCell & { readonly formula: string };
  /** HF sheet id of the subject. */
  readonly sheet: number;
  readonly root: FormulaNode;
  /** The divisor of a Non_Negative_Division_Subject; `undefined` for any other subject. */
  readonly divisor: FormulaNode | undefined;
}

class Analyzer {
  constructor(
    private readonly scratch: Scratch,
    private readonly subject: Subject,
  ) {}

  private text(node: FormulaNode): string {
    return this.subject.cell.formula.slice(node.start, node.end);
  }

  /** Node text that can stand left of a comparison without changing meaning. */
  private operandText(node: FormulaNode): string {
    const precedence = node.kind === "binary" ? (PRECEDENCE.get(node.op) ?? 0) : Infinity;
    return precedence <= 2 ? `(${this.text(node)})` : this.text(node);
  }

  private evaluate(node: FormulaNode): CellScalar | undefined {
    return this.scratch.evaluate(this.text(node), this.subject.sheet);
  }

  noErrors(counterexample: FuzzAssignment): Outcome {
    this.scratch.use(counterexample);
    const value = this.scratch.value(this.subject.key);
    if (!isCellError(value)) {
      return miss(`${this.subject.label} is ${formatScalar(value)} with the failing test values, not an error`);
    }
    return this.errorGuard(value.code, counterexample);
  }

  bound(op: ComparisonOp, bound: number, counterexample: FuzzAssignment): Outcome {
    this.scratch.use(counterexample);
    const value = this.scratch.value(this.subject.key);
    if (isCellError(value)) return this.errorGuard(value.code, counterexample);
    if (this.subject.divisor !== undefined && op === ">=" && bound === 0) return this.divisorGuard(counterexample);
    if (numeric(value) === undefined) {
      return miss(`${this.subject.label} is ${formatScalar(value)} with the failing test values, not a number`);
    }
    if (op === ">=") return { kind: "clamp", fn: "MAX", bound };
    if (op === "<=") return { kind: "clamp", fn: "MIN", bound };
    if (op === ">" || op === "<") {
      return miss(
        `capping ${this.subject.label} with MAX or MIN can keep it at ${formatNumber(bound)} ` +
          `but not strictly beyond it, as "${op} ${formatNumber(bound)}" requires`,
      );
    }
    return miss(`"${op} ${formatNumber(bound)}" is not a lower or upper bound`);
  }

  private errorGuard(code: string, counterexample: FuzzAssignment): Outcome {
    if (code === "#DIV/0!") {
      return this.subject.divisor !== undefined ? this.divisorGuard(counterexample) : this.zeroDivisorGuard(counterexample);
    }
    if (code === "#NUM!") return this.argumentGuard(counterexample);
    return miss(`${this.subject.label} is ${code} with the failing test values, and automatic fixes cover only #DIV/0! and #NUM!`);
  }

  /** Requirement 13.3, 13.4: `IF(<divisor><=0,...)` on a Non_Negative_Division_Subject. */
  private divisorGuard(counterexample: FuzzAssignment): Outcome {
    const divisor = this.subject.divisor;
    if (divisor === undefined) return miss(`${this.subject.label} is not a division`);
    this.scratch.use(counterexample);
    const value = this.evaluate(divisor);
    const number = numeric(value);
    const text = this.text(divisor);
    if (number === undefined || number > 0) {
      return miss(`its divisor ${text} is ${formatScalar(value)} with the failing test values, so a check for ${text}<=0 would not change the result`);
    }
    return { kind: "guard", condition: `${this.operandText(divisor)}<=0`, because: `instead of dividing by a zero or negative ${text}` };
  }

  /** Requirement 13.1: `IF(<divisor>=0,...)` for the first divisor written in the formula that is 0. */
  private zeroDivisorGuard(counterexample: FuzzAssignment): Outcome {
    this.scratch.use(counterexample);
    const divisors = nodesOf(this.subject.root)
      .flatMap((node) => (node.kind === "binary" && node.op === "/" ? [node.right] : []))
      .sort((a, b) => a.start - b.start);
    for (const divisor of divisors) {
      if (numeric(this.evaluate(divisor)) === 0) {
        return { kind: "guard", condition: `${this.operandText(divisor)}=0`, because: "instead of dividing by zero" };
      }
    }
    return miss(
      `${this.subject.label} is #DIV/0! with the failing test values but no divisor written in its formula is 0 there, ` +
        "so the division by zero happens in a cell this formula reads; fix that cell instead",
    );
  }

  /**
   * `IRR(<values>)` that returns `#NUM!` under the counterexample: guard the
   * sign change and give this call alone a convergence fallback. Only when the
   * guarded call is not an error under the counterexample and, where the
   * loaded workbook computes a value, gives back exactly that value.
   */
  private irrGuard(call: FormulaNode & { readonly kind: "call" }, counterexample: FuzzAssignment): Fix | undefined {
    if (call.name.toUpperCase() !== "IRR" || call.args.length < 1 || call.args.length > 2) return undefined;
    const [values, guess] = call.args;
    const source = this.subject.cell.formula;
    const valuesText = this.text(values);
    if (values.kind !== "leaf" || !REFERENCE_TEXT.test(valuesText) || !isLiteralGuess(guess, source)) return undefined;
    const callText = this.text(call);
    const fallback = "0";
    const guarded = `IF(AND(MIN(${valuesText})<0,MAX(${valuesText})>0),IFERROR(${callText},${fallback}),${fallback})`;

    this.scratch.use(counterexample);
    if (isCellError(this.scratch.evaluate(guarded, this.subject.sheet))) return undefined;
    this.scratch.use(undefined);
    const loaded = this.scratch.evaluate(callText, this.subject.sheet);
    const loadedGuarded = this.scratch.evaluate(guarded, this.subject.sheet);
    this.scratch.use(counterexample);
    if (loaded === undefined || loadedGuarded === undefined) return undefined;
    if (!isCellError(loaded) && !scalarEqual(loaded, loadedGuarded)) return undefined;
    return { kind: "irr", start: call.start, end: call.end, values: valuesText };
  }

  /**
   * Requirement 13.2: `IF(<argument><=0,...)` for the argument that makes a
   * function return `#NUM!`, or the IRR sign-change guard for `IRR(<values>)`.
   */
  private argumentGuard(counterexample: FuzzAssignment): Outcome {
    this.scratch.use(counterexample);
    const calls = nodesOf(this.subject.root).filter((node) => node.kind === "call");
    for (const call of calls) {
      if (call.kind !== "call") continue;
      const result = this.evaluate(call);
      if (!isCellError(result) || result.code !== "#NUM!") continue;
      const irr = this.irrGuard(call, counterexample);
      if (irr !== undefined) return irr;
      this.scratch.use(counterexample);
      const values = call.args.map((arg) => (arg.kind === "empty" ? null : this.evaluate(arg)));
      if (values.some((value) => isCellError(value))) continue; // the error comes from an argument
      const candidates = call.args.filter((arg, i) => arg.kind !== "empty" && (numeric(values[i]) ?? 1) <= 0);
      this.scratch.use(undefined);
      const loaded = candidates.map((arg) => numeric(this.evaluate(arg)));
      this.scratch.use(counterexample);
      for (const [i, arg] of candidates.entries()) {
        const restored = loaded[i];
        if (restored === undefined || restored <= 0) continue;
        const source = this.subject.cell.formula;
        const substituted =
          source.slice(call.start, arg.start) + `(${formatNumber(restored)})` + source.slice(arg.end, call.end);
        if (isCellError(this.scratch.evaluate(substituted, this.subject.sheet))) continue;
        return {
          kind: "guard",
          condition: `${this.operandText(arg)}<=0`,
          because: `instead of letting ${call.name} return #NUM!`,
        };
      }
      return {
        kind: "miss",
        why: `${call.name} returns #NUM! with the failing test values and no check on its arguments prevents it`,
        sentence: NO_AUTOMATIC_GUARD,
      };
    }
    return miss(
      `${this.subject.label} is #NUM! with the failing test values, but no function written in its formula raises it, ` +
        "so the error comes from a cell this formula reads",
    );
  }
}

interface PlannedGuard {
  readonly condition: string;
  readonly because: string;
  readonly ruleIds: string[];
}

interface PlannedClamp {
  readonly bound: number;
  readonly ruleIds: string[];
}

function addRule(ruleIds: string[], ruleId: string): string[] {
  return ruleIds.includes(ruleId) ? ruleIds : [...ruleIds, ruleId];
}

interface PlannedIrr {
  readonly start: number;
  readonly end: number;
  readonly values: string;
  readonly ruleIds: string[];
}

/** Collects the fixes of every failure on one cell into one formula (Requirement 13.4, 13.6). */
class PatchPlan {
  private readonly guards: PlannedGuard[] = [];
  private readonly irrs: PlannedIrr[] = [];
  private lower: PlannedClamp | undefined;
  private upper: PlannedClamp | undefined;

  add(fix: Fix, ruleId: string): void {
    if (fix.kind === "irr") {
      const index = this.irrs.findIndex((irr) => irr.start === fix.start && irr.end === fix.end);
      if (index < 0) this.irrs.push({ start: fix.start, end: fix.end, values: fix.values, ruleIds: [ruleId] });
      else this.irrs[index] = { ...this.irrs[index], ruleIds: addRule(this.irrs[index].ruleIds, ruleId) };
      return;
    }
    if (fix.kind === "guard") {
      const index = this.guards.findIndex((guard) => guard.condition === fix.condition);
      if (index < 0) this.guards.push({ condition: fix.condition, because: fix.because, ruleIds: [ruleId] });
      else this.guards[index] = { ...this.guards[index], ruleIds: addRule(this.guards[index].ruleIds, ruleId) };
      return;
    }
    // The tightest bound satisfies every rule that asks for a looser one.
    if (fix.fn === "MAX") {
      const bound = this.lower === undefined ? fix.bound : Math.max(this.lower.bound, fix.bound);
      this.lower = { bound, ruleIds: addRule(this.lower?.ruleIds ?? [], ruleId) };
    } else {
      const bound = this.upper === undefined ? fix.bound : Math.min(this.upper.bound, fix.bound);
      this.upper = { bound, ruleIds: addRule(this.upper?.ruleIds ?? [], ruleId) };
    }
  }

  /**
   * Inside out: each guarded IRR call gets its convergence fallback in place,
   * clamps wrap the expression, each IRR sign-change guard wraps that, and the
   * `IF` guards go outermost, first guard outermost. `expression` is the
   * original formula, whose offsets the IRR spans use.
   */
  formula(expression: string, fallback: string): string {
    let formula = expression;
    for (const irr of [...this.irrs].sort((a, b) => b.start - a.start)) {
      formula = `${formula.slice(0, irr.start)}IFERROR(${formula.slice(irr.start, irr.end)},${fallback})${formula.slice(irr.end)}`;
    }
    if (this.lower !== undefined) formula = `MAX(${formatNumber(this.lower.bound)},${formula})`;
    if (this.upper !== undefined) formula = `MIN(${formatNumber(this.upper.bound)},${formula})`;
    const signChecks = [...new Set(this.irrs.map((irr) => irr.values))];
    for (const values of signChecks.reverse()) formula = `IF(AND(MIN(${values})<0,MAX(${values})>0),${formula},${fallback})`;
    for (const guard of [...this.guards].reverse()) formula = `IF(${guard.condition},${fallback},${formula})`;
    return formula;
  }

  /** One sentence naming each guarded condition and the rules it addresses (Requirement 13.12). */
  rationale(subject: string, fallback: string): string {
    const clauses = this.guards.map(
      (guard) => `return ${fallback} when ${guard.condition} ${guard.because} (${rulesPhrase(guard.ruleIds)})`,
    );
    for (const irr of this.irrs) {
      clauses.push(
        `return ${fallback} when the cash flows in ${irr.values} have no sign change or IRR does not converge, ` +
          `instead of letting IRR return #NUM! (${rulesPhrase(irr.ruleIds)})`,
      );
    }
    if (this.lower !== undefined) {
      clauses.push(`keep ${subject} at or above ${formatNumber(this.lower.bound)} with MAX (${rulesPhrase(this.lower.ruleIds)})`);
    }
    if (this.upper !== undefined) {
      clauses.push(`keep ${subject} at or below ${formatNumber(this.upper.bound)} with MIN (${rulesPhrase(this.upper.ruleIds)})`);
    }
    const sentence = joinList(clauses);
    return `${sentence.charAt(0).toUpperCase()}${sentence.slice(1)}.`;
  }
}

/** Requirement 13.11: HyperFormula parses `afterFormula` and it does not evaluate to `#NAME?`. */
function acceptedByEngine(scratch: Scratch, formula: string, sheet: number): boolean {
  scratch.use(undefined);
  if (!scratch.hf.validateFormula(`=${engineFormula(formula)}`)) return false;
  let raw: CellValue | CellValue[][];
  try {
    raw = scratch.hf.calculateFormula(`=${engineFormula(formula)}`, sheet);
  } catch {
    return false;
  }
  return !(raw instanceof DetailedCellError && (raw.type === ErrorType.NAME || raw.type === ErrorType.ERROR));
}

export interface SynthesisOptions {
  /**
   * An HF_Instance built from `model` to evaluate guard candidates in, such as
   * the caller's own. The synthesizer writes counterexample inputs into it and
   * writes every input cell's content back before returning. Without one, a
   * private instance is built and destroyed.
   */
  readonly hf?: HfInstance;
}

/**
 * Proposes one patch for the failures of one rule subject (Requirement 13).
 *
 * `failures` are the `FuzzFailureReport`s of one cell; `rules` is the job's
 * full rule set (`FuzzJobConfig.rules`), which names each failing rule and
 * decides whether the cell is a Non_Negative_Division_Subject. `ruleId` of
 * the proposal is the first failure's rule; `rationale` names every rule.
 * Returns `{ reason }` naming the rule when any failure has no template.
 */
export function synthesizePatch(
  model: WorkbookModel,
  ledger: readonly CellTrustEntry[],
  failures: readonly FuzzFailureReport[],
  rules: readonly EarsRuleAst[],
  guardFallback?: number,
  options: SynthesisOptions = {},
): SynthesisResult {
  const ruleIds = [...new Set(failures.map((failure) => failure.ruleId))];
  const cannot = (why: string): SynthesisResult => ({ reason: `DreadSheet cannot fix ${rulesPhrase(ruleIds)} because ${why}.` });
  if (failures.length === 0) return { reason: "DreadSheet has no failing rule to fix." };
  const fallbackValue: unknown = guardFallback ?? 0;
  if (typeof fallbackValue !== "number" || !Number.isFinite(fallbackValue)) {
    return cannot(`the fallback value must be a finite number, not ${String(fallbackValue)}`);
  }
  const fallback = formatNumber(fallbackValue);

  // One subject cell for every failure.
  const ruleById = new Map(rules.map((rule) => [rule.id, rule]));
  const cells = cellsByKey(model);
  let subjectKey: CellKey | undefined;
  let subjectOperand: EarsOperand | undefined;
  for (const failure of failures) {
    const rule = ruleById.get(failure.ruleId);
    if (rule === undefined) return cannot(`rule ${failure.ruleId} is not in the supplied rule set`);
    const key = operandKey(model, rule.subject);
    if (key === undefined) return cannot(`the subject of rule ${rule.id} is not a cell of the workbook`);
    if (subjectKey !== undefined && key !== subjectKey) {
      return cannot(`the failures are on more than one cell (${subjectKey} and ${key}); fix one cell at a time`);
    }
    subjectKey = key;
    subjectOperand ??= rule.subject;
  }
  if (subjectKey === undefined || subjectOperand === undefined) return { reason: "DreadSheet has no failing rule to patch." };
  const label = operandLabel(subjectOperand, subjectKey);
  const cell = cells.get(subjectKey);
  if (cell?.formula === undefined || cell.readError !== undefined) return cannot(`${label} holds no readable formula`);
  const formula = cell.formula;
  const trust = ledger.find((entry) => `${entry.ref.sheet}!${entry.ref.address}` === subjectKey);
  if (trust?.label === "Unsupported") return cannot(`${label} is labeled Unsupported, so its formula is never evaluated`);
  for (const failure of failures) {
    for (const key of Object.keys(failure.counterexample) as CellKey[]) {
      const input = cells.get(key);
      if (input === undefined || input.formula !== undefined) {
        return cannot(`the failing example of rule ${failure.ruleId} sets ${key}, which is not a value cell of the workbook`);
      }
    }
  }
  const root = parseFormula(formula);
  if (root === undefined) return cannot(`DreadSheet cannot parse the formula ${formula} of ${label}`);

  // Non_Negative_Division_Subject: `<numerator>/<denominator>` with a `>= 0` Bound rule on it.
  const top = unwrap(root);
  const hasNonNegativeBound = rules.some((rule) => {
    const shape = ruleShape(rule);
    return shape.kind === "bound" && shape.op === ">=" && shape.value === 0 && operandKey(model, rule.subject) === subjectKey;
  });
  const divisor = top.kind === "binary" && top.op === "/" && hasNonNegativeBound ? top.right : undefined;

  let hf: HfInstance;
  const ownInstance = options.hf === undefined;
  try {
    hf = options.hf ?? buildEvaluatedInstance(model).hf;
  } catch (error) {
    return cannot(`HyperFormula could not rebuild the workbook: ${errorText(error)}`);
  }
  const scratch = new Scratch(hf, cells);
  try {
    const sheet = hf.getSheetId(cell.ref.sheet);
    if (sheet === undefined) return cannot(`sheet ${cell.ref.sheet} is missing from the formula engine`);
    const analyzer = new Analyzer(scratch, { key: subjectKey, label, cell: { ...cell, formula }, sheet, root, divisor });
    const plan = new PatchPlan();
    for (const failure of failures) {
      const rule = ruleById.get(failure.ruleId);
      if (rule === undefined) continue; // checked above
      const shape = ruleShape(rule);
      const outcome =
        shape.kind === "noErrors"
          ? analyzer.noErrors(failure.counterexample)
          : shape.kind === "bound"
            ? analyzer.bound(shape.op, shape.value, failure.counterexample)
            : miss("automatic fixes cover only “never shows an error” rules and rules that keep an output above or below a number");
      if (outcome.kind === "miss") {
        return { reason: outcome.sentence ?? `DreadSheet has no automatic fix for rule ${rule.id} because ${outcome.why}.` };
      }
      plan.add(outcome, rule.id);
    }
    const afterFormula = plan.formula(formula, fallback);
    if (!acceptedByEngine(scratch, afterFormula, sheet)) {
      return cannot(`the formula engine rejects the fixed formula ${afterFormula}`);
    }
    return {
      patch: {
        patchId: `patch:${failures[0].jobId}:${subjectKey}:${ruleIds.join("+")}`,
        ruleId: failures[0].ruleId,
        target: cell.ref,
        beforeFormula: formula,
        afterFormula,
        rationale: plan.rationale(label, fallback),
      },
    };
  } finally {
    if (ownInstance) hf.destroy();
    else scratch.use(undefined); // the caller's instance ends with every input as loaded
  }
}

// ---------------------------------------------------------------------------
// Patch_Verifier (Requirement 14)
// ---------------------------------------------------------------------------

function verifyError(patchId: string, code: PatchVerifyErrorCode, message: string, cell?: CellKey): PatchVerifyError {
  return { code, message, patchId, ...(cell === undefined ? {} : { cell }) };
}

function fromPreError(patchId: string, error: FuzzPreError): PatchVerifyError {
  return { ...error, patchId };
}

/** The model cell `patch` replaces, after checking that the patch fits the workbook. */
function patchTarget(model: WorkbookModel, patch: PatchProposal): { cell: WorkbookCell } | PatchVerifyError {
  const raw: unknown = patch;
  const patchId = isRecord(raw) && typeof raw.patchId === "string" ? raw.patchId : "(no id)";
  const invalid = (message: string, cell?: CellKey) => verifyError(patchId, "INVALID_PATCH", message, cell);
  if (!isRecord(raw) || !isRecord(raw.target)) return invalid(`Patch ${patchId} has no target cell.`);
  const { sheet, address } = raw.target;
  if (typeof sheet !== "string" || typeof address !== "string") return invalid(`Patch ${patchId} has no target cell.`);
  const key = operandKey(model, { kind: "cell", ref: { sheet, address, row: 0, col: 0 } }) ?? `${sheet}!${address}`;
  const cell = cellsByKey(model).get(key);
  if (cell?.formula === undefined || cell.readError !== undefined) {
    return invalid(`Patch ${patchId} targets ${key}, which holds no readable formula.`, key);
  }
  if (raw.beforeFormula !== cell.formula) {
    return invalid(
      `Patch ${patchId} expects ${key} to hold ${String(raw.beforeFormula)}, but it holds ${cell.formula}.`,
      key,
    );
  }
  const after = raw.afterFormula;
  if (typeof after !== "string" || after.trim() === "" || after.trimStart().startsWith("=")) {
    return invalid(`Patch ${patchId} needs an afterFormula without a leading "=".`, key);
  }
  if (cannotEvaluate(cell.formula)) {
    return invalid(`Patch ${patchId} targets ${key}, which is Unsupported and never evaluated.`, key);
  }
  if (cannotEvaluate(after)) {
    return invalid(`Patch ${patchId} uses a construct DreadSheet does not evaluate: ${after}.`, key);
  }
  return { cell };
}

function withFormula(model: WorkbookModel, target: WorkbookCell, formula: string): WorkbookModel {
  // A patched shared master or child becomes a single formula (Requirement 15.4).
  const patched: WorkbookCell = {
    ref: target.ref,
    cached: target.cached,
    formula,
    formulaKind: "single",
    ...(target.numFmt === undefined ? {} : { numFmt: target.numFmt }),
  };
  return {
    ...model,
    sheets: model.sheets.map((sheet) =>
      sheet.name !== target.ref.sheet
        ? sheet
        : { ...sheet, cells: sheet.cells.map((cell) => (cell === target ? patched : cell)) },
    ),
  };
}

/** Requirement 14.7: patched entries whose label differs from the original. */
function ledgerChanges(original: readonly CellTrustEntry[], patched: readonly CellTrustEntry[]): CellTrustEntry[] {
  const labels = new Map(original.map((entry) => [`${entry.ref.sheet}!${entry.ref.address}`, entry.label]));
  return patched.filter((entry) => labels.get(`${entry.ref.sheet}!${entry.ref.address}`) !== entry.label);
}

interface Change {
  readonly key: CellKey;
  readonly before: CellScalar;
  readonly after: CellScalar;
}

interface ComparedCell {
  readonly key: CellKey;
  readonly original: SimpleCellAddress;
  readonly patched: SimpleCellAddress;
}

function isRangeTarget(target: SimpleCellAddress | SimpleCellRange): target is SimpleCellRange {
  return "start" in target && "end" in target;
}

function targetId(target: SimpleCellAddress | SimpleCellRange): string {
  return isRangeTarget(target)
    ? `${target.start.sheet}:${target.start.row}:${target.start.col}:${target.end.row}:${target.end.col}`
    : `${target.sheet}:${target.row}:${target.col}`;
}

/**
 * HF addresses (`sheet:row:col`) of the patched cell and every cell that
 * depends on it, through ranges and defined names. Only these can differ
 * between the two workbooks: every other cell has the same formula and the
 * same inputs. `undefined` when HyperFormula cannot list dependents.
 */
function affectedAddresses(hf: HfInstance, target: SimpleCellAddress): Set<string> | undefined {
  const reached = new Set<string>([targetId(target)]);
  const seen = new Set<string>();
  const pending: (SimpleCellAddress | SimpleCellRange)[] = [target];
  try {
    for (let next = pending.pop(); next !== undefined; next = pending.pop()) {
      const id = targetId(next);
      if (seen.has(id)) continue;
      seen.add(id);
      for (const dependent of hf.getCellDependents(next)) {
        if (!isRangeTarget(dependent) && dependent.sheet >= 0) reached.add(targetId(dependent));
        pending.push(dependent);
      }
    }
  } catch {
    return undefined;
  }
  return reached;
}

/** Formula cells to compare: the patched cell and its dependents, or every formula cell as a fallback. */
function comparedCells(original: Rebuilt, patched: Rebuilt, target: WorkbookCell): ComparedCell[] {
  const start = hfAddress(original.hf, target);
  const affected = start === undefined ? undefined : affectedAddresses(original.hf, start);
  const compared: ComparedCell[] = [];
  for (const sheet of original.model.sheets) {
    for (const cell of sheet.cells) {
      if (cell.formula === undefined) continue;
      const a = hfAddress(original.hf, cell);
      const b = hfAddress(patched.hf, cell);
      if (a === undefined || b === undefined) continue;
      if (affected !== undefined && !affected.has(targetId(a))) continue;
      compared.push({ key: cellKey(cell), original: a, patched: b });
    }
  }
  return compared;
}

function describeChanges(changes: readonly Change[]): string {
  const named = changes
    .slice(0, 3)
    .map((change) => `${change.key} from ${formatScalar(change.before)} to ${formatScalar(change.after)}`);
  const extra = changes.length - named.length;
  return joinList(extra > 0 ? [...named, `${extra} more cells`] : named);
}

type PreservationOutcome = { readonly holds: true } | { readonly holds: false; readonly failure: FuzzFailureReport };

/** Values both workbooks hold now for `cells` that are not Scalar_Equal. */
function changedCells(original: Rebuilt, patched: Rebuilt, cells: readonly ComparedCell[]): Change[] {
  const changes: Change[] = [];
  for (const cell of cells) {
    const a = toScalar(original.hf.getCellValue(cell.original));
    const b = toScalar(patched.hf.getCellValue(cell.patched));
    if (!scalarEqual(a, b)) changes.push({ key: cell.key, before: a, after: b });
  }
  return changes;
}

/** Numeric loaded values of the job inputs, as the assignment of a failure found in the workbook as loaded. */
function loadedAssignment(original: Rebuilt, config: FuzzJobConfig): FuzzAssignment {
  const cells = cellsByKey(original.model);
  const assignment: Record<CellKey, number> = {};
  for (const input of config.inputs) {
    const key: CellKey = `${input.ref.sheet}!${input.ref.address}`;
    const cell = cells.get(key);
    const address = cell === undefined ? undefined : hfAddress(original.hf, cell);
    const value = address === undefined ? undefined : toScalar(original.hf.getCellValue(address));
    if (typeof value === "number") assignment[key] = value;
  }
  return assignment;
}

/**
 * Preservation_Property (Requirement 14.3, 14.6): on every generated
 * assignment where all rules pass on the original workbook, and in the
 * workbook as loaded when all rules pass there, every formula cell of the
 * patched workbook is Scalar_Equal to the original. Stops at the first
 * assignment with a changed value, without shrinking. Only the patched cell
 * and its dependents are compared; no other cell can change.
 */
function checkPreservation(
  original: Rebuilt,
  patched: Rebuilt,
  patch: PatchProposal,
  target: WorkbookCell,
  config: FuzzJobConfig,
): PreservationOutcome | PatchVerifyError {
  const before = assignmentChecker(original.model, original.hf, original.ledger, config);
  if (isFuzzPreError(before)) return fromPreError(patch.patchId, before);
  const after = assignmentChecker(patched.model, patched.hf, patched.ledger, config);
  if (isFuzzPreError(after)) return fromPreError(patch.patchId, after);
  const cells = comparedCells(original, patched, target);
  const changedReport = (assignment: FuzzAssignment, changes: readonly Change[], where: string, run: Pick<FuzzFailureReport, "seed" | "path" | "numRuns">): FuzzFailureReport => {
    const observed: Record<CellKey, CellScalar> = {};
    for (const change of changes) observed[change.key] = change.after;
    return {
      jobId: config.jobId,
      ruleId: patch.ruleId,
      ...run,
      numShrinks: 0,
      counterexample: assignment,
      observed,
      shrinkTrace: [{ depth: 0, assignment, failed: true }],
      precedents: [],
      errorMessage:
        `Patch ${patch.patchId} changes ${describeChanges(changes)} ` +
        `${where} where every checked rule passes on the original workbook.`,
    };
  };

  let found: Change[] = [];
  const property = fc.property(before.assignments, (assignment) => {
    before.write(assignment);
    after.write(assignment);
    if (!before.allRulesPass()) return true;
    const changes = changedCells(original, patched, cells);
    if (changes.length > 0) found = changes;
    return changes.length === 0;
  });
  try {
    const details = fc.check<[FuzzAssignment]>(property, {
      seed: before.seed,
      numRuns: before.numRuns,
      endOnFailure: true,
      plugins: [fc.interruptAfterTimeLimit(before.timeLimitMs)],
    });
    if (details.counterexample !== null) {
      if (found.length === 0) {
        const why = errorText(details.errorInstance);
        return verifyError(patch.patchId, "ENGINE_FAILED", `Checking preservation for patch ${patch.patchId} failed: ${why}`);
      }
      const [assignment] = details.counterexample;
      const run = { seed: details.seed, path: details.counterexamplePath, numRuns: details.numRuns };
      return { holds: false, failure: changedReport(assignment, found, "on an assignment", run) };
    }
    if (details.interrupted) {
      return verifyError(
        patch.patchId,
        "INTERRUPTED",
        interruptedMessage(before.timeLimitMs, "checking that your current results stay the same"),
      );
    }
  } finally {
    before.restore();
    after.restore();
  }

  // The workbook as loaded: both instances hold the loaded inputs again.
  if (!before.allRulesPass()) return { holds: true }; // the loaded state is itself a failure the patch must change
  const loadedChanges = changedCells(original, patched, cells);
  if (loadedChanges.length === 0) return { holds: true };
  const run = { seed: before.seed, path: "", numRuns: 0 };
  return { holds: false, failure: changedReport(loadedAssignment(original, config), loadedChanges, "in the workbook as loaded,", run) };
}

/** "2.5 s" or "500 ms": the time limit as the user reads it. */
function limitText(timeLimitMs: number): string {
  return timeLimitMs >= 1000 ? `${Number((timeLimitMs / 1000).toFixed(2))} s` : `${timeLimitMs} ms`;
}

/** Shown to the user as is, so it names no internal id; the error's `patchId` carries the patch. */
function interruptedMessage(timeLimitMs: number, stage: string): string {
  return (
    `Verification stopped at the ${limitText(timeLimitMs)} time limit while ${stage}, so the fix is not verified. ` +
    "Large workbooks can need more time than DreadSheet allows."
  );
}

function interrupted(patch: PatchProposal, config: FuzzJobConfig, stage: string): PatchVerifyError {
  return verifyError(patch.patchId, "INTERRUPTED", interruptedMessage(config.timeLimitMs, stage));
}

function runVerification(
  original: Rebuilt,
  patched: Rebuilt,
  patch: PatchProposal,
  target: WorkbookCell,
  config: FuzzJobConfig,
  now: Clock,
): VerificationReceipt | PatchVerifyError {
  // The same job on the original workbook recovers each shrunk counterexample and its Replay_Token.
  const baseline = runFuzzJob(original.model, original.hf, original.ledger, config, now);
  if (isFuzzPreError(baseline)) return fromPreError(patch.patchId, baseline);
  if (baseline.interrupted) return interrupted(patch, config, "re-running the audit on your original workbook");

  // As many fresh runs as the job itself (at least VERIFY_NUM_RUNS): a re-audit with the same
  // seed, inputs, and rules makes exactly these runs, so it cannot find a break this check missed.
  const freshRuns = Math.max(VERIFY_NUM_RUNS, config.numRuns);
  const changes = ledgerChanges(original.ledger, patched.ledger);
  const receipt = (passed: boolean, remainingFailure?: FuzzFailureReport): VerificationReceipt => ({
    patchId: patch.patchId,
    sourceSha256: original.model.sha256,
    seed: baseline.seed,
    numRuns: freshRuns,
    ruleIdsChecked: config.rules.map((rule) => rule.id),
    passed,
    ...(remainingFailure === undefined ? {} : { remainingFailure }),
    ledgerChanges: changes,
    engines: { ...ENGINE_VERSIONS },
    createdAt: now(),
  });

  // Fix_Property, part 1: every shrunk counterexample passes on the patched workbook.
  // A ReplayMiss means it passes: fast-check walks the path from the input domains alone,
  // and the token was produced from this same config just above, so it cannot be stale.
  for (const failure of baseline.failures) {
    const token = { seed: failure.seed, path: failure.path };
    const replayed = replayRule(patched.model, patched.hf, patched.ledger, config, failure.ruleId, token);
    if (isFuzzPreError(replayed)) return fromPreError(patch.patchId, replayed);
    if (!isReplayMiss(replayed)) return receipt(false, replayed);
  }

  // Fix_Property, part 2: fresh runs with the job seed for every rule.
  const fresh = runFuzzJob(patched.model, patched.hf, patched.ledger, { ...config, numRuns: freshRuns }, now);
  if (isFuzzPreError(fresh)) return fromPreError(patch.patchId, fresh);
  if (fresh.failures.length > 0) return receipt(false, fresh.failures[0]);
  if (fresh.interrupted) return interrupted(patch, config, "running new tests on the fixed workbook");

  // Preservation_Property: VERIFY_NUM_RUNS seeded assignments, then the workbook as loaded.
  const preservation = checkPreservation(original, patched, patch, target, { ...config, numRuns: VERIFY_NUM_RUNS });
  if ("code" in preservation) return preservation;
  return preservation.holds ? receipt(true) : receipt(false, preservation.failure);
}

/**
 * Proves `patch` against the rules of `config` (Requirement 14) and returns
 * a `VerificationReceipt`. `passed` comes only from the Fix_Property and the
 * Preservation_Property; nothing on the proposal is trusted. Returns a
 * `PatchVerifyError` instead of a receipt when the patch does not fit the
 * workbook, the config is rejected, or the time limit interrupts a run.
 *
 * Every rule in `config.rules` must pass on the patched workbook, so a
 * caller verifying one cell's patch passes the rules of that cell.
 * The WorkbookModel and the caller's HF_Instance are never touched.
 */
export async function verifyPatch(
  model: WorkbookModel,
  patch: PatchProposal,
  config: FuzzJobConfig,
  now: Clock,
): Promise<VerificationReceipt | PatchVerifyError> {
  const target = patchTarget(model, patch);
  if ("code" in target) return target;
  const patchedModel = withFormula(model, target.cell, patch.afterFormula);
  const built: Rebuilt[] = [];
  try {
    try {
      built.push(rebuild(model));
      built.push(rebuild(patchedModel));
    } catch (error) {
      return verifyError(patch.patchId, "ENGINE_FAILED", `The formula engine could not rebuild the workbook: ${errorText(error)}`);
    }
    const [original, patched] = built;
    if (!patched.hf.validateFormula(`=${engineFormula(patch.afterFormula)}`)) {
      const key = cellKey(target.cell);
      return verifyError(patch.patchId, "INVALID_PATCH", `The formula engine cannot parse the fixed formula ${patch.afterFormula} for ${key}.`, key);
    }
    return runVerification(original, patched, patch, target.cell, config, now);
  } finally {
    for (const { hf } of built) hf.destroy();
  }
}
