/**
 * EARS_Compiler (Requirements 7-10): EARS rule text -> `EarsRuleAst`, the
 * EARS_Printer, the Arbitrary_Builder, and the Rule_Translator_Port.
 *
 * Grammar. Keywords are case-insensitive and must end at a word boundary.
 * Whitespace between tokens is optional where punctuation separates them.
 *
 *   rule        := prefix "THE" operand "SHALL" assertion
 *   prefix      := ""                      ubiquitous
 *                | "WHEN" trigger          event
 *                | "WHILE" trigger         state
 *                | "IF" trigger "THEN"     unwanted
 *                | "WHERE" trigger         optional
 *   trigger     := conjunction ("OR" conjunction)*
 *   conjunction := comparison ("AND" comparison)*
 *   comparison  := operand op (number | operand)
 *   assertion   := "have" "no" "errors"                            No_Errors
 *                | "be" op number                                  Bound
 *                | "be" "non-decreasing" "in" operand              Monotonic
 *                | "equal" "the" "sum" "of" operand ("," operand)* Conservation
 *   operand     := defined-name | sheet "!" address | "'" sheet "'" "!" address
 *   op          := "=" | "<>" | "<" | "<=" | ">" | ">="
 *   number      := -?digits(.digits)?([eE][+-]?digits)?
 *
 * Operands resolve against the WorkbookModel case-insensitively and are
 * stored with the model's spelling; addresses are uppercase without `$`.
 * A cell operand must be a cell the model holds (a value or a formula).
 *
 * Pure: no I/O, no randomness outside fast-check arbitraries, no clock.
 */
import * as fc from "fast-check";
import type {
  CellKey,
  CellRef,
  CellTrustEntry,
  ComparisonOp,
  EarsOperand,
  EarsParseError,
  EarsPattern,
  EarsPredicate,
  EarsRuleAst,
  FuzzDomain,
  NamedRange,
  WorkbookModel,
} from "./contracts";

// ---------------------------------------------------------------------------
// Character classes
// ---------------------------------------------------------------------------

const ASCII_NAME_START = /[A-Za-z_\\]/;
const ASCII_NAME_CHAR = /[A-Za-z0-9_.\\]/;
const WHITESPACE = /\s/;

/** Excel names may contain non-ASCII letters; any non-space character from U+00C0 up is accepted. */
function isNonAsciiNameChar(ch: string): boolean {
  return ch >= "\u00C0" && !WHITESPACE.test(ch);
}

function isNameStart(ch: string | undefined): boolean {
  return ch !== undefined && ch !== "" && (ASCII_NAME_START.test(ch) || isNonAsciiNameChar(ch));
}

function isNameChar(ch: string | undefined): boolean {
  return ch !== undefined && ch !== "" && (ASCII_NAME_CHAR.test(ch) || isNonAsciiNameChar(ch));
}

/** A number literal ends at any character that cannot continue a word; a trailing `.` is its own token. */
function continuesNumber(ch: string | undefined): boolean {
  return ch !== "." && isNameChar(ch);
}

/** Longest operators first so `<=` is not read as `<`. */
const COMPARISON_OPS: readonly ComparisonOp[] = ["<>", "<=", ">=", "=", "<", ">"];
const NUMBER = /-?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?/y;
const ADDRESS = /\$?([A-Za-z]{1,3})\$?(\d+)/y;
/** A defined name's range text when it names exactly one cell, e.g. `Runway!$B$5` or `'Side Sheet'!$A$1`. */
const SINGLE_CELL_RANGE = /^(?:'((?:[^']|'')*)'|([^'!]+))!\$?([A-Za-z]{1,3})\$?(\d+)$/;

const OPERAND_EXPECTED = "a defined name or Sheet!A1 cell reference";
const OPERATOR_EXPECTED = "a comparison operator (=, <>, <, <=, >, >=)";

const TRIGGER_PREFIXES: readonly (readonly [keyword: string, pattern: EarsPattern])[] = [
  ["WHEN", "event"],
  ["WHILE", "state"],
  ["IF", "unwanted"],
  ["WHERE", "optional"],
];

// ---------------------------------------------------------------------------
// Operand formatting (shared by the printer and error messages)
// ---------------------------------------------------------------------------

function isPlainSheetName(sheet: string): boolean {
  if (!isNameStart(sheet[0])) return false;
  for (let i = 1; i < sheet.length; i++) if (!isNameChar(sheet[i])) return false;
  return true;
}

function formatSheet(sheet: string): string {
  return isPlainSheetName(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`;
}

function formatCell(sheet: string, address: string): string {
  return `${formatSheet(sheet)}!${address}`;
}

function formatNumber(value: number): string {
  if (!Number.isFinite(value)) throw new Error(`printRule: ${value} is not a finite number.`);
  return String(value === 0 ? 0 : value);
}

// ---------------------------------------------------------------------------
// Model index
// ---------------------------------------------------------------------------

interface ModelIndex {
  /** Lowercase sheet name -> model spelling. */
  readonly sheets: ReadonlyMap<string, string>;
  /** `${modelSheet}!${ADDRESS}` -> the model's CellRef. */
  readonly cells: ReadonlyMap<string, CellRef>;
  /** Lowercase defined name -> model NamedRange. */
  readonly names: ReadonlyMap<string, NamedRange>;
  readonly ledger: ReadonlyMap<CellKey, CellTrustEntry>;
}

/**
 * One index per model and ledger. Models and ledgers are never mutated, so
 * the index of a 350,000-cell workbook is built once, not once per rule text
 * (rule inference compiles hundreds of candidate texts).
 */
const INDEX_CACHE = new WeakMap<WorkbookModel, WeakMap<readonly CellTrustEntry[], ModelIndex>>();

function indexOf(model: WorkbookModel, ledger: readonly CellTrustEntry[]): ModelIndex {
  let byLedger = INDEX_CACHE.get(model);
  if (byLedger === undefined) {
    byLedger = new WeakMap();
    INDEX_CACHE.set(model, byLedger);
  }
  let index = byLedger.get(ledger);
  if (index === undefined) {
    index = buildIndex(model, ledger);
    byLedger.set(ledger, index);
  }
  return index;
}

function buildIndex(model: WorkbookModel, ledger: readonly CellTrustEntry[]): ModelIndex {
  const sheets = new Map<string, string>();
  const cells = new Map<string, CellRef>();
  for (const sheet of model.sheets) {
    const lower = sheet.name.toLowerCase();
    if (!sheets.has(lower)) sheets.set(lower, sheet.name);
    for (const cell of sheet.cells) cells.set(`${cell.ref.sheet}!${cell.ref.address}`, cell.ref);
  }
  const names = new Map<string, NamedRange>();
  for (const named of model.namedRanges) {
    const lower = named.name.toLowerCase();
    if (!names.has(lower)) names.set(lower, named);
  }
  const byKey = new Map<CellKey, CellTrustEntry>();
  for (const entry of ledger) byKey.set(`${entry.ref.sheet}!${entry.ref.address}`, entry);
  return { sheets, cells, names, ledger: byKey };
}

// ---------------------------------------------------------------------------
// Parser
// ---------------------------------------------------------------------------

class EarsSyntaxError extends Error {
  constructor(
    readonly offset: number,
    message: string,
  ) {
    super(message);
  }
}

interface ParsedRule {
  readonly pattern: EarsPattern;
  readonly trigger?: EarsPredicate;
  readonly subject: EarsOperand;
  readonly assertion: EarsPredicate;
}

/** Recursive-descent parser over one rule text. Throws `EarsSyntaxError`. */
class RuleParser {
  private pos = 0;

  constructor(
    private readonly text: string,
    private readonly index: ModelIndex,
  ) {}

  parse(): ParsedRule {
    const prefix = this.parsePrefix();
    this.skipSpace();
    const subjectAt = this.pos;
    const subject = this.parseOperand();
    this.checkFuzzable(subject, subjectAt);
    this.expectKeyword("SHALL");
    const assertion = this.parseAssertion(subject);
    this.skipSpace();
    if (this.pos < this.text.length) {
      this.fail(assertion.kind === "conservation_sum" ? '"," or end of rule' : "end of rule");
    }
    return prefix.trigger === undefined
      ? { pattern: prefix.pattern, subject, assertion }
      : { pattern: prefix.pattern, trigger: prefix.trigger, subject, assertion };
  }

  private parsePrefix(): { readonly pattern: EarsPattern; readonly trigger?: EarsPredicate } {
    for (const [keyword, pattern] of TRIGGER_PREFIXES) {
      if (!this.acceptKeyword(keyword)) continue;
      const trigger = this.parseTrigger();
      const next = pattern === "unwanted" ? "THEN" : "THE";
      if (!this.acceptKeyword(next)) this.fail(`"AND", "OR", or "${next}"`);
      if (pattern === "unwanted") this.expectKeyword("THE");
      return { pattern, trigger };
    }
    if (!this.acceptKeyword("THE")) this.fail('"THE", "WHEN", "WHILE", "IF", or "WHERE"');
    return { pattern: "ubiquitous" };
  }

  /** OR of ANDs, flattened; a single clause is returned unwrapped. */
  private parseTrigger(): EarsPredicate {
    const disjuncts: EarsPredicate[] = [];
    let conjuncts: EarsPredicate[] = [this.parseComparison()];
    for (;;) {
      if (this.acceptKeyword("AND")) {
        conjuncts.push(this.parseComparison());
      } else if (this.acceptKeyword("OR")) {
        disjuncts.push(conjunction(conjuncts));
        conjuncts = [this.parseComparison()];
      } else {
        break;
      }
    }
    disjuncts.push(conjunction(conjuncts));
    return disjuncts.length === 1 ? disjuncts[0] : { kind: "or", clauses: disjuncts };
  }

  private parseComparison(): EarsPredicate {
    const left = this.parseOperand();
    const op = this.parseOperator(OPERATOR_EXPECTED);
    const right = this.parseValue();
    return { kind: "compare", op, left, right };
  }

  private parseAssertion(subject: EarsOperand): EarsPredicate {
    if (this.acceptKeyword("have")) {
      this.expectKeyword("no");
      this.expectKeyword("errors");
      return { kind: "not", clause: { kind: "isError", operand: subject } };
    }
    if (this.acceptKeyword("be")) {
      if (this.acceptKeyword("non-decreasing")) {
        this.expectKeyword("in");
        return { kind: "monotonic", subject, input: this.parseOperand() };
      }
      const op = this.parseOperator(`${OPERATOR_EXPECTED} or "non-decreasing"`);
      const value = this.parseNumber("a number");
      return { kind: "compare", op, left: subject, right: { kind: "number", value } };
    }
    if (this.acceptKeyword("equal")) {
      this.expectKeyword("the");
      this.expectKeyword("sum");
      this.expectKeyword("of");
      const operands = [this.parseOperand()];
      while (this.acceptComma()) operands.push(this.parseOperand());
      return { kind: "conservation_sum", subject, operands };
    }
    return this.fail('"have", "be", or "equal"');
  }

  /** Right side of a trigger comparison: an operand or a number literal. */
  private parseValue(): EarsOperand {
    this.skipSpace();
    const ch = this.text[this.pos];
    if (ch === "'" || isNameStart(ch)) return this.parseOperand();
    NUMBER.lastIndex = this.pos;
    if (NUMBER.test(this.text)) return { kind: "number", value: this.parseNumber("a number") };
    return this.fail("a number, defined name, or Sheet!A1 cell reference");
  }

  private parseOperand(): EarsOperand {
    this.skipSpace();
    const start = this.pos;
    const ch = this.text[start];
    if (ch === "'") return this.finishCellRef(this.readQuotedSheet(), start);
    if (!isNameStart(ch)) return this.fail(OPERAND_EXPECTED);
    let end = start + 1;
    while (isNameChar(this.text[end])) end++;
    const word = this.text.slice(start, end);
    this.pos = end;
    if (this.text[end] === "!") return this.finishCellRef(word, start);
    const named = this.index.names.get(word.toLowerCase());
    if (named === undefined) {
      throw new EarsSyntaxError(start, `Unknown defined name "${word}": the workbook defines no such name.`);
    }
    return { kind: "name", name: named.name };
  }

  /** Reads `'...'` (with `''` escapes) at the cursor and returns the unescaped sheet name. */
  private readQuotedSheet(): string {
    let name = "";
    let i = this.pos + 1;
    while (i < this.text.length) {
      if (this.text[i] === "'") {
        if (this.text[i + 1] === "'") {
          name += "'";
          i += 2;
          continue;
        }
        this.pos = i + 1;
        return name;
      }
      name += this.text[i];
      i++;
    }
    return this.fail(`"'" to close the sheet name`, this.text.length);
  }

  private finishCellRef(sheetText: string, start: number): EarsOperand {
    if (this.text[this.pos] !== "!") return this.fail('"!" after the sheet name');
    this.pos++;
    ADDRESS.lastIndex = this.pos;
    const match = ADDRESS.exec(this.text);
    if (match === null || isNameChar(this.text[this.pos + match[0].length])) {
      return this.fail('a cell address such as A1 after "!"');
    }
    this.pos += match[0].length;
    const address = `${match[1].toUpperCase()}${Number(match[2])}`;

    const sheet = this.index.sheets.get(sheetText.toLowerCase());
    if (sheet === undefined) {
      throw new EarsSyntaxError(start, `Unknown sheet "${sheetText}": the workbook has no sheet with that name.`);
    }
    const ref = this.index.cells.get(`${sheet}!${address}`);
    if (ref === undefined) {
      throw new EarsSyntaxError(
        start,
        `Unknown cell ${formatCell(sheet, address)}: the workbook has no value or formula in that cell.`,
      );
    }
    return { kind: "cell", ref: { sheet: ref.sheet, address: ref.address, row: ref.row, col: ref.col } };
  }

  private parseOperator(expected: string): ComparisonOp {
    this.skipSpace();
    for (const op of COMPARISON_OPS) {
      if (this.text.startsWith(op, this.pos)) {
        this.pos += op.length;
        return op;
      }
    }
    return this.fail(expected);
  }

  private parseNumber(expected: string): number {
    this.skipSpace();
    const start = this.pos;
    NUMBER.lastIndex = start;
    const match = NUMBER.exec(this.text);
    if (match === null || continuesNumber(this.text[start + match[0].length])) return this.fail(expected);
    const value = Number(match[0]);
    if (!Number.isFinite(value)) return this.fail("a finite number");
    this.pos = start + match[0].length;
    return value === 0 ? 0 : value;
  }

  /** Requirement 7.7: an `Unsupported` subject cannot be fuzzed. */
  private checkFuzzable(subject: EarsOperand, at: number): void {
    let key: CellKey | undefined;
    let label: string;
    if (subject.kind === "cell") {
      key = `${subject.ref.sheet}!${subject.ref.address}`;
      label = formatCell(subject.ref.sheet, subject.ref.address);
    } else if (subject.kind === "name") {
      key = this.namedCell(subject.name);
      label = key === undefined ? subject.name : `${subject.name} (${key})`;
    } else {
      return;
    }
    const entry = key === undefined ? undefined : this.index.ledger.get(key);
    // A subject that is Unsupported only because it reads such a cell compiles; the audit then names that
    // cell as the reason it cannot run (Requirement 11.8 in the fuzz engine).
    if (entry?.label !== "Unsupported" || entry.dependsOnUnsupported !== undefined) return;
    throw new EarsSyntaxError(
      at,
      `The output ${label} cannot be tested because DreadSheet does not evaluate it (Unsupported).`,
    );
  }

  /** CellKey of a defined name that refers to one cell of the model, else `undefined`. */
  private namedCell(name: string): CellKey | undefined {
    const range = this.index.names.get(name.toLowerCase())?.range;
    const match = range === undefined ? null : SINGLE_CELL_RANGE.exec(range);
    if (match === null) return undefined;
    const sheetText = match[1] !== undefined ? match[1].replace(/''/g, "'") : match[2];
    const sheet = this.index.sheets.get(sheetText.toLowerCase());
    if (sheet === undefined) return undefined;
    return `${sheet}!${match[3].toUpperCase()}${Number(match[4])}`;
  }

  private skipSpace(): void {
    while (this.pos < this.text.length && WHITESPACE.test(this.text[this.pos])) this.pos++;
  }

  /** Consumes `word` (case-insensitive, whole word) at the next token, if present. */
  private acceptKeyword(word: string): boolean {
    this.skipSpace();
    const candidate = this.text.slice(this.pos, this.pos + word.length);
    if (candidate.toLowerCase() !== word.toLowerCase()) return false;
    if (isNameChar(this.text[this.pos + word.length])) return false;
    this.pos += word.length;
    return true;
  }

  private expectKeyword(word: string): void {
    if (!this.acceptKeyword(word)) this.fail(`"${word}"`);
  }

  private acceptComma(): boolean {
    this.skipSpace();
    if (this.text[this.pos] !== ",") return false;
    this.pos++;
    return true;
  }

  private fail(expected: string, at: number = this.pos): never {
    throw new EarsSyntaxError(at, `Expected ${expected}, found ${this.describeAt(at)}.`);
  }

  /** The token starting at `at`, quoted, for error messages. */
  private describeAt(at: number): string {
    if (at >= this.text.length) return "end of rule";
    let end = at;
    while (end < this.text.length && (isNameChar(this.text[end]) || "$-!".includes(this.text[end]))) end++;
    if (end === at) while (end < this.text.length && "<>=".includes(this.text[end])) end++;
    if (end === at) end = at + 1;
    return JSON.stringify(this.text.slice(at, end));
  }
}

function conjunction(clauses: readonly EarsPredicate[]): EarsPredicate {
  return clauses.length === 1 ? clauses[0] : { kind: "and", clauses };
}

export type CompileResult =
  | { readonly asts: readonly EarsRuleAst[] }
  | { readonly error: EarsParseError };

/**
 * Compiles rule texts in input order with ids `R1`, `R2`, ... (Requirement 7).
 * Returns the first `EarsParseError` encountered; its `source` is the failing
 * text. Identical texts and model always produce deep-equal results.
 */
export function compileRules(
  texts: readonly string[],
  model: WorkbookModel,
  ledger: readonly CellTrustEntry[],
): CompileResult {
  const index = indexOf(model, ledger);
  const asts: EarsRuleAst[] = [];
  for (const [position, source] of texts.entries()) {
    if (typeof source !== "string") {
      return { error: { source: String(source), offset: 0, message: "Expected rule text, found a non-string value." } };
    }
    try {
      const parsed = new RuleParser(source, index).parse();
      asts.push({ id: `R${position + 1}`, source, ...parsed });
    } catch (error) {
      if (error instanceof EarsSyntaxError) {
        return { error: { source, offset: error.offset, message: error.message } };
      }
      throw error;
    }
  }
  return { asts };
}

// ---------------------------------------------------------------------------
// EARS_Printer
// ---------------------------------------------------------------------------

function printOperand(operand: EarsOperand): string {
  switch (operand.kind) {
    case "name":
      return operand.name;
    case "cell":
      return formatCell(operand.ref.sheet, operand.ref.address);
    case "number":
      return formatNumber(operand.value);
    case "string":
    case "boolean":
      throw new Error(`printRule: ${operand.kind} operands have no EARS form.`);
  }
}

function printComparison(predicate: EarsPredicate): string {
  if (predicate.kind !== "compare") throw new Error(`printRule: a "${predicate.kind}" trigger clause has no EARS form.`);
  return `${printOperand(predicate.left)} ${predicate.op} ${printOperand(predicate.right)}`;
}

function printConjunction(predicate: EarsPredicate): string {
  return predicate.kind === "and" ? predicate.clauses.map(printComparison).join(" AND ") : printComparison(predicate);
}

function printTrigger(predicate: EarsPredicate): string {
  return predicate.kind === "or" ? predicate.clauses.map(printConjunction).join(" OR ") : printConjunction(predicate);
}

function printAssertion(ast: EarsRuleAst): string {
  const assertion = ast.assertion;
  switch (assertion.kind) {
    case "not":
      if (assertion.clause.kind === "isError") return "have no errors";
      break;
    case "compare":
      if (assertion.right.kind === "number") return `be ${assertion.op} ${formatNumber(assertion.right.value)}`;
      break;
    case "monotonic":
      return `be non-decreasing in ${printOperand(assertion.input)}`;
    case "conservation_sum":
      if (assertion.operands.length > 0) return `equal the sum of ${assertion.operands.map(printOperand).join(", ")}`;
      break;
    default:
      break;
  }
  throw new Error(`printRule: rule ${ast.id} has a "${assertion.kind}" assertion with no EARS form.`);
}

/**
 * EARS_Printer (Requirement 8): canonical text for an AST produced by
 * `compileRules`. Keywords print uppercase, assertion phrases lowercase,
 * single spaces, `, ` between summed operands, sheet names quoted only when
 * needed. Compiling the output yields the same AST apart from `source`.
 *
 * Throws for AST shapes `compileRules` never produces.
 */
export function printRule(ast: EarsRuleAst): string {
  const body = `THE ${printOperand(ast.subject)} SHALL ${printAssertion(ast)}`;
  if (ast.pattern === "ubiquitous") {
    if (ast.trigger !== undefined) throw new Error(`printRule: ubiquitous rule ${ast.id} has a trigger.`);
    return body;
  }
  if (ast.trigger === undefined) throw new Error(`printRule: ${ast.pattern} rule ${ast.id} has no trigger.`);
  const trigger = printTrigger(ast.trigger);
  switch (ast.pattern) {
    case "event":
      return `WHEN ${trigger} ${body}`;
    case "state":
      return `WHILE ${trigger} ${body}`;
    case "unwanted":
      return `IF ${trigger} THEN ${body}`;
    case "optional":
      return `WHERE ${trigger} ${body}`;
  }
}

// ---------------------------------------------------------------------------
// Arbitrary_Builder
// ---------------------------------------------------------------------------

export type DomainField = "kind" | "min" | "max" | "minCents" | "maxCents";

export interface DomainError {
  readonly code: "INVALID_DOMAIN";
  /** The `FuzzDomain` field at fault. */
  readonly field: DomainField;
  readonly message: string;
}

export function isDomainError(value: fc.Arbitrary<number> | DomainError): value is DomainError {
  return "code" in value && value.code === "INVALID_DOMAIN";
}

/**
 * fast-check's default bias does not always reach `min`, `max`, and `0`
 * within 1,000 runs (seed 4242 misses both bounds of `double [-1e6, 1e6]`),
 * so 1 in 5 values comes from those boundary constants (Requirement 10.5).
 */
const BOUNDARY_WEIGHT = 1;
const INTERIOR_WEIGHT = 4;

function positiveZero(value: number): number {
  return value === 0 ? 0 : value;
}

/** Shrink_Target: `0` when the domain contains it, else the bound closest to `0`. */
function shrinkTarget(min: number, max: number): number {
  if (min <= 0 && max >= 0) return 0;
  return min > 0 ? min : max;
}

/**
 * Mixes `min`, `max`, and `0` (as the Shrink_Target when in range) into
 * `interior`. The Shrink_Target comes first because `fc.constantFrom`
 * shrinks toward its first value, so every shrink step on either branch
 * moves toward the Shrink_Target.
 */
function withBoundaries(interior: fc.Arbitrary<number>, min: number, max: number): fc.Arbitrary<number> {
  const candidates = [shrinkTarget(min, max), min, max].map(positiveZero);
  const constants = candidates.filter((value, i) => candidates.indexOf(value) === i);
  return fc.oneof(
    { arbitrary: fc.constantFrom(...constants), weight: BOUNDARY_WEIGHT },
    { arbitrary: interior, weight: INTERIOR_WEIGHT },
  );
}

function invalid(field: DomainField, message: string): DomainError {
  return { code: "INVALID_DOMAIN", field, message };
}

function describeValue(value: unknown): string {
  if (typeof value === "number") return String(value);
  if (typeof value === "string") return JSON.stringify(value);
  return value === null ? "null" : typeof value;
}

function checkBound(field: DomainField, value: unknown, integer: boolean): DomainError | undefined {
  if (typeof value !== "number" || !Number.isFinite(value)) {
    return invalid(field, `Domain field "${field}" must be a finite number, got ${describeValue(value)}.`);
  }
  if (integer && !Number.isInteger(value)) {
    return invalid(field, `Domain field "${field}" must be an integer, got ${value}.`);
  }
  if (integer && !Number.isSafeInteger(value)) {
    return invalid(field, `Domain field "${field}" must be a safe integer (magnitude at most 2^53 - 1), got ${value}.`);
  }
  return undefined;
}

function checkRange(
  minField: DomainField,
  min: unknown,
  maxField: DomainField,
  max: unknown,
  integer: boolean,
): DomainError | undefined {
  const error = checkBound(minField, min, integer) ?? checkBound(maxField, max, integer);
  if (error !== undefined) return error;
  if (typeof min === "number" && typeof max === "number" && min > max) {
    return invalid(minField, `Domain field "${minField}" (${min}) must be less than or equal to "${maxField}" (${max}).`);
  }
  return undefined;
}

/**
 * Arbitrary_Builder (Requirement 10). `cents` draws integers and divides by
 * 100; `integer` draws integers; `double` and `rate` draw finite doubles.
 * Every value lies in the domain bounds, `-0` becomes `0`, and `min`, `max`,
 * and `0` (when in range) are always reachable. Invalid domains return a
 * `DomainError` naming the field; this function never throws.
 */
export function buildArbitrary(domain: FuzzDomain): fc.Arbitrary<number> | DomainError {
  // Domains arrive from the UI through the worker, so check the shape at runtime too.
  const raw: unknown = domain;
  if (typeof raw !== "object" || raw === null) {
    return invalid("kind", `Domain field "kind" is missing because the domain is ${describeValue(raw)}.`);
  }
  const kind: unknown = domain.kind;
  switch (domain.kind) {
    case "cents": {
      const error = checkRange("minCents", domain.minCents, "maxCents", domain.maxCents, true);
      if (error !== undefined) return error;
      const { minCents, maxCents } = domain;
      return withBoundaries(fc.integer({ min: minCents, max: maxCents }), minCents, maxCents).map((cents) =>
        positiveZero(cents / 100),
      );
    }
    case "integer": {
      const error = checkRange("min", domain.min, "max", domain.max, true);
      if (error !== undefined) return error;
      return withBoundaries(fc.integer({ min: domain.min, max: domain.max }), domain.min, domain.max).map(positiveZero);
    }
    case "double":
    case "rate": {
      const error = checkRange("min", domain.min, "max", domain.max, false);
      if (error !== undefined) return error;
      // fc.double orders -0 below 0 and throws for { min: 0, max: -0 }, a domain that is valid
      // because 0 <= -0. Every generated -0 becomes 0 anyway, so +0 bounds allow the same values.
      const min = positiveZero(domain.min);
      const max = positiveZero(domain.max);
      const interior = fc.double({ min, max, noNaN: true, noDefaultInfinity: true });
      return withBoundaries(interior, min, max).map(positiveZero);
    }
    default:
      return invalid("kind", `Domain field "kind" must be cents, integer, double, or rate, got ${describeValue(kind)}.`);
  }
}

// ---------------------------------------------------------------------------
// Rule_Translator_Port
// ---------------------------------------------------------------------------

/** Turns free-form analyst text into EARS rule texts (Requirement 9). Implementations must stay on the device. */
export interface RuleTranslatorPort {
  translate(analystText: string, model: WorkbookModel): readonly string[];
}

/**
 * Fixed rule sets per Fixture_Set file name, in canonical EARS_Printer form.
 * Kept in the core because core modules cannot import from `tools/`.
 *
 * - saas-runway: RunwayMonths = Cash/MonthlyBurn fails No_Errors when
 *   Revenue = OpEx and the `>= 0` Bound when Revenue > OpEx.
 * - unit-margin: MarginPerNetUnit fails No_Errors when Returns = UnitsSold.
 * - loan-irr: Payment (PMT) fails No_Errors when TermMonths = 0.
 * - kiro-demo-excelsheet: presentation version of the loan/IRR fixture;
 *   the production worker infers its PMT and IRR safety rules from the model.
 * - ugly-edge-cases: Conservation and Monotonic rules that hold, because
 *   Edge!D1 is SUM(B3:B6).
 */
export const FIXTURE_RULE_SETS: ReadonlyMap<string, readonly string[]> = new Map<string, readonly string[]>([
  [
    "saas-runway.xlsx",
    Object.freeze(["THE RunwayMonths SHALL have no errors", "THE RunwayMonths SHALL be >= 0"]),
  ],
  ["unit-margin.xlsx", Object.freeze(["THE MarginPerNetUnit SHALL have no errors"])],
  ["loan-irr.xlsx", Object.freeze(["THE Payment SHALL have no errors"])],
  ["kiro-demo-excelsheet.xlsx", Object.freeze(["THE Payment SHALL have no errors"])],
  [
    "ugly-edge-cases.xlsx",
    Object.freeze([
      "THE Edge!D1 SHALL equal the sum of Edge!B3, Edge!B4, Edge!B5, Edge!B6",
      "THE Edge!D1 SHALL be non-decreasing in Edge!B3",
    ]),
  ],
]);

/**
 * Stub_Translator: deterministic, offline, no network requests.
 * - A Fixture_Set file name (trimmed, any case) returns that fixture's rule set.
 * - Any other text is returned unchanged as one rule, so EARS text passes
 *   through and anything else gets a precise `EarsParseError` from `compileRules`.
 */
export const stubTranslator: RuleTranslatorPort = Object.freeze({
  translate(analystText: string): readonly string[] {
    const fixture = FIXTURE_RULE_SETS.get(analystText.trim().toLowerCase());
    return fixture === undefined ? [analystText] : [...fixture];
  },
});

/** Translates analyst text with `translator`, or with the Stub_Translator when none is injected (Requirement 9.2). */
export function translateRules(
  analystText: string,
  model: WorkbookModel,
  translator: RuleTranslatorPort = stubTranslator,
): readonly string[] {
  return translator.translate(analystText, model);
}
