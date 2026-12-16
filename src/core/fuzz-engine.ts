/**
 * Fuzz_Engine (Requirements 11 and 12): runs fast-check against the reused
 * HF_Instance, one `fc.check` per rule, and turns each failure into a
 * `FuzzFailureReport` with its Shrink_Spine, precedent chain, and Replay_Token.
 *
 * Per run, the assignment is written in one `hf.batch()` and every value is
 * read after the batch has returned. After the job, every input cell gets its
 * pre-job content back in one batch, so the HF_Instance ends where it started.
 * The WorkbookModel is never mutated.
 *
 * Rule semantics:
 * - A trigger that does not hold makes the run pass without checking the assertion.
 * - Comparisons: numbers (an empty value counts as 0) use Numeric_Tolerance,
 *   so `=` means "within tolerance", `<`/`>` need a difference beyond it, and
 *   `<=`/`>=` accept either. Any comparison with an error is false. Other
 *   kinds compare with Scalar_Equality for `=`/`<>`; ordering is false.
 * - `conservation_sum` needs the subject and every operand to be numbers.
 * - `monotonic` draws a second value for the varied input from its domain,
 *   evaluates the lower value first, and passes when the subject at the higher
 *   value is `>=` the first (within tolerance). Equal draws pass. The trigger
 *   must hold under both assignments. `counterexample` is the lower assignment.
 *
 * Randomness comes only from the seeded arbitraries. The core reads no clock
 * here; fast-check's time-limit plugin does, and it only decides interruption.
 */
import * as fc from "fast-check";
import type { RawCellContent, SimpleCellAddress, SimpleCellRange } from "hyperformula";
import { type CellIndex, cellIndexOf } from "./cell-index";
import type { Clock } from "./clock";
import {
  type CellError,
  type CellKey,
  type CellScalar,
  type CellTrustEntry,
  type ComparisonOp,
  DEMO_SEED,
  type EarsOperand,
  type EarsPredicate,
  type EarsRuleAst,
  type FuzzAssignment,
  type FuzzFailureReport,
  type FuzzInput,
  type FuzzJobConfig,
  type FuzzJobSummary,
  type MonotonicPair,
  type ShrinkStep,
  type WorkbookCell,
  type WorkbookModel,
} from "./contracts";
import { buildArbitrary, isDomainError, printRule } from "./ears-compiler";
import { type HfInstance, toScalar } from "./hf-parity";
import { timeLimitPlugins } from "./run-budget";
import { scalarEqual, withinTolerance } from "./scalar";
import { foldDepthFirst, type Memo } from "./workbook-walk";

/** `timeLimitMs` for fuzz runs started from the browser UI (Requirement 11.12). */
export const INTERACTIVE_TIME_LIMIT_MS = 2500;

/**
 * `timeLimitMs` for Deterministic_Mode: `npm run test:props` and `--mode stub` (Requirement 11.13). Under the
 * run-count budget (`run-budget.ts`, selected for every test run) it is carried in the config but bounds nothing:
 * the run count does, so a busy machine cannot change a result.
 */
export const DETERMINISTIC_TIME_LIMIT_MS = 10_000;

// ---------------------------------------------------------------------------
// Public result shapes (internal to the core, not boundary contracts)
// ---------------------------------------------------------------------------

export type FuzzPreErrorCode =
  | "INVALID_CONFIG"
  | "INPUT_NOT_FOUND"
  | "INPUT_IS_FORMULA"
  | "INPUT_UNREADABLE"
  | "INVALID_DOMAIN"
  | "INVALID_RULE"
  | "UNSUPPORTED_PRECEDENT"
  | "RULE_NOT_FOUND";

/** A job rejected before any run started. `message` names the cell and, for rule problems, the rule. */
export interface FuzzPreError {
  readonly code: FuzzPreErrorCode;
  readonly message: string;
  readonly ruleId?: string;
  readonly cell?: CellKey;
}

export function isFuzzPreError(value: object): value is FuzzPreError {
  return "code" in value;
}

/** Replay_Token: `runDetails.seed` and `runDetails.counterexamplePath` of a failure. */
export interface ReplayToken {
  readonly seed: number;
  readonly path: string;
}

/** fast-check `counterexamplePath`: colon-separated non-negative run and shrink indexes. */
const REPLAY_PATH = /^\d+(?::\d+)*$/;

/** The replayed path did not fail, e.g. because the workbook or config changed. */
export interface ReplayMiss {
  readonly reproduced: false;
  readonly ruleId: string;
  readonly message: string;
}

export function isReplayMiss(value: object): value is ReplayMiss {
  return "reproduced" in value && value.reproduced === false;
}

// ---------------------------------------------------------------------------
// Workbook index: cell lookup and direct precedents
// ---------------------------------------------------------------------------

/** A resolved cell: model key, HF address, and its id in the model's cell index. */
interface CellAt {
  readonly key: CellKey;
  readonly address: SimpleCellAddress;
  /** -1 for a cell the model stores nothing in. */
  readonly id: number;
}

const A1_ADDRESS = /^\$?([A-Za-z]{1,3})\$?(\d+)$/;

function columnIndex(letters: string): number {
  let index = 0;
  for (const ch of letters.toUpperCase()) index = index * 26 + (ch.charCodeAt(0) - 64);
  return index - 1;
}

function columnLetters(index: number): string {
  let letters = "";
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) {
    letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
  }
  return letters;
}

function isRange(target: SimpleCellAddress | SimpleCellRange): target is SimpleCellRange {
  return "start" in target && "end" in target;
}

const NO_CELLS: readonly number[] = Object.freeze([]);

class WorkbookIndex {
  /** The model's cells by id, shared with every other index of the same model. */
  readonly cells: CellIndex;
  private readonly sheetByLowerName = new Map<string, string>();
  private readonly sheetIdByName = new Map<string, number>();
  private readonly sheetById = new Map<number, { readonly name: string; readonly position: number }>();
  private readonly rangeByLowerName = new Map<string, string>();
  /** Ids of the cells labeled Unsupported. */
  private readonly unsupported = new Set<number>();
  /** Unsupported cells that are never evaluated themselves (not only fed by one). */
  private readonly unsupportedRoots = new Set<number>();
  /** Formula cells only: a value cell reads nothing, and a large workbook is mostly value cells. */
  private readonly directCache = new Map<number, readonly number[]>();

  constructor(
    model: WorkbookModel,
    private readonly hf: HfInstance,
    ledger: readonly CellTrustEntry[],
  ) {
    this.cells = cellIndexOf(model);
    model.sheets.forEach((sheet, position) => {
      const id = hf.getSheetId(sheet.name);
      if (id === undefined) return;
      const lower = sheet.name.toLowerCase();
      if (!this.sheetByLowerName.has(lower)) this.sheetByLowerName.set(lower, sheet.name);
      this.sheetIdByName.set(sheet.name, id);
      this.sheetById.set(id, { name: sheet.name, position });
    });
    for (const named of model.namedRanges) {
      const lower = named.name.toLowerCase();
      if (!this.rangeByLowerName.has(lower)) this.rangeByLowerName.set(lower, named.range);
    }
    for (const entry of ledger) {
      if (entry.label !== "Unsupported") continue;
      const id = this.cells.idOf(`${entry.ref.sheet}!${entry.ref.address}`);
      if (id < 0) continue;
      this.unsupported.add(id);
      if (entry.dependsOnUnsupported === undefined) this.unsupportedRoots.add(id);
    }
  }

  /** The model cell stored at `at`, or `undefined` for an empty cell. */
  cell(at: CellAt): WorkbookCell | undefined {
    return at.id < 0 ? undefined : this.cells.cellOf(at.id);
  }

  isUnsupportedRoot(id: number): boolean {
    return this.unsupportedRoots.has(id);
  }

  /** Unsupported cells among `start` and everything it reads, in workbook order. */
  unsupportedAmong(start: CellAt): number[] {
    if (this.unsupported.size === 0) return [];
    return precedentIds(this, start.id)
      .filter((id) => this.unsupported.has(id))
      .sort((a, b) => this.cells.compare(a, b));
  }

  /** Resolves `sheet` (any case) and an A1 address (any case, `$` allowed) to a cell of a model sheet. */
  at(sheet: unknown, address: unknown): CellAt | undefined {
    if (typeof sheet !== "string" || typeof address !== "string") return undefined;
    const name = this.sheetByLowerName.get(sheet.toLowerCase());
    const match = A1_ADDRESS.exec(address);
    if (name === undefined || match === null) return undefined;
    return this.make(name, Number(match[2]) - 1, columnIndex(match[1]));
  }

  /** A defined name that refers to one cell resolves to it; `"range"` for anything else it names. */
  named(name: string): CellAt | "range" | undefined {
    const range = this.rangeByLowerName.get(name.toLowerCase());
    if (range === undefined) return undefined;
    const address = this.parseAddress(range, 0);
    return address === undefined ? "range" : (this.fromHf(address) ?? "range");
  }

  /**
   * Model cells the formula in `cell` reads directly, in workbook order.
   * HyperFormula reports precedents reached through a named expression with
   * `sheet: -1`, so names are resolved through `WorkbookModel.namedRanges`.
   * Cells loaded as values (including Unsupported cells) have none.
   */
  direct(id: number): readonly number[] {
    const cached = this.directCache.get(id);
    if (cached !== undefined) return cached;
    const address = this.address(id);
    if (address === undefined || !this.hf.doesCellHaveFormula(address)) return NO_CELLS;
    const targets = this.hf.getCellPrecedents(address).filter((t) => (isRange(t) ? t.start : t).sheet >= 0);
    targets.push(...this.namedTargets(address));
    const found = new Set<number>();
    for (const target of targets) for (const at of this.cellsIn(target)) if (at !== id) found.add(at);
    const result = [...found].sort((a, b) => this.cells.compare(a, b));
    this.directCache.set(id, result);
    return result;
  }

  /** The stored cell `id` as the engine addresses it. */
  atId(id: number): CellAt {
    const { ref } = this.cells.cellOf(id);
    return { key: this.cells.keyOf(id), address: { sheet: this.sheetIdByName.get(ref.sheet) ?? -1, row: ref.row - 1, col: ref.col - 1 }, id };
  }

  private address(id: number): SimpleCellAddress | undefined {
    const { ref } = this.cells.cellOf(id);
    const sheet = this.sheetIdByName.get(ref.sheet);
    return sheet === undefined ? undefined : { sheet, row: ref.row - 1, col: ref.col - 1 };
  }

  private namedTargets(address: SimpleCellAddress): (SimpleCellAddress | SimpleCellRange)[] {
    const formula = this.hf.getCellFormula(address);
    if (formula === undefined) return [];
    let names: string[];
    try {
      names = this.hf.getNamedExpressionsFromFormula(formula);
    } catch {
      return [];
    }
    const targets: (SimpleCellAddress | SimpleCellRange)[] = [];
    for (const name of names) {
      const range = this.rangeByLowerName.get(name.toLowerCase());
      if (range === undefined) continue; // TRUE/FALSE and other HF-only names
      const parsed = this.parseRange(range, address.sheet) ?? this.parseAddress(range, address.sheet);
      if (parsed !== undefined) targets.push(parsed);
    }
    return targets;
  }

  /** Ids of the model cells (values and formulas) inside an HF address or range. */
  private cellsIn(target: SimpleCellAddress | SimpleCellRange): readonly number[] {
    const start = isRange(target) ? target.start : target;
    const position = this.sheetById.get(start.sheet)?.position;
    if (position === undefined) return NO_CELLS;
    if (isRange(target)) return this.cells.inRange(position, start.row, start.col, target.end.row, target.end.col);
    const id = this.cells.idAt(position, start.row, start.col);
    return id < 0 ? NO_CELLS : [id];
  }

  private fromHf(address: SimpleCellAddress): CellAt | undefined {
    const sheet = this.sheetById.get(address.sheet);
    return sheet === undefined ? undefined : this.make(sheet.name, address.row, address.col);
  }

  private make(sheetName: string, row: number, col: number): CellAt | undefined {
    const id = this.sheetIdByName.get(sheetName);
    const position = id === undefined ? undefined : this.sheetById.get(id)?.position;
    if (id === undefined || position === undefined || !(row >= 0) || !(col >= 0)) return undefined;
    return {
      key: `${sheetName}!${columnLetters(col)}${row + 1}`,
      address: { sheet: id, row, col },
      id: this.cells.idAt(position, row, col),
    };
  }

  private parseAddress(text: string, contextSheet: number): SimpleCellAddress | undefined {
    try {
      return this.hf.simpleCellAddressFromString(text, contextSheet);
    } catch {
      return undefined;
    }
  }

  private parseRange(text: string, contextSheet: number): SimpleCellRange | undefined {
    try {
      return this.hf.simpleCellRangeFromString(text, contextSheet);
    } catch {
      return undefined;
    }
  }
}

/**
 * One WorkbookIndex per HF_Instance, model, and ledger. Building one walks
 * every cell (about 200 ms for 350,000 cells), and a session prepares many
 * jobs on the same workbook: one per rule, plus each failing example,
 * verification stage, and export check. Models and ledgers are never
 * mutated. A caller that writes formulas into an instance writes guards
 * that read the cells the original formulas read, so the cached
 * precedents stay valid.
 */
const INDEXES = new WeakMap<HfInstance, WeakMap<WorkbookModel, WeakMap<readonly CellTrustEntry[], WorkbookIndex>>>();

function indexFor(model: WorkbookModel, hf: HfInstance, ledger: readonly CellTrustEntry[]): WorkbookIndex {
  let byModel = INDEXES.get(hf);
  if (byModel === undefined) {
    byModel = new WeakMap();
    INDEXES.set(hf, byModel);
  }
  let byLedger = byModel.get(model);
  if (byLedger === undefined) {
    byLedger = new WeakMap();
    byModel.set(model, byLedger);
  }
  let index = byLedger.get(ledger);
  if (index === undefined) {
    index = new WorkbookIndex(model, hf, ledger);
    byLedger.set(ledger, index);
  }
  return index;
}

// ---------------------------------------------------------------------------
// Job preparation: validation and pre-run rejections (Requirement 11.7, 11.8)
// ---------------------------------------------------------------------------

class PreRunRejection extends Error {
  constructor(readonly error: FuzzPreError) {
    super(error.message);
  }
}

function reject(code: FuzzPreErrorCode, message: string, extra: { ruleId?: string; cell?: CellKey } = {}): never {
  throw new PreRunRejection({ code, message, ...extra });
}

type Operand =
  | { readonly kind: "cell"; readonly cell: CellAt }
  | { readonly kind: "literal"; readonly value: CellScalar };

/** `EarsPredicate` with operands resolved to cells. `monotonic` only appears as a whole assertion. */
type Check =
  | { readonly kind: "compare"; readonly op: ComparisonOp; readonly left: Operand; readonly right: Operand }
  | { readonly kind: "isNumber"; readonly operand: Operand }
  | { readonly kind: "isError"; readonly operand: Operand }
  | { readonly kind: "and"; readonly clauses: readonly Check[] }
  | { readonly kind: "or"; readonly clauses: readonly Check[] }
  | { readonly kind: "not"; readonly clause: Check }
  | { readonly kind: "sum"; readonly subject: Operand; readonly operands: readonly Operand[] };

type Assertion =
  | { readonly kind: "check"; readonly check: Check }
  | { readonly kind: "monotonic"; readonly subject: Operand; readonly input: PreparedInput };

interface PreparedInput {
  readonly cell: CellAt;
  readonly arbitrary: fc.Arbitrary<number>;
  /** Pre-job HF content, written back after the job. */
  readonly original: RawCellContent;
}

interface PreparedRule {
  readonly ast: EarsRuleAst;
  readonly subject: CellAt;
  readonly trigger: Check | undefined;
  readonly assertion: Assertion;
  /**
   * Transitive precedents of the subject that lie on a path from a fuzz input, inputs first. Worked out when a
   * failure report asks for it: a rule that holds never needs it, and a consolidation total reads 260,000 cells.
   */
  readonly precedents: () => readonly CellAt[];
  /** Names the rule id and quotes its canonical EARS_Printer text (Requirement 12.10). */
  readonly description: string;
}

interface PreparedJob {
  readonly seed: number;
  readonly numRuns: number;
  readonly timeLimitMs: number;
  readonly inputs: readonly PreparedInput[];
  readonly rules: readonly PreparedRule[];
}

const COMPARISON_OPS: ReadonlySet<string> = new Set<ComparisonOp>(["=", "<>", "<", "<=", ">", ">="]);

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null;
}

function kindOf(value: unknown): string {
  return isRecord(value) && typeof value.kind === "string" ? JSON.stringify(value.kind) : typeof value;
}

/** Requirement 11.2, 11.3: `"demo"` and a missing seed both use DEMO_SEED. */
function resolveSeed(config: FuzzJobConfig): number {
  if (config.mode === "demo") return DEMO_SEED;
  const seed: unknown = config.seed;
  if (seed === undefined || seed === null) return DEMO_SEED;
  if (typeof seed !== "number" || !Number.isSafeInteger(seed)) {
    reject("INVALID_CONFIG", `The fuzz seed must be an integer, got ${String(seed)}.`);
  }
  return seed;
}

function validateLimits(config: FuzzJobConfig): { numRuns: number; timeLimitMs: number } {
  const numRuns: unknown = config.numRuns;
  if (typeof numRuns !== "number" || !Number.isSafeInteger(numRuns) || numRuns < 1) {
    reject("INVALID_CONFIG", `numRuns must be a positive integer, got ${String(numRuns)}.`);
  }
  const timeLimitMs: unknown = config.timeLimitMs;
  if (typeof timeLimitMs !== "number" || !Number.isFinite(timeLimitMs) || timeLimitMs < 0) {
    reject("INVALID_CONFIG", `timeLimitMs must be a finite number >= 0, got ${String(timeLimitMs)}.`);
  }
  return { numRuns, timeLimitMs };
}

function describeRef(ref: unknown): string {
  if (!isRecord(ref)) return String(ref);
  return `${String(ref.sheet)}!${String(ref.address)}`;
}

function prepareInput(index: WorkbookIndex, hf: HfInstance, input: FuzzInput, seen: Set<CellKey>): PreparedInput {
  const ref: unknown = isRecord(input) ? input.ref : undefined;
  const at = isRecord(ref) ? index.at(ref.sheet, ref.address) : undefined;
  const name = at?.key ?? describeRef(ref);
  const cell = at === undefined ? undefined : index.cell(at);
  if (at === undefined || cell === undefined) {
    reject("INPUT_NOT_FOUND", `Input ${name} is not a cell with a value in the workbook.`, {
      ...(at === undefined ? {} : { cell: at.key }),
    });
  }
  if (cell.formula !== undefined) {
    const message = `Input ${at.key} holds the formula ${cell.formula}; only cells that hold a value can be varied.`;
    reject("INPUT_IS_FORMULA", message, { cell: at.key });
  }
  if (cell.readError !== undefined) {
    reject("INPUT_UNREADABLE", `Input ${at.key} could not be read from the file: ${cell.readError}`, {
      cell: at.key,
    });
  }
  if (seen.has(at.key)) reject("INVALID_CONFIG", `Input ${at.key} is listed more than once.`, { cell: at.key });
  seen.add(at.key);
  const arbitrary = buildArbitrary(input.domain);
  if (isDomainError(arbitrary)) {
    reject("INVALID_DOMAIN", `Input ${at.key}: ${arbitrary.message}`, { cell: at.key });
  }
  return { cell: at, arbitrary, original: hf.getCellSerialized(at.address) };
}

function canonicalText(ast: EarsRuleAst): string {
  try {
    return printRule(ast);
  } catch {
    return String(ast.source); // an AST compileRules never produces has no canonical text
  }
}

class RulePreparer {
  constructor(
    private readonly index: WorkbookIndex,
    private readonly inputs: readonly PreparedInput[],
    private readonly ruleId: string,
  ) {}

  operand(operand: EarsOperand): Operand {
    const raw: unknown = operand;
    if (!isRecord(raw)) return this.fail(`has an operand of kind ${kindOf(raw)}`);
    switch (operand.kind) {
      case "cell": {
        const ref: unknown = operand.ref;
        const at = isRecord(ref) ? this.index.at(ref.sheet, ref.address) : undefined;
        if (at === undefined) return this.fail(`refers to ${describeRef(ref)}, which is not a cell of the workbook`);
        return { kind: "cell", cell: at };
      }
      case "name": {
        const at = this.index.named(String(operand.name));
        if (at === undefined) return this.fail(`refers to the unknown defined name ${String(operand.name)}`);
        if (at === "range") return this.fail(`uses the defined name ${operand.name}, which does not refer to one cell`);
        return { kind: "cell", cell: at };
      }
      case "number":
        if (typeof operand.value !== "number" || !Number.isFinite(operand.value)) {
          return this.fail(`has a number operand that is not finite (${String(operand.value)})`);
        }
        return { kind: "literal", value: operand.value === 0 ? 0 : operand.value };
      case "string":
      case "boolean":
        return { kind: "literal", value: operand.value };
      default:
        return this.fail(`has an operand of kind ${kindOf(raw)}`);
    }
  }

  check(predicate: EarsPredicate): Check {
    const raw: unknown = predicate;
    if (!isRecord(raw)) return this.fail(`has a predicate of kind ${kindOf(raw)}`);
    switch (predicate.kind) {
      case "compare":
        if (!COMPARISON_OPS.has(predicate.op)) return this.fail(`uses the unknown operator ${String(predicate.op)}`);
        return {
          kind: "compare",
          op: predicate.op,
          left: this.operand(predicate.left),
          right: this.operand(predicate.right),
        };
      case "isNumber":
      case "isError":
        return { kind: predicate.kind, operand: this.operand(predicate.operand) };
      case "and":
      case "or":
        if (!Array.isArray(predicate.clauses)) return this.fail(`has an "${predicate.kind}" predicate without clauses`);
        return { kind: predicate.kind, clauses: predicate.clauses.map((clause) => this.check(clause)) };
      case "not":
        return { kind: "not", clause: this.check(predicate.clause) };
      case "conservation_sum":
        if (!Array.isArray(predicate.operands)) return this.fail("has a conservation_sum predicate without operands");
        return {
          kind: "sum",
          subject: this.operand(predicate.subject),
          operands: predicate.operands.map((operand) => this.operand(operand)),
        };
      case "monotonic":
        return this.fail("uses monotonic inside another predicate; it is only supported as the whole assertion");
      default:
        return this.fail(`has a predicate of kind ${kindOf(raw)}`);
    }
  }

  assertion(predicate: EarsPredicate): Assertion {
    if (!isRecord(predicate) || predicate.kind !== "monotonic") return { kind: "check", check: this.check(predicate) };
    const varied = this.operand(predicate.input);
    const input =
      varied.kind === "cell" ? this.inputs.find((candidate) => candidate.cell.key === varied.cell.key) : undefined;
    if (varied.kind !== "cell" || input === undefined) {
      const name = varied.kind === "cell" ? varied.cell.key : "a literal";
      return this.fail(`varies ${name}, which is not one of the inputs DreadSheet varies for this rule`);
    }
    return { kind: "monotonic", subject: this.operand(predicate.subject), input };
  }

  fail(problem: string): never {
    return reject("INVALID_RULE", `Rule ${this.ruleId} ${problem}.`, { ruleId: this.ruleId });
  }
}

/** Every stored cell the cell `subject` reads, transitively, itself included; none for an empty cell. */
function precedentIds(index: WorkbookIndex, subject: number): number[] {
  const found: number[] = [];
  if (subject < 0) return found;
  const seen = new Uint8Array(index.cells.size);
  const pending: number[] = [subject];
  for (let next = pending.pop(); next !== undefined; next = pending.pop()) {
    if (seen[next] === 1) continue;
    seen[next] = 1;
    found.push(next);
    for (const precedent of index.direct(next)) if (seen[precedent] === 0) pending.push(precedent);
  }
  return found;
}

/** A yes/no memo over cell ids for `foldDepthFirst`: one byte a cell. */
function flagMemo(size: number): Memo<number, boolean> {
  const flags = new Uint8Array(size);
  return {
    get: (id) => (flags[id] === 0 ? undefined : flags[id] === 2),
    set: (id, value) => {
      flags[id] = value ? 2 : 1;
    },
  };
}

/**
 * Requirement 12.7: the subject's transitive precedents that are fuzz inputs
 * or depend on one, ordered inputs first, then by distance from the inputs,
 * ties in workbook order. The subject itself is not included.
 */
function inputChain(index: WorkbookIndex, subject: CellAt, inputIds: ReadonlySet<number>): CellAt[] {
  const reaches = flagMemo(index.cells.size);
  const reachesInput = (id: number): boolean =>
    foldDepthFirst(id, reaches, false, (at) => index.direct(at), (at, values) => inputIds.has(at) || values.includes(true));
  const members = new Set<number>();
  for (const id of precedentIds(index, subject.id)) if (id !== subject.id && reachesInput(id)) members.add(id);

  const depths = new Map<number, number>();
  const memberPrecedents = (id: number): readonly number[] => (inputIds.has(id) ? [] : index.direct(id).filter((precedent) => members.has(precedent)));
  const depthOf = (id: number): number =>
    foldDepthFirst(id, depths, 0, memberPrecedents, (_, values) => values.reduce((depth, value) => Math.max(depth, value + 1), 0));
  return [...members].sort((a, b) => depthOf(a) - depthOf(b) || index.cells.compare(a, b)).map((id) => index.atId(id));
}

function prepareRule(index: WorkbookIndex, inputs: readonly PreparedInput[], ast: EarsRuleAst): PreparedRule {
  const raw: unknown = ast;
  const ruleId = isRecord(raw) && typeof raw.id === "string" ? raw.id : "(no id)";
  // Explicit type so `preparer.fail(...)` (returns never) narrows control flow.
  const preparer: RulePreparer = new RulePreparer(index, inputs, ruleId);
  if (!isRecord(raw) || typeof raw.id !== "string") preparer.fail("is not a rule AST with an id");

  const subjectOperand = preparer.operand(ast.subject);
  if (subjectOperand.kind !== "cell") preparer.fail("has a literal subject instead of a cell or defined name");
  const subject = subjectOperand.cell;

  // Requirement 11.8: reject before any run if the subject depends on an Unsupported cell.
  const unsupported = index.unsupportedAmong(subject);
  if (unsupported.length > 0) {
    // Name a cell that is never evaluated itself, not one that is Unsupported only because it reads one.
    const roots = unsupported.filter((candidate) => index.isUnsupportedRoot(candidate));
    const cell = index.cells.keyOf(roots.find((candidate) => candidate === subject.id) ?? roots[0] ?? unsupported[0]);
    const why =
      cell === subject.key
        ? `its subject ${subject.key} is labeled Unsupported`
        : `its subject ${subject.key} depends on the Unsupported cell ${cell}`;
    reject("UNSUPPORTED_PRECEDENT", `Rule ${ruleId} cannot be tested because ${why}.`, { ruleId, cell });
  }

  const trigger = ast.trigger === undefined ? undefined : preparer.check(ast.trigger);
  const assertion = preparer.assertion(ast.assertion);
  const inputIds = new Set(inputs.map((input) => input.cell.id));
  let chain: readonly CellAt[] | undefined;
  return {
    ast,
    subject,
    trigger,
    assertion,
    precedents: () => (chain ??= inputChain(index, subject, inputIds)),
    description: `Rule ${ruleId} failed: "${canonicalText(ast)}".`,
  };
}

function prepareJob(
  model: WorkbookModel,
  hf: HfInstance,
  ledger: readonly CellTrustEntry[],
  config: FuzzJobConfig,
): PreparedJob {
  const raw: unknown = config;
  if (!isRecord(raw) || !Array.isArray(raw.inputs) || !Array.isArray(raw.rules)) {
    reject("INVALID_CONFIG", "The fuzz job config must list inputs and rules.");
  }
  const seed = resolveSeed(config);
  const { numRuns, timeLimitMs } = validateLimits(config);
  const index = indexFor(model, hf, ledger);
  const seen = new Set<CellKey>();
  const inputs = config.inputs.map((input) => prepareInput(index, hf, input, seen));
  const rules = config.rules.map((ast) => prepareRule(index, inputs, ast));
  return { seed, numRuns, timeLimitMs, inputs, rules };
}

function prepare(
  model: WorkbookModel,
  hf: HfInstance,
  ledger: readonly CellTrustEntry[],
  config: FuzzJobConfig,
): PreparedJob | FuzzPreError {
  try {
    return prepareJob(model, hf, ledger, config);
  } catch (error) {
    if (error instanceof PreRunRejection) return error.error;
    throw error;
  }
}

// ---------------------------------------------------------------------------
// Evaluation
// ---------------------------------------------------------------------------

/** What one fast-check run evaluates: one assignment, or two for `monotonic`. */
interface RunCase {
  readonly first: FuzzAssignment;
  /** The higher-input assignment of a monotonic pair; absent when both draws were equal. */
  readonly second?: FuzzAssignment;
}

/** Thrown inside the property so `errorInstance` carries the rule's description (and, for `monotonic`, both points). */
class RuleViolation extends Error {
  constructor(
    message: string,
    readonly pair?: MonotonicPair,
  ) {
    super(message);
    this.name = "RuleViolation";
  }
}

function writeAssignment(hf: HfInstance, inputs: readonly PreparedInput[], assignment: FuzzAssignment): void {
  hf.batch(() => {
    for (const input of inputs) hf.setCellContents(input.cell.address, assignment[input.cell.key]);
  });
}

function restoreInputs(hf: HfInstance, inputs: readonly PreparedInput[]): void {
  if (inputs.length === 0) return;
  hf.batch(() => {
    for (const input of inputs) hf.setCellContents(input.cell.address, input.original);
  });
}

function readCell(hf: HfInstance, cell: CellAt): CellScalar {
  return toScalar(hf.getCellValue(cell.address));
}

function valueOf(hf: HfInstance, operand: Operand): CellScalar {
  return operand.kind === "cell" ? readCell(hf, operand.cell) : operand.value;
}

function isCellError(value: CellScalar): value is CellError {
  return typeof value === "object" && value !== null;
}

/** Numbers as-is, an empty value as 0, anything else `undefined`. */
function numeric(value: CellScalar): number | undefined {
  if (typeof value === "number") return value;
  return value === null ? 0 : undefined;
}

function compare(op: ComparisonOp, left: CellScalar, right: CellScalar): boolean {
  if (isCellError(left) || isCellError(right)) return false;
  const a = numeric(left);
  const b = numeric(right);
  if (a !== undefined && b !== undefined) {
    const equal = withinTolerance(a, b);
    switch (op) {
      case "=":
        return equal;
      case "<>":
        return !equal;
      case "<":
        return a < b && !equal;
      case "<=":
        return a < b || equal;
      case ">":
        return a > b && !equal;
      case ">=":
        return a > b || equal;
    }
  }
  if (op === "=") return scalarEqual(left, right);
  if (op === "<>") return !scalarEqual(left, right);
  return false;
}

function holds(hf: HfInstance, check: Check): boolean {
  switch (check.kind) {
    case "compare":
      return compare(check.op, valueOf(hf, check.left), valueOf(hf, check.right));
    case "isNumber":
      return typeof valueOf(hf, check.operand) === "number";
    case "isError":
      return isCellError(valueOf(hf, check.operand));
    case "and":
      return check.clauses.every((clause) => holds(hf, clause));
    case "or":
      return check.clauses.some((clause) => holds(hf, clause));
    case "not":
      return !holds(hf, check.clause);
    case "sum": {
      const total = numeric(valueOf(hf, check.subject));
      if (total === undefined) return false;
      let sum = 0;
      for (const operand of check.operands) {
        const value = numeric(valueOf(hf, operand));
        if (value === undefined) return false;
        sum += value;
      }
      return withinTolerance(total, sum);
    }
  }
}

function formatScalar(value: CellScalar): string {
  if (value === null) return "empty";
  if (typeof value === "string") return JSON.stringify(value);
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "number") return String(value);
  return value.code;
}

function nonDecreasing(before: CellScalar, after: CellScalar): boolean {
  const a = numeric(before);
  const b = numeric(after);
  return a !== undefined && b !== undefined && (b > a || withinTolerance(a, b));
}

/** One fast-check run. Returns on pass, throws `RuleViolation` on a violation. */
function runCase(hf: HfInstance, inputs: readonly PreparedInput[], rule: PreparedRule, sample: RunCase): void {
  writeAssignment(hf, inputs, sample.first);
  if (rule.trigger !== undefined && !holds(hf, rule.trigger)) return;
  const assertion = rule.assertion;
  if (assertion.kind === "check") {
    if (!holds(hf, assertion.check)) throw new RuleViolation(rule.description);
    return;
  }

  // Requirement 7.11: two assignments differing only in the varied input, the second greater.
  if (sample.second === undefined) return;
  const before = valueOf(hf, assertion.subject);
  writeAssignment(hf, inputs, sample.second);
  if (rule.trigger !== undefined && !holds(hf, rule.trigger)) return;
  const after = valueOf(hf, assertion.subject);
  if (nonDecreasing(before, after)) return;
  const key = assertion.input.cell.key;
  const subjectKey = assertion.subject.kind === "cell" ? assertion.subject.cell.key : undefined;
  const subject = subjectKey ?? "The subject";
  throw new RuleViolation(
    `${rule.description} ${subject} went from ${formatScalar(before)} to ${formatScalar(after)} ` +
      `when ${key} went from ${sample.first[key]} to ${sample.second[key]}.`,
    {
      input: key,
      inputBefore: sample.first[key],
      inputAfter: sample.second[key],
      ...(subjectKey === undefined ? {} : { subject: subjectKey }),
      subjectBefore: before,
      subjectAfter: after,
    },
  );
}

/** Whether `rule` passes on the values the HF_Instance holds now. A `monotonic` rule compares two assignments, so it passes on one. */
function passesAt(hf: HfInstance, rule: PreparedRule): boolean {
  if (rule.trigger !== undefined && !holds(hf, rule.trigger)) return true;
  return rule.assertion.kind !== "check" || holds(hf, rule.assertion.check);
}

function toAssignment(inputs: readonly PreparedInput[], values: readonly number[]): FuzzAssignment {
  const assignment: Record<CellKey, number> = {};
  inputs.forEach((input, i) => {
    assignment[input.cell.key] = values[i];
  });
  return assignment;
}

function assignmentArbitrary(inputs: readonly PreparedInput[]): fc.Arbitrary<FuzzAssignment> {
  return fc.tuple(...inputs.map((input) => input.arbitrary)).map((values) => toAssignment(inputs, values));
}

function caseArbitrary(inputs: readonly PreparedInput[], rule: PreparedRule): fc.Arbitrary<RunCase> {
  const assignments = assignmentArbitrary(inputs);
  const assertion = rule.assertion;
  if (assertion.kind !== "monotonic") return assignments.map((first): RunCase => ({ first }));
  const key = assertion.input.cell.key;
  return fc.tuple(assignments, assertion.input.arbitrary).map(([base, other]): RunCase => {
    const current = base[key];
    if (other === current) return { first: base };
    return {
      first: { ...base, [key]: Math.min(current, other) },
      second: { ...base, [key]: Math.max(current, other) },
    };
  });
}

/** Requirement 11.1: one `fc.check` per rule, v4 plugin form of the time limit (`failOnInterrupt` stays `false`). */
function checkRule(
  hf: HfInstance,
  job: PreparedJob,
  rule: PreparedRule,
  replay?: ReplayToken,
): fc.RunDetails<[RunCase]> {
  const property = fc.property(caseArbitrary(job.inputs, rule), (sample) => runCase(hf, job.inputs, rule, sample));
  return fc.check<[RunCase]>(property, {
    seed: replay?.seed ?? job.seed,
    numRuns: job.numRuns,
    verbose: fc.VerbosityLevel.VeryVerbose,
    // The time limit under the wall-clock budget; under the run-count budget (tests) numRuns alone bounds the check.
    plugins: timeLimitPlugins(job.timeLimitMs, fc.interruptAfterTimeLimit),
    ...(replay === undefined ? {} : { path: replay.path }),
  });
}

// ---------------------------------------------------------------------------
// Failure reports (Requirement 12)
// ---------------------------------------------------------------------------

/** Shrink_Spine: depth-first along the first failing node at each level of `executionSummary`. */
function shrinkSpine(summary: readonly fc.ExecutionTree<[RunCase]>[]): ShrinkStep[] {
  const steps: ShrinkStep[] = [];
  let level = summary;
  for (;;) {
    const failing = level.find((node) => node.status === fc.ExecutionStatus.Failure);
    if (failing === undefined) return steps;
    steps.push({ depth: steps.length, assignment: failing.value[0].first, failed: true });
    level = failing.children;
  }
}

function messageOf(errorInstance: unknown, fallback: string): string {
  if (errorInstance instanceof Error && errorInstance.message !== "") return errorInstance.message;
  if (typeof errorInstance === "string" && errorInstance !== "") return errorInstance;
  return fallback;
}

function failureReport(
  hf: HfInstance,
  job: PreparedJob,
  rule: PreparedRule,
  jobId: string,
  details: fc.RunDetailsFailureProperty<[RunCase]>,
): FuzzFailureReport {
  const counterexample = details.counterexample[0].first;
  const spine = shrinkSpine(details.executionSummary);
  const shrinkTrace = spine.length > 0 ? spine : [{ depth: 0, assignment: counterexample, failed: true }];

  // Requirement 12.8: values under the counterexample; the caller restores the inputs afterward.
  writeAssignment(hf, job.inputs, counterexample);
  const observed: Record<CellKey, CellScalar> = {};
  const precedents = rule.precedents();
  for (const cell of [...precedents, rule.subject]) observed[cell.key] = readCell(hf, cell);

  return {
    jobId,
    ruleId: rule.ast.id,
    seed: details.seed,
    path: details.counterexamplePath,
    numRuns: details.numRuns,
    numShrinks: shrinkTrace.length - 1,
    counterexample,
    observed,
    shrinkTrace,
    precedents: precedents.map((cell) => cell.key),
    errorMessage: messageOf(details.errorInstance, rule.description),
    // The error of the final (shrunk) counterexample run, so the pair matches `counterexample`.
    ...(details.errorInstance instanceof RuleViolation && details.errorInstance.pair !== undefined
      ? { monotonicPair: details.errorInstance.pair }
      : {}),
  };
}

/** The run found a counterexample (possibly with shrinking cut short by the time limit). */
function asFailure(details: fc.RunDetails<[RunCase]>): fc.RunDetailsFailureProperty<[RunCase]> | undefined {
  return details.counterexample !== null ? details : undefined;
}

// ---------------------------------------------------------------------------
// Entry points
// ---------------------------------------------------------------------------

/**
 * Runs every rule of `config` against `hf` (Requirement 11). Returns a
 * `FuzzPreError` before any run when an input or rule is rejected.
 *
 * - A rule with a counterexample becomes a `FuzzFailureReport`, also when the
 *   time limit later cut its shrinking short.
 * - A rule that completes without a counterexample or interruption joins
 *   `passedRuleIds`.
 * - A rule interrupted before a counterexample is in neither list; the
 *   remaining rules still run, each with its own `timeLimitMs` budget.
 * - `interrupted` is `true` iff fast-check reported an interruption for at least one rule.
 *
 * `now` is accepted for signature stability; `FuzzJobSummary` carries no timestamp in contracts 1.1.0.
 */
export function runFuzzJob(
  model: WorkbookModel,
  hf: HfInstance,
  ledger: readonly CellTrustEntry[],
  config: FuzzJobConfig,
  // eslint-disable-next-line @typescript-eslint/no-unused-vars -- reserved: no time field in FuzzJobSummary yet
  now: Clock,
): FuzzJobSummary | FuzzPreError {
  const job = prepare(model, hf, ledger, config);
  if (isFuzzPreError(job)) return job;

  const passedRuleIds: string[] = [];
  const failures: FuzzFailureReport[] = [];
  let interrupted = false;
  let runsCompleted = 0;
  try {
    for (const rule of job.rules) {
      const details = checkRule(hf, job, rule);
      runsCompleted += details.numRuns;
      if (details.interrupted) interrupted = true;
      const failure = asFailure(details);
      if (failure !== undefined) failures.push(failureReport(hf, job, rule, config.jobId, failure));
      else if (!details.failed && !details.interrupted) passedRuleIds.push(rule.ast.id);
      // Otherwise interrupted before a counterexample: in neither list (Requirement 11.10, 11.16).
    }
  } finally {
    restoreInputs(hf, job.inputs); // Requirement 11.6
  }
  return { jobId: config.jobId, seed: job.seed, runsCompleted, interrupted, passedRuleIds, failures };
}

/**
 * Reruns rule `ruleId` of `config` with a Replay_Token (Requirement 12.9) and
 * returns the reproduced failure, whose `counterexample` deep-equals the
 * original. Applies the same pre-run checks as `runFuzzJob` and restores the
 * input cells afterward.
 */
export function replayRule(
  model: WorkbookModel,
  hf: HfInstance,
  ledger: readonly CellTrustEntry[],
  config: FuzzJobConfig,
  ruleId: string,
  token: ReplayToken,
): FuzzFailureReport | FuzzPreError | ReplayMiss {
  const job = prepare(model, hf, ledger, config);
  if (isFuzzPreError(job)) return job;
  const rule = job.rules.find((candidate) => candidate.ast.id === ruleId);
  if (rule === undefined) {
    return { code: "RULE_NOT_FOUND", message: `Rule ${ruleId} is not in fuzz job ${config.jobId}.`, ruleId };
  }
  const seed: unknown = isRecord(token) ? token.seed : undefined;
  const path: unknown = isRecord(token) ? token.path : undefined;
  if (typeof seed !== "number" || !Number.isSafeInteger(seed) || typeof path !== "string" || !REPLAY_PATH.test(path)) {
    const message = 'A replay token needs an integer seed and a path of run indexes such as "12:3:0".';
    return { code: "INVALID_CONFIG", message, ruleId };
  }
  // fast-check generates every run before the first index, so a huge index would hang the worker.
  const firstRun = Number(path.split(":")[0]);
  if (firstRun >= job.numRuns) {
    const message =
      `Replay path ${path} starts at run ${firstRun}, ` +
      `but fuzz job ${config.jobId} has numRuns ${job.numRuns}.`;
    return { code: "INVALID_CONFIG", message, ruleId };
  }
  const miss = (detail: string): ReplayMiss => ({
    reproduced: false,
    ruleId,
    message: `Replaying rule ${ruleId} with seed ${seed} and path ${path} ${detail}.`,
  });
  try {
    let details: fc.RunDetails<[RunCase]>;
    try {
      details = checkRule(hf, job, rule, { seed, path });
    } catch (error) {
      // fast-check throws when a shrink step in the path does not exist (a stale token).
      return miss(`failed: ${error instanceof Error ? error.message : String(error)}`);
    }
    const failure = asFailure(details);
    if (failure === undefined) return miss("did not reproduce a failure");
    return failureReport(hf, job, rule, config.jobId, failure);
  } finally {
    restoreInputs(hf, job.inputs);
  }
}

/**
 * Checks the rules of one fuzz job one assignment at a time, so the
 * Patch_Verifier can compare two workbooks on the same generated inputs
 * (Requirement 14.3). Built with the same pre-run checks as `runFuzzJob`.
 */
export interface AssignmentChecker {
  /** The job seed after `"demo"` / missing-seed resolution (Requirement 11.2, 11.3). */
  readonly seed: number;
  readonly numRuns: number;
  readonly timeLimitMs: number;
  /** Assignments over the job inputs, drawn as `runFuzzJob` draws them for a rule that is not `monotonic`. */
  readonly assignments: fc.Arbitrary<FuzzAssignment>;
  /** Writes `assignment` to the HF_Instance in one batch. */
  write(assignment: FuzzAssignment): void;
  /**
   * Whether every rule passes on the assignment last written. A rule whose
   * trigger does not hold passes; a `monotonic` rule compares two
   * assignments, so it passes on any single one. Call after `write` returns.
   */
  allRulesPass(): boolean;
  /** Writes every input cell's pre-job content back in one batch. */
  restore(): void;
}

export function assignmentChecker(
  model: WorkbookModel,
  hf: HfInstance,
  ledger: readonly CellTrustEntry[],
  config: FuzzJobConfig,
): AssignmentChecker | FuzzPreError {
  const job = prepare(model, hf, ledger, config);
  if (isFuzzPreError(job)) return job;
  return {
    seed: job.seed,
    numRuns: job.numRuns,
    timeLimitMs: job.timeLimitMs,
    assignments: assignmentArbitrary(job.inputs),
    write: (assignment) => writeAssignment(hf, job.inputs, assignment),
    allRulesPass: () => job.rules.every((rule) => passesAt(hf, rule)),
    restore: () => restoreInputs(hf, job.inputs),
  };
}
