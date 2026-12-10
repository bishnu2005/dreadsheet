/**
 * Preflight_Scanner: inspects formula text before evaluation and flags
 * Unsupported_Constructs (Requirement 5).
 *
 * - Calls to functions in `UNSUPPORTED_FUNCTIONS`, matched case-insensitively
 *   and only as a whole identifier followed by `(`. Every `OFFSET(` call is
 *   flagged, whatever its arguments.
 * - 3D references (`Sheet1:Sheet3!A1`, `'Q1 Data:Q4 Data'!B2`).
 * - Structured table references (`Table1[Column]`, `[@Column]`, `Table1[#All]`).
 * - External workbook references (`[1]Sheet1!A1`, `'[Book.xlsx]Sheet1'!A1`).
 *
 * String literals are masked before any detector runs, so `"INDIRECT"` or a
 * bracketed substring inside quotes is never flagged. Pure text processing.
 */
import { UNSUPPORTED_FUNCTIONS } from "./contracts";

export interface UnsupportedConstruct {
  /**
   * `engineFunc`, `addInFunc`, and `unknownName` come from the engine checks
   * (`engineGapConstructs`, and the adapter's `#NAME?` check), never from `scanFormula`.
   */
  readonly kind:
    | "func"
    | "ref3d"
    | "tableRef"
    | "externalRef"
    | "engineFunc"
    | "addInFunc"
    | "unknownName"
    /** A function neither Excel's list nor the engine knows, in a cell Excel saved a value for. */
    | "unknownFunc"
    /** A DDE link (`cmd|'/C calc'!A0`): a request to another program, never run. */
    | "ddeLink";
  /** Exact source text from the formula, quoted in the ledger reason. */
  readonly text: string;
}

/**
 * Result of scanning one formula. The cell it belongs to is the key of the
 * findings map handed to the Trust_Ledger (`CellKey`), so no `ref` is stored.
 */
export interface PreflightFinding {
  /** Canonical names from `UNSUPPORTED_FUNCTIONS`, first-occurrence order, no duplicates. */
  readonly unsupportedFunctions: readonly string[];
  /** Every flagged construct in source order, including function calls. */
  readonly constructs: readonly UnsupportedConstruct[];
}

const UNSUPPORTED_SET: ReadonlySet<string> = new Set<string>(UNSUPPORTED_FUNCTIONS);

/** Prefixes Excel writes before newer function names in the file format, alone or stacked (`_xlfn._xlws.SORT`). */
const FUTURE_FUNCTION_PREFIX = /^(?:_(?:xlfn|xlws)\.)+/i;

/** Prefixes of functions that run outside the workbook: user-defined (`_xludf.`) and XLL add-in (`_xll.`) functions. */
const ADD_IN_PREFIX = /^_(?:xludf|xll)\./i;

/** Identifier-like tokens (function names, defined names, cell refs). */
const TOKEN = /[A-Za-z0-9_.\\]+/g;

/** Cell, range, column, row, or defined-name text after a `!`. */
const REF_TAIL = String.raw`[$A-Za-z0-9_.:\\]*`;
const SHEET_ID = String.raw`[A-Za-z_\\][A-Za-z0-9_.]*`;

/** Unquoted 3D reference: `Sheet1:Sheet3!A1`. */
const REF_3D_UNQUOTED = new RegExp(
  String.raw`(?<![A-Za-z0-9_.\\\]'!])${SHEET_ID}:${SHEET_ID}!${REF_TAIL}`,
  "g",
);

/** External reference in unquoted form: `[1]Sheet1!A1`, `[Book.xlsx]Sheet1!A1`, `[1]!Name`. */
const EXTERNAL_UNQUOTED = new RegExp(
  String.raw`\[[^\[\]]+\](?:${SHEET_ID}(?::${SHEET_ID})?)?!${REF_TAIL}`,
  "g",
);

/** A run of characters masked out of the formula. */
interface Span {
  readonly start: number;
  readonly end: number; // exclusive
  readonly quote: '"' | "'";
}

/**
 * Finds string literals (`"..."`, with `""` escapes) and quoted sheet names
 * (`'...'`, with `''` escapes). An unterminated quote runs to the end.
 */
function quotedSpans(formula: string): Span[] {
  const spans: Span[] = [];
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch !== '"' && ch !== "'") {
      i++;
      continue;
    }
    const start = i;
    i++;
    while (i < formula.length) {
      if (formula[i] === ch) {
        if (formula[i + 1] === ch) {
          i += 2;
          continue;
        }
        i++;
        break;
      }
      i++;
    }
    spans.push({ start, end: i, quote: ch });
  }
  return spans;
}

/** Replaces each span with spaces, keeping every other offset unchanged. */
function mask(text: string, spans: readonly Span[]): string {
  let out = "";
  let cursor = 0;
  for (const span of spans) {
    out += text.slice(cursor, span.start) + " ".repeat(span.end - span.start);
    cursor = span.end;
  }
  return out + text.slice(cursor);
}

function maskRange(text: string, start: number, end: number): string {
  return text.slice(0, start) + " ".repeat(end - start) + text.slice(end);
}

const BANG_TAIL = new RegExp(`^!${REF_TAIL}`);

/** Length of `!<reference>` starting at `at` (the `!`), at least 1. */
function tailLength(text: string, at: number): number {
  const tail = BANG_TAIL.exec(text.slice(at));
  return tail ? tail[0].length : 1;
}

interface Located extends UnsupportedConstruct {
  readonly start: number;
}

function findFunctionCalls(formula: string, masked: string): Located[] {
  const found: Located[] = [];
  for (const match of masked.matchAll(TOKEN)) {
    const start = match.index;
    const token = match[0];
    let after = start + token.length;
    while (after < masked.length && /\s/.test(masked[after])) after++;
    if (masked[after] !== "(") continue;
    const name = token.replace(FUTURE_FUNCTION_PREFIX, "").toUpperCase();
    if (UNSUPPORTED_SET.has(name)) {
      found.push({ kind: "func", text: formula.slice(start, start + token.length), start });
    }
  }
  return found;
}

/**
 * External references. `stringsMasked` hides only `"..."` literals, because
 * the quoted form `'[Book.xlsx]Sheet1'!A1` lives inside single quotes.
 * Returns the findings and the text with them blanked out.
 */
function findExternalRefs(
  formula: string,
  stringsMasked: string,
  spans: readonly Span[],
): { found: Located[]; rest: string } {
  const found: Located[] = [];
  let rest = stringsMasked;

  for (const span of spans) {
    if (span.quote !== "'" || formula[span.start + 1] !== "[") continue;
    if (stringsMasked[span.end] !== "!") continue;
    const end = span.end + tailLength(stringsMasked, span.end);
    found.push({ kind: "externalRef", text: formula.slice(span.start, end), start: span.start });
    rest = maskRange(rest, span.start, end);
  }

  for (const match of [...rest.matchAll(EXTERNAL_UNQUOTED)]) {
    const start = match.index;
    const end = start + match[0].length;
    found.push({ kind: "externalRef", text: formula.slice(start, end), start });
    rest = maskRange(rest, start, end);
  }
  return { found, rest };
}

/** Index just past the `]` that closes the `[` at `open`, or the text end. */
function closingBracket(text: string, open: number): number {
  let depth = 0;
  for (let i = open; i < text.length; i++) {
    if (text[i] === "[") depth++;
    else if (text[i] === "]") {
      depth--;
      if (depth === 0) return i + 1;
    }
  }
  return text.length;
}

/**
 * Structured references. Runs on text with strings, quoted sheet names, and
 * external references already blanked, so every remaining `[` opens a table
 * specifier. Excel forbids `[` and `]` in sheet names.
 */
function findTableRefs(formula: string, rest: string): Located[] {
  const found: Located[] = [];
  let i = 0;
  while (i < rest.length) {
    if (rest[i] !== "[") {
      i++;
      continue;
    }
    let start = i;
    while (start > 0 && /[A-Za-z0-9_.\\]/.test(rest[start - 1])) start--;
    const end = closingBracket(rest, i);
    found.push({ kind: "tableRef", text: formula.slice(start, end), start });
    i = end;
  }
  return found;
}

function find3dRefs(formula: string, allMasked: string, spans: readonly Span[]): Located[] {
  const found: Located[] = [];
  for (const match of allMasked.matchAll(REF_3D_UNQUOTED)) {
    found.push({ kind: "ref3d", text: formula.slice(match.index, match.index + match[0].length), start: match.index });
  }
  // Quoted form: 'First Sheet:Last Sheet'!A1. External refs are reported separately.
  for (const span of spans) {
    if (span.quote !== "'" || allMasked[span.end] !== "!") continue;
    const inner = formula.slice(span.start + 1, span.end - 1);
    if (inner.startsWith("[") || !inner.includes(":")) continue;
    const end = span.end + tailLength(allMasked, span.end);
    found.push({ kind: "ref3d", text: formula.slice(span.start, end), start: span.start });
  }
  return found;
}

/**
 * Plain-language name of a construct, quoting reference text exactly:
 * `function OFFSET`, `3D reference "Sheet1:Sheet3!A1"`,
 * `structured table reference "Table1[Amount]"`,
 * `external workbook reference "[1]Sheet1!A1"`.
 */
export function describeConstruct(construct: UnsupportedConstruct): string {
  switch (construct.kind) {
    case "func":
    case "engineFunc":
      return `function ${construct.text.replace(FUTURE_FUNCTION_PREFIX, "").toUpperCase()}`;
    case "addInFunc":
      return `add-in function ${construct.text.replace(ADD_IN_PREFIX, "").toUpperCase()}`;
    case "unknownName":
      return `defined name ${construct.text}`;
    case "unknownFunc":
      return `unknown function ${construct.text.replace(FUTURE_FUNCTION_PREFIX, "").toUpperCase()}`;
    case "ddeLink":
      return `DDE link "${construct.text}"`;
    case "ref3d":
      return `3D reference "${construct.text}"`;
    case "tableRef":
      return `structured table reference "${construct.text}"`;
    case "externalRef":
      return `external workbook reference "${construct.text}"`;
  }
}

/** Every construct in a finding, described once each, in source order. */
export function describeFinding(finding: PreflightFinding): readonly string[] {
  return [...new Set(finding.constructs.map(describeConstruct))];
}

/**
 * Every function a formula calls, as canonical upper-case names with any
 * `_xlfn.`/`_xlws.` prefix stripped, in first-occurrence order without
 * duplicates. Same call-token rule as the scanner: a whole identifier
 * followed by `(`, outside string literals and quoted sheet names.
 */
export function calledFunctions(formula: string): readonly string[] {
  const masked = mask(formula, quotedSpans(formula));
  const names: string[] = [];
  for (const match of masked.matchAll(TOKEN)) {
    let after = match.index + match[0].length;
    while (after < masked.length && /\s/.test(masked[after])) after++;
    if (masked[after] !== "(") continue;
    const name = match[0].replace(FUTURE_FUNCTION_PREFIX, "").toUpperCase();
    if (!names.includes(name)) names.push(name);
  }
  return names;
}

/**
 * Calls the evaluating engine cannot run, in source order, once each:
 * - `engineFunc`: an Excel function (`isExcelFunction`) the engine does not
 *   implement (`engineHas` is false), e.g. `_xlfn.LET` or `XMATCH`;
 * - `addInFunc`: a user-defined or add-in function (`_xludf.` / `_xll.` prefix).
 * Functions `scanFormula` already flags (`UNSUPPORTED_FUNCTIONS`) are left to it.
 * A name neither Excel nor the engine knows is not reported: it is a real
 * `#NAME?`, which the Trust_Ledger compares with Excel's cached value as is.
 */
export function engineGapConstructs(
  formula: string,
  engineHas: (name: string) => boolean,
  isExcelFunction: (name: string) => boolean,
): UnsupportedConstruct[] {
  const masked = mask(formula, quotedSpans(formula));
  const found: UnsupportedConstruct[] = [];
  const seen = new Set<string>();
  // DDE: `server|topic!item`, e.g. `cmd|'/C calc'!A0`. A `|` outside strings appears in no other formula.
  const pipe = masked.indexOf("|");
  if (pipe >= 0) {
    let start = pipe;
    while (start > 0 && /[A-Za-z0-9_.\\]/.test(masked[start - 1])) start--;
    let end = pipe + 1;
    while (end < formula.length && !/[,;)]/.test(masked[end])) end++;
    found.push({ kind: "ddeLink", text: formula.slice(start, end) });
    seen.add("dde");
  }
  for (const match of masked.matchAll(TOKEN)) {
    let after = match.index + match[0].length;
    while (after < masked.length && /\s/.test(masked[after])) after++;
    if (masked[after] !== "(") continue;
    const token = formula.slice(match.index, match.index + match[0].length);
    let construct: UnsupportedConstruct | undefined;
    if (ADD_IN_PREFIX.test(token)) {
      construct = { kind: "addInFunc", text: token };
    } else {
      const name = token.replace(FUTURE_FUNCTION_PREFIX, "").toUpperCase();
      if (!UNSUPPORTED_SET.has(name) && isExcelFunction(name) && !engineHas(name)) construct = { kind: "engineFunc", text: token };
    }
    if (construct === undefined) continue;
    const id = describeConstruct(construct);
    if (seen.has(id)) continue;
    seen.add(id);
    found.push(construct);
  }
  return found;
}

/** Canonical function name of a call construct: prefixes stripped, upper case. `undefined` for other kinds. */
export function constructFunctionName(construct: UnsupportedConstruct): string | undefined {
  if (construct.kind === "func" || construct.kind === "engineFunc" || construct.kind === "unknownFunc") {
    return construct.text.replace(FUTURE_FUNCTION_PREFIX, "").toUpperCase();
  }
  if (construct.kind === "addInFunc") return construct.text.replace(ADD_IN_PREFIX, "").toUpperCase();
  return undefined;
}

/** `finding` with `extra` constructs appended (each new function also listed in `unsupportedFunctions`). */
export function withConstructs(finding: PreflightFinding | null, extra: readonly UnsupportedConstruct[]): PreflightFinding | null {
  if (extra.length === 0) return finding;
  const unsupportedFunctions = [...(finding?.unsupportedFunctions ?? [])];
  for (const construct of extra) {
    const name = constructFunctionName(construct);
    if (name !== undefined && !unsupportedFunctions.includes(name)) unsupportedFunctions.push(name);
  }
  return { unsupportedFunctions, constructs: [...(finding?.constructs ?? []), ...extra] };
}

/**
 * Scans one formula (stored without a leading `=`). Returns `null` when the
 * formula has no Unsupported_Construct.
 */
export function scanFormula(formula: string): PreflightFinding | null {
  const spans = quotedSpans(formula);
  const allMasked = mask(formula, spans);
  const stringsMasked = mask(
    formula,
    spans.filter((span) => span.quote === '"'),
  );

  const external = findExternalRefs(formula, stringsMasked, spans);
  const tableRest = mask(
    external.rest,
    spans.filter((span) => span.quote === "'"),
  );

  const located: Located[] = [
    ...findFunctionCalls(formula, allMasked),
    ...find3dRefs(formula, allMasked, spans),
    ...findTableRefs(formula, tableRest),
    ...external.found,
  ].sort((a, b) => a.start - b.start);

  if (located.length === 0) return null;

  const unsupportedFunctions: string[] = [];
  for (const item of located) {
    if (item.kind !== "func") continue;
    const name = item.text.replace(FUTURE_FUNCTION_PREFIX, "").toUpperCase();
    if (!unsupportedFunctions.includes(name)) unsupportedFunctions.push(name);
  }
  return {
    unsupportedFunctions,
    constructs: located.map(({ kind, text }) => ({ kind, text })),
  };
}
