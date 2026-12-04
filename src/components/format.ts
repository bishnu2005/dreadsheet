/**
 * Display helpers for the ledger UI: cell values in the workbook's own
 * number format, A1 addresses, and short labels. Pure functions, no core
 * imports beyond contract types.
 */
import type { CellError, CellKey, CellScalar, FuzzDomain, MonotonicPair } from "@/core/contracts";

export function isCellError(value: CellScalar | undefined): value is CellError {
  return typeof value === "object" && value !== null;
}

export function splitKey(key: CellKey): { sheet: string; address: string } {
  const bang = key.lastIndexOf("!");
  return { sheet: key.slice(0, bang), address: key.slice(bang + 1) };
}

export function columnLetters(index0: number): string {
  let letters = "";
  for (let n = index0 + 1; n > 0; n = Math.floor((n - 1) / 26)) {
    letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
  }
  return letters;
}

export function columnIndex(letters: string): number {
  let index = 0;
  for (const ch of letters.toUpperCase()) index = index * 26 + (ch.charCodeAt(0) - 64);
  return index - 1;
}

/** `B3:C4` -> every A1 address inside, row by row. */
export function expandRange(range: string): string[] {
  const match = /^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/i.exec(range.trim());
  if (match === null) return [];
  const c1 = columnIndex(match[1]);
  const r1 = Number(match[2]);
  const c2 = match[3] === undefined ? c1 : columnIndex(match[3]);
  const r2 = match[4] === undefined ? r1 : Number(match[4]);
  const out: string[] = [];
  for (let row = Math.min(r1, r2); row <= Math.max(r1, r2); row++) {
    for (let col = Math.min(c1, c2); col <= Math.max(c1, c2); col++) out.push(`${columnLetters(col)}${row}`);
  }
  return out;
}

/** Shows the sheet only when it differs from `contextSheet`. */
export function shortKey(key: CellKey, contextSheet?: string): string {
  const { sheet, address } = splitKey(key);
  return sheet === contextSheet ? address : key;
}

// ---------------------------------------------------------------------------
// Excel number formats (the common subset)
// ---------------------------------------------------------------------------

interface Section {
  readonly prefix: string;
  readonly suffix: string;
  readonly decimals: number;
  readonly thousands: boolean;
  readonly percent: boolean;
  readonly hasDigits: boolean;
}

function splitSections(format: string): string[] {
  const sections: string[] = [];
  let current = "";
  let quoted = false;
  for (let i = 0; i < format.length; i++) {
    const ch = format[i];
    if (ch === '"') quoted = !quoted;
    if (ch === "\\" && i + 1 < format.length) {
      current += ch + format[i + 1];
      i++;
      continue;
    }
    if (ch === ";" && !quoted) {
      sections.push(current);
      current = "";
      continue;
    }
    current += ch;
  }
  sections.push(current);
  return sections;
}

/** Literal text of a format fragment: quoted strings, escapes, currency tags, and the `%` sign (kept, it scales by 100). */
function literal(fragment: string): string {
  let out = "";
  for (let i = 0; i < fragment.length; i++) {
    const ch = fragment[i];
    if (ch === '"') {
      const end = fragment.indexOf('"', i + 1);
      out += fragment.slice(i + 1, end < 0 ? undefined : end);
      i = end < 0 ? fragment.length : end;
    } else if (ch === "\\" && i + 1 < fragment.length) {
      out += fragment[++i];
    } else if (ch === "_" && i + 1 < fragment.length) {
      out += " ";
      i++;
    } else if (ch === "*" && i + 1 < fragment.length) {
      i++;
    } else if (ch === "[") {
      const end = fragment.indexOf("]", i);
      const tag = fragment.slice(i + 1, end < 0 ? undefined : end);
      if (tag.startsWith("$")) out += tag.slice(1).split("-")[0];
      i = end < 0 ? fragment.length : end;
    } else if (!"#0?,.".includes(ch)) {
      out += ch;
    }
  }
  return out;
}

function parseSection(section: string): Section {
  const digitsAt = section.search(/[#0?]/);
  if (digitsAt < 0) {
    return { prefix: literal(section), suffix: "", decimals: 0, thousands: false, percent: section.includes("%"), hasDigits: false };
  }
  let end = digitsAt;
  while (end < section.length && "#0?,.".includes(section[end])) end++;
  const body = section.slice(digitsAt, end);
  const dot = body.indexOf(".");
  const decimals = dot < 0 ? 0 : body.slice(dot + 1).replace(/[^0#?]/g, "").length;
  return {
    prefix: literal(section.slice(0, digitsAt)),
    suffix: literal(section.slice(end)),
    decimals,
    thousands: body.slice(0, dot < 0 ? undefined : dot).includes(","),
    percent: section.includes("%"),
    hasDigits: true,
  };
}

function generalNumber(value: number): string {
  if (value === 0) return "0";
  const magnitude = Math.abs(value);
  if (magnitude >= 1e11 || magnitude < 1e-9) return value.toExponential(5).replace(/\.?0+e/, "E").replace("e", "E");
  return String(Number(value.toPrecision(10)));
}

/** Excel serial (1900 system with the leap-year bug) to ISO date. */
function serialToIso(serial: number): string {
  const whole = Math.floor(serial);
  const days = whole > 59 ? whole - 1 : whole; // serial 60 is the phantom 1900-02-29
  if (whole === 60) return "1900-02-29";
  const ms = Date.UTC(1899, 11, 31) + days * 86_400_000;
  const date = new Date(ms);
  const iso = date.toISOString().slice(0, 10);
  const fraction = serial - whole;
  if (fraction <= 0) return iso;
  const seconds = Math.round(fraction * 86_400);
  const hh = String(Math.floor(seconds / 3600)).padStart(2, "0");
  const mm = String(Math.floor((seconds % 3600) / 60)).padStart(2, "0");
  return `${iso} ${hh}:${mm}`;
}

function isDateFormat(format: string): boolean {
  const bare = format
    .replace(/"[^"]*"/g, "")
    .replace(/\[[^\]]*\]/g, "")
    .replace(/\\./g, "")
    .replace(/_./g, "")
    .replace(/\*./g, "");
  if (/general/i.test(bare)) return false;
  return /[dmyhs]|am\/pm|a\/p/i.test(bare);
}

export function formatNumber(value: number, numFmt?: string): string {
  if (!Number.isFinite(value)) return String(value);
  if (numFmt === undefined || numFmt === "" || /^general$/i.test(numFmt.trim())) return generalNumber(value);
  if (isDateFormat(numFmt)) return serialToIso(value);
  const sections = splitSections(numFmt);
  const useNegative = value < 0 && sections.length > 1 && sections[1].trim() !== "";
  const useZero = value === 0 && sections.length > 2 && sections[2].trim() !== "";
  const raw = useZero ? sections[2] : useNegative ? sections[1] : sections[0];
  const section = parseSection(raw);
  if (!section.hasDigits) return section.prefix || generalNumber(value);
  const scaled = (useNegative ? Math.abs(value) : value) * (section.percent ? 100 : 1);
  const body = scaled.toLocaleString("en-US", {
    minimumFractionDigits: section.decimals,
    maximumFractionDigits: section.decimals,
    useGrouping: section.thousands,
  });
  const sign = !useNegative && scaled < 0 && body.startsWith("-") ? "-" : "";
  const digits = sign === "" ? body : body.slice(1);
  return `${sign}${section.prefix}${digits}${section.suffix}`;
}

export function formatScalar(value: CellScalar | undefined, numFmt?: string): string {
  if (value === undefined || value === null) return "";
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "number") return formatNumber(value, numFmt);
  if (typeof value === "string") return value;
  return value.code;
}

export function formatPlain(value: CellScalar | undefined): string {
  if (value === undefined) return "(none)";
  if (value === null) return "empty";
  if (typeof value === "number") return generalNumber(value);
  return formatScalar(value);
}

function isNameChar(ch: string, first: boolean): boolean {
  if (ch >= "\u00C0") return !/\s/.test(ch);
  return first ? /[A-Za-z_\\]/.test(ch) : /[A-Za-z0-9_.\\]/.test(ch);
}

/** EARS operand for a cell: `Sheet!A1`, quoting the sheet only when the grammar needs it. */
export function cellOperand(key: CellKey): string {
  const { sheet, address } = splitKey(key);
  const plain = sheet.length > 0 && [...sheet].every((ch, i) => isNameChar(ch, i === 0));
  return `${plain ? sheet : `'${sheet.replace(/'/g, "''")}'`}!${address}`;
}

export function formatCount(value: number): string {
  return value.toLocaleString("en-US");
}

/**
 * A number for a sentence: whole numbers grouped (`38,890`), others with two
 * decimals (`35,000.70`), more when two values would otherwise read the same.
 */
function readable(value: number, decimals: number): string {
  if (Number.isInteger(value)) return value.toLocaleString("en-US");
  if (Math.abs(value) < 1) return String(Number(value.toPrecision(Math.max(decimals, 4))));
  return value.toLocaleString("en-US", { minimumFractionDigits: decimals, maximumFractionDigits: decimals });
}

/** Two values of one cell, written so a difference between them stays visible. */
function pairText(a: CellScalar, b: CellScalar, numFmt?: string): [string, string] {
  if (typeof a !== "number" || typeof b !== "number") {
    const one = (value: CellScalar): string =>
      typeof value === "number" ? (numFmt === undefined ? readable(value, 2) : formatNumber(value, numFmt)) : formatScalar(value, numFmt);
    return [one(a), one(b)];
  }
  if (numFmt !== undefined) {
    const shown: [string, string] = [formatNumber(a, numFmt), formatNumber(b, numFmt)];
    if (shown[0] !== shown[1] || a === b) return shown;
  }
  let decimals = 2;
  while (decimals < 6 && a !== b && readable(a, decimals) === readable(b, decimals)) decimals++;
  return [readable(a, decimals), readable(b, decimals)];
}

export interface DropLabels {
  readonly inputLabel?: string;
  readonly outputLabel?: string;
  readonly inputFormat?: string;
  readonly outputFormat?: string;
}

/** Both points of a failed "never drops" rule: `Input: 38,890 → 50,001 · Output dropped: 35,001 → 35,000.70`. */
export function formatMonotonicDrop(pair: MonotonicPair, labels: DropLabels = {}): string {
  const [inputBefore, inputAfter] = pairText(pair.inputBefore, pair.inputAfter, labels.inputFormat);
  const [before, after] = pairText(pair.subjectBefore, pair.subjectAfter, labels.outputFormat);
  return `${labels.inputLabel ?? "Input"}: ${inputBefore} → ${inputAfter} · ${labels.outputLabel ?? "Output"} dropped: ${before} → ${after}`;
}

export function formatMs(ms: number): string {
  return ms < 1000 ? `${Math.round(ms)} ms` : `${(ms / 1000).toFixed(2)} s`;
}

export function describeDomain(domain: FuzzDomain): string {
  switch (domain.kind) {
    case "cents":
      return `${formatCount(domain.minCents / 100)} to ${formatCount(domain.maxCents / 100)} by 0.01`;
    case "integer":
      return `${formatCount(domain.min)} to ${formatCount(domain.max)} whole`;
    case "double":
    case "rate":
      return `${domain.min} to ${domain.max}`;
  }
}
