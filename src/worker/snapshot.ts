/**
 * Builds the compact `WorkbookSnapshot` the main thread renders from: one set
 * of parallel typed arrays per sheet and one shared string table, so a
 * 500,000-cell workbook crosses the worker boundary as transferable buffers
 * instead of millions of small objects (see docs/ARCHITECTURE.md).
 *
 * Worker side only; the main thread reads snapshots through
 * `src/components/workbook-view.ts`.
 */
import { type CellKey, type CellScalar, type CellTrustEntry, TRUST_LABELS, type TrustLabel, type WorkbookModel } from "../core/contracts";
import {
  type CellChanges,
  ERROR_CODES,
  FLAG_ENGINE_VALUE,
  FLAG_FORMULA,
  FLAG_INPUT,
  FLAG_READ_ERROR,
  KIND_BOOLEAN,
  KIND_EMPTY,
  KIND_ERROR,
  KIND_NONE,
  KIND_NUMBER,
  KIND_STRING,
  type SheetSnapshot,
  TRUST_SHIFT,
  type WorkbookSnapshot,
} from "./protocol";

const ERROR_INDEX = new Map<string, number>(ERROR_CODES.map((code, i) => [code, i]));

/** Encodes a value as (kind, number, string); `undefined` is KIND_NONE. */
export function encodeValue(value: CellScalar | undefined): { kind: number; num: number; text: string | null } {
  if (value === undefined) return { kind: KIND_NONE, num: 0, text: null };
  if (value === null) return { kind: KIND_EMPTY, num: 0, text: null };
  if (typeof value === "number") return { kind: KIND_NUMBER, num: value, text: null };
  if (typeof value === "string") return { kind: KIND_STRING, num: 0, text: value };
  if (typeof value === "boolean") return { kind: KIND_BOOLEAN, num: value ? 1 : 0, text: null };
  return { kind: KIND_ERROR, num: ERROR_INDEX.get(value.code) ?? ERROR_INDEX.get("#CALC!") ?? 8, text: null };
}

/** The standard sentence of a label, which the snapshot does not repeat per cell. */
export const STANDARD_REASONS: Readonly<Record<"Verified" | "No oracle", string>> = Object.freeze({
  Verified: "HyperFormula matches Excel's cached value.",
  "No oracle": "The file stores no cached Excel value to compare with the HyperFormula result.",
});

function needsDetail(entry: CellTrustEntry): boolean {
  if (entry.label === "Divergent" || entry.label === "Unsupported") return true;
  return entry.reason !== STANDARD_REASONS[entry.label];
}

class StringTable {
  readonly strings: string[] = [];
  private readonly index = new Map<string, number>();

  id(text: string): number {
    let found = this.index.get(text);
    if (found === undefined) {
      found = this.strings.length;
      this.strings.push(text);
      this.index.set(text, found);
    }
    return found;
  }
}

/** Buffers of every typed array in `snapshot`, for `postMessage`'s transfer list. */
export function snapshotTransfer(snapshot: WorkbookSnapshot): ArrayBuffer[] {
  const buffers: ArrayBuffer[] = [];
  for (const sheet of snapshot.sheets) {
    for (const array of [sheet.widths, sheet.rows, sheet.cols, sheet.kinds, sheet.nums, sheet.strs, sheet.formulas, sheet.fmts, sheet.flags]) {
      if (array.buffer instanceof ArrayBuffer && !buffers.includes(array.buffer)) buffers.push(array.buffer);
    }
  }
  return buffers;
}

export function changesTransfer(changes: CellChanges): ArrayBuffer[] {
  return [changes.sheets, changes.rows, changes.cols, changes.kinds, changes.nums]
    .map((array) => array.buffer)
    .filter((buffer): buffer is ArrayBuffer => buffer instanceof ArrayBuffer);
}

/**
 * The snapshot of `model` with its Trust Ledger labels and input flags.
 * `widths` holds the saved column widths per sheet name, when known.
 */
export function buildSnapshot(
  model: WorkbookModel,
  ledger: readonly CellTrustEntry[],
  inputs: Pick<ReadonlySet<CellKey>, "has" | "size">,
  widths: ReadonlyMap<string, readonly number[]> = new Map(),
): WorkbookSnapshot {
  const table = new StringTable();
  const trust = new Map<CellKey, CellTrustEntry>();
  const trustCounts = Object.fromEntries(TRUST_LABELS.map((label) => [label, 0])) as Record<TrustLabel, number>;
  const trustDetails: CellTrustEntry[] = [];
  for (const entry of ledger) {
    trust.set(`${entry.ref.sheet}!${entry.ref.address}`, entry);
    trustCounts[entry.label] += 1;
    if (needsDetail(entry)) trustDetails.push(entry);
  }

  const sheets: SheetSnapshot[] = model.sheets.map((sheet) => {
    const order = sheet.cells.map((_, i) => i);
    let sorted = true;
    for (let i = 1; i < sheet.cells.length && sorted; i++) {
      const a = sheet.cells[i - 1].ref;
      const b = sheet.cells[i].ref;
      if (a.row > b.row || (a.row === b.row && a.col >= b.col)) sorted = false;
    }
    if (!sorted) order.sort((x, y) => sheet.cells[x].ref.row - sheet.cells[y].ref.row || sheet.cells[x].ref.col - sheet.cells[y].ref.col);

    const count = sheet.cells.length;
    const rows = new Uint32Array(count);
    const cols = new Uint16Array(count);
    const kinds = new Uint8Array(count);
    const nums = new Float64Array(count);
    const strs = new Int32Array(count).fill(-1);
    const formulas = new Int32Array(count).fill(-1);
    const fmts = new Int32Array(count).fill(-1);
    const flags = new Uint8Array(count);
    order.forEach((source, i) => {
      const cell = sheet.cells[source];
      const key: CellKey = `${sheet.name}!${cell.ref.address}`;
      rows[i] = cell.ref.row;
      cols[i] = cell.ref.col;
      let flag = 0;
      let shown: CellScalar | undefined = cell.cached;
      if (cell.formula !== undefined) {
        flag |= FLAG_FORMULA;
        formulas[i] = table.id(cell.formula);
        const entry = trust.get(key);
        if (entry !== undefined) {
          flag |= (TRUST_LABELS.indexOf(entry.label) + 1) << TRUST_SHIFT;
          if (cell.cached === undefined && entry.engineValue !== undefined) {
            shown = entry.engineValue;
            flag |= FLAG_ENGINE_VALUE;
          }
        }
      }
      if (cell.readError !== undefined) {
        flag |= FLAG_READ_ERROR;
        shown = undefined;
      }
      if (inputs.has(key)) flag |= FLAG_INPUT;
      const encoded = encodeValue(shown);
      kinds[i] = encoded.kind;
      nums[i] = encoded.num;
      if (encoded.text !== null) strs[i] = table.id(encoded.text);
      if (cell.numFmt !== undefined) fmts[i] = table.id(cell.numFmt);
      flags[i] = flag;
    });
    const saved = widths.get(sheet.name) ?? [];
    return {
      name: sheet.name,
      index: sheet.index,
      rowCount: sheet.rowCount,
      columnCount: sheet.columnCount,
      merges: sheet.merges,
      widths: Float32Array.from(saved),
      count,
      rows,
      cols,
      kinds,
      nums,
      strs,
      formulas,
      fmts,
      flags,
    };
  });

  return {
    fileName: model.fileName,
    sha256: model.sha256,
    byteLength: model.byteLength,
    nonEmptyCellCount: model.nonEmptyCellCount,
    formulaCount: model.formulaCount,
    inputCount: inputs.size,
    warnings: model.warnings,
    omittedParts: model.omittedParts ?? [],
    namedRanges: model.namedRanges,
    strings: table.strings,
    sheets,
    trustCounts,
    trustDetails,
  };
}

/** Changed cells as parallel arrays; `sheetIndex` maps a sheet name to its position. */
export function buildChanges(
  changed: readonly { readonly sheet: string; readonly row: number; readonly col: number; readonly value: CellScalar }[],
  sheetIndex: ReadonlyMap<string, number>,
): CellChanges {
  const usable = changed.filter((change) => sheetIndex.has(change.sheet));
  const count = usable.length;
  const sheets = new Uint16Array(count);
  const rows = new Uint32Array(count);
  const cols = new Uint16Array(count);
  const kinds = new Uint8Array(count);
  const nums = new Float64Array(count);
  const texts: (string | null)[] = new Array<string | null>(count).fill(null);
  usable.forEach((change, i) => {
    sheets[i] = sheetIndex.get(change.sheet) ?? 0;
    rows[i] = change.row;
    cols[i] = change.col;
    const encoded = encodeValue(change.value);
    kinds[i] = encoded.kind;
    nums[i] = encoded.num;
    texts[i] = encoded.text;
  });
  return { count, sheets, rows, cols, kinds, nums, texts };
}
