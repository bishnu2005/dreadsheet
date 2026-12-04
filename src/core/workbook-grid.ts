/**
 * Spatial index over the stored cells of one sheet, for range lookups that
 * cost the rows they touch plus the cells they return instead of a scan of
 * the whole sheet. Used wherever a HyperFormula range precedent is expanded
 * to model cells (Trust_Ledger, Fuzz_Engine, Instant_Scan, worker graph).
 *
 * Coordinates are 0-based, as in HyperFormula addresses. Pure TypeScript.
 */

/** One stored row: ascending columns and the value stored at each. */
interface GridRow<T> {
  readonly cols: number[];
  readonly values: T[];
}

/** First index in ascending `items` whose value is `>= target`. */
function lowerBound(items: readonly number[], target: number): number {
  let lo = 0;
  let hi = items.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (items[mid] < target) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

export class SheetGrid<T> {
  private readonly rows = new Map<number, GridRow<T>>();
  private sortedRows: number[] = [];
  private sorted = true;

  /** Adds or replaces the value at a cell. */
  set(row: number, col: number, value: T): void {
    let entry = this.rows.get(row);
    if (entry === undefined) {
      entry = { cols: [], values: [] };
      this.rows.set(row, entry);
      this.sortedRows.push(row);
      this.sorted = false;
    }
    const last = entry.cols.length - 1;
    if (last < 0 || entry.cols[last] < col) {
      entry.cols.push(col);
      entry.values.push(value);
      return;
    }
    const at = lowerBound(entry.cols, col);
    if (entry.cols[at] === col) entry.values[at] = value;
    else {
      entry.cols.splice(at, 0, col);
      entry.values.splice(at, 0, value);
    }
  }

  get(row: number, col: number): T | undefined {
    const entry = this.rows.get(row);
    if (entry === undefined) return undefined;
    const at = lowerBound(entry.cols, col);
    return entry.cols[at] === col ? entry.values[at] : undefined;
  }

  get size(): number {
    let size = 0;
    for (const entry of this.rows.values()) size += entry.cols.length;
    return size;
  }

  /**
   * Values inside the inclusive rectangle, row by row, left to right.
   * Bounds may be in any order and may be infinite (`A:A` ends at row
   * Infinity in HyperFormula); negative bounds are clamped to 0.
   */
  inRange(rowA: number, colA: number, rowB: number, colB: number): T[] {
    const r1 = Math.max(0, Math.min(rowA, rowB));
    const r2 = Math.max(rowA, rowB);
    const c1 = Math.max(0, Math.min(colA, colB));
    const c2 = Math.max(colA, colB);
    const found: T[] = [];
    if (!(r1 <= r2) || !(c1 <= c2)) return found;
    const rows = this.rowOrder();
    for (let i = lowerBound(rows, r1); i < rows.length && rows[i] <= r2; i++) {
      const entry = this.rows.get(rows[i]);
      if (entry === undefined) continue;
      for (let j = lowerBound(entry.cols, c1); j < entry.cols.length && entry.cols[j] <= c2; j++) found.push(entry.values[j]);
    }
    return found;
  }

  private rowOrder(): readonly number[] {
    if (!this.sorted) {
      this.sortedRows.sort((a, b) => a - b);
      this.sorted = true;
    }
    return this.sortedRows;
  }
}
