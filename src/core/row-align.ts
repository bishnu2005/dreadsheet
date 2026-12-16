/**
 * Which row of one version of a sheet became which row of the other, from the rows' content alone.
 *
 * Every row has a hash (`key`): rows with the same hash hold the same cells. The steps, from sure to likely:
 * 1. equal rows at the start and at the end pair up
 * 2. rows whose hash occurs once in both pair up, in the longest order both versions share
 * 3. the same with the looser hash (`loose`), which ignores numbers and what a formula points at
 * 4. what is left between two pairs goes to the most alike rows; as many left on one side as on the other pair up in
 *    order (a row that was rewritten)
 *
 * The order of rows never changes: a row that moved reads as removed and added. Pure arithmetic over ids.
 */

/** One row: its cells by column, each as an interned id of its content. */
export interface RowContent {
  /** Hash of the whole row; 0 for a blank row. */
  readonly key: number;
  readonly loose: number;
  /** Columns with content, ascending, with the ids of what they hold. */
  readonly cols: readonly number[];
  readonly ids: readonly number[];
  readonly looseIds: readonly number[];
}

export const BLANK_ROW: RowContent = Object.freeze({ key: 0, loose: 0, cols: [], ids: [], looseIds: [] });

/** Rows at least this alike are versions of one row. */
const ALIKE = 0.5;
/** A leftover block is compared row by row up to this many pairs. */
const MAX_COMPARED = 250_000;

/** How alike two rows are, 0 to 1: equal cells count 1, a changed number or reference 0.5. */
export function rowLikeness(a: RowContent, b: RowContent): number {
  if (a.cols.length === 0 && b.cols.length === 0) return 0.1;
  let i = 0;
  let j = 0;
  let same = 0;
  let columns = 0;
  while (i < a.cols.length || j < b.cols.length) {
    columns++;
    const left = a.cols[i] ?? Number.POSITIVE_INFINITY;
    const right = b.cols[j] ?? Number.POSITIVE_INFINITY;
    if (left === right) {
      if (a.ids[i] === b.ids[j]) same += 1;
      else if (a.looseIds[i] === b.looseIds[j]) same += 0.5;
      i++;
      j++;
    } else if (left < right) i++;
    else j++;
  }
  return same / columns;
}

interface Pair {
  readonly a: number;
  readonly b: number;
}

/** The longest run of `pairs` (ascending in `a`) whose `b` ascends too. */
function longestAscending(pairs: readonly Pair[]): Pair[] {
  const tails: number[] = [];
  const before = new Int32Array(pairs.length).fill(-1);
  pairs.forEach((pair, i) => {
    let low = 0;
    let high = tails.length;
    while (low < high) {
      const mid = (low + high) >> 1;
      if (pairs[tails[mid]].b < pair.b) low = mid + 1;
      else high = mid;
    }
    if (low > 0) before[i] = tails[low - 1];
    tails[low] = i;
  });
  const out: Pair[] = [];
  for (let i = tails.at(-1) ?? -1; i >= 0; i = before[i]) out.push(pairs[i]);
  return out.reverse();
}

/** Pairs of the items two sequences share in order, most alike in total: `likeness` is 0 for a pair that may not be. */
export function bestPairs(n: number, m: number, likeness: (a: number, b: number) => number): Pair[] {
  const width = m + 1;
  const score = new Float64Array((n + 1) * width);
  const alike = new Float64Array(n * m);
  for (let i = n - 1; i >= 0; i--) {
    for (let j = m - 1; j >= 0; j--) {
      const own = likeness(i, j);
      alike[i * m + j] = own;
      const paired = own > 0 ? own + score[(i + 1) * width + j + 1] : 0;
      score[i * width + j] = Math.max(paired, score[(i + 1) * width + j], score[i * width + j + 1]);
    }
  }
  const pairs: Pair[] = [];
  let i = 0;
  let j = 0;
  while (i < n && j < m) {
    const own = alike[i * m + j];
    const here = score[i * width + j];
    if (own > 0 && here === own + score[(i + 1) * width + j + 1]) pairs.push({ a: i++, b: j++ });
    else if (here === score[(i + 1) * width + j]) i++;
    else j++;
  }
  return pairs;
}

/** For each row of `a` (0-based), its row in `b`, or -1 when it has none. The rows it names ascend. */
export function alignRows(a: readonly RowContent[], b: readonly RowContent[]): Int32Array {
  const pairs = new Int32Array(a.length).fill(-1);

  /** Pairs of hashes found exactly once on both sides, in shared order. */
  const anchors = (aLow: number, aHigh: number, bLow: number, bHigh: number, hash: "key" | "loose"): Pair[] => {
    const seen = new Map<number, { a: number; b: number }>();
    for (let i = aLow; i < aHigh; i++) {
      const id = a[i][hash];
      if (id !== 0) seen.set(id, { a: seen.has(id) ? -1 : i, b: -2 });
    }
    for (let j = bLow; j < bHigh; j++) {
      const entry = seen.get(b[j][hash]);
      if (entry !== undefined) entry.b = entry.b === -2 ? j : -1;
    }
    return longestAscending([...seen.values()].filter((entry) => entry.a >= 0 && entry.b >= 0).sort((x, y) => x.a - y.a));
  };

  const leftover = (aLow: number, aHigh: number, bLow: number, bHigh: number): void => {
    const n = aHigh - aLow;
    const m = bHigh - bLow;
    if (n * m > MAX_COMPARED) {
      // Too many to compare row by row: they pair up in order from the top.
      for (let k = 0; k < Math.min(n, m); k++) pairs[aLow + k] = bLow + k;
      return;
    }
    const likely = bestPairs(n, m, (i, j) => {
      const left = a[aLow + i];
      const right = b[bLow + j];
      const own = rowLikeness(left, right);
      return own >= ALIKE || (left.key === 0 && right.key === 0) ? own : 0;
    });
    let i = 0;
    let j = 0;
    for (const pair of [...likely, { a: n, b: m }]) {
      // As many rows left between two pairs on each side: rewritten rows, paired in order.
      if (pair.a - i === pair.b - j) for (; i < pair.a; i++, j++) pairs[aLow + i] = bLow + j;
      if (pair.a < n) pairs[aLow + pair.a] = bLow + pair.b;
      i = pair.a + 1;
      j = pair.b + 1;
    }
  };

  // Blocks still to align, on an explicit stack: a sheet of 100,000 rows can split into as many blocks.
  const blocks: [number, number, number, number][] = [[0, a.length, 0, b.length]];
  for (let block = blocks.pop(); block !== undefined; block = blocks.pop()) {
    let [aLow, aHigh, bLow, bHigh] = block;
    while (aLow < aHigh && bLow < bHigh && a[aLow].key === b[bLow].key) pairs[aLow++] = bLow++;
    while (aLow < aHigh && bLow < bHigh && a[aHigh - 1].key === b[bHigh - 1].key) pairs[--aHigh] = --bHigh;
    if (aLow === aHigh || bLow === bHigh) continue;
    let found = anchors(aLow, aHigh, bLow, bHigh, "key");
    if (found.length === 0) found = anchors(aLow, aHigh, bLow, bHigh, "loose");
    if (found.length === 0) {
      leftover(aLow, aHigh, bLow, bHigh);
      continue;
    }
    let i = aLow;
    let j = bLow;
    for (const pair of [...found, { a: aHigh, b: bHigh }]) {
      if (pair.a < aHigh) pairs[pair.a] = pair.b;
      blocks.push([i, pair.a, j, pair.b]);
      i = pair.a + 1;
      j = pair.b + 1;
    }
  }
  return pairs;
}
