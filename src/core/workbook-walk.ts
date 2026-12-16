/**
 * Memoized depth-first fold over a precedent graph, with an explicit stack so
 * a long chain (a 100,000-row running balance) cannot overflow the call
 * stack. It gives exactly what this recursion gives:
 *
 *   value(key) = memo(key) if known, else: memo(key) = provisional (the cycle
 *   guard), fold every child in `children(key)` order without
 *   short-circuiting, then memo(key) = combine(key, childValues).
 *
 * Pure TypeScript, no workbook types beyond the key.
 */
export function foldDepthFirst<K, V>(
  start: K,
  memo: Memo<K, V>,
  provisional: V,
  children: (key: K) => readonly K[],
  combine: (key: K, values: readonly V[]) => V,
): V {
  const known = memo.get(start);
  if (known !== undefined) return known;
  interface Frame {
    readonly key: K;
    readonly children: readonly K[];
    next: number;
    readonly values: V[];
  }
  memo.set(start, provisional);
  const frames: Frame[] = [{ key: start, children: children(start), next: 0, values: [] }];
  let result = provisional;
  while (frames.length > 0) {
    const frame = frames[frames.length - 1];
    if (frame.next < frame.children.length) {
      const child = frame.children[frame.next++];
      const value = memo.get(child);
      if (value !== undefined) {
        frame.values.push(value);
        continue;
      }
      memo.set(child, provisional);
      frames.push({ key: child, children: children(child), next: 0, values: [] });
      continue;
    }
    frames.pop();
    result = combine(frame.key, frame.values);
    memo.set(frame.key, result);
    frames[frames.length - 1]?.values.push(result);
  }
  return result;
}

/** What the fold remembers per key: a `Map`, or something smaller when keys are cell ids. */
export interface Memo<K, V> {
  get(key: K): V | undefined;
  set(key: K, value: V): unknown;
}
