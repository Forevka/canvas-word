// What two sequences have in common, in order. Exact for sequences of ordinary length;
// longer ones are first divided at what occurs once in both.

export type Pair = [ai: number, bi: number];

/** Cells in the table of the exact method: some megabytes, and some milliseconds. */
const TABLE_LIMIT = 4_000_000;

/** Numbers for keys, so that they compare fast. */
export function numbered(...lists: readonly string[][]): Int32Array[] {
  const ids = new Map<string, number>();
  return lists.map((list) => Int32Array.from(list, (key) => {
    let id = ids.get(key);
    if (id === undefined) ids.set(key, (id = ids.size));
    return id;
  }));
}

/** The longest common subsequence, as pairs of indices. */
export function common(a: Int32Array, b: Int32Array): Pair[] {
  const out: Pair[] = [];
  between(a, 0, a.length, b, 0, b.length, out);
  return out;
}

function between(a: Int32Array, a0: number, a1: number, b: Int32Array, b0: number, b1: number, out: Pair[]): void {
  while (a0 < a1 && b0 < b1 && a[a0] === b[b0]) out.push([a0++, b0++]);
  let tail = 0;
  while (a1 - tail > a0 && b1 - tail > b0 && a[a1 - tail - 1] === b[b1 - tail - 1]) tail++;
  const [aEnd, bEnd] = [a1 - tail, b1 - tail];
  if (a0 < aEnd && b0 < bEnd) {
    if ((aEnd - a0) * (bEnd - b0) <= TABLE_LIMIT) byTable(a, a0, aEnd, b, b0, bEnd, out);
    else {
      let [i, j] = [a0, b0];
      for (const [ai, bi] of onceInBoth(a, a0, aEnd, b, b0, bEnd)) {
        if (ai < i || bi < j) continue;
        between(a, i, ai, b, j, bi, out);
        out.push([ai, bi]);
        [i, j] = [ai + 1, bi + 1];
      }
      // Without such a thing there is nothing to go by, and all of it counts as changed.
      if (i > a0 || j > b0) between(a, i, aEnd, b, j, bEnd, out);
    }
  }
  for (let k = 0; k < tail; k++) out.push([aEnd + k, bEnd + k]);
}

function byTable(a: Int32Array, a0: number, a1: number, b: Int32Array, b0: number, b1: number, out: Pair[]): void {
  const [n, m] = [a1 - a0, b1 - b0];
  const width = m + 1;
  const best = new Uint16Array((n + 1) * width);
  for (let i = n - 1; i >= 0; i--) {
    for (let j = m - 1; j >= 0; j--) {
      const at = i * width + j;
      best[at] = a[a0 + i] === b[b0 + j] ? best[at + width + 1]! + 1 : Math.max(best[at + width]!, best[at + 1]!);
    }
  }
  for (let i = 0, j = 0; i < n && j < m; ) {
    if (a[a0 + i] === b[b0 + j]) out.push([a0 + i++, b0 + j++]);
    else if (best[(i + 1) * width + j]! >= best[i * width + j + 1]!) i++;
    else j++;
  }
}

/** What occurs once in both, as far as it is in the same order. */
export function onceInBoth(a: Int32Array, a0: number, a1: number, b: Int32Array, b0: number, b1: number): Pair[] {
  const places = (list: Int32Array, from: number, to: number): Map<number, number> => {
    const at = new Map<number, number>();
    for (let i = from; i < to; i++) at.set(list[i]!, at.has(list[i]!) ? -1 : i);
    return at;
  };
  const [inA, inB] = [places(a, a0, a1), places(b, b0, b1)];
  const pairs: Pair[] = [];
  for (const [key, ai] of inA) {
    const bi = inB.get(key);
    if (ai >= 0 && bi !== undefined && bi >= 0) pairs.push([ai, bi]);
  }
  return increasing(pairs);
}

/** The most pairs (in order of their first index) whose second index only goes up. */
function increasing(pairs: Pair[]): Pair[] {
  const ends: number[] = []; // the pair with which the best run of each length ends
  const before = new Int32Array(pairs.length);
  pairs.forEach(([, bi], k) => {
    let [lo, hi] = [0, ends.length];
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (pairs[ends[mid]!]![1] < bi) lo = mid + 1;
      else hi = mid;
    }
    before[k] = lo > 0 ? ends[lo - 1]! : -1;
    ends[lo] = k;
  });
  const out: Pair[] = [];
  for (let k = ends.at(-1) ?? -1; k >= 0; k = before[k]!) out.push(pairs[k]!);
  return out.reverse();
}
