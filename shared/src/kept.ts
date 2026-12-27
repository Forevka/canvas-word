// What is left of a paragraph's text in another version of it, so that a place in the one can be found
// in the other: when an earlier version is restored while somebody writes in it.
import { common, numbered } from "./compare/sequence";

/** `length` letters that are at `was` in the old text and at `is` in the new one. */
export interface Stretch {
  was: number;
  is: number;
  length: number;
}

/** Above this only the beginning and the end are compared. A paragraph of 1,000 changed words has about four million. */
const CELLS = 4_000_000;

const WORDS = /[\p{L}\p{N}\p{M}]+|\s+|[^]/gu;

/** How much of `x` is at the beginning and at the end of `y` too, if one of them is the other with something in it. */
function halves(x: string, y: string): [first: number, last: number] | undefined {
  const short = Math.min(x.length, y.length);
  let [first, last] = [0, 0];
  while (first < short && x[first] === y[first]) first++;
  while (last < short - first && x[x.length - 1 - last] === y[y.length - 1 - last]) last++;
  if (first + last < short) return undefined;
  const inSign = (text: string, at: number): boolean => at > 0 && /[\uDC00-\uDFFF]/.test(text[at] ?? "");
  return inSign(x, first) || inSign(y, first) || inSign(x, x.length - last) || inSign(y, y.length - last) ? undefined : [first, last];
}

/** Where a word of `a` is one of `b` that somebody was writing in. */
function sameWord(a: readonly string[], b: readonly string[]): [number, number] | undefined {
  if (a.length * b.length > 10_000) return undefined;
  for (const [i, x] of a.entries()) {
    if (x.length < 3) continue;
    const j = b.findIndex((y) => y.length >= 3 && halves(x, y));
    if (j >= 0) return [i, j];
  }
  return undefined;
}

/** What two texts have in common, in order: whole words, and the two halves of one that something was put into.
 *  `left`: how much comparing may still be done, for several texts together. */
export function stretchesIn(before: string, after: string, left = { cells: CELLS }): Stretch[] {
  const [a, b] = [before.match(WORDS) ?? [], after.match(WORDS) ?? []];
  const most = Math.min(a.length, b.length);
  let [head, tail] = [0, 0];
  while (head < most && a[head] === b[head]) head++;
  while (tail < most - head && a[a.length - 1 - tail] === b[b.length - 1 - tail]) tail++;
  // Spaces are everywhere: they go with the words beside them.
  const words = (all: readonly string[]): number[] => all.slice(head, all.length - tail).flatMap((w, i) => (w.trim() ? [head + i] : []));
  const [inA, inB] = [words(a), words(b)];
  const cells = inA.length * inB.length;
  let pairs: (readonly [number, number])[] = [];
  if (cells > 0 && cells <= left.cells) {
    left.cells -= cells;
    const [x, y] = numbered(inA.map((i) => a[i]!), inB.map((i) => b[i]!));
    pairs = common(x!, y!).map(([i, j]) => [inA[i]!, inB[j]!]);
  }

  const out: Stretch[] = [];
  let [i, j, was, is] = [0, 0, 0, 0];
  const add = (length: number): void => {
    const last = out.at(-1);
    if (last && last.was + last.length === was && last.is + last.length === is) last.length += length;
    else if (length > 0) out.push({ was, is, length });
    [was, is] = [was + length, is + length];
  };
  const between = (toA: number, toB: number): void => {
    const [restA, restB] = [a.slice(i, toA), b.slice(j, toB)];
    const [x, y] = [restA.join(""), restB.join("")];
    const both = halves(x, y);
    const word = both ? undefined : sameWord(restA, restB);
    if (word) {
      const at = [i + word[0], j + word[1]] as const;
      between(...at);
      between(at[0] + 1, at[1] + 1);
      return between(toA, toB);
    }
    const [endA, endB] = [was + x.length, is + y.length];
    if (both) {
      add(both[0]);
      [was, is] = [endA - both[1], endB - both[1]];
      add(both[1]);
    }
    [was, is, i, j] = [endA, endB, toA, toB];
  };
  const same = [
    ...Array.from({ length: head }, (_, k) => [k, k] as const), ...pairs,
    ...Array.from({ length: tail }, (_, k) => [a.length - tail + k, b.length - tail + k] as const),
  ];
  for (const [ai, bi] of same) {
    between(ai, bi);
    add(a[ai]!.length);
    [i, j] = [ai + 1, bi + 1];
  }
  between(a.length, b.length);
  return out;
}

/** An offset in the old text in the new one of `length` letters. Where its words are gone, it is behind what is there instead. */
export function offsetIn(stretches: readonly Stretch[], offset: number, length: number): number {
  let end = 0;
  let until = 0;
  for (const s of stretches) {
    if (offset <= until) break;
    if (offset <= s.was) return s.is;
    if (offset <= s.was + s.length) return s.is + offset - s.was;
    [until, end] = [s.was + s.length, s.is + s.length];
  }
  return offset <= until ? end : length;
}
