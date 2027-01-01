// Which block (or table row) of one document is which of the other.

import type { Block, ImageBlock, Run, TableRow } from "../model/document";
import { BIBLIOGRAPHY_BLOCK, listsAll } from "../citations/derive";
import { common, numbered, onceInBoth, type Pair } from "./sequence";
import { formulaKey, plainText } from "./text";

export interface Alignable {
  /** Two of them with the same key say the same. */
  key: string;
  words: ReadonlyMap<string, number>;
  /** How many words there are. */
  size: number;
  /** Only alike if this is the same. */
  sort: string;
  /** Alike for this alone, added to what the words say. */
  bonus?: string;
}

/** From here on, two things are versions of one another. */
const ALIKE = 0.5;
/** Pairs to weigh; beyond that only what is the same counts. */
const WEIGH_LIMIT = 200_000;
/** And words to look up for that. */
const WORDS_LIMIT = 40_000_000;

export function bagOf(text: string): { words: Map<string, number>; size: number } {
  const words = new Map<string, number>();
  let size = 0;
  for (const [w] of text.toLowerCase().matchAll(/[\p{L}\p{M}\p{N}]+/gu)) {
    words.set(w, (words.get(w) ?? 0) + 1);
    size++;
  }
  return { words, size };
}

export function sharedWords(a: ReadonlyMap<string, number>, b: ReadonlyMap<string, number>): number {
  if (a.size > b.size) return sharedWords(b, a);
  let n = 0;
  for (const [w, count] of a) n += Math.min(count, b.get(w) ?? 0);
  return n;
}

export function likeness(a: Alignable, b: Alignable): number {
  if (a.sort !== b.sort) return 0;
  const extra = a.bonus && a.bonus === b.bonus ? 0.3 : 0;
  if (a.size === 0 || b.size === 0) return extra;
  const both = sharedWords(a.words, b.words);
  const least = Math.min(a.size, b.size);
  // A paragraph that lost its second half, or got one, is still that paragraph.
  const part = least >= 6 && both / least >= 0.85 ? ALIKE + 0.05 : 0;
  return Math.max((2 * both) / (a.size + b.size), part) + extra;
}

/** Whether there aren't too many of them to hold each against each. */
export function canWeigh(a: readonly Alignable[], b: readonly Alignable[]): boolean {
  const words = (list: readonly Alignable[]): number => list.reduce((n, x) => n + x.words.size, 0);
  return a.length * b.length <= WEIGH_LIMIT && Math.min(b.length * words(a), a.length * words(b)) <= WORDS_LIMIT;
}

/** Pairs that are the same or alike, in order in both. */
export function align(a: readonly Alignable[], b: readonly Alignable[]): Pair[] {
  const [ka, kb] = numbered(a.map((x) => x.key), b.map((x) => x.key)) as [Int32Array, Int32Array];
  const out: Pair[] = [];
  const same = (i: number, j: number): boolean => ka[i] === kb[j];
  const within = (a0: number, a1: number, b0: number, b1: number, divide: boolean): void => {
    while (a0 < a1 && b0 < b1 && same(a0, b0)) out.push([a0++, b0++]);
    let tail = 0;
    while (a1 - tail > a0 && b1 - tail > b0 && same(a1 - tail - 1, b1 - tail - 1)) tail++;
    const [aEnd, bEnd] = [a1 - tail, b1 - tail];
    if (a0 < aEnd && b0 < bEnd) {
      const fixed = divide ? onceInBoth(ka, a0, aEnd, kb, b0, bEnd).filter(([i]) => a[i]!.size > 0) : [];
      if (fixed.length > 0) {
        let [i, j] = [a0, b0];
        for (const [ai, bi] of fixed) {
          within(i, ai, j, bi, true);
          out.push([ai, bi]);
          [i, j] = [ai + 1, bi + 1];
        }
        within(i, aEnd, j, bEnd, true);
      } else if (canWeigh(a.slice(a0, aEnd), b.slice(b0, bEnd))) weigh(a, a0, aEnd, b, b0, bEnd, same, out);
      else {
        let [i, j] = [a0, b0];
        const step = (ai: number, bi: number): void => {
          if (canWeigh(a.slice(i, ai), b.slice(j, bi))) weigh(a, i, ai, b, j, bi, same, out);
          [i, j] = [ai + 1, bi + 1];
        };
        for (const [ai, bi] of common(ka.subarray(a0, aEnd), kb.subarray(b0, bEnd))) {
          step(a0 + ai, b0 + bi);
          out.push([a0 + ai, b0 + bi]);
        }
        step(aEnd, bEnd);
      }
    }
    for (let k = 0; k < tail; k++) out.push([aEnd + k, bEnd + k]);
  };
  within(0, a.length, 0, b.length, true);
  return out;
}

/** The pairs that are most alike in total. */
function weigh(a: readonly Alignable[], a0: number, a1: number, b: readonly Alignable[], b0: number, b1: number, same: (i: number, j: number) => boolean, out: Pair[]): void {
  const [n, m] = [a1 - a0, b1 - b0];
  const width = m + 1;
  const best = new Float32Array((n + 1) * width);
  const worth = new Float32Array(n * m);
  for (let i = n - 1; i >= 0; i--) {
    for (let j = m - 1; j >= 0; j--) {
      const [x, y] = [a[a0 + i]!, b[b0 + j]!];
      let w = 0;
      // What is the same holds all the more the longer it is, and an empty line hardly at all.
      if (same(a0 + i, b0 + j)) w = x.size > 0 ? 1 + Math.min(x.size, 20) / 20 : 0.05;
      else {
        const like = likeness(x, y);
        if (like >= ALIKE) w = like;
      }
      worth[i * m + j] = w;
      const at = i * width + j;
      best[at] = Math.max(best[at + width]!, best[at + 1]!, w > 0 ? w + best[at + width + 1]! : 0);
    }
  }
  for (let i = 0, j = 0; i < n && j < m; ) {
    const at = i * width + j;
    const w = worth[i * m + j]!;
    if (w > 0 && best[at]! <= w + best[at + width + 1]! + 1e-4) out.push([a0 + i++, b0 + j++]);
    else if (best[at + width]! >= best[at + 1]!) i++;
    else j++;
  }
}

// ---- what blocks and rows say ---------------------------------------------------------------

export const columnsOf = (row: TableRow): string => row.cells.map((c) => `${c.colSpan ?? 1}x${c.rowSpan ?? 1}`).join(",");

type TextOf = (runs: readonly Run[]) => string;

export function textOfBlocks(blocks: readonly Block[], textOf: TextOf = plainText): string {
  return blocks.map((b): string => {
    if (b.kind === "paragraph") return textOf(b.runs);
    if (b.kind === "table") return b.rows.map((r) => textOfRow(r, textOf)).join("\n");
    return b.kind === "shape" ? textOfBlocks(b.text?.blocks ?? [], textOf) : "";
  }).join("\n");
}
export const textOfRow = (row: TableRow, textOf: TextOf = plainText): string => row.cells.map((c) => textOfBlocks(c.blocks, textOf)).join("\t");

export function describeBlock(b: Block, imageKey: (b: ImageBlock) => string, textOf: TextOf): Alignable {
  const none = { words: new Map<string, number>(), size: 0 };
  switch (b.kind) {
    case "paragraph": {
      const text = textOf(b.runs);
      return { key: `p ${text}`, sort: "p", ...bagOf(text) };
    }
    case "table": {
      const text = b.rows.map((r) => textOfRow(r, textOf)).join("\n");
      return { key: `t ${b.rows.map(columnsOf).join(";")} ${text}`, sort: "t", bonus: String(Math.max(0, ...b.rows.map((r) => r.cells.length))), ...bagOf(text) };
    }
    case "image":
      return { key: `i ${imageKey(b)}`, sort: "i", ...none, size: 1 };
    case "equation":
      return { key: `e ${formulaKey(b.equation.root)}`, sort: "e", ...none, size: 1 };
    case "custom":
      return { key: `c ${b.customType} ${b.customType === BIBLIOGRAPHY_BLOCK ? listsAll(b) : JSON.stringify(b.data)}`, sort: "c", ...none, size: 1 };
    case "shape":
      return { key: `s ${JSON.stringify([b.geometry, b.group?.children.length])} ${textOfBlocks(b.text?.blocks ?? [], textOf)}`, sort: "s", ...none, size: 1 };
  }
}

export function describeRow(row: TableRow, imageKey: (b: ImageBlock) => string, textOf: TextOf): Alignable {
  const cells = row.cells.map((c) => c.blocks.map((b) => describeBlock(b, imageKey, textOf).key).join("\n"));
  const first = row.cells[0] ? textOfBlocks(row.cells[0].blocks, textOf).trim() : "";
  return { key: `${columnsOf(row)} ${cells.join("\t")}`, sort: columnsOf(row), bonus: first, ...bagOf(textOfRow(row, textOf)) };
}
