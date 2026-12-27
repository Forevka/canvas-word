// The words of a paragraph, and which of them are the same in two versions of it.

import type { CharStyle, FieldDef, Paragraph, Run } from "../model/document";
import { itemsOf } from "../citations/clean";
import { buildInstruction } from "../fieldEval";
import { isDerivedField } from "../references";
import { common, numbered } from "./sequence";

export interface Token {
  text: string;
  /** What has to be the same for two of them to be the same. */
  key: string;
  /** In UTF-16 units, in its paragraph's text. */
  start: number;
  end: number;
  /** Which of the paragraphs it is in. */
  para: number;
  /** The end of a paragraph. */
  mark?: boolean;
}

/** A word or a number (3.50, 10,000 and it's are one), white space, or one other character. */
const WORD = /[\p{L}\p{M}\p{N}_]+(?:[.,'’][\p{L}\p{M}\p{N}_]+)*|\s+|[^\p{L}\p{M}\p{N}_\s]/gu;

/** How notes and fields are recognized, where their text (a number) doesn't tell. */
export interface TokenKeys {
  note(kind: "footnote" | "endnote", id: string): string;
  field(id: string): FieldDef | undefined;
  /** What an object of another program holds: all that is said of it here is what kind it is. */
  object(id: string): string;
}

/** Fields that say something else in every copy without anybody having changed them. */
const COMPUTED = new Set(["PAGE", "NUMPAGES", "PAGEREF", "DATE", "TIME", "SECTIONPAGES"]);
const isComputed = (def: FieldDef | undefined): boolean => COMPUTED.has(def?.name ?? "") || isDerivedField(def?.spec);

const atomOf = (style: CharStyle): unknown => style.footnoteRef ?? style.endnoteRef ?? style.fieldId ?? style.equation ?? style.symbol;

export function tokensOf(p: Paragraph, para: number, keys: TokenKeys): Token[] {
  const out: Token[] = [];
  let at = 0;
  for (let i = 0; i < p.runs.length; ) {
    const { style } = p.runs[i]!;
    const atom = atomOf(style);
    let text = p.runs[i++]!.text;
    while (i < p.runs.length && atomOf(p.runs[i]!.style) === atom) text += p.runs[i++]!.text;
    if (atom === undefined) {
      for (const m of text.matchAll(WORD)) out.push({ text: m[0], key: m[0], start: at + m.index, end: at + m.index + m[0].length, para });
    } else if (text) {
      out.push({ text, key: `\u0000${atomKey(style, text, keys)}`, start: at, end: at + text.length, para });
    }
    at += text.length;
  }
  return out;
}

function atomKey(style: CharStyle, text: string, keys: TokenKeys): string {
  if (style.footnoteRef !== undefined) return keys.note("footnote", style.footnoteRef);
  if (style.endnoteRef !== undefined) return keys.note("endnote", style.endnoteRef);
  if (style.fieldId !== undefined) {
    const def = keys.field(style.fieldId);
    // A file says more of a citation than what it cites: its language, and that no title takes the author's place.
    const spec = def?.spec;
    if (spec?.type === "CITATION") return `field${buildInstruction({ type: spec.type, items: itemsOf(spec).map((it) => (it.suppressAuthor ? { ...it, suppressTitle: false } : it)) })}`;
    // Which look the result keeps when Word updates it is not a change of the text.
    const code = def?.instruction.replace(/\\\*\s*(?:CHAR|MERGE)FORMAT\b/gi, "").trim().replace(/\s+/g, " ") ?? "";
    return isComputed(def) ? `field ${code}` : `field ${code} ${text}`;
  }
  if (style.equation?.object) return `object ${keys.object(style.equation.object.objectRef)}`;
  return style.equation ? `formula ${formulaKey(style.equation.root)}` : JSON.stringify(style.symbol) + text;
}

/** What a formula says, however its parts are grouped. */
export function formulaKey(node: unknown): string {
  if (Array.isArray(node)) return node.map(formulaKey).join(" ");
  if (typeof node !== "object" || node === null) return "";
  const { type, text, ...parts } = node as Record<string, unknown>;
  if (typeof text === "string") return text;
  const inside = Object.keys(parts).sort().map((k) => formulaKey(parts[k])).filter(Boolean).join(" ");
  return type === "row" ? inside : `${String(type)}(${inside})`;
}

export interface Hunk {
  same: boolean;
  a: Token[];
  b: Token[];
}

/** Stretches that are the same and stretches that aren't, by turns. */
export function compareTokens(a: Token[], b: Token[]): Hunk[] {
  const [ka, kb] = numbered(a.map((t) => t.key), b.map((t) => t.key));
  const hunks: Hunk[] = [];
  const add = (same: boolean, as: Token[], bs: Token[]): void => {
    if (as.length + bs.length === 0) return;
    const last = hunks.at(-1);
    if (last?.same === same) (last.a.push(...as), last.b.push(...bs));
    else hunks.push({ same, a: as, b: bs });
  };
  let [i, j] = [0, 0];
  for (const [ai, bi] of common(ka!, kb!)) {
    add(false, a.slice(i, ai), b.slice(j, bi));
    add(true, [a[ai]!], [b[bi]!]);
    [i, j] = [ai + 1, bi + 1];
  }
  add(false, a.slice(i), b.slice(j));
  return readable(hunks);
}

const lengthOf = (tokens: Token[]): number => tokens.reduce((n, t) => n + (t.text.trim() ? t.text.length : 0), 0);

/** "The seller shall" → "A buyer may" has two spaces in common. Say it as one change: what is
 *  the same between two changes goes with them if it is no longer than either. */
function readable(hunks: Hunk[]): Hunk[] {
  const out = hunks.slice(0, 1);
  let lengths = hunks[0] ? [lengthOf(hunks[0].a), lengthOf(hunks[0].b)] as const : [0, 0] as const; // of the last one in `out`
  for (let k = 1; k < hunks.length; k++) {
    const [left, mid, right] = [out.at(-1)!, hunks[k]!, hunks[k + 1]];
    if (right && mid.same && !left.same && !right.same && !mid.a.some((t) => t.mark)) {
      const after = [lengthOf(right.a), lengthOf(right.b)] as const;
      const [spare, other] = [lengthOf(mid.a), lengthOf(mid.b)];
      // Next to a plain addition or removal even a space matters: "a b" → "a new b".
      const bothSides = (left.a.length + right.a.length > 0) && (left.b.length + right.b.length > 0);
      const full = left.a.length > 0 && left.b.length > 0 && right.a.length > 0 && right.b.length > 0;
      if (bothSides && spare <= Math.max(...lengths) && spare <= Math.max(...after) && (spare === 0 || full)) {
        for (const h of [mid, right]) {
          for (const t of h.a) left.a.push(t);
          for (const t of h.b) left.b.push(t);
        }
        lengths = [lengths[0] + spare + after[0], lengths[1] + other + after[1]];
        k++;
        continue;
      }
    }
    out.push(mid);
    lengths = [lengthOf(mid.a), lengthOf(mid.b)];
  }
  // A new word comes with the space after it, not with the one before.
  for (let k = 0; k < out.length - 1; k++) {
    const [h, next] = [out[k]!, out[k + 1]!];
    const own = h.a.length === 0 ? h.b : h.b.length === 0 ? h.a : [];
    if (h.same || own.length < 2 || own[0]!.text.trim() || own[0]!.mark || own[0]!.key !== next.a[0]?.key || own.some((t) => t.para !== own[0]!.para)) continue;
    const before = out[k - 1];
    const [side, last] = h.a.length === 0 ? (["b", next.b[0]!] as const) : (["a", next.a[0]!] as const);
    if (last.para !== own[0]!.para || !before?.same) continue;
    const other = side === "a" ? "b" : "a";
    before[side].push(own.shift()!);
    before[other].push(next[other].shift()!);
    own.push(next[side].shift()!);
    if (next.a.length === 0) out.splice(k + 1, 1);
  }
  return out;
}

/** The text without what fields work out: a caption that only has another number is the same. */
export const ownText = (runs: readonly Run[], field: TokenKeys["field"]): string =>
  plainText(runs.filter((r) => r.style.fieldId === undefined || !isComputed(field(r.style.fieldId))));

export const plainText = (runs: readonly Run[]): string => runs.map((r) => r.text).join("");
