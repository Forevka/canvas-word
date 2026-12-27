// Spellcheck: which words are looked at, what is known about them, and where a wrong one
// is on a page. The words go to the host's `check` and nowhere else.
//
// Everything starts at a page being painted: it asks for its marks, words nobody has asked
// about yet are collected, and when the answers are in the page is painted again. So a long
// document costs no more than the pages somebody looks at, and layout is never involved.

import type { CharStyle, Paragraph } from "@cw/shared";
import { textOfRuns, TOKEN } from "@cw/shared";
import { xWithinFrag, type Rect } from "../layout/geometry";
import type { Page, PlacedBlock } from "../layout/layoutTree";

/** Spelling, from whatever source you like: a service, a dictionary, the browser's extension.
 *  `language` is a tag like "en-US": the text's own, or else `language` below. */
export interface SpellcheckOptions {
  /** Return those of `words` that are misspelled. Each word is asked about once. */
  check(words: string[], language: string): string[] | Promise<string[]>;
  /** Corrections for a misspelled word, best first. Without it, none are offered. */
  suggest?(word: string, language: string): string[] | Promise<string[]>;
  /** The user added a word to the dictionary. Without it, that isn't offered. */
  addWord?(word: string, language: string): void | Promise<void>;
  /** For text that doesn't say what language it is in. Default: that of the page the editor is on, or the browser. */
  language?: string;
}

export interface Word {
  start: number;
  end: number;
  text: string;
  language: string;
}

/** Where a page's blocks are placed; tables hold more of them. */
type Placed = Pick<PlacedBlock, "blockId" | "x" | "y" | "lines" | "table">;

// Letters with their marks, joined by apostrophes. A hyphen divides: each part is a word.
const WORD = /[\p{L}\p{M}]+(?:['’][\p{L}\p{M}]+)*/gu;
/** A chunk between spaces that is an address, a path or a code rather than words. */
const NOT_PROSE = /[@\\_\d]|:\/\/|\/.*\/|\p{L}\.\p{L}/u;
/** Scripts written without spaces between words. */
const UNSPACED = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Script=Thai}\p{Script=Lao}\p{Script=Khmer}\p{Script=Myanmar}]/u;
const COMPLEX = /[\p{Script=Arabic}\p{Script=Hebrew}]/u;

/** The words of a paragraph worth checking. Like Word, it leaves out words in capitals and
 *  whatever has digits in it. */
export function wordsOf(para: Pick<Paragraph, "runs">, language: string): Word[] {
  const text = textOfRuns(para.runs).replace(TOKEN, (t) => " ".repeat(t.length)); // a page number has no letters
  const words: Word[] = [];
  const runs: { end: number; style: CharStyle }[] = [];
  let at = 0;
  for (const r of para.runs) runs.push({ end: (at += r.text.length), style: r.style });
  let run = 0;
  for (const chunk of text.matchAll(/\S+/gu)) {
    if (NOT_PROSE.test(chunk[0])) continue;
    for (const m of chunk[0].matchAll(WORD)) {
      const word = m[0];
      const start = chunk.index + m.index;
      if ([...word].length < 2 || UNSPACED.test(word) || (word === word.toLocaleUpperCase() && word !== word.toLocaleLowerCase())) continue;
      while (run < runs.length - 1 && runs[run]!.end <= start) run++;
      const style = runs[run]!.style;
      // What is hidden or not to be checked, a note's mark and what a field shows stay out of it, also in the middle of a word.
      let last = run;
      while (last < runs.length - 1 && runs[last]!.end < start + word.length) last++;
      if (runs.slice(run, last + 1).some(({ style: s }) => s.hidden || s.noProof || s.footnoteRef || s.endnoteRef || s.fieldId !== undefined)) continue;
      const own = COMPLEX.test(word) ? (style.lang?.bidi ?? style.lang?.val) : style.lang?.val;
      if (own === "zxx" || own === "x-none") continue;
      words.push({ start, end: start + word.length, text: word, language: own ?? language });
    }
  }
  return words;
}

/** A paragraph with blanks for what is suggested to go, which would be read as one word with what
 *  is there instead of it. A word that only loses letters in the middle isn't looked at. */
export function withoutDeleted(para: Paragraph, deleted: readonly { start: number; end: number }[]): Paragraph {
  const text = textOfRuns(para.runs);
  const letter = (at: number): boolean => /[\p{L}\p{M}]/u.test(text.charAt(at));
  let end = 0;
  return {
    ...para,
    runs: para.runs.map((r) => {
      const start = end;
      end += r.text.length;
      return deleted.reduce((run, d) => {
        const [from, to] = [Math.max(d.start - start, 0), Math.min(d.end - start, r.text.length)];
        if (from >= to) return run;
        return { ...run, text: run.text.slice(0, from) + (letter(d.start - 1) && letter(d.end) ? "0" : " ").repeat(to - from) + run.text.slice(to) };
      }, r);
    }),
  };
}

export interface SpellingDeps {
  paragraph(blockId: string): Paragraph | undefined;
  /** The place of the caret, if there is one: the word being typed isn't marked yet. */
  caret(): { blockId: string; offset: number } | null;
  /** Answers came in, or were taken back: paint again. */
  repaint(): void;
  defaultLanguage(): string;
}

export interface Spelling {
  setOptions(opts: SpellcheckOptions | null): void;
  readonly options: SpellcheckOptions | null;
  /** The wrong words on a page. If the page can be seen, asks about those it doesn't know,
   *  and repaints when it does. */
  marks(page: Page, seen: boolean): Rect[];
  /** The caret went somewhere: the word it was holding back may be marked now. */
  caretMoved(): void;
  /** The wrong word at a place in the text. */
  at(blockId: string, offset: number): Word | null;
  /** The next wrong word after a place, through these paragraphs in turn and round, whether or
   *  not they have been seen. Null if there is none, undefined if the options changed meanwhile.
   *  Throws if `check` does. */
  next(blockIds: string[], from: { blockId: string; offset: number }, wanted: (blockId: string, word: Word) => boolean): Promise<(Word & { blockId: string }) | null | undefined>;
  suggest(word: Word): Promise<string[]>;
  /** Stop marking a word in this editor. */
  ignore(word: Word): void;
  addWord(word: Word): Promise<void>;
  destroy(): void;
}

const key = (w: Pick<Word, "text" | "language">): string => `${w.language}\n${w.text.replaceAll("’", "'")}`;
const ASK_AFTER_MS = 200;
const MOST_AT_ONCE = 500;
/** Paragraphs looked through before asking about their words. */
const PARAGRAPHS_AT_ONCE = 40;

export function createSpelling(deps: SpellingDeps): Spelling {
  let options: SpellcheckOptions | null = null;
  let wrong = new Map<string, boolean>();
  const ignored = new Set<string>();
  let words = new WeakMap<Paragraph, Word[]>();
  let asked = new Map<string, Set<string>>();
  let timer: ReturnType<typeof setTimeout> | null = null;
  /** Answers to questions asked under earlier options are dropped. */
  let round = 0;
  /** Questions without an answer yet, and words that got none. */
  const waiting = new Set<Promise<void>>();
  let failed = new Map<string, unknown>();
  /** The word not marked because the caret is at its end. */
  let heldBack: { blockId: string; offset: number } | null = null;

  const language = (): string => options?.language ?? deps.defaultLanguage();

  const wordsIn = (blockId: string): Word[] => {
    const para = deps.paragraph(blockId);
    if (!para) return [];
    let found = words.get(para);
    if (!found) words.set(para, (found = wordsOf(para, language())));
    return found;
  };

  const isWrong = (w: Word): boolean => wrong.get(key(w)) === true && !ignored.has(key(w));

  const ask = (): void => {
    timer = null;
    const [now, opts, batch] = [round, options, asked];
    asked = new Map();
    if (!opts) return;
    for (const [lang, set] of batch) {
      const all = [...set];
      for (let i = 0; i < all.length; i += MOST_AT_ONCE) {
        const some = all.slice(i, i + MOST_AT_ONCE);
        const question: Promise<void> = (async () => {
          const bad = new Set(await opts.check(some, lang));
          if (now !== round) return;
          for (const text of some) wrong.set(key({ text, language: lang }), bad.has(text));
          if (bad.size > 0) deps.repaint();
        })().catch((err: unknown) => {
          // Not marked, and not asked again until the options change: a service that is down
          // must not be asked at every paint.
          console.warn("[canvas-word] spellcheck failed", err);
          if (now === round) for (const text of some) failed.set(key({ text, language: lang }), err);
        }).finally(() => waiting.delete(question));
        waiting.add(question);
      }
    }
  };

  const wantToKnow = (w: Word): void => {
    const k = key(w);
    if (wrong.has(k)) return;
    wrong.set(k, false);
    let set = asked.get(w.language);
    if (!set) asked.set(w.language, (set = new Set()));
    set.add(w.text.replaceAll("’", "'"));
    timer ??= setTimeout(ask, ASK_AFTER_MS);
  };

  const collect = (blocks: Placed[], pageIndex: number, seen: boolean, out: Rect[]): void => {
    const caret = deps.caret();
    for (const b of blocks) {
      if (b.table) for (const cell of b.table.rows.flatMap((r) => r.cells)) if (!cell.rotation) collect(cell.blocks, pageIndex, seen, out);
      if (b.lines.length === 0) continue;
      // A paragraph can go on over several pages.
      const here = b.lines.flatMap((l) => l.fragments).filter((f) => f.blockId === b.blockId);
      const [first, end] = [Math.min(...here.map((f) => f.startOffset)), Math.max(...here.map((f) => f.endOffset))];
      const bad = wordsIn(b.blockId).filter((w) => {
        if (w.end <= first || w.start >= end) return false;
        // Not while it is being typed. It is asked about once the caret has left.
        if (caret?.blockId === b.blockId && caret.offset === w.end) {
          if (wrong.get(key(w)) !== false) heldBack = caret;
          return false;
        }
        if (seen) wantToKnow(w);
        return isWrong(w);
      });
      if (bad.length === 0) continue;
      for (const line of b.lines) {
        for (const frag of line.fragments) {
          if (frag.equation || frag.blockId !== b.blockId) continue;
          for (const w of bad) {
            const [from, to] = [Math.max(w.start, frag.startOffset), Math.min(w.end, frag.endOffset)];
            if (from >= to) continue;
            const [x1, x2] = [xWithinFrag(frag, from), xWithinFrag(frag, to)];
            out.push({ pageIndex, x: b.x + Math.min(x1, x2), y: b.y + line.y, width: Math.abs(x2 - x1), height: line.ascent + 3 });
          }
        }
      }
    }
  };

  const forget = (): void => {
    round++;
    wrong = new Map();
    words = new WeakMap();
    asked = new Map();
    failed = new Map();
    if (timer) clearTimeout(timer);
    timer = null;
  };

  return {
    get options() {
      return options;
    },
    setOptions(next) {
      forget();
      options = next;
      deps.repaint();
    },
    marks(page, seen) {
      if (!options) return [];
      const out: Rect[] = [];
      for (const part of [page.blocks, page.header, page.footer]) if (part) collect(part, page.index, seen, out);
      return out;
    },
    caretMoved() {
      if (!heldBack) return;
      const caret = deps.caret();
      if (caret?.blockId === heldBack.blockId && caret.offset === heldBack.offset) return;
      heldBack = null;
      deps.repaint();
    },
    at(blockId, offset) {
      if (!options) return null;
      return wordsIn(blockId).find((w) => w.start <= offset && offset <= w.end && isWrong(w)) ?? null;
    },
    async next(blockIds, from, wanted) {
      const now = round;
      for (const k of failed.keys()) wrong.delete(k); // somebody wants to know: ask again
      failed.clear();
      const first = Math.max(0, blockIds.indexOf(from.blockId));
      const inTurn = [...blockIds.slice(first), ...blockIds.slice(0, first + 1)];
      for (let i = 0; i < inTurn.length; i += PARAGRAPHS_AT_ONCE) {
        const some = inTurn.slice(i, i + PARAGRAPHS_AT_ONCE);
        for (const id of some) for (const w of wordsIn(id)) wantToKnow(w);
        if (timer) clearTimeout(timer);
        ask();
        await Promise.all(waiting);
        if (now !== round || !options) return undefined;
        if (failed.size > 0) throw failed.values().next().value;
        for (const [n, blockId] of some.entries()) {
          // The first paragraph comes twice: from the place on, and at the end up to it.
          const word = wordsIn(blockId).find((w) => (i + n > 0 || blockId !== from.blockId || w.start >= from.offset) && isWrong(w) && wanted(blockId, w));
          if (word) return { ...word, blockId };
        }
      }
      return null;
    },
    async suggest(word) {
      const found = (await options?.suggest?.(word.text.replaceAll("’", "'"), word.language)) ?? [];
      // Keep the apostrophe the text uses.
      return word.text.includes("’") ? found.map((s) => s.replaceAll("'", "’")) : found;
    },
    ignore(word) {
      ignored.add(key(word));
      deps.repaint();
    },
    async addWord(word) {
      const k = key(word);
      const already = ignored.has(k);
      ignored.add(k);
      deps.repaint();
      try {
        await options?.addWord?.(word.text.replaceAll("’", "'"), word.language);
      } catch (err) {
        // Marked again, so that it can be tried again.
        if (!already) ignored.delete(k);
        deps.repaint();
        console.warn("[canvas-word] the word could not be added to the dictionary", err);
      }
    },
    destroy: forget,
  };
}
