// @forevka/wordcanvas/spellcheck — a spellchecker that runs on the user's own computer, from
// Hunspell dictionaries (.aff and .dic) that your app serves. No text leaves the page.
//
//   import { localSpellcheck } from "@forevka/wordcanvas/spellcheck";
//   new WordCanvas({ container, spellcheck: localSpellcheck({
//     dictionaries: { "en-US": { aff: "/dict/en.aff", dic: "/dict/en.dic" } },
//   }) });
//
// It works in a worker: reading a dictionary takes a good part of a second. nspell knows no compounds
// (COMPOUNDBEGIN and the like), so German won't do, and it writes out every form of every word
// when it reads a dictionary, which takes too long for Italian or Portuguese.

import type { SpellcheckOptions } from "./spellcheck";
import type { FromSpellWorker, ToSpellWorker } from "./worker";

export interface LocalDictionary {
  /** Where the page can fetch the .aff file. */
  aff: string;
  /** Where the page can fetch the .dic file. */
  dic: string;
}

export interface LocalSpellcheckOptions {
  /** By language tag. Text in "en-GB" uses "en-GB", else "en", else another "en-…".
   *  Text in a language without a dictionary isn't checked. */
  dictionaries: Record<string, LocalDictionary>;
  /** Words that are right in every language: names, terms, what the user added before. */
  words?: string[];
  /** For text that doesn't say what language it is in. */
  language?: string;
  /** The user added a word. Save it, and pass it in `words` next time. */
  onAddWord?(word: string, language: string): void;
}

export interface LocalSpellcheck extends SpellcheckOptions {
  /** Stop the worker. One spellchecker can serve several editors, so they don't do it. */
  destroy(): void;
}

/** The dictionary to use for a language, or null. */
export function dictionaryFor(language: string, available: string[]): string | null {
  const wanted = language.toLowerCase();
  const base = wanted.split("-")[0]!;
  const find = (fits: (tag: string) => boolean): string | undefined => available.find((tag) => fits(tag.toLowerCase()));
  return find((t) => t === wanted) ?? find((t) => t === base) ?? find((t) => t.split("-")[0] === base) ?? null;
}

/** How many keystrokes apart two words are. Swapping neighbouring letters is one. */
function distance(a: string, b: string): number {
  const rows = [Array.from({ length: b.length + 1 }, (_, j) => j)];
  for (let i = 1; i <= a.length; i++) {
    const row = [i];
    for (let j = 1; j <= b.length; j++) {
      let d = Math.min(rows[i - 1]![j]! + 1, row[j - 1]! + 1, rows[i - 1]![j - 1]! + (a[i - 1] === b[j - 1] ? 0 : 1));
      if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) d = Math.min(d, rows[i - 2]![j - 2]! + 1);
      row.push(d);
    }
    rows.push(row);
  }
  return rows[a.length]![b.length]!;
}

/** Likeliest first; the dictionary gives them by the alphabet. People swap letters more than
 *  they add, drop or mistake them, and rarely get the first one wrong. */
export function ranked(word: string, suggestions: string[]): string[] {
  const lower = word.toLowerCase();
  const letters = (s: string): string => [...s].sort().join("");
  const cost = (s: string): number => {
    const l = s.toLowerCase();
    return distance(lower, l) + (l[0] === lower[0] ? 0 : 0.5) - (letters(l) === letters(lower) ? 0.75 : 0) + (s !== l && word === lower ? 0.25 : 0);
  };
  return suggestions.map((s) => ({ s, c: cost(s) })).sort((a, b) => a.c - b.c).map(({ s }) => s);
}

export function localSpellcheck(opts: LocalSpellcheckOptions): LocalSpellcheck {
  const tags = Object.keys(opts.dictionaries);
  const words = new Set(opts.words ?? []);
  const waiting = new Map<number, { resolve: (words: string[]) => void; reject: (err: Error) => void }>();
  let worker: Worker | null = null;
  let lastId = 0;

  const fail = (message: string): void => {
    for (const w of waiting.values()) w.reject(new Error(message));
    waiting.clear();
    worker?.terminate();
    worker = null;
  };

  const ask = (kind: "check" | "suggest", list: string[], language: string): Promise<string[]> => {
    const tag = dictionaryFor(language, tags);
    if (tag === null) return Promise.resolve([]);
    if (!worker) {
      worker = new Worker(new URL("./worker.ts", import.meta.url), { type: "module" });
      worker.onmessage = (e: MessageEvent<FromSpellWorker>) => {
        const { id, words: found, error } = e.data;
        const w = waiting.get(id);
        waiting.delete(id);
        if (error === undefined) w?.resolve(found);
        else w?.reject(new Error(error));
      };
      worker.onerror = (e) => fail(`the spellcheck worker failed: ${e.message}`);
    }
    const { aff, dic } = opts.dictionaries[tag]!;
    // The worker has another base address than the page.
    const abs = (url: string): string => new URL(url, document.baseURI).href;
    const msg: ToSpellWorker = { id: ++lastId, kind, words: list, dictionary: { aff: abs(aff), dic: abs(dic) } };
    return new Promise((resolve, reject) => {
      waiting.set(msg.id, { resolve, reject });
      worker!.postMessage(msg);
    });
  };

  return {
    ...(opts.language !== undefined ? { language: opts.language } : {}),
    async check(list, language) {
      return (await ask("check", list, language)).filter((w) => !words.has(w));
    },
    suggest: async (word, language) => ranked(word, await ask("suggest", [word], language)),
    addWord(word, language) {
      words.add(word);
      opts.onAddWord?.(word, language);
    },
    destroy: () => fail("the spellchecker was stopped"),
  };
}
