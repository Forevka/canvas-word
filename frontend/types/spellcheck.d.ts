// Public types for @forevka/wordcanvas/spellcheck — a spellchecker for the editor's
// `spellcheck` option that runs in the browser, in a worker, from Hunspell dictionaries
// that your app serves. No text leaves the page.
import type { SpellcheckOptions } from "./wordcanvas";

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

/** Create a spellchecker from dictionaries. Files are fetched when first needed. It is for English:
 *  it knows no compounds, as German has, and takes too long to read dictionaries with very many word
 *  forms, such as those of Italian and Portuguese. */
export declare function localSpellcheck(opts: LocalSpellcheckOptions): LocalSpellcheck;
