// The texts of the interface. Each part of the editor has a table in ./en, which comes with its code, and reads
// it with `reader`. Another language is one table for all of them, which is only loaded where it is chosen.
//
// The language belongs to the page, like the stylesheets do: texts are read in hundreds of places that don't know
// for which editor they write. It is not the language of the document: what is written into a document, such as
// "Figure" in a caption, goes by the document and has no place here.

/** A text by the number `n` in it. English has `one` and `other`, Ukrainian also `few` and `many`. */
export interface Plural {
  zero?: string;
  one?: string;
  two?: string;
  few?: string;
  many?: string;
  other: string;
}
/** "{name}" in it stands for what is only known when it is shown. */
export type Text = string | Plural;
export type Table = Readonly<Record<string, Text>>;

type Names<S> = S extends `${string}{${infer Name}}${infer Rest}` ? Name | Names<Rest> : never;
type ValuesOf<T> = T extends string ? Names<T> : T extends { other: infer O } ? Names<O> | "n" : never;
/** Reads one of these texts, with a value for each name in it. */
export type Reader<S extends Table> = <K extends keyof S & string>(
  key: K,
  ...values: [ValuesOf<S[K]>] extends [never] ? [] : [{ [N in ValuesOf<S[K]>]: N extends "n" ? number : string | number }]
) => string;

/** The same keys in another language. */
export type Translation<S extends Table> = { readonly [K in keyof S]: Text };

export const ENGLISH = "en-US";
let locale = ENGLISH;
let translated: Table = {};

/** What dates, numbers and plural forms of the interface go by. */
export const textLocale = (): string => locale;

/** For screen readers, and what else goes by the language of a part of the page. Nothing in English, as it always was. */
export const markLanguage = (el: HTMLElement): boolean => {
  if (locale !== ENGLISH) el.lang = locale;
  return locale !== ENGLISH;
};

/** For a time of the day, which is written as the browser does it as long as the interface is in English. */
export const chosenLocale = (): string | undefined => (locale === ENGLISH ? undefined : locale);

const plurals = new Map<string, Intl.PluralRules>();
const numbers = new Map<string, Intl.NumberFormat>();
const pluralOf = (n: number, of: string): keyof Plural => {
  let rules = plurals.get(of);
  if (!rules) plurals.set(of, (rules = new Intl.PluralRules(of)));
  return rules.select(n);
};
/** A number as people write it: "1,234.5", and "1 234,5" in Ukrainian. */
export function formatNumber(n: number, grouped = true): string {
  const key = `${locale} ${grouped}`;
  let format = numbers.get(key);
  if (!format) numbers.set(key, (format = new Intl.NumberFormat(locale, { useGrouping: grouped, maximumFractionDigits: 20 })));
  return format.format(n);
}

function fill(text: Text, of: string, values: Readonly<Record<string, string | number>> | undefined): string {
  const chosen = typeof text === "string" ? text : (text[pluralOf(Number(values?.["n"]), of)] ?? text.other);
  if (!values) return chosen;
  return chosen.replace(/\{(\w+)\}/g, (all, name: string) => {
    const v = Object.hasOwn(values, name) ? values[name] : undefined;
    return v === undefined ? all : typeof v === "number" ? formatNumber(v, false) : v;
  });
}

export function reader<const S extends Table>(english: S): Reader<S> {
  return ((key: string, values?: Record<string, string | number>) => {
    const own = Object.hasOwn(translated, key) ? translated[key] : undefined;
    return own === undefined ? fill(english[key]!, ENGLISH, values) : fill(own, locale, values);
  }) as Reader<S>;
}

/** From now on, the texts are these. What is missing in `table` is in English. */
export function useTexts(newLocale: string, table: Table): void {
  locale = newLocale;
  translated = table;
}

/** Whether any text is another than the English one. */
export const hasOwnTexts = (): boolean => Object.keys(translated).length > 0;

/** The editor waits for its texts, but not for ever. */
const WAITS_MS = 10_000;
export const inTime = <T>(loading: Promise<T>): Promise<T> => {
  let timer: ReturnType<typeof setTimeout> | undefined;
  return Promise.race([
    loading,
    new Promise<never>((_, reject) => (timer = setTimeout(() => reject(new Error(`nothing came within ${WAITS_MS / 1000} seconds`)), WAITS_MS))),
  ]).finally(() => clearTimeout(timer));
};
