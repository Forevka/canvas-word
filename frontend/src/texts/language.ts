// Choosing the language of the interface: the option `language`. Only loaded where it is given.
import type { TextKey } from "./en";
import { ENGLISH, useTexts, type Plural, type Table, type Text } from "./texts";

/** The languages that come with the editor. */
export type LanguageId = "en" | "uk";

/** Some texts of the interface, by their keys. */
export type SomeTexts = { readonly [K in TextKey]?: Text };

export interface LanguageOptions {
  /** A language tag, "pl" or "en-GB": dates, numbers and plural forms go by it. If the editor has texts in this language,
   *  it uses them. */
  locale: string;
  /** Your own texts, or a function that loads them. What is missing is as the editor has it, or else in English. */
  texts?: SomeTexts | (() => Promise<SomeTexts>);
}

const COMES_WITH_IT: Readonly<Record<string, () => Promise<Table>>> = {
  uk: () => import("./uk").then((m) => m.ukrainian),
};

const isText = (v: unknown): v is Text =>
  typeof v === "string" || (typeof v === "object" && v !== null && typeof (v as Plural).other === "string" && Object.values(v).every((form) => typeof form === "string"));

/** The editor waits for its texts, but not for ever. */
const WAITS_MS = 10_000;
const inTime = <T>(loading: Promise<T>): Promise<T> => {
  let timer: ReturnType<typeof setTimeout> | undefined;
  return Promise.race([
    loading,
    new Promise<never>((_, reject) => (timer = setTimeout(() => reject(new Error(`nothing came within ${WAITS_MS / 1000} seconds`)), WAITS_MS))),
  ]).finally(() => clearTimeout(timer));
};

/** Loads what `option` asks for. Call the result to use it from then on. It never fails: an editor in English is better than none. */
export async function loadLanguage(option: LanguageId | LanguageOptions): Promise<() => void> {
  const asked: LanguageOptions = typeof option === "string" ? { locale: option } : option;
  const warn = (what: string, e?: unknown): void => console.warn(`[wordcanvas] language "${asked.locale}": ${what}`, ...(e === undefined ? [] : [e]));
  let tag = ENGLISH;
  try {
    tag = Intl.getCanonicalLocales(asked.locale)[0] ?? ENGLISH;
  } catch (e) {
    warn("this is not a language tag.", e);
  }
  const load = async (from: Table | (() => Promise<Table>) | undefined): Promise<Table> => {
    try {
      const table = typeof from === "function" ? await inTime(from()) : from;
      return Object.fromEntries(Object.entries(table ?? {}).filter(([, v]) => isText(v)));
    } catch (e) {
      warn("its texts couldn't be loaded.", e);
      return {};
    }
  };
  const language = tag.split("-")[0]!;
  const [own, builtIn] = await Promise.all([
    load(asked.texts as Table | (() => Promise<Table>) | undefined),
    load(Object.hasOwn(COMES_WITH_IT, language) ? COMES_WITH_IT[language] : undefined),
  ]);
  const table = { ...builtIn, ...own };
  if (language !== "en" && Object.keys(table).length === 0) {
    warn("there are no texts for it, so the editor is in English.");
    tag = ENGLISH;
  }
  return () => useTexts(tag === "en" ? ENGLISH : tag, table);
}
