// The order of a numbered list that goes by the alphabet: Ukrainian sources, then the others in
// Cyrillic letters, then those in Latin ones, then the rest. The numbers in the text come from
// it, so it has to be the same for everybody: it has a table of its own and doesn't ask the
// browser, whose alphabets differ by version and put ґ before г.

import { dstuFront, dstuHeading } from "./entries";
import { creators, initials, isOthers, surname } from "./names";
import type { CitationStyleId, Source, SourceName } from "./types";

/** The Ukrainian alphabet, with the letters of the other languages where theirs have them. Those in
 *  brackets count as one. */
const CYRILLIC = "а ә б в г ґ ѓ ғ д ђ [её] є ж з ѕ и і ї й ј к ќ қ л љ м н њ ң о ө п р с т ћ у ў ұ ү ф х һ ц ч џ ш щ ъ ы ь э ю я";
const PLACE = new Map(CYRILLIC.split(" ").flatMap((letters, i) => [...letters.replace(/[[\]]/g, "")].map((ch) => [ch, String.fromCharCode(0x100 + i)] as const)));

const APOSTROPHES = /['’ʼ‘‛`´′ʹ]/g;
const LATIN = /\p{Script=Latin}/u;
const IS_CYRILLIC = /\p{Script=Cyrillic}/u;
/** Latin letters that a base letter and a mark don't make up. */
const FOLDED: Readonly<Record<string, string>> = { ł: "l", ø: "o", đ: "d", ð: "d", þ: "th", ß: "ss", æ: "ae", œ: "oe", ı: "i" };

/** Ends a word, and sorts before anything in one: "Коваль Я." comes before "Ковальчук А." */
const WORD = "\u0001";
/** Ends a name, and sorts before another word of it. */
const NAME = "\u0000";

const wordsOf = (text: string): string[] => text.normalize("NFKC").toLowerCase().replace(APOSTROPHES, "").match(/[\p{L}\p{N}\p{M}]+/gu) ?? [];

/** A word as text that sorts by its code units: digits by their value, then Cyrillic, then Latin, then other letters. */
function wordKey(word: string): string {
  // "Iваненко" typed with a Latin I.
  const w = IS_CYRILLIC.test(word) ? word.replace(/i/g, "і") : word;
  let out = "";
  for (const [piece] of w.matchAll(/\d+|[^\d]/gu)) {
    if (/\d/.test(piece)) {
      const n = piece.replace(/^0+(?=\d)/, "");
      out += String.fromCharCode(0x10 + Math.min(n.length, 0xe0)) + n;
      continue;
    }
    const place = PLACE.get(piece);
    if (place) out += place;
    else if (IS_CYRILLIC.test(piece)) out += `\u0f00${piece}`;
    else if (LATIN.test(piece)) out += FOLDED[piece] ? latin(FOLDED[piece]) : latin(piece.normalize("NFD").replace(/\p{M}/gu, ""));
    else if (!/\p{M}/u.test(piece)) out += `\uf000${piece}`;
  }
  return out;
}
const latin = (letters: string): string => [...letters].map((ch) => String.fromCharCode(0x1000 + ch.codePointAt(0)!)).join("");

const keyOf = (text: string): string => wordsOf(text).map(wordKey).join(WORD);
/** With initials, as the numbered styles write them: who signs as "Олена" and as "О." is one person. */
const nameKey = (n: SourceName): string => [keyOf(surname(n)), keyOf(!n.family && !n.literal ? "" : `${initials(n.given, { dot: ".", gap: " ", hyphen: " " })} ${n.suffix ?? ""}`)].join(NAME);

const title = (s: Source): string => (s.title ?? "").replace(/^(?:an?|the)\s+/i, "");

/** "uk", "uk-UA", "uk_UA", "ukr". */
const UKRAINIAN = /^(?:uk|ukr|ukrainian)(?![a-z])/i;
/** Other languages that are written in Cyrillic letters. */
const OTHERS = /^(?:ab|av|ba|be|bel|belarusian|bg|bul|bulgarian|ce|cv|kk|kaz|ky|kir|mk|mkd|macedonian|mn|os|ru|rus|russian|sr|srp|serbian|tg|tt|udm)(?![a-z])/i;
const HAS_UKRAINIAN = /[іїєґ]/iu;
/** Letters that Ukrainian hasn't got, "и" as a word, and endings such as those of "теория" and "издание". */
const NOT_UKRAINIAN = /[ыэъёўјљњћџђѓќѕәғқңөұүһ]|(?<!\p{L})и(?!\p{L})|[нцтрсзлгд]и[яею](?!\p{L})/iu;
/** What is quoted can be in another language, as in a work about a foreign novel. */
const QUOTED = /«(?:[^«»]|«[^«»]*»)*»|“[^“”]*”|„[^„“”]*[“”]|"[^"]*"/g;

/** Whether a text in Cyrillic letters is Ukrainian, or undefined if its letters don't tell. */
function looksUkrainian(text: string | undefined): boolean | undefined {
  const all = (text ?? "").normalize("NFC");
  const own = all.replace(QUOTED, " ");
  const t = IS_CYRILLIC.test(own) ? own : all;
  return NOT_UKRAINIAN.test(t) ? false : HAS_UKRAINIAN.test(t) ? true : undefined;
}

const count = (text: string, letters: RegExp): number => text.match(new RegExp(letters, "gu"))?.length ?? 0;

/** 0 Ukrainian, 1 other Cyrillic, 2 Latin, 3 the rest. */
function groupOf(s: Source, name: string | undefined, heading: string): number {
  const first = /\p{L}[\p{L}\p{M}'’ʼ]*/u.exec(name ?? heading)?.[0];
  if (!first) return 3;
  // "XX століття" and "COVID-19 в Україні" are Ukrainian titles all the same.
  const cyrillic = IS_CYRILLIC.test(first) || (name === undefined && count(heading, IS_CYRILLIC) > count(heading, LATIN));
  if (!cyrillic) return LATIN.test(first) ? 2 : 3;
  const language = s.language ?? "";
  if (UKRAINIAN.test(language)) return 0;
  if (OTHERS.test(language)) return 1;
  // Any other language may only be what Word was set to.
  return (looksUkrainian(s.title) ?? looksUkrainian(s.containerTitle) ?? looksUkrainian(name)) === false ? 1 : 0;
}

interface Place {
  group: number;
  /** What the entry begins with: its authors, or its title. */
  heading: string;
  year: string;
  title: string;
}

/** More names than this aren't compared. */
const MAX_COMPARED = 100;

function placeOf(s: Source, style: CitationStyleId): Place {
  const names = (style === "dstu" ? dstuFront(s) : creators(s).names).filter((n) => !isOthers(n)).slice(0, MAX_COMPARED);
  const heading = names.length ? "" : style === "dstu" ? dstuHeading(s) : title(s);
  return {
    group: groupOf(s, names[0] && surname(names[0]), heading),
    heading: names.length ? names.map(nameKey).join(NAME) : keyOf(heading),
    year: keyOf(s.year ?? ""),
    title: keyOf(title(s)),
  };
}

const by = (a: string, b: string): number => (a < b ? -1 : a > b ? 1 : 0);

/** By the alphabet: the author, then the year, then the title. */
export function byAlphabet(sources: readonly Source[], style: CitationStyleId): Source[] {
  return sources
    .map((s) => ({ s, at: placeOf(s, style) }))
    .sort(({ s: a, at: x }, { s: b, at: y }) =>
      // Work without a date comes first, as in the styles that name the author.
      x.group - y.group || by(x.heading, y.heading) || by(x.year, y.year) || (a.month ?? 0) - (b.month ?? 0) || (a.day ?? 0) - (b.day ?? 0) || by(x.title, y.title) || by(a.tag, b.tag))
    .map(({ s }) => s);
}
