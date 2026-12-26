// The small rules of typesetting that citation styles share: how text is joined, page ranges,
// dates, capitals, links.

import type { RichSpan, RichText, Source, SourceDate } from "./types";

type Piece = string | RichSpan | RichText | undefined | false;

export const plain = (t: RichText): string => t.map((s) => s.text).join("");

/** Puts pieces together, leaving out what is missing. */
export function rich(...pieces: Piece[]): RichText {
  const out: RichText = [];
  const push = (s: RichSpan): void => {
    if (!s.text) return;
    const last = out[out.length - 1];
    if (last && !!last.italic === !!s.italic && last.link === s.link) last.text += s.text;
    else out.push({ ...s });
  };
  for (const p of pieces) {
    if (!p) continue;
    if (typeof p === "string") push({ text: p });
    else if (Array.isArray(p)) p.forEach(push);
    else push(p);
  }
  return out;
}

export const italic = (text: string | undefined): RichText => (text ? [{ text, italic: true }] : []);
export const isEmpty = (p: Piece): boolean => !p || (typeof p === "string" ? p === "" : Array.isArray(p) ? p.every((s) => !s.text) : p.text === "");

/** The pieces that are there, with `sep` between them. */
export function joined(sep: string, ...pieces: Piece[]): RichText {
  const there = pieces.filter((p) => !isEmpty(p));
  return rich(...there.flatMap((p, i) => (i ? [sep, p] : [p])));
}

const ENDS = /[.?!…]["'”’»]*$/;

/** Ends it with a full stop, unless it ends with a mark of its own. */
export function stop(p: Piece): RichText {
  const t = rich(p);
  return t.length === 0 || ENDS.test(plain(t)) ? t : rich(t, ".");
}

/** Sentences one after another: "Title. Publisher." */
export const sentences = (...pieces: Piece[]): RichText => joined(" ", ...pieces.map(stop));

/** A title in American quotation marks, which take the mark that follows inside. */
export const quoted = (title: string, mark: string): string => `“${title}${/[?!…]$/.test(title) || (mark === "." && title.endsWith(".")) ? "" : mark}”`;

// ---- pages ----

const DASH = "–";
/** Two page numbers and what is between them, or one alone: a long number is gone through once. */
const RANGE = /(\d+)(?:–(\d+))?/g;

/** "12-15" with an en dash, and nothing done to "S12" or "chapter 3-a". */
export const enDash = (pages: string): string => pages.trim().replace(/(\w)\s*(?:-{1,3}|–|—)\s*(?=\w)/g, (m, a: string) => (/[\d ivxlcdm]/i.test(a) ? `${a}${DASH}` : m));

/** How Chicago and MLA shorten the last page: 308–19, 103–4 (Chicago), 103–04 (MLA). */
export function shortRange(pages: string, how: "chicago" | "mla"): string {
  return enDash(pages).replace(RANGE, (all, from: string, to?: string) => {
    if (!to || from.length !== to.length || from.length < 3 || Number(to) <= Number(from)) return all;
    let same = 0;
    while (from[same] === to[same]) same++;
    const changed = to.length - same;
    if (how === "mla") return `${from}–${to.slice(-Math.max(2, changed))}`;
    if (Number(from) % 100 === 0) return all;
    if (Number(from) % 100 < 10) return `${from}–${to.slice(-changed)}`;
    return changed > 2 && from.length > 3 ? all : `${from}–${to.slice(-Math.max(2, changed))}`;
  });
}

/** Vancouver leaves out the digits that repeat: 284-7. */
export const shortestRange = (pages: string): string =>
  enDash(pages)
    .replace(RANGE, (all, from: string, to?: string) => {
      if (!to || from.length !== to.length || Number(to) <= Number(from)) return all;
      let same = 0;
      while (from[same] === to[same]) same++;
      return `${from}–${to.slice(same)}`;
    })
    .replace(/–/g, "-");

const isPageNumber = (s: string): boolean => /^[a-z]?\d+[a-z]?$|^[ivxlcdm]+$/i.test(s.trim());

/** "12" → "p. 12", "12-15" → "pp. 12–15"; what isn't a page number stays as typed. */
export function withPageLabel(locator: string, one: string, many: string, range: (p: string) => string = enDash): string {
  const parts = locator.trim().split(/[,;–—]|-{1,3}/).map((p) => p.trim()).filter(Boolean);
  if (parts.length === 0 || !parts.every(isPageNumber)) return locator.trim();
  return `${parts.length > 1 ? many : one}${range(locator)}`;
}

// ---- dates ----

const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const MLA_MONTHS = ["Jan.", "Feb.", "Mar.", "Apr.", "May", "June", "July", "Aug.", "Sept.", "Oct.", "Nov.", "Dec."];
const IEEE_MONTHS = ["Jan.", "Feb.", "Mar.", "Apr.", "May", "Jun.", "Jul.", "Aug.", "Sep.", "Oct.", "Nov.", "Dec."];

export const monthName = (month: number | undefined, how: "full" | "mla" | "ieee" | "nlm" = "full"): string => {
  if (!month || month < 1 || month > 12) return "";
  return how === "full" ? MONTHS[month - 1]! : how === "mla" ? MLA_MONTHS[month - 1]! : how === "ieee" ? IEEE_MONTHS[month - 1]! : MONTHS[month - 1]!.slice(0, 3);
};

const words = (...w: (string | number | undefined)[]): string => w.filter((x) => x !== undefined && x !== "").join(" ");

/** "3 August 2021" */
export const dayMonthYear = (d: SourceDate, how: "full" | "mla" = "full"): string => words(d.month ? d.day : undefined, monthName(d.month, how), d.year);
/** "August 3, 2021" */
export const monthDayYear = (d: SourceDate, how: "full" | "ieee" = "full"): string => {
  const md = words(monthName(d.month, how), d.month ? d.day : undefined);
  return md && d.year ? `${md}${d.day || how === "ieee" ? "," : ""} ${d.year}` : md || (d.year ?? "");
};
/** "2002 Jul 25" */
export const yearMonthDay = (d: SourceDate): string => words(d.year, monthName(d.month, "nlm"), d.month ? d.day : undefined);
/** "16.05.2009" */
export const dotted = (d: SourceDate): string => {
  const two = (n: number): string => String(n).padStart(2, "0");
  return [d.month && d.day ? two(d.day) : "", d.month ? two(d.month) : "", d.year ?? ""].filter(Boolean).join(".");
};

export const hasDate = (d: SourceDate | undefined): d is SourceDate => !!d && !!(d.year || d.month);

// ---- links ----

/** The DOI alone, however it was typed: "10.1000/182". */
export const bareDoi = (doi: string): string => doi.trim().replace(/^(?:https?:\/\/)?(?:dx\.)?doi\.org\//i, "").replace(/^doi:\s*/i, "");
export const doiUrl = (doi: string): string => `https://doi.org/${bareDoi(doi)}`;
const safeLink = (url: string): string | undefined => (/^https?:\/\//i.test(url) ? url : undefined);
export const linked = (url: string, text = url): RichSpan => {
  const link = safeLink(url);
  return link ? { text, link } : { text };
};
/** The best address: a DOI outlives a URL. */
export const addressOf = (s: Source): RichSpan | undefined => (s.DOI ? linked(doiUrl(s.DOI)) : s.URL ? linked(s.URL.trim()) : undefined);

// ---- capitals ----

const SMALL = new Set(
  ("a an the and but or nor for so yet as at by in of off on per to up via with from into onto upon over under about above across after against along among around before behind below beneath beside between beyond down during except inside like near outside past since through throughout till toward towards underneath until within without than vs vs.").split(" "),
);
const LATIN = /^[^Ѐ-ӿͰ-Ͽ֐-׿؀-ۿ぀-ヿ一-鿿가-힯]*$/;

const isEnglish = (text: string, language: string | undefined, documentLanguage: string | undefined): boolean => {
  if (language) return /^en\b/i.test(language);
  if (!LATIN.test(text)) return false;
  // A Latin title in a Ukrainian document is most likely English; in a German one it is German.
  return !documentLanguage || /^(en|uk|ru|be|bg|sr|mk|kk|el|he|ar|zh|ja|ko)\b/i.test(documentLanguage);
};

/** A word without the marks around it. */
export function bare(word: string, before: RegExp, after = before): string {
  const chars = [...word];
  let [from, to] = [0, chars.length];
  while (from < to && !before.test(chars[from]!)) from++;
  while (to > from && !after.test(chars[to - 1]!)) to--;
  return chars.slice(from, to).join("");
}
export const WORD = /[\p{L}\p{N}]/u;

const capital = (w: string): string => w.replace(/^([^\p{L}\p{N}]*)(\p{Ll})/u, (_, lead: string, c: string) => lead + c.toUpperCase());

/** Headline capitals, for English titles only: other languages don't use them. */
export function titleCase(text: string, language?: string, documentLanguage?: string): string {
  if (!isEnglish(text, language, documentLanguage)) return text;
  const parts = text.split(/(\s+)/);
  const last = parts.reduce((at, p, i) => (/\p{L}/u.test(p) ? i : at), 0);
  let first = true;
  return parts
    .map((w, i) => {
      if (!/\p{L}/u.test(w)) return w;
      const ends = /[:?!.—]["'”’)]*$/.test(w) && !SMALL.has(w.toLowerCase());
      const starts = first || ends || i === last;
      first = ends;
      const alone = bare(w.toLowerCase(), /\p{L}/u, /[\p{L}.]/u);
      if (/\p{Ll}\p{Lu}/u.test(w)) return w; // iPhone, mRNA
      if (!starts && SMALL.has(alone)) return /^[^\p{L}]*\p{Lu}\p{Lu}/u.test(w) ? w : w.toLowerCase();
      return w
        .split("-")
        .map((h, n) => (n > 0 && SMALL.has(h.toLowerCase()) ? h : capital(h)))
        .join("-");
    })
    .join("");
}

/** "The Use Of Sleep" → "The use of sleep". Capitals inside a word, acronyms and what is in
 *  `keep` stay; the name of a place can't be told from another word, so this is only done where
 *  a person asks for it or a BibTeX file marks its names. */
export function sentenceCase(text: string, keep: ReadonlySet<string> = new Set()): string {
  let first = true;
  return text
    .split(/(\s+)/)
    .map((w) => {
      if (!/\p{L}/u.test(w)) return w;
      const starts = first;
      first = /[:?!.]["'”’)]*$/.test(w);
      const alone = bare(w, WORD);
      if (starts || alone === "I" || keep.has(alone)) return w;
      return w
        .split("-")
        .map((h) => (/^[^\p{L}]*\p{Lu}(?:[’']*\p{Ll})*[^\p{L}]*$/u.test(h) ? h.toLowerCase() : h))
        .join("-");
    })
    .join("");
}

/** The title up to its colon: enough to name it by in the text. */
export const shortTitle = (title: string): string => title.split(/[:?!]\s|\s[—–]\s/)[0]!.trim();
