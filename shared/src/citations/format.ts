// Citations in the text, and the list of sources with its order, numbers and year letters.
// Pure: the same sources, cited in the same order, always read the same.

import { ENTRY } from "./entries";
import { creators, familyFirstInFull, initials, isOrganisation, isPart, list, surname } from "./names";
import { isEmpty, italic, joined, plain, rich, shortRange, shortTitle, titleCase, withPageLabel } from "./text";
import { DEFAULT_CITATION_STYLE, type BibliographyEntry, type CitationItem, type CitationStyleId, type RichText, type Source } from "./types";

export type Sources = Readonly<Record<string, Source>>;

export interface FormatOptions {
  style?: CitationStyleId;
  /** The document's language tag: numbered Ukrainian citations say "с.", English ones "p.". */
  language?: string;
  /** The sources that are cited, in the order they are first cited. Without it, all of them. */
  cited?: readonly string[];
  /** Also list the sources that nothing cites. */
  all?: boolean;
}

export interface CitationFormatter {
  citation(items: readonly CitationItem[]): RichText;
  bibliography(): BibliographyEntry[];
}

/** How the styles that name the author differ. */
interface AuthorStyle {
  and: string;
  serial: "never" | "three";
  /** With more authors than this only the first is named. */
  most: number;
  etAl: RichText;
  noDate: string;
  /** Between the author and the year. */
  gap: string;
  order: "list" | "year" | "typed";
  /** Names more authors, rather than one with a letter, when two works would look the same. */
  expands: boolean;
  locator(text: string): string;
}

const AUTHOR_STYLES: Record<"apa" | "chicago" | "harvard" | "mla", AuthorStyle> = {
  apa: { and: "&", serial: "three", most: 2, etAl: rich("et al."), noDate: "n.d.", gap: ", ", order: "list", expands: true, locator: (t) => withPageLabel(t, "p. ", "pp. ") },
  chicago: { and: "and", serial: "three", most: 3, etAl: rich("et al."), noDate: "n.d.", gap: " ", order: "typed", expands: true, locator: (t) => shortRange(t, "chicago") },
  harvard: { and: "and", serial: "never", most: 3, etAl: italic("et al."), noDate: "no date", gap: ", ", order: "year", expands: false, locator: (t) => withPageLabel(t, "p. ", "pp. ") },
  mla: { and: "and", serial: "never", most: 2, etAl: rich("et al."), noDate: "", gap: " ", order: "typed", expands: false, locator: (t) => shortRange(t, "mla") },
};

const NUMBERED: Record<"ieee" | "vancouver" | "dstu", { open: string; close: string; sep: string; each: boolean; label(n: number): string }> = {
  ieee: { open: "[", close: "]", sep: ", ", each: true, label: (n) => `[${n}]` },
  vancouver: { open: "(", close: ")", sep: ",", each: false, label: (n) => `${n}.` },
  dstu: { open: "[", close: "]", sep: "; ", each: false, label: (n) => `${n}.` },
};

const isNumbered = (style: CitationStyleId): style is keyof typeof NUMBERED => style in NUMBERED;

/** Words come before what follows them, whatever the alphabet; the same for everybody, so not
 *  by the language of the browser. */
const collator = new Intl.Collator("en", { sensitivity: "base", numeric: true, ignorePunctuation: true });
const compare = (a: string, b: string): number => collator.compare(a, b) || (a < b ? -1 : a > b ? 1 : 0);

const sortTitle = (s: Source): string => (s.title ?? "").replace(/^(?:an?|the)\s+/i, "");

/** By author, then year, then title. */
function compareSources(a: Source, b: Source): number {
  const as = creators(a).names.map(familyFirstInFull);
  const bs = creators(b).names.map(familyFirstInFull);
  if (as.length === 0) as.push(sortTitle(a));
  if (bs.length === 0) bs.push(sortTitle(b));
  for (let i = 0; i < Math.min(as.length, bs.length); i++) {
    const c = compare(as[i]!, bs[i]!);
    if (c) return c;
  }
  // Work without a date comes first.
  return as.length - bs.length || compare(a.year ?? "", b.year ?? "") || (a.month ?? 0) - (b.month ?? 0) || (a.day ?? 0) - (b.day ?? 0) || compare(sortTitle(a), sortTitle(b)) || compare(a.tag, b.tag);
}

const PLAIN = { dot: "", gap: "", hyphen: "" };
const LETTERS = "abcdefghijklmnopqrstuvwxyz";
/** 0 → a, 26 → aa. */
const letterOf = (n: number): string => (n < 26 ? LETTERS[n]! : letterOf(Math.floor(n / 26) - 1) + LETTERS[n % 26]!);

/** What an item adds after its source: "p. 5, my emphasis". */
const withSuffix = (core: RichText, suffix: string | undefined): RichText => {
  const s = suffix?.trim();
  return !s ? core : rich(core, /^[,;:.)]/.test(s) ? "" : isEmpty(core) ? "" : ", ", s);
};
const withPrefix = (core: RichText, prefix: string | undefined): RichText => (prefix?.trim() ? rich(prefix.trim(), " ", core) : core);

export function createCitationFormatter(sources: Sources, options: FormatOptions = {}): CitationFormatter {
  const style = options.style ?? DEFAULT_CITATION_STYLE;
  const cited = [...new Set(options.cited ?? Object.keys(sources))].filter((tag) => sources[tag]);
  const rest = options.all ? Object.values(sources).filter((s) => !cited.includes(s.tag)).sort(compareSources) : [];
  const context = options.language ? { language: options.language } : {};
  return isNumbered(style)
    ? numbered(style, sources, [...cited.map((t) => sources[t]!), ...rest], options.language, context)
    : named(style, sources, [...cited.map((t) => sources[t]!), ...rest].sort(compareSources), context);
}

// ---- numbered ----

function numbered(style: keyof typeof NUMBERED, sources: Sources, listed: Source[], language: string | undefined, context: { language?: string }): CitationFormatter {
  const how = NUMBERED[style];
  const number = new Map(listed.map((s, i) => [s.tag, i + 1]));
  const ukrainian = style === "dstu" && !/^en\b/i.test(language ?? "");
  const page = (t: string): string => (ukrainian ? withPageLabel(t, "с. ", "с. ") : withPageLabel(t, "p. ", "pp. "));

  const citation = (items: readonly CitationItem[]): RichText => {
    interface Part { from: number; to: number; text: RichText; prefix: string }
    const bare = new Set<number>();
    const parts: Part[] = [];
    for (const it of items) {
      const n = number.get(it.tag);
      if (n === undefined) {
        parts.push({ from: Infinity, to: Infinity, text: rich(it.tag), prefix: "" });
        continue;
      }
      const volume = it.volume ? (ukrainian ? `т. ${it.volume}` : `vol. ${it.volume}`) : "";
      const where = joined(", ", volume, it.locator?.trim() ? page(it.locator) : "");
      if (where.length || it.suffix?.trim() || it.prefix?.trim()) parts.push({ from: n, to: n, text: withSuffix(joined(", ", String(n), where), it.suffix), prefix: it.prefix?.trim() ?? "" });
      else bare.add(n);
    }
    const alone = [...bare].sort((a, b) => a - b);
    for (let i = 0; i < alone.length; ) {
      let j = i;
      while (alone[j + 1] === alone[j]! + 1) j++;
      // Two in a row are as short without a dash.
      const to = j - i >= 2 ? j : i;
      const [a, b] = [alone[i]!, alone[to]!];
      parts.push({ from: a, to: b, text: rich(a === b ? String(a) : how.each ? `${a}]–[${b}` : `${a}–${b}`), prefix: "" });
      i = to + 1;
    }
    parts.sort((a, b) => a.from - b.from);
    if (how.each) return joined(how.sep, ...parts.map((p) => rich(p.prefix ? `${p.prefix} ` : "", how.open, p.text, how.close)));
    // "(1,3–5)", but words need more room: "(see 2, for more; 3, p. 7)".
    const sep = items.some((it) => it.locator?.trim() || it.volume || it.prefix?.trim() || it.suffix?.trim()) ? "; " : how.sep;
    return rich(how.open, joined(sep, ...parts.map((p) => withPrefix(p.text, p.prefix))), how.close);
  };

  return {
    citation,
    bibliography: () => listed.filter((s) => sources[s.tag]).map((s, i) => ({ tag: s.tag, label: how.label(i + 1), text: ENTRY[style](s, { ...context, yearLetter: "" }) })),
  };
}

// ---- by author ----

function named(style: keyof typeof AUTHOR_STYLES, sources: Sources, listed: Source[], context: { language?: string }): CitationFormatter {
  const how = AUTHOR_STYLES[style];
  const place = new Map(listed.map((s, i) => [s.tag, i]));
  const namesOf = new Map(listed.map((s) => [s.tag, creators(s).names]));
  const everyone = (s: Source): string => (namesOf.get(s.tag) ?? creators(s).names).map(familyFirstInFull).join("|").toLowerCase();
  const names = (s: Source): string[] => (namesOf.get(s.tag) ?? creators(s).names).map(surname);

  /** Two people of one family name are told apart by their initials. */
  const familyInitials = new Map<string, Set<string>>();
  for (const s of listed) {
    const first = namesOf.get(s.tag)![0];
    if (!first || isOrganisation(first) || !first.given) continue;
    const key = surname(first).toLowerCase();
    familyInitials.set(key, (familyInitials.get(key) ?? new Set()).add(initials(first.given, PLAIN).toLowerCase()));
  }
  const needsInitials = (s: Source): string => {
    const first = (namesOf.get(s.tag) ?? creators(s).names)[0];
    if (!first?.given || isOrganisation(first)) return "";
    const mine = initials(first.given, PLAIN).toLowerCase();
    // "J." and "J. M." are taken for one person who signs in two ways.
    const others = [...(familyInitials.get(surname(first).toLowerCase()) ?? [])];
    if (!others.some((o) => !o.startsWith(mine) && !mine.startsWith(o))) return "";
    return `${initials(first.given, { dot: ".", gap: style === "harvard" ? "" : " ", hyphen: "-" })} `;
  };

  const shown = (s: Source, count: number): string => {
    const all = names(s);
    return count >= all.length ? all.join("|").toLowerCase() : `${all.slice(0, count).join("|").toLowerCase()}|…`;
  };
  const countOf = new Map<string, number>();
  const count = (s: Source): number => {
    const known = countOf.get(s.tag);
    if (known !== undefined) return known;
    const all = names(s);
    let n = all.length <= how.most ? all.length : 1;
    if (how.expands && n < all.length) {
      const rivals = listed.filter((o) => o.tag !== s.tag && o.year === s.year && everyone(o) !== everyone(s) && names(o).length > how.most);
      while (n < all.length && rivals.some((o) => shown(o, n) === shown(s, n))) n++;
      // "et al." can't stand for one person.
      if (n === all.length - 1) n = all.length;
    }
    countOf.set(s.tag, n);
    return n;
  };

  // The letters after a year: works that would otherwise be cited in the same way.
  const letters = new Map<string, string>();
  if (style !== "mla") {
    const groups = new Map<string, Source[]>();
    for (const s of listed) {
      if (names(s).length === 0) continue;
      const key = `${how.expands ? everyone(s) : `${needsInitials(s)}${shown(s, count(s))}`}#${s.year ?? ""}`;
      groups.set(key, [...(groups.get(key) ?? []), s]);
    }
    for (const g of groups.values()) if (g.length > 1) g.forEach((s, i) => letters.set(s.tag, letterOf(i)));
  }

  const title = (s: Source): RichText => {
    const cased = style === "harvard" ? (s.title ?? "") : titleCase(s.title ?? "", s.language, context.language);
    const short = shortTitle(cased) || s.tag;
    const inQuotes = isPart(s) || (s.type === "webpage" && style !== "harvard" && style !== "apa");
    return inQuotes ? rich(style === "harvard" ? `‘${short}’` : `“${short}”`) : italic(short);
  };
  const author = (s: Source): RichText => {
    const all = names(s);
    if (all.length === 0) return title(s);
    const n = count(s);
    const first = needsInitials(s);
    const some = all.slice(0, n).map((x, i) => (i === 0 ? first + x : x));
    return n < all.length ? rich(some.join(", "), n > 1 ? ", " : " ", how.etAl) : rich(list(some, how.and, how.serial));
  };
  const year = (s: Source): string => {
    const letter = letters.get(s.tag) ?? "";
    return s.year ? s.year + letter : `${how.noDate}${letter ? (style === "harvard" ? ` ${letter}` : `-${letter}`) : ""}`;
  };
  const worksBy = new Map<string, number>();
  if (style === "mla") for (const s of listed) worksBy.set(shown(s, count(s)), (worksBy.get(shown(s, count(s))) ?? 0) + 1);

  const locator = (it: CitationItem): string => [it.volume ? `vol. ${it.volume}` : "", it.locator?.trim() ? how.locator(it.locator) : ""].filter(Boolean).join(", ");

  const mlaItem = (s: Source, it: CitationItem): RichText => {
    const byAuthor = names(s).length > 0;
    const several = byAuthor && (worksBy.get(shown(s, count(s))) ?? 0) > 1;
    const where = locator(it);
    const who = it.suppressAuthor || !byAuthor ? [] : author(s);
    // With the author named in the sentence and no page there must still be something to show.
    // With the author left out too, it is Word's way to say "nothing in its place".
    const what = ((!it.suppressTitle || it.suppressAuthor) && (several || (!byAuthor && !it.suppressAuthor))) || (who.length === 0 && !where) ? title(s) : [];
    return joined(" ", joined(", ", who, what), where);
  };

  const citation = (items: readonly CitationItem[]): RichText => {
    const known = items.filter((it) => sources[it.tag] && place.has(it.tag));
    const ordered = [...known];
    const at = (it: CitationItem): number => place.get(it.tag)!;
    if (how.order === "list") ordered.sort((a, b) => at(a) - at(b));
    else if (how.order === "year") ordered.sort((a, b) => compare(sources[a.tag]!.year ?? "", sources[b.tag]!.year ?? "") || at(a) - at(b));
    const out: RichText[] = [];
    let previous: { who: string; open: boolean } | null = null;
    for (const it of ordered) {
      const s = sources[it.tag]!;
      if (style === "mla") {
        out.push(withPrefix(withSuffix(mlaItem(s, it), it.suffix), it.prefix));
        continue;
      }
      const who = author(s);
      const when = it.suppressYear && !it.suppressAuthor ? "" : year(s);
      const where = locator(it);
      const last = out[out.length - 1];
      if (last && previous?.open && previous.who === plain(who) && !it.prefix && !it.suppressAuthor && when) {
        out[out.length - 1] = withSuffix(joined(", ", last, when, where), it.suffix);
      } else {
        // "(Author, n.d.)": Chicago has a comma only where there is no year.
        const gap = style === "chicago" && !s.year ? ", " : how.gap;
        const core = joined(", ", joined(gap, it.suppressAuthor ? "" : who, when), where);
        out.push(withPrefix(withSuffix(core, it.suffix), it.prefix));
      }
      previous = { who: plain(who), open: !where && !it.suffix && !!when && !it.suppressAuthor };
    }
    for (const it of items) if (!known.includes(it)) out.push(rich(it.tag));
    return rich("(", joined("; ", ...out), ")");
  };

  return {
    citation,
    bibliography: () => listed.map((s) => ({ tag: s.tag, text: ENTRY[style](s, { ...context, yearLetter: letters.get(s.tag) ?? "" }) })),
  };
}

/** One citation. Numbers, year letters and initials depend on what else is cited, so for more
 *  than one use `createCitationFormatter`. */
export const formatCitation = (items: readonly CitationItem[], sources: Sources, options?: FormatOptions): RichText => createCitationFormatter(sources, options).citation(items);
export const formatBibliography = (sources: Sources, options?: FormatOptions): BibliographyEntry[] => createCitationFormatter(sources, options).bibliography();

/** What the list of sources is called, in the style and the language of the document. */
export function bibliographyHeading(style: CitationStyleId, language?: string): string {
  const lang = language?.slice(0, 2).toLowerCase();
  if (style === "dstu" && lang !== "en") return "Список використаних джерел";
  if (lang && HEADINGS[lang]) return HEADINGS[lang];
  return style === "mla" ? "Works Cited" : "References";
}
const HEADINGS: Record<string, string> = {
  uk: "Список використаних джерел",
  de: "Literaturverzeichnis",
  fr: "Bibliographie",
  es: "Referencias",
  it: "Bibliografia",
  pt: "Referências",
  pl: "Bibliografia",
  nl: "Literatuurlijst",
  cs: "Seznam literatury",
  sk: "Zoznam literatúry",
  sv: "Referenser",
  ru: "Список литературы",
};
