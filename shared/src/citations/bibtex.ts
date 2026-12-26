// BibTeX and BibLaTeX: what reference managers and publishers' "cite this" buttons give out.

import { own } from "./clean";
import { decodeLatex, dropBraces, encodeLatex } from "./latex";
import { isOthers, OTHERS } from "./names";
import { isSource, makeTag, type ReadSources } from "./tags";
import { bare, bareDoi, sentenceCase, WORD } from "./text";
import { SOURCE_TYPES, type Source, type SourceDate, type SourceName, type SourceType } from "./types";

const TYPES: Record<string, SourceType> = {
  article: "article", book: "book", mvbook: "book", booklet: "book", manual: "book", proceedings: "book", collection: "book", inbook: "chapter", incollection: "chapter", suppbook: "chapter",
  inproceedings: "conference", conference: "conference", phdthesis: "thesis", mastersthesis: "thesis", thesis: "thesis", techreport: "report", report: "report",
  online: "webpage", electronic: "webpage", www: "webpage", standard: "standard", legislation: "law", jurisdiction: "law", legal: "law", misc: "other", unpublished: "other",
};

const MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];

interface RawEntry {
  type: string;
  key: string;
  fields: Record<string, string>;
}

/** How much a file can say by naming what it said before: names can be made of names. */
class Allowance {
  constructor(private left: number) {}
  take(length: number): boolean {
    if (length > this.left) return false;
    this.left -= length;
    return true;
  }
}

/** Splits a file into entries. What it can't make sense of is skipped, up to the next "@". */
function readEntries(text: string, repeats: Allowance): RawEntry[] {
  const strings = new Map(MONTHS.map((m, i) => [m, String(i + 1)]));
  const out: RawEntry[] = [];
  let i = 0;
  const space = (): void => {
    while (i < text.length && /[\s,]/.test(text[i]!)) i++;
  };
  /** What stands between a pair of braces (or quotes), braces inside included. */
  const group = (close: string): string => {
    const from = ++i;
    let depth = 0;
    for (; i < text.length; i++) {
      const c = text[i]!;
      if (c === "\\") i++;
      else if (depth === 0 && c === close) return text.slice(from, i++);
      else if (c === "{") depth++;
      else if (c === "}") depth--;
    }
    return text.slice(from);
  };
  const value = (): string => {
    let v = "";
    for (;;) {
      while (/\s/.test(text[i] ?? "")) i++;
      const c = text[i];
      if (c === "{") v += group("}");
      else if (c === '"') v += group('"');
      else {
        const word = /^[^\s,#{}()"=]+/.exec(text.slice(i, i + 200))?.[0] ?? "";
        i += word.length;
        const named = strings.get(word.toLowerCase());
        v += named !== undefined && repeats.take(named.length) ? named : word;
      }
      while (/\s/.test(text[i] ?? "")) i++;
      if (text[i] !== "#") return v;
      i++;
    }
  };
  while ((i = text.indexOf("@", i)) >= 0) {
    const head = /^@\s*([a-zA-Z]+)\s*([{(])/.exec(text.slice(i, i + 60));
    if (!head) {
      i++;
      continue;
    }
    const type = head[1]!.toLowerCase();
    const end = head[2] === "{" ? "}" : ")";
    i += head[0].length;
    if (type === "comment" || type === "preamble") {
      i--;
      group(end);
      continue;
    }
    let key = "";
    if (type !== "string") {
      key = /^[^,})\s]*/.exec(text.slice(i, i + 1000).trimStart())?.[0] ?? "";
      i = text.indexOf(key, i) + key.length;
    }
    const fields = Object.create(null) as Record<string, string>;
    for (;;) {
      space();
      if (i >= text.length || text[i] === end) {
        i++;
        break;
      }
      const name = /^([^\s=,{}"@]+)\s*=/.exec(text.slice(i, i + 200));
      if (!name) break; // a broken entry: the next one starts at its own "@"
      i += name[0].length;
      const v = value();
      if (type === "string") strings.set(name[1]!.toLowerCase(), v);
      else fields[name[1]!.toLowerCase()] ??= v;
    }
    if (type !== "string") out.push({ type, key, fields });
  }
  return out;
}

/** Splits at a word that stands outside braces. */
function splitOutside(text: string, at: RegExp): string[] {
  const out: string[] = [];
  let depth = 0;
  let from = 0;
  for (let i = 0; i < text.length; i++) {
    if (text[i] === "{") depth++;
    else if (text[i] === "}") depth--;
    else if (depth === 0) {
      const m = at.exec(text.slice(i, i + 12));
      if (m?.index === 0) {
        out.push(text.slice(from, i));
        from = i + m[0].length;
        i = from - 1;
      }
    }
  }
  return [...out, text.slice(from)].map((s) => s.trim());
}

function readNames(value: string | undefined): SourceName[] | undefined {
  if (!value) return undefined;
  const names = splitOutside(decodeLatex(value).replace(/\s+/g, " "), /^\s+and\s+/i).filter((n, i) => n && (i > 0 || !/^others$/i.test(n)));
  const out = names.map((n): SourceName => {
    if (/^others$/i.test(n)) return { literal: OTHERS };
    // {World Health Organization}: braces around the whole name keep it in one piece.
    if (/^\{[^{}]*\}$/.test(n)) return { literal: dropBraces(n) };
    const parts = splitOutside(n, /^,/).map(dropBraces);
    if (parts.length > 2) return { family: parts[0]!, ...(parts[2] ? { given: parts[2] } : {}), ...(parts[1] ? { suffix: parts[1] } : {}) };
    if (parts.length === 2) return { family: parts[0]!, ...(parts[1] ? { given: parts[1] } : {}) };
    const words = splitOutside(n, /^\s+/).filter(Boolean);
    if (words.length === 1) return { literal: dropBraces(words[0]!) };
    // "Ludwig van Beethoven": the family name starts with the word in small letters.
    const small = words.findIndex((w, k) => k > 0 && k < words.length - 1 && /^\p{Ll}/u.test(w));
    const at = small > 0 ? small : words.length - 1;
    return { given: dropBraces(words.slice(0, at).join(" ")), family: dropBraces(words.slice(at).join(" ")) };
  });
  return out.length ? out : undefined;
}

/** A title as BibTeX means it: capitals outside braces are the style's to choose, those inside
 *  stay. Only a file that uses the braces is taken at its word; most don't. */
function readTitle(value: string | undefined): string | undefined {
  if (!value) return undefined;
  const text = decodeLatex(value);
  const inner = /^\s*\{([^{}]*)\}\s*$/.exec(text);
  if (inner) return dropBraces(text);
  const kept = [...text.matchAll(/\{([^{}]+)\}/g)].flatMap((m) => m[1]!.split(/\s+/)).filter((w) => /\p{Lu}/u.test(w));
  const title = dropBraces(text);
  if (kept.length === 0) return title;
  // Words that mix braces and letters, "{B}ayesian", are kept whole.
  const whole = text.split(/\s+/).filter((w) => /\{[^{}]*\p{Lu}/u.test(w)).map((w) => bare(dropBraces(w), WORD));
  return sentenceCase(title, new Set([...kept.map((w) => bare(w, WORD)), ...whole]));
}

export function readDate(text: string | undefined): SourceDate | undefined {
  const m = /^\s*(\d{4})(?:[-/](\d{1,2}))?(?:[-/](\d{1,2}))?/.exec(text ?? "");
  if (!m) return undefined;
  const month = Number(m[2]);
  const day = Number(m[3]);
  return { year: m[1]!, ...(month >= 1 && month <= 12 ? { month, ...(day >= 1 && day <= 31 ? { day } : {}) } : {}) };
}

const LANGUAGES: Record<string, string> = { english: "en", american: "en-US", british: "en-GB", ukrainian: "uk", german: "de", ngerman: "de", french: "fr", spanish: "es", italian: "it", polish: "pl", portuguese: "pt", russian: "ru", dutch: "nl", czech: "cs" };

/** Reads a `.bib` file. Entries it can't read are left out. */
export const parseBibtex = (text: string): Source[] => readBibtex(text).sources;

export function readBibtex(text: string): ReadSources {
  const repeats = new Allowance(1_000_000 + 4 * text.length);
  const entries = readEntries(text, repeats);
  const byKey = new Map(entries.map((e) => [e.key.toLowerCase(), e]));
  /** What a parent gives, and how much that is. */
  const given = new Map<RawEntry, { fields: Record<string, string>; size: number }>();
  const from = (parent: RawEntry | undefined): Record<string, string> => {
    if (!parent) return {};
    let g = given.get(parent);
    if (!g) {
      const { title } = parent.fields;
      const fields = { ...parent.fields, ...(title ? { booktitle: title } : {}) };
      given.set(parent, (g = { fields, size: Object.values(fields).reduce((n, v) => n + v.length, 0) }));
    }
    return repeats.take(g.size) ? g.fields : {};
  };
  const used = new Set<string>();
  const out: Source[] = [];
  for (const e of entries) {
    // crossref: a paper takes what it doesn't say from its proceedings.
    const parent = e.fields["crossref"] ? byKey.get(e.fields["crossref"].toLowerCase()) : undefined;
    const mine = e.fields;
    const inherited = from(parent);
    const raw = (...names: string[]): string | undefined => names.map((n) => mine[n]).find((v) => v?.trim()) ?? names.map((n) => (n === "title" || n === "author" ? undefined : own(inherited, n))).find((v) => v?.trim());
    const get = (...names: string[]): string | undefined => {
      const v = raw(...names);
      return v === undefined ? undefined : dropBraces(decodeLatex(v)) || undefined;
    };
    let type = own(TYPES, e.type) ?? "other";
    const url = raw("url", "howpublished")?.match(/https?:\/\/[^\s{}]+/)?.[0]?.replace(/\\([_%&#~])/g, "$1");
    // As `toBibtex` writes what BibTeX has no type for.
    const said = get("entrysubtype") as SourceType | undefined;
    const known = type === "other" && !!said && SOURCE_TYPES.includes(said);
    if (known) type = said;
    else if (type === "other" && url && !get("journal", "journaltitle", "publisher", "booktitle")) type = "webpage";
    const date = readDate(get("date")) ?? {};
    const monthText = get("month")?.toLowerCase();
    const month = date.month ?? (monthText ? (/^\d+$/.test(monthText) ? Number(monthText) : MONTHS.findIndex((m) => monthText.startsWith(m)) + 1) : 0);
    const day = date.day ?? Number(get("day") ?? /\b(\d{1,2})\b/.exec(/[a-z]/.test(monthText ?? "") ? monthText! : "")?.[1] ?? 0);
    const eprint = get("eprint");
    const arxiv = eprint && /arxiv/i.test(get("archiveprefix", "eprinttype") ?? "") ? eprint : undefined;
    // Not text: "--" is no dash in it.
    const doi = raw("doi")?.replace(/[\\{}]/g, "").trim() || /doi\.org\/(10\.\S+)/i.exec(url ?? "")?.[1];
    const title = readTitle(mine["title"]);
    const subtitle = readTitle(mine["subtitle"]);
    const accessed = readDate(get("urldate", "lastchecked"));
    const genre =
      e.type === "mastersthesis" ? (get("type") ?? "Master's thesis") : e.type === "phdthesis" ? get("type") : get("type")?.replace(/^phdthesis$/i, "PhD thesis").replace(/^mathesis$/i, "Master's thesis");
    const fields: Omit<{ [K in keyof Source]: Source[K] | undefined }, "tag" | "type"> = {
      title: title && subtitle ? `${title}: ${subtitle}` : title,
      author: readNames(raw("author")),
      editor: readNames(raw("editor")),
      translator: readNames(raw("translator")),
      containerTitle: get("journal", "journaltitle", "booktitle", "maintitle") ?? (arxiv ? "arXiv" : type === "webpage" ? get(...(known ? ["organization"] : ["organization", "publisher"])) : undefined),
      publisher: type === "webpage" ? (known ? get("publisher") : undefined) : get("publisher", "school", "institution", "organization"),
      publisherPlace: get("address", "location"),
      year: date.year ?? get("year"),
      month: month >= 1 && month <= 12 ? month : undefined,
      day: month && day >= 1 && day <= 31 ? day : undefined,
      volume: get("volume"),
      issue: type === "article" ? get("number", "issue") : get("issue"),
      pages: (get("pages") ?? (type === "book" || type === "thesis" ? get("pagetotal") : undefined))?.replace(/\s*[–-]+\s*/g, "-"),
      edition: get("edition"),
      DOI: doi ? bareDoi(doi) : undefined,
      ISBN: get("isbn"),
      URL: url ?? (arxiv ? `https://arxiv.org/abs/${arxiv}` : undefined),
      accessed,
      number: (type === "article" ? get("eid", "articleno") : get("number")) ?? (arxiv ? `arXiv:${arxiv}` : undefined),
      genre,
      language: ((l) => (l ? (own(LANGUAGES, l.toLowerCase()) ?? (/^[a-z]{2}(-|$)/i.test(l) ? l : undefined)) : undefined))(get("langid", "language")),
    };
    const s = { tag: "", type } as Source;
    for (const [k, v] of Object.entries(fields)) if (v !== undefined && v !== "") (s as unknown as Record<string, unknown>)[k] = v;
    if (!isSource(s)) continue;
    s.tag = makeTag(s, used, e.key);
    used.add(s.tag);
    out.push(s);
  }
  return { sources: out, skipped: entries.length - out.length };
}

const TO_BIBTEX: Record<SourceType, string> = { book: "book", chapter: "incollection", article: "article", conference: "inproceedings", thesis: "phdthesis", report: "techreport", webpage: "misc", standard: "misc", law: "misc", other: "misc" };

/** Writes a `.bib` file that every reference manager reads. */
export function toBibtex(sources: Iterable<Source>): string {
  const used = new Set<string>();
  const out: string[] = [];
  for (const s of sources) {
    const type = s.type === "thesis" && /master|магіст/i.test(s.genre ?? "") ? "mastersthesis" : TO_BIBTEX[s.type];
    const key = makeTag(s, used, s.tag);
    used.add(key);
    const people = (names: SourceName[] | undefined): string | undefined =>
      names?.map((n, i) => (i > 0 && isOthers(n) ? OTHERS : n.family ? [n.family, n.suffix, n.given].filter(Boolean).map((p) => encodeLatex(p!)).join(", ") : `{${encodeLatex(n.literal ?? n.given ?? "")}}`)).join(" and ");
    const text = (v: string | undefined): string | undefined => (v ? encodeLatex(v) : undefined);
    const place = type === "phdthesis" || type === "mastersthesis" ? "school" : type === "techreport" ? "institution" : "publisher";
    const date = (d: SourceDate): string => [d.year, d.month && String(d.month).padStart(2, "0"), d.month && d.day && String(d.day).padStart(2, "0")].filter(Boolean).join("-");
    const fields: [string, string | undefined][] = [
      ["entrysubtype", type === "misc" ? s.type : undefined],
      // A second pair of braces keeps the capitals as they are.
      ["title", s.title ? `{${encodeLatex(s.title)}}` : undefined],
      ["author", people(s.author)],
      ["editor", people(s.editor)],
      ["translator", people(s.translator)],
      [type === "article" ? "journal" : s.type === "webpage" ? "organization" : "booktitle", text(s.containerTitle)],
      [place, text(s.publisher)],
      ["address", text(s.publisherPlace)],
      ["year", text(s.year)],
      ["month", s.month ? MONTHS[s.month - 1] : undefined],
      ["day", s.day ? String(s.day) : undefined],
      ["volume", text(s.volume)],
      ["number", text(s.type === "article" ? s.issue : s.number)],
      ["issue", text(s.type === "article" ? undefined : s.issue)],
      ["eid", text(s.type === "article" ? s.number : undefined)],
      ["pages", s.pages?.split(/[–-]+/).map((p) => encodeLatex(p.trim())).join("--")],
      ["edition", text(s.edition)],
      ["type", text(s.genre)],
      ["doi", s.DOI ? bareDoi(s.DOI) : undefined],
      ["isbn", text(s.ISBN)],
      ["url", s.URL],
      ["urldate", s.accessed?.year ? date(s.accessed) : undefined],
      ["langid", Object.entries(LANGUAGES).find(([, l]) => l === s.language)?.[0]],
    ];
    out.push(`@${type}{${key},\n${fields.flatMap(([k, v]) => (v ? [`  ${k} = ${k === "month" ? v : `{${v}}`}`] : [])).join(",\n")}\n}\n`);
  }
  return out.join("\n");
}
