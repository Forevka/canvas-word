// CSL-JSON: what Zotero and most web services exchange.

import { readDate } from "./bibtex";
import { own } from "./clean";
import { isSource, makeTag, type ReadSources } from "./tags";
import { bareDoi } from "./text";
import type { Source, SourceDate, SourceName, SourceType } from "./types";

const TYPES: Record<string, SourceType> = {
  book: "book", chapter: "chapter", "entry-encyclopedia": "chapter", "entry-dictionary": "chapter", entry: "chapter", "article-journal": "article", "article-magazine": "article", "article-newspaper": "article", article: "article",
  "paper-conference": "conference", thesis: "thesis", report: "report", webpage: "webpage", post: "webpage", "post-weblog": "webpage", standard: "standard", legislation: "law", bill: "law", legal_case: "law", regulation: "law",
};
const FROM: Record<SourceType, string> = {
  book: "book", chapter: "chapter", article: "article-journal", conference: "paper-conference", thesis: "thesis", report: "report", webpage: "webpage", standard: "standard", law: "legislation", other: "document",
};

type Json = Record<string, unknown>;
const str = (v: unknown): string | undefined => (typeof v === "string" ? v.replace(/<\/?(?:i|b|sup|sub|sc|span)\b[^<>]*>/gi, "").trim() || undefined : typeof v === "number" ? String(v) : Array.isArray(v) && !Array.isArray(v[0]) ? str(v[0]) : undefined);

function names(v: unknown): SourceName[] | undefined {
  if (!Array.isArray(v)) return undefined;
  const out = (v as Json[]).flatMap((n): SourceName[] => {
    if (!n || typeof n !== "object") return [];
    const family = [str(n["non-dropping-particle"]), str(n["family"])].filter(Boolean).join(" ");
    const given = [str(n["given"]), str(n["dropping-particle"])].filter(Boolean).join(" ");
    const suffix = str(n["suffix"]);
    if (family) return [{ family, ...(given ? { given } : {}), ...(suffix ? { suffix } : {}) }];
    // Crossref has "name" where CSL says "literal".
    const literal = str(n["literal"]) ?? str(n["name"]) ?? given;
    return literal ? [{ literal }] : [];
  });
  return out.length ? out : undefined;
}

function date(v: unknown): SourceDate | undefined {
  if (!v || typeof v !== "object") return undefined;
  const d = v as Json;
  const parts = Array.isArray(d["date-parts"]) ? (d["date-parts"] as unknown[])[0] : undefined;
  if (Array.isArray(parts) && parts[0] !== null && parts[0] !== undefined) {
    const [, m, day] = parts.map((p) => Number(p));
    return { year: String(parts[0]), ...(m && m >= 1 && m <= 12 ? { month: m, ...(day && day >= 1 && day <= 31 ? { day } : {}) } : {}) };
  }
  const raw = str(d["raw"]) ?? str(d["literal"]);
  if (/^\d{4}(-\d{1,2}){0,2}$/.test(raw ?? "")) return readDate(raw);
  return raw ? { year: raw } : undefined;
}

/** Reads CSL-JSON: a list of items, one item, or `{ items: [...] }`. Throws when it isn't JSON. */
export const parseCslJson = (text: string): Source[] => readCslJson(text).sources;

export function readCslJson(text: string): ReadSources {
  const data: unknown = JSON.parse(text);
  const items = Array.isArray(data) ? data : Array.isArray((data as Json | null)?.["items"]) ? ((data as Json)["items"] as unknown[]) : [data];
  const used = new Set<string>();
  const out: Source[] = [];
  for (const it of items as Json[]) {
    if (!it || typeof it !== "object") continue;
    const type = own(TYPES, str(it["type"]) ?? "") ?? "other";
    const doi = str(it["DOI"]);
    const container = str(it["container-title"]);
    const number = str(it["number"]) ?? str(it["article-number"]);
    const all: Partial<Record<keyof Source, unknown>> = {
      title: str(it["title"]), author: names(it["author"]), editor: names(it["editor"]), translator: names(it["translator"]), containerTitle: container ?? str(it["event-title"]),
      publisher: str(it["publisher"]), publisherPlace: str(it["publisher-place"]), ...date(it["issued"]), volume: str(it["volume"]), issue: str(it["issue"]), pages: str(it["page"]) ?? str(it["number-of-pages"]),
      edition: str(it["edition"]), DOI: doi ? bareDoi(doi) : undefined, ISBN: str(it["ISBN"]), URL: str(it["URL"]), accessed: date(it["accessed"]), number, genre: str(it["genre"]), language: str(it["language"]),
    };
    const s = { tag: "", type } as Source;
    for (const [k, v] of Object.entries(all)) if (v !== undefined) (s as unknown as Record<string, unknown>)[k] = v;
    if (!isSource(s)) continue;
    // Zotero's ids are addresses, which make no tag.
    const id = str(it["citation-key"]) ?? str(it["id"]);
    s.tag = makeTag(s, used, id && /^[\p{L}][\p{L}\p{N}_:.-]*$/u.test(id) ? id : undefined);
    used.add(s.tag);
    out.push(s);
  }
  return { sources: out, skipped: items.length - out.length };
}

const dateParts = (d: SourceDate): Json => (/^\d+$/.test(d.year ?? "") ? { "date-parts": [[Number(d.year), ...(d.month ? [d.month, ...(d.day ? [d.day] : [])] : [])]] } : { literal: d.year });

export function toCslJson(sources: Iterable<Source>): Json[] {
  return [...sources].map((s) => {
    const people = (n: SourceName[] | undefined): Json[] | undefined => n?.map((p) => ({ ...p }));
    const all: Json = {
      id: s.tag, type: FROM[s.type], title: s.title, author: people(s.author), editor: people(s.editor), translator: people(s.translator), "container-title": s.containerTitle, publisher: s.publisher, "publisher-place": s.publisherPlace,
      issued: s.year ? dateParts(s) : undefined, volume: s.volume, issue: s.issue, [s.type === "book" ? "number-of-pages" : "page"]: s.pages, edition: s.edition, DOI: s.DOI, ISBN: s.ISBN, URL: s.URL,
      accessed: s.accessed?.year ? dateParts(s.accessed) : undefined, number: s.number, genre: s.genre, language: s.language,
    };
    return Object.fromEntries(Object.entries(all).filter(([, v]) => v !== undefined));
  });
}
