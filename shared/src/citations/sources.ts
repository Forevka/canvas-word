// Whole lists of sources: reading a file of any kind, finding doubles, searching.

import { readBibtex } from "./bibtex";
import { readCslJson } from "./csljson";
import { creators, surname } from "./names";
import { readRis } from "./ris";
import { isSource, type ReadSources } from "./tags";
import { bareDoi } from "./text";
import { SOURCE_TYPES, type CitationItem, type Source, type SourceDate, type SourceName, type SourceType } from "./types";

/** Reads BibTeX, RIS or CSL-JSON, whichever it is. */
export const parseSources = (text: string): Source[] => readSources(text).sources;

/** The same, and how many entries were left out because nothing in them names a work. */
export function readSources(text: string): ReadSources {
  const t = text.replace(/^\uFEFF/, "").trim();
  if (/^[[{]/.test(t)) {
    try {
      return readCslJson(t);
    } catch {
      return { sources: [], skipped: 0 };
    }
  }
  if (/^\s*TY\s{1,2}-/m.test(t)) return readRis(t);
  return readBibtex(t);
}

const squeeze = (t: string | undefined): string => (t ?? "").toLowerCase().normalize("NFKD").replace(/[^\p{L}\p{N}]+/gu, "");

/** Whether two entries are one work: the same DOI, or, where one has none, the same title, year
 *  and first author. */
export function sameSource(a: Source, b: Source): boolean {
  if (a.DOI && b.DOI) return bareDoi(a.DOI).toLowerCase() === bareDoi(b.DOI).toLowerCase();
  const who = (s: Source): string => squeeze(creators(s).names[0] && surname(creators(s).names[0]!));
  return squeeze(a.title) !== "" && a.type === b.type && squeeze(a.title) === squeeze(b.title) && a.year === b.year && who(a) === who(b) && (a.edition ?? "") === (b.edition ?? "");
}

/** Groups of two or more that are one work. */
export function duplicateSources(sources: readonly Source[]): Source[][] {
  const groups: Source[][] = [];
  for (const s of sources) {
    const g = groups.find((x) => sameSource(x[0]!, s));
    if (g) g.push(s);
    else groups.push([s]);
  }
  return groups.filter((g) => g.length > 1);
}

/** One source with what each of them knows; the first wins where they differ. */
export const mergeSources = (group: readonly Source[]): Source => Object.assign({}, ...[...group].reverse()) as Source;

/** Every word has to be found, in any field. */
export function matchesSource(s: Source, query: string): boolean {
  const words = query.toLowerCase().split(/\s+/).filter(Boolean);
  if (words.length === 0) return true;
  const names = [...(s.author ?? []), ...(s.editor ?? [])].map((n) => `${n.given ?? ""} ${n.family ?? ""} ${n.literal ?? ""}`);
  const text = [s.tag, s.title, s.containerTitle, s.year, s.publisher, s.DOI, s.ISBN, s.number, ...names].join(" ").toLowerCase();
  return words.every((w) => text.includes(w));
}

const TEXT_FIELDS = ["title", "containerTitle", "publisher", "publisherPlace", "year", "volume", "issue", "pages", "edition", "DOI", "ISBN", "URL", "number", "genre", "language"] as const;
const text = (v: unknown): string | undefined => (typeof v === "string" || typeof v === "number" ? String(v).trim() || undefined : undefined);
const whole = (v: unknown, max: number): number | undefined => (Number.isInteger(Number(v)) && Number(v) >= 1 && Number(v) <= max ? Number(v) : undefined);

/** A source from outside (a host, the clipboard) with only what a source has, or null if there
 *  is nothing to it. */
export function cleanSource(value: unknown): Source | null {
  if (!value || typeof value !== "object") return null;
  const v = value as Record<string, unknown>;
  const out: Source = { tag: text(v.tag) ?? "", type: SOURCE_TYPES.includes(v.type as SourceType) ? (v.type as SourceType) : "other" };
  for (const k of TEXT_FIELDS) {
    const t = text(v[k]);
    if (t) out[k] = t;
  }
  if (out.URL && !/^https?:\/\//i.test(out.URL)) delete out.URL;
  for (const k of ["author", "editor", "translator"] as const) {
    if (!Array.isArray(v[k])) continue;
    const names = (v[k] as unknown[]).flatMap((n): SourceName[] => {
      if (!n || typeof n !== "object") return text(n) ? [{ literal: text(n)! }] : [];
      const name: SourceName = {};
      for (const part of ["family", "given", "suffix", "literal"] as const) {
        const t = text((n as Record<string, unknown>)[part]);
        if (t) name[part] = t;
      }
      return name.family || name.literal || name.given ? [name] : [];
    });
    if (names.length) out[k] = names;
  }
  const date = (d: Record<string, unknown>): Pick<SourceDate, "month" | "day"> => {
    const month = whole(d.month, 12);
    const day = whole(d.day, 31);
    return { ...(month ? { month } : {}), ...(month && day ? { day } : {}) };
  };
  Object.assign(out, date(v));
  const seen = v.accessed as Record<string, unknown> | undefined;
  if (seen && typeof seen === "object" && text(seen.year)) out.accessed = { year: text(seen.year)!, ...date(seen) };
  return isSource(out) ? out : null;
}

/** The same for what a citation says of its sources. */
export function cleanItems(value: unknown): CitationItem[] {
  if (!Array.isArray(value)) return [];
  return value.flatMap((raw): CitationItem[] => {
    const v = (raw ?? {}) as Record<string, unknown>;
    const tag = text(v.tag);
    if (!tag) return [];
    const it: CitationItem = { tag };
    for (const k of ["locator", "prefix", "suffix", "volume"] as const) if (typeof v[k] === "string" && v[k]) it[k] = v[k];
    for (const k of ["suppressAuthor", "suppressYear", "suppressTitle"] as const) if (v[k] === true) it[k] = true;
    return [it];
  });
}
