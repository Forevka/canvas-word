// Sources and citations as they are shown and written. A file, a host, the clipboard or another
// editor can put anything into a document, so nothing here is taken for what its type says:
// what isn't a source, a name or a date is left out, and no field is endless.

import type { Document, FieldSpec } from "../model/document";
import { isSource } from "./tags";
import { DEFAULT_CITATION_STYLE, SOURCE_TYPES, CITATION_STYLES, type CitationItem, type CitationStyleId, type Source, type SourceDate, type SourceName, type SourceType } from "./types";

/** The longest that a field of a source or a citation is shown. */
const MAX_FIELD = 5000;

/** What a table says of a word from outside: not what every object has, like "constructor". */
export const own = <T>(table: Readonly<Record<string, T>> | undefined, key: string): T | undefined =>
  table && Object.prototype.hasOwnProperty.call(table, key) ? table[key] : undefined;

export const hash = (text: string): number => {
  let h = 0x811c9dc5;
  for (let i = 0; i < text.length; i++) h = Math.imul(h ^ text.charCodeAt(i), 0x01000193);
  return h >>> 0;
};

/** Cut to size, and never through the middle of a character. */
export const clip = (text: string, most: number): string => (text.length > most ? `${text.slice(0, most - 1).replace(/[\uD800-\uDBFF]$/, "")}…` : text);

const oneLine = (v: string): string => clip(v, MAX_FIELD).replace(/[\u0000-\u001F\u007F]+/g, " ");
const text = (v: unknown): string | undefined => (typeof v === "string" || (typeof v === "number" && Number.isFinite(v)) ? oneLine(String(v)).trim() || undefined : undefined);
const whole = (v: unknown, max: number): number | undefined => (Number.isInteger(Number(v)) && Number(v) >= 1 && Number(v) <= max ? Number(v) : undefined);

const TEXT_FIELDS = ["title", "containerTitle", "publisher", "publisherPlace", "year", "volume", "issue", "pages", "edition", "DOI", "ISBN", "URL", "number", "genre", "language"] as const;

function tidySource(v: Record<string, unknown>, tag: string): Source {
  const out: Source = { tag, type: SOURCE_TYPES.includes(v.type as SourceType) ? (v.type as SourceType) : "other" };
  for (const k of TEXT_FIELDS) {
    const t = text(v[k]);
    if (t) out[k] = t;
  }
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
  return out;
}

const strings = (v: unknown): string[] => (Array.isArray(v) ? v.filter((x): x is string => typeof x === "string") : []);

/** A source from outside (a host, the clipboard) with only what a source has, or null if there
 *  is nothing to it. */
export function cleanSource(value: unknown): Source | null {
  if (!value || typeof value !== "object") return null;
  const v = value as Record<string, unknown>;
  const out = tidySource(v, text(v.tag) ?? "");
  if (out.URL && !/^https?:\/\//i.test(out.URL)) delete out.URL;
  // XML that the export reads again before it writes it (sourcesXml.ts).
  const carried = strings(v.carried).filter((x) => x.length <= 4 * MAX_FIELD).slice(0, 100);
  if (carried.length) out.carried = carried;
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
    for (const k of ["locator", "prefix", "suffix", "volume"] as const) if (typeof v[k] === "string" && v[k]) it[k] = oneLine(v[k]);
    for (const k of ["suppressAuthor", "suppressYear", "suppressTitle"] as const) if (v[k] === true) it[k] = true;
    return [it];
  });
}

export type SourceMap = ReadonlyMap<string, Source>;
const NONE: SourceMap = new Map();

const tidy = new WeakMap<object, Source>();
export function tidySources(sources: unknown): SourceMap {
  if (!sources || typeof sources !== "object") return NONE;
  const out = new Map<string, Source>();
  for (const [tag, v] of Object.entries(sources)) {
    if (!v || typeof v !== "object") continue;
    let s = tidy.get(v as object);
    if (s?.tag !== tag) {
      const raw = v as Record<string, unknown>;
      s = tidySource(raw, tag);
      const guid = text(raw.guid);
      if (guid) s.guid = guid;
      const carried = strings(raw.carried);
      if (carried.length) s.carried = carried;
      if (raw.withCitation === true) s.withCitation = true;
      const former = strings(raw.formerTags);
      if (former.length) s.formerTags = former;
      tidy.set(v as object, s);
    }
    out.set(tag, s);
  }
  return out;
}

const bySources = new WeakMap<object, SourceMap>();
/** The sources of a document by their tags. Read them here rather than from `doc.sources`,
 *  which is as it came. */
export function sourcesOf(doc: Document): SourceMap {
  const { sources } = doc;
  if (!sources || typeof sources !== "object") return NONE;
  let map = bySources.get(sources);
  if (!map) bySources.set(sources, (map = tidySources(sources)));
  return map;
}

const bySpec = new WeakMap<object, readonly CitationItem[]>();
/** What a citation cites, likewise. */
export function itemsOf(spec: Extract<FieldSpec, { type: "CITATION" }>): readonly CitationItem[] {
  let items = bySpec.get(spec);
  if (!items) bySpec.set(spec, (items = cleanItems(spec.items)));
  return items;
}

/** The style itself, or the usual one for one that this version doesn't know. */
export const knownStyle = (style: unknown): CitationStyleId => CITATION_STYLES.find((s) => s.id === style)?.id ?? DEFAULT_CITATION_STYLE;
