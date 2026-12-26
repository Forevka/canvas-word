// RIS: what library catalogues and databases give out.

import { own } from "./clean";
import { isSource, makeTag, type ReadSources } from "./tags";
import { bareDoi } from "./text";
import type { Source, SourceDate, SourceName, SourceType } from "./types";

const TYPES: Record<string, SourceType> = {
  BOOK: "book", EBOOK: "book", EDBOOK: "book", CHAP: "chapter", ECHAP: "chapter", ENCYC: "chapter", DICT: "chapter", JOUR: "article", EJOUR: "article", JFULL: "article", MGZN: "article", NEWS: "article", INPR: "article",
  CONF: "conference", CPAPER: "conference", CPROC: "conference", THES: "thesis", RPRT: "report", GOVDOC: "report", ELEC: "webpage", WEB: "webpage", BLOG: "webpage", ICOMM: "webpage", STAND: "standard",
  STAT: "law", BILL: "law", CASE: "law", LEGAL: "law", HEAR: "law",
};

function readName(text: string): SourceName {
  const parts = text.split(",").map((p) => p.trim());
  if (parts.length === 1) return { literal: parts[0]! };
  return { family: parts[0]!, ...(parts[1] ? { given: parts[1] } : {}), ...(parts[2] ? { suffix: parts[2] } : {}) };
}

/** "2019/05/12/", "2019", "2019-05-12", "May 2019" */
function readDate(text: string | undefined): SourceDate {
  const m = /(\d{4})(?:[/-](\d{1,2}))?(?:[/-](\d{1,2}))?/.exec(text ?? "");
  if (!m) return {};
  const month = Number(m[2]);
  const day = Number(m[3]);
  return { year: m[1]!, ...(month >= 1 && month <= 12 ? { month, ...(day >= 1 && day <= 31 ? { day } : {}) } : {}) };
}

/** Reads a `.ris` file. */
export const parseRis = (text: string): Source[] => readRis(text).sources;

export function readRis(text: string): ReadSources {
  const out: Source[] = [];
  let skipped = 0;
  const used = new Set<string>();
  let fields: Map<string, string[]> | null = null;
  let last: string[] | null = null;
  const finish = (): void => {
    const f = fields;
    fields = null;
    last = null;
    if (!f) return;
    const get = (...keys: string[]): string | undefined => keys.map((k) => f.get(k)?.[0]).find((v) => v);
    const names = (...keys: string[]): SourceName[] | undefined => {
      const all = keys.flatMap((k) => f.get(k) ?? []).map(readName);
      return all.length ? all : undefined;
    };
    const type = own(TYPES, (get("TY") ?? "").toUpperCase()) ?? "other";
    const part = type === "chapter" || type === "conference";
    const from = get("SP");
    const to = get("EP");
    const date = { ...readDate(get("PY", "Y1")), ...readDate(get("DA")) };
    const accessed = readDate(get("Y2"));
    const doi = get("DO") ?? /doi\.org\/(10\.\S+)/i.exec(get("UR") ?? "")?.[1];
    const all: Partial<Record<keyof Source, unknown>> = {
      title: get("TI", "T1", "CT", ...(type === "book" ? ["BT"] : [])),
      author: names("AU", "A1"),
      // A2 is the editor of a book or its parts, and something else elsewhere.
      editor: names("ED", ...(part || type === "book" ? ["A2"] : [])),
      translator: names("A4", "TA"),
      containerTitle: get("JO", "JF", "T2", "BT", "JA", "J2"),
      publisher: get("PB"),
      publisherPlace: get("CY", "PP"),
      ...date,
      volume: get("VL"),
      issue: get("IS"),
      pages: from && to && from !== to ? `${from}-${to}` : from,
      edition: get("ET"),
      DOI: doi ? bareDoi(doi) : undefined,
      ISBN: type === "book" || part ? get("SN") : undefined,
      URL: get("UR", "L1", "LK"),
      accessed: accessed.year ? accessed : undefined,
      number: get("M1", "C7"),
      genre: type === "thesis" || type === "report" ? get("M3") : undefined,
      language: /^[a-z]{2}(-|$)/i.test(get("LA") ?? "") ? get("LA") : undefined,
    };
    const s = { tag: "", type } as Source;
    for (const [k, v] of Object.entries(all)) if (v !== undefined && v !== "") (s as unknown as Record<string, unknown>)[k] = v;
    // The title of the whole, where a book repeats its own.
    if (s.containerTitle && s.containerTitle === s.title) delete s.containerTitle;
    if (!isSource(s)) {
      skipped++;
      return;
    }
    s.tag = makeTag(s, used);
    used.add(s.tag);
    out.push(s);
  };
  for (const line of text.replace(/^\uFEFF/, "").split(/\r\n|\r|\n/)) {
    const m = /^\s*([A-Z][A-Z0-9])\s{1,2}-(?:\s(.*))?$/.exec(line);
    if (!m) {
      // A long line goes on in the next one.
      if (last && line.trim()) last[last.length - 1] += ` ${line.trim()}`;
      continue;
    }
    const [, key, value = ""] = m;
    if (key === "TY") {
      finish();
      fields = new Map();
    }
    if (key === "ER") finish();
    if (!fields) continue;
    const known: string[] = fields.get(key!) ?? [];
    known.push(value.trim());
    fields.set(key!, known);
    last = known;
  }
  finish();
  return { sources: out, skipped };
}
