// Whole lists of sources: reading a file of any kind, finding doubles, searching.

import { parseBibtex } from "./bibtex";
import { parseCslJson } from "./csljson";
import { creators, surname } from "./names";
import { parseRis } from "./ris";
import { bareDoi } from "./text";
import type { Source } from "./types";

/** Reads BibTeX, RIS or CSL-JSON, whichever it is. */
export function parseSources(text: string): Source[] {
  const t = text.replace(/^\uFEFF/, "").trim();
  if (/^[[{]/.test(t)) {
    try {
      return parseCslJson(t);
    } catch {
      return [];
    }
  }
  if (/^\s*TY\s{1,2}-/m.test(t)) return parseRis(t);
  return parseBibtex(t);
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
