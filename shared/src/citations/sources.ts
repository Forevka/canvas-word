// Whole lists of sources: reading a file of any kind, finding doubles, searching.

import { readBibtex } from "./bibtex";
import { readCslJson } from "./csljson";
import { creators, surname } from "./names";
import { readRis } from "./ris";
import type { ReadSources } from "./tags";
import { bareDoi } from "./text";
import type { Source } from "./types";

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
  if (/^[ \t]*TY[ \t]{1,2}-/m.test(t)) return readRis(t);
  return readBibtex(t);
}

const squeeze = (t: string | undefined): string => (t ?? "").toLowerCase().normalize("NFKD").replace(/[^\p{L}\p{N}]+/gu, "");

/** What two entries of one work have in common where one of them has no DOI. */
function workOf(s: Source): string | undefined {
  const title = squeeze(s.title);
  const first = creators(s).names[0];
  return title && JSON.stringify([s.type, title, s.year ?? "", squeeze(first && surname(first)), s.edition ?? ""]);
}
const doiOf = (s: Source): string => bareDoi(s.DOI!).toLowerCase();

/** Whether two entries are one work: the same DOI, or, where one has none, the same title, year
 *  and first author. */
export function sameSource(a: Source, b: Source): boolean {
  if (a.DOI && b.DOI) return doiOf(a) === doiOf(b);
  return !!workOf(a) && workOf(a) === workOf(b);
}

/** Finds the same work among many, without comparing each with each. */
export class Works<T> {
  private readonly byDoi = new Map<string, [number, T]>();
  private readonly byWork = new Map<string, [number, T]>();
  private readonly withoutDoi = new Map<string, [number, T]>();
  private count = 0;

  add(s: Source, value: T): void {
    const entry: [number, T] = [this.count++, value];
    const put = (map: Map<string, [number, T]>, key: string | undefined): void => {
      if (key && !map.has(key)) map.set(key, entry);
    };
    if (s.DOI) put(this.byDoi, doiOf(s));
    put(this.byWork, workOf(s));
    if (!s.DOI) put(this.withoutDoi, workOf(s));
  }

  /** The first that was added of those that `sameSource` takes for this one. */
  find(s: Source): T | undefined {
    const work = workOf(s) ?? "";
    if (!s.DOI) return this.byWork.get(work)?.[1];
    const [a, b] = [this.byDoi.get(doiOf(s)), this.withoutDoi.get(work)];
    return (a && b ? (a[0] < b[0] ? a : b) : (a ?? b))?.[1];
  }
}

/** Groups of two or more that are one work. */
export function duplicateSources(sources: readonly Source[]): Source[][] {
  const groups: Source[][] = [];
  const works = new Works<Source[]>();
  for (const s of sources) {
    const g = works.find(s);
    if (g) g.push(s);
    else {
      groups.push([s]);
      works.add(s, groups[groups.length - 1]!);
    }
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
