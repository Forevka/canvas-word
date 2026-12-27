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

/** What an entry says of its work. Laws of one day can share their title, as volumes do, and
 *  "Introduction" is in many books: `details` tell them apart. */
interface Identity {
  doi?: string | undefined;
  work: string | undefined;
  details: (string | undefined)[];
}
const isbnOf = (s: Source): string | undefined => {
  const digits = s.ISBN?.replace(/[\s-]/g, "") ?? "";
  // The same number, in its short and its long form.
  return digits.length === 13 ? digits.slice(3, 12) : digits.length === 10 ? digits.slice(0, 9) : squeeze(s.ISBN);
};
const identityOf = (s: Source): Identity => ({
  doi: s.DOI && bareDoi(s.DOI).toLowerCase(),
  work: workOf(s),
  details: [
    squeeze(s.number).replace(/^no(?=\d)/i, ""), // "№ 5" and "5"
    ...[s.volume, s.issue, s.containerTitle, s.pages, creators(s).names.length ? undefined : s.publisher].map(squeeze),
    isbnOf(s), s.URL?.trim().replace(/^https?:\/\/(www\.)?|\/$/gi, ""), s.month && String(s.month), s.day && String(s.day),
  ].map((d) => d || undefined),
});
const isSame = (a: Identity, b: Identity): boolean =>
  a.doi && b.doi ? a.doi === b.doi : !!a.work && a.work === b.work && a.details.every((d, i) => !d || !b.details[i] || d === b.details[i]);

/** Whether two entries are one work: the same DOI, or, where one has none, the same title, year
 *  and first author, and nothing that tells them apart. To list a work twice does less harm than
 *  to cite another one. */
export const sameSource = (a: Source, b: Source): boolean => isSame(identityOf(a), identityOf(b));

/** Finds the same work among many. */
export class Works<T> {
  private readonly byDoi = new Map<string, Identity & { value: T }>();
  private readonly byWork = new Map<string, (Identity & { value: T })[]>();

  add(s: Source, value: T): void {
    const entry = { ...identityOf(s), value };
    if (entry.doi && !this.byDoi.has(entry.doi)) this.byDoi.set(entry.doi, entry);
    if (!entry.work) return;
    const others = this.byWork.get(entry.work);
    if (others) others.push(entry);
    else this.byWork.set(entry.work, [entry]);
  }

  /** The one that is this work; none if it could be several. */
  find(s: Source): T | undefined {
    return this.known(identityOf(s))?.value;
  }

  /** The same, for an entry that is then left out. What it says is from then on known of the
   *  one there is: a book of no volume can't be both the first and the second. */
  take(s: Source): T | undefined {
    const id = identityOf(s);
    const found = this.known(id);
    if (!found) return undefined;
    if (id.doi && !found.doi) this.byDoi.set((found.doi = id.doi), found);
    found.details = found.details.map((d, i) => d ?? id.details[i]);
    return found.value;
  }

  private known(id: Identity): (Identity & { value: T }) | undefined {
    let found = id.doi ? this.byDoi.get(id.doi) : undefined;
    if (!found && id.work) {
      const same = (this.byWork.get(id.work) ?? []).filter((k) => isSame(k, id));
      found = same.length > 1 ? same.find((k) => k.doi === id.doi && k.details.every((d, i) => d === id.details[i])) : same[0];
    }
    return found;
  }
}

/** The one among `sources` that is the same work. */
export function findSource(sources: Iterable<Source>, s: Source): Source | undefined {
  const works = new Works<Source>();
  for (const k of sources) works.add(k, k);
  return works.find(s);
}

/** Groups of two or more that are one work. */
export function duplicateSources(sources: readonly Source[]): Source[][] {
  const groups: Source[][] = [];
  const works = new Works<Source[]>();
  for (const s of sources) {
    const g = works.take(s);
    if (g) g.push(s);
    else {
      groups.push([s]);
      works.add(s, groups[groups.length - 1]!);
    }
  }
  return groups.filter((g) => g.length > 1);
}

/** One source with what each of them knows; the first wins where they differ. */
export function mergeSources(group: readonly Source[]): Source {
  const { withCitation: _, ...one } = Object.assign({}, ...[...group].reverse()) as Source;
  return group.every((s) => s.withCitation) ? { ...one, withCitation: true } : one;
}

/** Every word has to be found, in any field. */
export function matchesSource(s: Source, query: string): boolean {
  const words = query.toLowerCase().split(/\s+/).filter(Boolean);
  if (words.length === 0) return true;
  const names = [...(s.author ?? []), ...(s.editor ?? [])].map((n) => `${n.given ?? ""} ${n.family ?? ""} ${n.literal ?? ""}`);
  const text = [s.tag, s.title, s.containerTitle, s.year, s.publisher, s.DOI, s.ISBN, s.number, ...names].join(" ").toLowerCase();
  return words.every((w) => text.includes(w));
}
