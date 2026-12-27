import { hash } from "./clean";
import { creators, surname } from "./names";
import type { Source } from "./types";

/** Whether there is enough to find the work by. An entry with nothing of this isn't a source. */
export const isSource = (s: Source): boolean => !!(s.title || s.author?.length || s.editor?.length || s.DOI || /^https?:\/\//i.test(s.URL ?? ""));

/** What was read from a file, and how many of its entries had nothing to make a source of. */
export interface ReadSources {
  sources: Source[];
  skipped: number;
}

/** A tag that no other source has: the one it came with if it will do, else "Smith2020". Word
 *  puts tags into field codes, so they are one word. */
export function makeTag(s: Source, used: { has(tag: string): boolean }, wanted?: string): string {
  const clean = (t: string): string => t.replace(/[^\p{L}\p{N}_:.-]/gu, "").slice(0, 60);
  const first = creators(s).names[0] ?? s.editor?.[0];
  const base = clean(wanted ?? "") || clean(`${first ? surname(first).split(/\s+/)[0]! : (s.title ?? "").split(/\s+/).find((w) => w.length > 3) ?? "Source"}${/\d{4}/.exec(s.year ?? "")?.[0] ?? ""}`) || "Source";
  if (!used.has(base)) return base;
  // Thousands can want the same one.
  let next = tried.get(used);
  if (!next) tried.set(used, (next = new Map()));
  let i = next.get(base) ?? 2;
  while (used.has(`${base}-${i}`)) i++;
  next.set(base, i);
  return `${base}-${i}`;
}
const tried = new WeakMap<object, Map<string, number>>();

/** What isn't about the work itself. */
const NOT_SAID = new Set<string>(["withCitation", "formerTags", "carried", "guid"] satisfies (keyof Source)[]);

/** A tag that tells the source itself, "Smith2020-0k3f9ab", where others can have tags that
 *  aren't known here: another work by Smith from 2020 gets another one, the same work the same. */
export function sharedTag({ tag, ...s }: Source): string {
  const base = makeTag({ tag, ...s }, new Set(), tag.replace(/-[0-9a-z]{7}$/, "").slice(0, 50));
  const said = (k: string, v: unknown): unknown => (NOT_SAID.has(k) ? undefined : v && typeof v === "object" && !Array.isArray(v) ? Object.fromEntries(Object.entries(v).sort()) : v);
  return `${base}-${hash(JSON.stringify(s, said)).toString(36).padStart(7, "0")}`;
}
