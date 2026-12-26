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
  let tag = base;
  for (let i = 2; used.has(tag); i++) tag = `${base}-${i}`;
  return tag;
}
