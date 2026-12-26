import { creators, surname } from "./names";
import type { Source } from "./types";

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
