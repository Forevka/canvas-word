// Text that is suggested as deleted, by paragraph.
import type { StruckText } from "../references";
import { rangesOf, type ReviewLayer, type Suggestion } from "./model";

const cache = new WeakMap<readonly Suggestion[], StruckText>();

/** Undefined if there is none. The same map as long as the suggestions are the same. */
export function struckText(review: ReviewLayer | undefined): StruckText | undefined {
  if (!review?.suggestions.some((s) => s.kind === "delete")) return undefined;
  const known = cache.get(review.suggestions);
  if (known) return known;
  const out = new Map<string, { start: number; end: number }[]>();
  for (const { start, end } of review.suggestions.filter((s) => s.kind === "delete").flatMap(rangesOf)) {
    if (start.blockId !== end.blockId || end.offset <= start.offset) continue;
    const others = out.get(start.blockId);
    if (others) others.push({ start: start.offset, end: end.offset });
    else out.set(start.blockId, [{ start: start.offset, end: end.offset }]);
  }
  for (const all of out.values()) all.sort((a, b) => a.start - b.start);
  cache.set(review.suggestions, out);
  return out;
}
