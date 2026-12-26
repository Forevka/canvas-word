import { blockIndexOf, shownSuggestions, type DocPosition, type Document, type ReviewLayer } from "@cw/shared";

export type ReviewKind = "comment" | "suggestion";

export interface ReviewStop {
  id: string;
  start: DocPosition;
  end: DocPosition;
  /** The order of those at the same place. */
  rank?: number;
}

const compare = (doc: Document, a: DocPosition, b: DocPosition): number => blockIndexOf(doc, a.blockId) - blockIndexOf(doc, b.blockId) || a.offset - b.offset;

/** The comments (those not resolved) or suggestions in the order of the text. What isn't noted at
 *  a paragraph, such as a deleted row, is where `placeOf` says. */
export function reviewStops<T extends ReviewStop>(doc: Document, review: ReviewLayer, kind: ReviewKind, placeOf?: (id: string) => T | null): (ReviewStop | T)[] {
  const all = kind === "comment" ? review.threads.filter((t) => t.status === "open") : shownSuggestions(doc, review);
  return all
    .flatMap((x): (ReviewStop | T)[] => (blockIndexOf(doc, x.anchor.start.blockId) >= 0 ? [{ id: x.id, ...x.anchor }] : [placeOf?.(x.id) ?? []].flat()))
    .sort((a, b) => compare(doc, a.start, b.start) || compare(doc, a.end, b.end) || (a.rank ?? 0) - (b.rank ?? 0));
}

/** The one after or before `from`: the stop somebody is at, or else a place in the text. Goes
 *  round at the end. */
export function nextReviewStop(doc: Document, stops: ReviewStop[], from: string | DocPosition | null, direction: 1 | -1): ReviewStop | null {
  if (stops.length === 0) return null;
  const at = typeof from === "string" ? stops.findIndex((s) => s.id === from) : -1;
  if (at >= 0) return stops[(at + direction + stops.length) % stops.length]!;
  const place = typeof from === "string" ? null : from;
  if (!place) return stops.at(direction > 0 ? 0 : -1)!;
  return direction > 0 ? (stops.find((s) => compare(doc, s.start, place) >= 0) ?? stops[0]!) : (stops.filter((s) => compare(doc, s.start, place) < 0).at(-1) ?? stops.at(-1)!);
}

const words = new Intl.Segmenter(undefined, { granularity: "word" });

/** The word a caret is in or at the edge of, to comment on. */
export function wordAt(text: string, offset: number): { start: number; end: number } | null {
  const segments = words.segment(text);
  const word = [segments.containing(offset), segments.containing(offset - 1)].find((s) => s?.isWordLike);
  return word ? { start: word.index, end: word.index + word.segment.length } : null;
}
