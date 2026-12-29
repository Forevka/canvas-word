// Anchor rebasing + garbage collection. The review layer's anchors are
// offset-precise positions into the live document, so they must travel with
// every edit exactly like bookmarks do (see frontend rebaseBookmarks). The
// editor runs mapReviewAnchors with each applied core op's position-mapper —
// local edits, undo/redo, AND remote OT edits — then gcReviewLayer drops records
// whose text was removed.

import type { Inserted, MapPosition, Op } from "../model/ops";
import { mappersOf } from "../transform";
import type { ReviewAnchor, ReviewLayer, Suggestion } from "./model";
import { isCollapsedAnchor, rangesOf } from "./model";
import { mapThread } from "./places";

/** Through ONE op. (Through several at once, the character that a range ends with may be
 *  gone while its position still leads somewhere.) */
export function mapReviewAnchor(a: ReviewAnchor, mapPosition: MapPosition): ReviewAnchor {
  const [start, end] = [mapPosition(a.start), mapPosition(a.end)];
  if (start === a.start && end === a.end) return a;
  // Divide a paragraph right where a range ends, and that position goes to the new
  // paragraph. The range doesn't: it ends after its last character, wherever that is.
  if (start.blockId !== end.blockId && end.offset === 0 && a.start.blockId === a.end.blockId && a.end.offset > a.start.offset) {
    const last = mapPosition({ blockId: a.end.blockId, offset: a.end.offset - 1 });
    if (last.blockId === start.blockId) return { start, end: { blockId: last.blockId, offset: last.offset + 1 } };
  }
  return { start, end };
}

/** A range, where its paragraph may have been divided: then there is one in each. */
function divided(r: ReviewAnchor, mapPosition: MapPosition): ReviewAnchor[] {
  const a = mapReviewAnchor(r, mapPosition);
  if (r.start.blockId !== r.end.blockId || a.start.blockId === a.end.blockId) return [a];
  const at = (offset: number) => mapPosition({ blockId: r.start.blockId, offset });
  let [last, next] = [r.start.offset, r.end.offset]; // the last character of the first half
  while (next - last > 1) {
    const middle = (last + next) >> 1;
    if (at(middle).blockId === a.start.blockId) last = middle;
    else next = middle;
  }
  return [{ start: a.start, end: { blockId: a.start.blockId, offset: at(last).offset + 1 } }, { start: at(next), end: a.end }];
}

/** A range without the text that was put into it, or right behind it. */
function without(r: ReviewAnchor, { at, length }: Inserted, mapPosition: MapPosition): ReviewAnchor[] {
  const [first, last] = [at.blockId === r.start.blockId, at.blockId === r.end.blockId];
  if (last && at.offset === r.end.offset) return [r];
  if ((!first && !last) || (first && at.offset <= r.start.offset) || (last && at.offset > r.end.offset)) return [mapReviewAnchor(r, mapPosition)];
  return [{ start: r.start, end: at }, { start: { ...at, offset: at.offset + length }, end: mapPosition(r.end) }];
}

export function withRanges(s: Suggestion, ranges: readonly ReviewAnchor[]): Suggestion {
  const blocks = [...new Set(ranges.map((r) => r.start.blockId))];
  const parts: ReviewAnchor[] = [];
  for (const r of ranges.filter((x) => !isCollapsedAnchor(x)).sort((a, b) => blocks.indexOf(a.start.blockId) - blocks.indexOf(b.start.blockId) || a.start.offset - b.start.offset)) {
    const last = parts.at(-1);
    if (last && last.end.blockId === r.start.blockId && last.end.offset === r.start.offset) parts[parts.length - 1] = { start: last.start, end: r.end };
    else parts.push(r);
  }
  const { parts: _, ...rest } = s;
  const { start } = parts[0] ?? ranges[0]!;
  return { ...rest, anchor: { start, end: parts.at(-1)?.end ?? start }, ...(parts.length > 1 ? { parts } : {}) };
}

/** What went from the end of a paragraph, or from behind it, is put back at its end. Divided or
 *  joined, the paragraph has that in another one: this keeps which it can be. */
function withItsEnd(s: Suggestion, { start }: ReviewAnchor, mapPosition: MapPosition): Suggestion["structural"] {
  const { structural, anchor: { start: was } } = s;
  const went = structural?.was === "after" || (structural?.op.type === "setParaStyle" && structural.op.unset?.includes("sectionBreak"));
  if (!structural || !went || structural.seam === false || was.offset === 0 || start.blockId === was.blockId) return structural;
  const first = mapPosition({ blockId: was.blockId, offset: 0 });
  const along = start.offset > 0 && (first.blockId === was.blockId || (first.blockId === start.blockId && start.offset - first.offset === was.offset));
  if (!along) return { ...structural, seam: false };
  const { blockId, ends = [] } = structural;
  return [blockId, ...ends].includes(start.blockId) ? structural : { ...structural, ends: [...ends, start.blockId] };
}

/** Whether a range's paragraph, or the row or column it is in, was removed. */
const isGone = (r: ReviewAnchor, now: readonly ReviewAnchor[]): boolean =>
  now.length === 1 && now[0]!.start.blockId !== r.start.blockId && r.start.blockId === r.end.blockId && isCollapsedAnchor(now[0]!) && !isCollapsedAnchor(r);

/** Through ONE op. What is typed within a suggestion or right behind it is part of it only if the
 *  op says so: accepting a deletion must not take what somebody wrote instead. */
export function mapSuggestion(s: Suggestion, mapPosition: MapPosition): Suggestion {
  if (mapPosition.steps) return mapPosition.steps.reduce(mapSuggestion, s);
  if (s.kind === "structural") {
    const anchor = mapReviewAnchor(s.anchor, mapPosition);
    return anchor === s.anchor ? s : { ...s, anchor, ...(s.structural ? { structural: withItsEnd(s, anchor, mapPosition)! } : {}) };
  }
  const { inserted, edit } = mapPosition;
  // Text typed on has the same look, unlike what is pasted. And a change of the look takes none away.
  const grows = (s.kind === "format" && edit?.op.type !== "insertRuns") || (s.kind === "insert" && !s.exact && inserted?.suggestion === undefined);
  const before = rangesOf(s);
  const ranges = before.flatMap((r) => {
    const now = inserted && !grows ? without(r, inserted, mapPosition) : divided(r, mapPosition);
    return isGone(r, now) ? [r] : now; // it can come back, and then this is about the same text
  });
  if (inserted?.suggestion === s.id) ranges.push({ start: inserted.at, end: { ...inserted.at, offset: inserted.at.offset + inserted.length } });
  return ranges.length === before.length && ranges.every((r, i) => r === before[i]) ? s : withRanges(s, ranges);
}

/** The suggestions that an edit took text from, as they were: undoing it puts the text back, but
 *  not into them. */
export function cutBy(before: ReviewLayer, after: ReviewLayer, applied: readonly Op[], inverses: readonly Op[]): Suggestion[] {
  if (applied.every((op) => op.type === "insertText" || op.type === "insertRuns")) return [];
  const [now, back] = [new Map(after.suggestions.map((s) => [s.id, s])), mappersOf(inverses)];
  return before.suggestions.filter((s) => {
    const cut = now.get(s.id);
    return s.kind !== "structural" && cut !== s && (!cut || JSON.stringify(rangesOf(back.reduce(mapSuggestion, cut))) !== JSON.stringify(rangesOf(s)));
  });
}

/** Suggestions stored by an earlier version have grown over what was suggested right behind them.
 *  Takes that out again. */
export function untangled(layer: ReviewLayer): ReviewLayer {
  const inserts = new Map<string, Suggestion[]>();
  for (const s of layer.suggestions) {
    const { blockId } = s.anchor.start;
    if (s.kind === "insert" && blockId === s.anchor.end.blockId) inserts.set(blockId, [...(inserts.get(blockId) ?? []), s]);
  }
  let same = true;
  const suggestions = layer.suggestions.map((s) => {
    if (s.exact || (s.kind !== "insert" && s.kind !== "delete")) return s;
    let ranges = rangesOf(s);
    for (const later of inserts.get(s.anchor.start.blockId) ?? []) {
      if (later === s || later.createdAt <= s.createdAt || (s.kind === "insert" && later.author.id === s.author.id)) continue;
      for (const { start, end } of rangesOf(later)) {
        ranges = ranges.flatMap((r) => {
          if (r.start.blockId !== r.end.blockId || r.start.blockId !== start.blockId || end.offset <= r.start.offset || start.offset >= r.end.offset) return [r];
          return [{ start: r.start, end: start }, { start: end, end: r.end }].filter((x) => x.end.offset > x.start.offset);
        });
      }
    }
    if (ranges.length === 0) return s;
    const next = withRanges(s, ranges);
    if (JSON.stringify(rangesOf(next)) === JSON.stringify(rangesOf(s))) return s;
    same = false;
    return next;
  });
  return same ? layer : { ...layer, suggestions };
}

/** Rebase every suggestion + thread anchor through one core op's mapPosition.
 *  Pure; returns a new layer (cheap — only anchors change). */
export function mapReviewAnchors(layer: ReviewLayer, mapPosition: MapPosition): ReviewLayer {
  if (mapPosition.steps) return mapPosition.steps.reduce(mapReviewAnchors, layer);
  return {
    ...layer,
    suggestions: mapPosition.still ? layer.suggestions : layer.suggestions.map((s) => mapSuggestion(s, mapPosition)),
    threads: layer.threads.map((t) => mapThread(t, mapPosition)),
  };
}

/** Fold a sequence of mapPositions over the layer (late-join / batch fast-forward
 *  of anchors through core ops the receiver applied since baseVersion). */
export function mapReviewAnchorsAll(layer: ReviewLayer, mappers: readonly MapPosition[]): ReviewLayer {
  return {
    ...layer,
    suggestions: layer.suggestions.map((s) => mappers.reduce(mapSuggestion, s)),
    threads: layer.threads.map((t) => mappers.reduce(mapThread, t)),
  };
}

/** Drop dead suggestions: a suggestion whose anchor collapsed to a point means
 *  its underlying text was removed by an edit, so the record can never resolve to
 *  anything — remove it. Threads are NOT GC'd by length: a collapsed thread
 *  anchor is a legitimate point comment (and removeBlock maps it to a neighbor,
 *  same as bookmarks), so comments survive. */
export function gcReviewLayer(layer: ReviewLayer): ReviewLayer {
  // structural records carry no text range — their anchor is a degenerate point
  // on a block, so a collapsed anchor is NORMAL for them, not death. One whose block
  // is gone stays too: rejecting another can bring the block back (shownSuggestions).
  const suggestions = layer.suggestions.filter((s) => s.kind === "structural" || !isCollapsedAnchor(s.anchor));
  if (suggestions.length === layer.suggestions.length) return layer;
  return { ...layer, suggestions };
}

/** Convenience: rebase through one op then GC (the per-op pairing the runtime
 *  uses next to rebaseBookmarks). */
export function rebaseReview(layer: ReviewLayer, mapPosition: MapPosition): ReviewLayer {
  return gcReviewLayer(mapReviewAnchors(layer, mapPosition));
}
