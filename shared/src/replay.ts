// Replay: reconstruct a document version by folding the change log over a base
// snapshot. This is the heart of the "base + ordered changes" model — the server
// hands a client one base snapshot plus the ordered Change log, and the client
// (or the server, for checkpointing) replays it here.
//
// Everyone who folds the same ops onto the same document must get the same result,
// so this is the only place that defines how a stream of ops is applied.

import { changeOps, orderBySeq, type Change } from "./change";
import type { BookmarkRange, Document } from "./model/document";
import { applyOp, type ApplyResult, type MapPosition, type Op } from "./model/ops";
import type { DocPosition } from "./model/position";
import { locateParagraph, samePlaces } from "./model/text";
import { isHiddenBookmark } from "./captions";
import { mapPlace } from "./review/places";
import { deserializeDocument, type SerializedDocument } from "./persist/serialize";
import { soundDocument } from "./sound";

/** Where a bookmark that a cross-reference uses goes. Unlike other places it doesn't move
 *  to a neighbour when its paragraph is removed: it stays, pointing at nothing, so that the
 *  reference can say so, and finds its paragraph again if that is moved or put back. And
 *  what is typed right after it isn't part of it: a caption's text isn't its number. */
function rebaseHidden(doc: Document, r: BookmarkRange, map: (p: DocPosition) => DocPosition, merged: boolean): BookmarkRange {
  const start = map(r.start);
  if (!merged && start.blockId !== r.start.blockId && !locateParagraph(doc, r.start.blockId)) return r;
  if (r.whole) {
    return { start: { blockId: start.blockId, offset: 0 }, end: map(r.end), whole: true };
  }
  const end = map(r.end);
  if (r.end.offset === 0 || (r.end.blockId === r.start.blockId && r.end.offset === r.start.offset)) return { start, end };
  const last = map({ blockId: r.end.blockId, offset: r.end.offset - 1 });
  return { start, end: last.blockId !== end.blockId || last.offset + 1 < end.offset ? { blockId: last.blockId, offset: last.offset + 1 } : end };
}

/** Move bookmark ranges along with an edit. */
export function rebaseBookmarks(doc: Document, mapPosition: MapPosition, op?: Op): Document {
  if (!doc.bookmarks) return doc;
  if (mapPosition.steps) return mapPosition.steps.reduce((d, step) => rebaseBookmarks(d, step, step.edit?.op), doc);
  const next: Record<string, BookmarkRange> = {};
  let changed = false;
  for (const [name, r] of Object.entries(doc.bookmarks)) {
    const mapped = isHiddenBookmark(name)
      ? rebaseHidden(doc, r, mapPosition, op?.type === "mergeParagraphs")
      : { start: mapPosition(r.start), end: mapPosition(r.end) };
    const { anchor: { start, end }, lost } = r.whole ? { anchor: mapped } : mapPlace({ anchor: r, ...(r.lost ? { lost: r.lost } : {}) }, mapPosition, mapped);
    changed ||= lost !== r.lost ||
      start.blockId !== r.start.blockId || start.offset !== r.start.offset || end.blockId !== r.end.blockId || end.offset !== r.end.offset;
    const { lost: _, ...rest } = r;
    next[name] = { ...rest, start, end, ...(lost ? { lost } : {}) };
  }
  return changed ? samePlaces(doc, { ...doc, bookmarks: next }) : doc;
}

/** What has to follow `res.inverse` for the bookmarks to be again what they were in
 *  `before`: deleting text brings the ends of a bookmark in it together, and putting the
 *  text back doesn't tell where they were. */
export function restoreBookmarks(before: Document, res: ApplyResult): Op[] {
  if (!before.bookmarks || res.doc.bookmarks === before.bookmarks || res.inverse.type === "setBookmark" || res.inverse.type === "setDocument") return [];
  // As a server that doesn't know `lost` has it.
  const back = applyOp(res.doc, res.inverse);
  const after = rebaseBookmarks(back.doc, (p) => back.mapPosition(p), res.inverse).bookmarks ?? {};
  const same = (a: DocPosition, b: DocPosition): boolean => a.blockId === b.blockId && a.offset === b.offset;
  return Object.entries(before.bookmarks).flatMap(([name, range]): Op[] => {
    const now = after[name];
    return now && same(now.start, range.start) && same(now.end, range.end) ? [] : [{ type: "setBookmark", name, range }];
  });
}

/** Apply one op and carry the bookmarks along. Throws if the op does not fit. */
export function applyEdit(doc: Document, op: Op): ApplyResult {
  const res = applyOp(doc, op);
  const { mapPosition: moved } = res; // `res` in the function would keep the whole document in memory for every edit
  const { inserted, still, steps } = moved;
  const mapPosition = Object.assign((p: DocPosition) => moved(p), { ...(inserted ? { inserted } : {}), ...(still ? { still } : {}), ...(steps ? { steps } : {}), edit: { op, inverse: res.inverse } });
  return { ...res, doc: rebaseBookmarks(res.doc, mapPosition, op), mapPosition };
}

/** Apply an op from the shared log, or return null if it no longer fits.
 *
 *  Concurrent edits can leave an op without its target (a restyle of a table someone
 *  has just deleted). Such an op does nothing, and does so for everyone: throwing
 *  would make the document impossible to open, since every open replays the log. */
export function tryApplyEdit(doc: Document, op: Op): ApplyResult | null {
  try {
    return applyEdit(doc, op);
  } catch {
    // Something malformed in the document can be in the way of every edit. People see it put
    // right, so what they do there must not be lost. Versions before protocol 2 dropped such
    // an edit, and a log doesn't say who wrote it; but their editors didn't send what they
    // couldn't apply themselves, and the server no longer takes what does this to a document.
    const sound = soundDocument(doc);
    return sound === doc ? null : tryApplyEdit(sound, op);
  }
}

/** Apply ops from the log, for where they lead what is anchored in the text. */
export function mappersOn(doc: Document, ops: readonly Op[]): { doc: Document; mappers: MapPosition[] } {
  const mappers: MapPosition[] = [];
  for (const op of ops) {
    const res = tryApplyEdit(doc, op);
    if (!res) continue;
    doc = res.doc;
    mappers.push(res.mapPosition);
  }
  return { doc, mappers };
}

/** Fold a flat op stream onto a document (in the given order), skipping ops that
 *  no longer fit. */
export function applyOps(doc: Document, ops: readonly Op[]): Document {
  let d = doc;
  for (const op of ops) d = tryApplyEdit(d, op)?.doc ?? d;
  return d;
}

/** Apply a change set (ordered by seq) onto a document. */
export function applyChanges(doc: Document, changes: readonly Change[]): Document {
  return applyOps(doc, changeOps(changes));
}

/** Reconstruct a document version: deserialize the base snapshot, then fold the
 *  change log over it in seq order. `uptoSeq` (inclusive) yields a historical
 *  version for time-travel; omit it for the latest. */
export function reconstruct(
  base: SerializedDocument,
  changes: readonly Change[],
  uptoSeq?: number,
): Document {
  const ordered = orderBySeq(changes).filter(
    (c) => uptoSeq === undefined || (c.seq ?? Number.MAX_SAFE_INTEGER) <= uptoSeq,
  );
  return applyChanges(deserializeDocument(base), ordered);
}
