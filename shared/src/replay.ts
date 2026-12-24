// Replay: reconstruct a document version by folding the change log over a base
// snapshot. This is the heart of the "base + ordered changes" model — the server
// hands a client one base snapshot plus the ordered Change log, and the client
// (or the server, for checkpointing) replays it here.
//
// Everyone who folds the same ops onto the same document must get the same result,
// so this is the only place that defines how a stream of ops is applied.

import { changeOps, orderBySeq, type Change } from "./change";
import type { BookmarkRange, Document } from "./model/document";
import { applyOp, type ApplyResult, type Op } from "./model/ops";
import type { DocPosition } from "./model/position";
import { deserializeDocument, type SerializedDocument } from "./persist/serialize";

/** Move bookmark ranges along with an edit. */
export function rebaseBookmarks(doc: Document, mapPosition: (p: DocPosition) => DocPosition): Document {
  if (!doc.bookmarks) return doc;
  const next: Record<string, BookmarkRange> = {};
  let changed = false;
  for (const [name, r] of Object.entries(doc.bookmarks)) {
    const start = mapPosition(r.start);
    const end = mapPosition(r.end);
    changed ||=
      start.blockId !== r.start.blockId || start.offset !== r.start.offset || end.blockId !== r.end.blockId || end.offset !== r.end.offset;
    next[name] = { start, end };
  }
  return changed ? { ...doc, bookmarks: next } : doc;
}

/** Apply one op and carry the bookmarks along. Throws if the op does not fit. */
export function applyEdit(doc: Document, op: Op): ApplyResult {
  const res = applyOp(doc, op);
  return { ...res, doc: rebaseBookmarks(res.doc, res.mapPosition) };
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
    return null;
  }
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
