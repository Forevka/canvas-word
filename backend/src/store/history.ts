// Reading a document back out of its history, and keeping that cheap. A document is
// its newest snapshot plus the changes since. A new snapshot is written every CHECKPOINT_EVERY
// changes, or after CHECKPOINT_OPS ops if that is sooner (accepting every suggestion is one
// change with thousands), so opening one never replays more than that.
import {
  applyChanges,
  deserializeDocument,
  replayWithReview,
  serializeDocument,
  type Document,
  type ReviewLayer,
} from "@cw/shared";
import type { ChangeStore } from "./ChangeStore";

export const CHECKPOINT_EVERY = 500;
export const CHECKPOINT_OPS = 2_000;

export interface LoadedDocument {
  doc: Document;
  version: number;
}

/** The document at `version` (default: now), or null if there is no such version. */
export async function loadDocument(store: ChangeStore, docId: string, version?: number): Promise<LoadedDocument | null> {
  const snap = await store.getSnapshot(docId, version);
  if (!snap) return null;
  const changes = await store.getChanges(docId, snap.version, version);
  if (version !== undefined && snap.version + changes.length < version) return null;
  return { doc: applyChanges(deserializeDocument(snap.snapshot), changes), version: snap.version + changes.length };
}

/** The document and its comments + suggestions, anchored to the same version. For an
 *  earlier `version` they are as they were then, going by the version each was made on. */
export async function loadWithReview(
  store: ChangeStore,
  docId: string,
  version?: number,
): Promise<(LoadedDocument & { review: ReviewLayer; lastReviewOp: number }) | null> {
  const checkpoint = await store.getReviewSnapshot(docId, version);
  // Review ops first: each refers to a change that is stored before it.
  const ops = (await store.getReviewOps(docId, checkpoint?.lastOp)).filter((op) => version === undefined || op.dependsOnSeq <= version);
  // Start from a snapshot that is no newer than anything an anchor refers to.
  let from = checkpoint?.version ?? 0;
  for (const op of ops) from = Math.min(from, op.dependsOnSeq);
  const snap = await store.getSnapshot(docId, from);
  if (!snap) return null;
  const changes = await store.getChanges(docId, snap.version, version);
  if (version !== undefined && snap.version + changes.length < version) return null;
  const { doc, review } = replayWithReview(docId, snap.snapshot, snap.version, changes, ops, checkpoint ?? undefined);
  return {
    doc,
    version: snap.version + changes.length,
    review,
    lastReviewOp: ops.at(-1)?.serial ?? checkpoint?.lastOp ?? 0,
  };
}

/** Write a snapshot, and return its version. Failing to is harmless: the next stretch
 *  writes one that covers this too. */
export async function checkpoint(store: ChangeStore, docId: string): Promise<number | null> {
  try {
    const now = await loadWithReview(store, docId);
    if (!now) return null;
    await store.putSnapshot(docId, now.version, serializeDocument(now.doc));
    await store.putReviewSnapshot(docId, { version: now.version, lastOp: now.lastReviewOp, layer: now.review });
    return now.version;
  } catch (e) {
    console.error(`[cw-server] checkpoint of ${docId} failed`, e);
    return null;
  }
}
