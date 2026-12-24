// Reading a document back out of its history, and keeping that cheap. A document is
// its newest snapshot plus the changes since; every CHECKPOINT_EVERY changes a new
// snapshot is written, so opening one never replays more than that.
import {
  applyChanges,
  deserializeDocument,
  rehydrateReview,
  serializeDocument,
  type Change,
  type Document,
  type ReviewLayer,
} from "@cw/shared";
import type { ChangeStore } from "./ChangeStore";

export const CHECKPOINT_EVERY = 500;

export interface LoadedDocument {
  doc: Document;
  version: number;
}

/** The document at `version` (default: now), or null if there is no such version. */
export async function loadDocument(store: ChangeStore, docId: string, version?: number): Promise<LoadedDocument | null> {
  const snap = await store.getSnapshot(docId, version);
  if (!snap) return null;
  let changes = await store.getChanges(docId, snap.version);
  if (version !== undefined) {
    if (snap.version + changes.length < version) return null;
    changes = changes.slice(0, version - snap.version);
  }
  return { doc: applyChanges(deserializeDocument(snap.snapshot), changes), version: snap.version + changes.length };
}

/** The document and its comments + suggestions, anchored to the same version. */
export async function loadWithReview(
  store: ChangeStore,
  docId: string,
): Promise<(LoadedDocument & { review: ReviewLayer; lastReviewOp: number }) | null> {
  const checkpoint = await store.getReviewSnapshot(docId);
  // Start both from the version the overlay was folded at.
  const snap = await store.getSnapshot(docId, checkpoint?.version ?? 0);
  if (!snap) return null;
  // Review ops first: each refers to a change that is stored before it.
  const ops = await store.getReviewOps(docId, checkpoint?.lastOp);
  const changes = await store.getChanges(docId, snap.version);
  const oldest = Math.min(snap.version, ...ops.map((o) => o.dependsOnSeq));
  const earlier: Change[] = oldest < snap.version ? await store.getChanges(docId, oldest, snap.version) : [];
  const review = rehydrateReview(
    docId,
    snap.snapshot,
    snap.version,
    changes,
    ops,
    checkpoint ? { layer: checkpoint.layer, earlier } : undefined,
  );
  return {
    doc: applyChanges(deserializeDocument(snap.snapshot), changes),
    version: snap.version + changes.length,
    review,
    lastReviewOp: ops.at(-1)?.serial ?? checkpoint?.lastOp ?? 0,
  };
}

/** Write a snapshot if the change just stored at `seq` completes a stretch. Failing
 *  to is harmless: the next stretch writes one that covers this too. */
export async function maybeCheckpoint(store: ChangeStore, docId: string, seq: number): Promise<void> {
  if ((seq + 1) % CHECKPOINT_EVERY !== 0) return;
  try {
    const now = await loadWithReview(store, docId);
    if (!now) return;
    await store.putSnapshot(docId, now.version, serializeDocument(now.doc));
    await store.putReviewSnapshot(docId, { version: now.version, lastOp: now.lastReviewOp, layer: now.review });
  } catch (e) {
    console.error(`[cw-backend] checkpoint of ${docId} failed`, e);
  }
}
