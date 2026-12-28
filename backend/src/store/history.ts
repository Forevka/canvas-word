// Reading a document back out of its history, and keeping that cheap. A document is
// its newest snapshot plus the changes since. A new snapshot is written every CHECKPOINT_EVERY
// changes, or after CHECKPOINT_OPS ops if that is sooner (accepting every suggestion is one
// change with thousands), so opening one never replays more than that.
import { createHash } from "node:crypto";
import {
  deserializeDocument,
  replayingWithReview,
  serializeDocument,
  tryApplyEdit,
  type Change,
  type Document,
  type ReviewLayer,
  type SerializedDocument,
} from "@cw/shared";
import type { ChangeStore } from "./ChangeStore";
import { withStored } from "./refused";
import { inTurns, pause } from "./turns";

export const CHECKPOINT_EVERY = 500;
export const CHECKPOINT_OPS = 2_000;
const READ_TRIES = 3;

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
  return { doc: await inTurns(applying(snap.snapshot, changes)), version: snap.version + changes.length };
}

function* applying(base: SerializedDocument, changes: readonly Change[]): Generator<void, Document> {
  let doc = withStored(() => deserializeDocument(base));
  yield;
  for (const { ops } of changes) {
    for (const op of ops) {
      doc = withStored(() => tryApplyEdit(doc, op))?.doc ?? doc;
      yield;
    }
  }
  return doc;
}

/** The document and its comments + suggestions, anchored to the same version. For an
 *  earlier `version` they are as they were then, going by the version each was made on.
 *  `upTo` leaves out what came after that op without changing the text, as accepting an
 *  insertion does. Text and formatting that somebody suggests are stored before the
 *  suggestion, so if the text has them, it still counts, unless it was settled by then and
 *  only came back later. */
export async function loadWithReview(
  store: ChangeStore,
  docId: string,
  version?: number,
  upTo = Infinity,
): Promise<(LoadedDocument & { review: ReviewLayer; lastReviewOp: number }) | null> {
  let last = await store.getReviewSnapshot(docId, version);
  if (version && last && last.lastOp > upTo) last = await store.getReviewSnapshot(docId, version - 1);
  // Review ops first: each refers to a change that is stored before it.
  const log = await store.getReviewOps(docId, upTo === Infinity ? last?.lastOp : 0);
  const settled = new Set(log.flatMap(({ serial, op }) => (serial <= upTo && op.type === "removeSuggestion" ? [op.id] : [])));
  const ops = log.filter(
    ({ serial, op, dependsOnSeq }) =>
      serial > (last?.lastOp ?? 0) && (version === undefined || dependsOnSeq <= version) &&
      (serial <= upTo || (op.type === "addSuggestion" && op.s.kind !== "delete" && !settled.has(op.s.id))),
  );
  // Start from a snapshot that is no newer than anything an anchor refers to.
  let from = last?.version ?? 0;
  for (const op of ops) from = Math.min(from, op.dependsOnSeq);
  const snap = await store.getSnapshot(docId, from);
  if (!snap) return null;
  const changes = await store.getChanges(docId, snap.version, version);
  if (version !== undefined && snap.version + changes.length < version) return null;
  const { doc, review } = await inTurns(replayingWithReview(docId, snap.snapshot, snap.version, changes, ops, last ?? undefined));
  const now = {
    doc,
    version: snap.version + changes.length,
    review,
    lastReviewOp: ops.at(-1)?.serial ?? last?.lastOp ?? 0,
  };
  // An older server wrote those in between (see getSnapshot). The next one may be far off.
  if (version === undefined && now.version - (last?.version ?? 0) > CHECKPOINT_EVERY) await checkpoint(store, docId, now);
  return now;
}

/** Another one for every change to the document or its suggestions, which don't count as versions. Comments
 *  make no difference. Whichever store or snapshot it was read from, the same is the same. `created` (getBrief)
 *  tells it from one that had the same id and was deleted. */
export function documentTag(docId: string, created: string | undefined, { version, review }: { version: number; review: ReviewLayer }): string {
  // Postgres gives the keys of an object back in an order of its own.
  const inOrder = (_: string, v: unknown): unknown => (v && typeof v === "object" && !Array.isArray(v) ? Object.fromEntries(Object.entries(v).sort(([a], [b]) => (a < b ? -1 : 1))) : v);
  const suggestions = [...review.suggestions].sort((a, b) => (a.id < b.id ? -1 : 1));
  return createHash("sha256").update(JSON.stringify([docId, created, version, suggestions], inOrder)).digest("base64url").slice(0, 22);
}

/** The document as it is, with its tag. Its text and suggestions are read one after the other, so both are read again if
 *  somebody stored something in between. Not forever: the tag can then be one that the document never had, and with
 *  that nothing is replaced. */
export async function loadTagged(store: ChangeStore, docId: string): Promise<(NonNullable<Awaited<ReturnType<typeof loadWithReview>>> & { created: string | undefined; tag: string }) | null> {
  let brief = await store.getBrief(docId);
  for (let tries = 1; brief; tries++) {
    const now = await loadWithReview(store, docId);
    const after = await store.getBrief(docId);
    if (after?.revision === brief.revision || tries === READ_TRIES) return now && { ...now, created: brief.created, tag: documentTag(docId, brief.created, now) };
    brief = after;
  }
  return null;
}

/** Write a snapshot, and return its version. Failing to is harmless: the next stretch
 *  writes one that covers this too. */
export async function checkpoint(store: ChangeStore, docId: string, loaded?: Awaited<ReturnType<typeof loadWithReview>>): Promise<number | null> {
  try {
    const now = loaded ?? (await loadWithReview(store, docId));
    if (!now) return null;
    await pause();
    await store.putSnapshot(docId, now.version, serializeDocument(now.doc));
    await store.putReviewSnapshot(docId, { version: now.version, lastOp: now.lastReviewOp, layer: now.review });
    return now.version;
  } catch (e) {
    console.error(`[cw-server] checkpoint of ${docId} failed`, e);
    return null;
  }
}
