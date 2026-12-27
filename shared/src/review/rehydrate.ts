// Late-join rehydration: fold the persisted review-op log into a ReviewLayer
// whose anchors are fast-forwarded to the document's HEAD version. Each stored
// op carries the core version its anchor was authored against (dependsOnSeq);
// replaying the change log gives a position-mapper per change, and an op's
// anchor is mapped through the changes applied after its dependsOnSeq. So a user
// opening a shared document sees every suggestion/comment correctly placed
// against the current text. REVIEW.md §6.

import type { MapPosition as Mapper } from "../model/ops";
import { deserializeDocument, type SerializedDocument } from "../persist/serialize";
import type { Document } from "../model/document";
import type { Change } from "../change";
import { emptyReview, type ReviewLayer } from "./model";
import { applyReviewOps, type ReviewOp, type ReviewOpEnvelope } from "./ops";
import { mapThread } from "./places";
import { gcReviewLayer, mapReviewAnchorsAll, mapSuggestion, untangled } from "./rebase";
import { byParagraph } from "./resolve";
import { mappersOn } from "../replay";
import { soundDocument, soundReview, soundReviewOp } from "../sound";

/** Map the anchors embedded in a single review op through the mappers of core ops, in their
 *  order. Ops with no positional payload (removeSuggestion, addComment, setThreadStatus, …)
 *  pass through. */
export function mapReviewOpAnchors(op: ReviewOp, ...ms: Mapper[]): ReviewOp {
  return mapThrough(op, ms);
}

function mapThrough(op: ReviewOp, ms: readonly Mapper[]): ReviewOp {
  switch (op.type) {
    case "addSuggestion":
      return { ...op, s: ms.reduce(mapSuggestion, op.s) };
    case "addThread":
      return { ...op, t: ms.reduce(mapThread, op.t) };
    case "growSuggestion":
      return { ...op, end: ms.reduce((p, m) => m(p), op.end) };
    default:
      return op;
  }
}

/** `checkpoint` is an overlay already folded up to a version (>= baseVersion); the
 *  given `reviewOps` are the ones it does not contain yet. */
export function rehydrateReview(
  docId: string,
  base: SerializedDocument,
  baseVersion: number,
  changes: readonly Change[],
  reviewOps: readonly ReviewOpEnvelope[],
  checkpoint?: { layer: ReviewLayer; version: number },
): ReviewLayer {
  return replayWithReview(docId, base, baseVersion, changes, reviewOps, checkpoint).review;
}

/** rehydrateReview, and the document it replayed for that. */
export function replayWithReview(...args: Parameters<typeof replayingWithReview>): { doc: Document; review: ReviewLayer } {
  const steps = replayingWithReview(...args);
  for (;;) {
    const step = steps.next();
    if (step.done) return step.value;
  }
}

/** The same in steps of at most one change, since there can be tens of thousands. What is anchored moves
 *  along with each, so that no more than one of the documents in between is kept. */
export function* replayingWithReview(
  docId: string,
  base: SerializedDocument,
  baseVersion: number,
  changes: readonly Change[],
  reviewOps: readonly ReviewOpEnvelope[],
  checkpoint?: { layer: ReviewLayer; version: number },
): Generator<void, { doc: Document; review: ReviewLayer }> {
  let doc = deserializeDocument(base);
  yield;
  let version = baseVersion;
  const ops = reviewOps.flatMap((env) => {
    const op = soundReviewOp(env.op);
    return op ? [{ op, since: env.dependsOnSeq }] : [];
  });
  const waiting = [...ops].sort((a, b) => b.since - a.since);
  const moving: typeof ops = [];
  let layer: ReviewLayer | null = null;
  const laidOut = (saved: ReviewLayer): ReviewLayer => untangled(byParagraph(soundDocument(doc), soundReview(saved)));
  for (const ch of changes) {
    if (checkpoint && !layer && checkpoint.version <= version) {
      layer = laidOut(checkpoint.layer);
      yield;
    }
    while (waiting.length > 0 && waiting.at(-1)!.since <= version) moving.push(waiting.pop()!);
    const through = mappersOn(doc, ch.ops);
    doc = through.doc;
    if (layer) layer = mapReviewAnchorsAll(layer, through.mappers);
    for (const m of moving) m.op = mapThrough(m.op, through.mappers);
    version++;
    yield;
  }
  if (checkpoint) layer ??= laidOut(checkpoint.layer);
  yield;
  const at = layer ? { ...layer, docId, baseVersion: version } : emptyReview(docId, version);
  // Drop suggestions whose text was removed by later edits (collapsed anchors).
  return { doc, review: gcReviewLayer(applyReviewOps(at, ops.map(({ op }) => op))) };
}
