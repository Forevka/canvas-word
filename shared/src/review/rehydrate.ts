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
import { emptyReview, type ReviewAnchor, type ReviewLayer } from "./model";
import { applyReviewOps, type ReviewOp, type ReviewOpEnvelope } from "./ops";
import { gcReviewLayer, mapReviewAnchor, mapReviewAnchorsAll, mapSuggestion, untangled } from "./rebase";
import { byParagraph } from "./resolve";
import { tryApplyEdit } from "../replay";
import { soundDocument, soundReview, soundReviewOp } from "../sound";

/** Map the anchors embedded in a single review op through the mappers of core ops, in their
 *  order. Ops with no positional payload (removeSuggestion, addComment, setThreadStatus, …)
 *  pass through. */
export function mapReviewOpAnchors(op: ReviewOp, ...ms: Mapper[]): ReviewOp {
  return mapThrough(op, ms);
}

function mapThrough(op: ReviewOp, ms: readonly Mapper[]): ReviewOp {
  const mapAnchor = (a: ReviewAnchor): ReviewAnchor => ms.reduce(mapReviewAnchor, a);
  switch (op.type) {
    case "addSuggestion":
      return { ...op, s: ms.reduce(mapSuggestion, op.s) };
    case "addThread":
      return { ...op, t: { ...op.t, anchor: mapAnchor(op.t.anchor) } };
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
export function replayWithReview(
  docId: string,
  base: SerializedDocument,
  baseVersion: number,
  changes: readonly Change[],
  reviewOps: readonly ReviewOpEnvelope[],
  checkpoint?: { layer: ReviewLayer; version: number },
): { doc: Document; review: ReviewLayer } {
  // The position-mappers of each change's ops, in seq order (index i = the change
  // at seq baseVersion + i). Built by replaying the log over the base snapshot —
  // the same fold reconstruct() does, but capturing each op's mapPosition.
  let doc = deserializeDocument(base);
  const mappers: Mapper[] = [];
  const starts: number[] = []; // where those of each change begin
  let then = doc; // at the checkpoint
  for (const ch of changes) {
    starts.push(mappers.length);
    for (const op of ch.ops) {
      const res = tryApplyEdit(doc, op);
      if (!res) continue;
      doc = res.doc;
      mappers.push(res.mapPosition);
    }
    if (checkpoint && baseVersion + starts.length <= checkpoint.version) then = doc;
  }
  const head = baseVersion + changes.length;

  // What leads from version D to head (changes D..head-1).
  const forward = (D: number): Mapper[] => mappers.slice(starts[Math.max(0, D - baseVersion)] ?? mappers.length);

  const layer = checkpoint
    ? { ...mapReviewAnchorsAll(untangled(byParagraph(soundDocument(then), soundReview(checkpoint.layer))), forward(checkpoint.version)), docId, baseVersion: head }
    : emptyReview(docId, head);
  const ops = reviewOps.flatMap((env) => {
    const op = soundReviewOp(env.op);
    return op ? [mapThrough(op, forward(env.dependsOnSeq))] : [];
  });
  // Drop suggestions whose text was removed by later edits (collapsed anchors).
  return { doc, review: gcReviewLayer(applyReviewOps(layer, ops)) };
}
