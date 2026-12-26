// Export bake — fold all suggestions into a clean Document on a COPY, so the
// existing docx/PDF writers (which are review-blind) emit a plain file. Isomorphic
// (used by the editor's exportDocx AND the backend export route). Default export
// bakes "reject" (the original baseline: insertions removed, deletions kept);
// "accept" yields the final text. Comments aren't written by the core writers, so
// they need no baking.

import { tryApplyEdit } from "../replay";
import { soundDocument, soundReview } from "../sound";
import type { Document } from "../model/document";
import type { DocPosition } from "../model/position";
import type { ReviewLayer } from "./model";
import { mapReviewAnchors } from "./rebase";
import { acceptAllSuggestions, rejectAllSuggestions } from "./resolve";

export type BakeMode = "accept" | "reject";

/** Resolve every suggestion against `doc` and return the resulting Document.
 *  reject (default) = remove insertions, keep deletions → the original baseline.
 *  accept = keep insertions, remove deletions → the final text. */
export function bakeReview(doc: Document, review: ReviewLayer, mode: BakeMode = "reject"): Document {
  return bakeSuggestions(doc, review, mode).doc;
}

/** The same, with the review that is left: no suggestions, and the comments on their words.
 *  `mapPosition` says where a place in the document is now. */
export function bakeSuggestions(model: Document, layer: ReviewLayer, mode: BakeMode): { doc: Document; review: ReviewLayer; mapPosition: (at: DocPosition) => DocPosition } {
  const [doc, review] = [soundDocument(model), soundReview(layer)];
  const mappers: ((at: DocPosition) => DocPosition)[] = [];
  const mapPosition = (at: DocPosition): DocPosition => mappers.reduce((p, map) => map(p), at);
  if (review.suggestions.length === 0) return { doc, review, mapPosition };
  const res = mode === "accept" ? acceptAllSuggestions(doc, review) : rejectAllSuggestions(doc, review);
  // resolveAll emits ops back-to-front in document order, so applying them in
  // sequence keeps every op's coordinates valid (later edits don't shift earlier).
  let d = doc;
  let left: ReviewLayer = { ...review, suggestions: [] };
  for (const op of res.ops) {
    const edited = tryApplyEdit(d, op); // bookmarks go along
    if (!edited) continue;
    d = edited.doc;
    mappers.push(edited.mapPosition);
    left = mapReviewAnchors(left, edited.mapPosition);
  }
  return { doc: d, review: left, mapPosition };
}
