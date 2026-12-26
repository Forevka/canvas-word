// Export bake — fold all suggestions into a clean Document on a COPY, so the
// existing docx/PDF writers (which are review-blind) emit a plain file. Isomorphic
// (used by the editor's exportDocx AND the backend export route). Default export
// bakes "reject" (the original baseline: insertions removed, deletions kept);
// "accept" yields the final text. Comments aren't written by the core writers, so
// they need no baking.

import { tryApplyEdit } from "../replay";
import { soundDocument, soundReview } from "../sound";
import { contentsOps, isContentsEntry } from "../toc";
import type { Document } from "../model/document";
import type { Op } from "../model/ops";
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

interface Baked {
  doc: Document;
  review: ReviewLayer;
}

/** The same, with the review that is left: no suggestions, and the comments on their words. */
export function bakeSuggestions(model: Document, layer: ReviewLayer, mode: BakeMode): Baked {
  const [doc, review] = [soundDocument(model), soundReview(layer)];
  if (review.suggestions.length === 0) return { doc, review };
  const settled = settle(doc, review, mode);
  if (!doc.blocks.some(isContentsEntry)) return settled;
  // The contents are text of their own, and would go on saying what is only suggested.
  const other = settle(doc, review, mode === "accept" ? "reject" : "accept");
  return withOps(settled, contentsOps(settled.doc, [doc, other.doc]));
}

function settle(doc: Document, review: ReviewLayer, mode: BakeMode): Baked {
  const res = mode === "accept" ? acceptAllSuggestions(doc, review) : rejectAllSuggestions(doc, review);
  return withOps({ doc, review: { ...review, suggestions: [] } }, res.ops);
}

// resolveAll emits ops back-to-front in document order, so applying them in
// sequence keeps every op's coordinates valid (later edits don't shift earlier).
function withOps({ doc, review }: Baked, ops: readonly Op[]): Baked {
  for (const op of ops) {
    const edited = tryApplyEdit(doc, op); // bookmarks go along
    if (!edited) continue;
    doc = edited.doc;
    review = mapReviewAnchors(review, edited.mapPosition);
  }
  return { doc, review };
}
