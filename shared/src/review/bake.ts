// Export bake — fold all suggestions into a clean Document on a COPY, so the
// existing docx/PDF writers (which are review-blind) emit a plain file. Isomorphic
// (used by the editor's exportDocx AND the backend export route). Default export
// bakes "reject" (the original baseline: insertions removed, deletions kept);
// "accept" yields the final text. Comments aren't written by the core writers, so
// they need no baking.

import { soundDocument, soundReview } from "../sound";
import { contentsOps, isContentsEntry } from "../toc";
import type { Document } from "../model/document";
import type { Op } from "../model/ops";
import type { ReviewLayer } from "./model";
import { settleAll, withOps, type BakeMode, type Baked } from "./settle";

export type { BakeMode };

/** Resolve every suggestion against `doc` and return the resulting Document.
 *  reject (default) = remove insertions, keep deletions → the original baseline.
 *  accept = keep insertions, remove deletions → the final text. */
export function bakeReview(doc: Document, review: ReviewLayer, mode: BakeMode = "reject"): Document {
  return bakeSuggestions(doc, review, mode).doc;
}

/** The same, with the review that is left: no suggestions, and the comments on their words.
 *  `mapPosition` says where a place in the document is now. */
export function bakeSuggestions(model: Document, layer: ReviewLayer, mode: BakeMode): Baked {
  const [doc, review] = [soundDocument(model), soundReview(layer)];
  if (review.suggestions.length === 0) return { doc, review, mapPosition: (at) => at };
  const settled = settleAll(doc, review, mode);
  if (!doc.blocks.some(isContentsEntry)) return settled;
  // The contents are text of their own, and would go on saying what is only suggested.
  const other = settleAll(doc, review, mode === "accept" ? "reject" : "accept");
  return withOps(settled, contentsOps(settled.doc, [doc, other.doc]));
}

/** The ops that make the contents say, line by line, what the headings say once all suggestions
 *  are accepted. What else a file has in them stays. */
export function contentsUpdate(doc: Document, review?: ReviewLayer): Op[] {
  if (!review || review.suggestions.length === 0) return contentsOps(doc, [doc], doc);
  return contentsOps(doc, [doc, settleAll(doc, review, "reject").doc], settleAll(doc, review, "accept").doc);
}
