// All suggestions accepted or rejected at once. Without the table of contents (bake.ts), which
// would bring everything that references need into the worker that opens files.

import { tryApplyEdit } from "../replay";
import type { Document } from "../model/document";
import type { Op } from "../model/ops";
import type { DocPosition } from "../model/position";
import type { ReviewLayer } from "./model";
import { mapReviewAnchors } from "./rebase";
import { acceptAllSuggestions, rejectAllSuggestions } from "./resolve";

export type BakeMode = "accept" | "reject";

export interface Baked {
  doc: Document;
  review: ReviewLayer;
  mapPosition: (at: DocPosition) => DocPosition;
}

export function settleAll(doc: Document, review: ReviewLayer, mode: BakeMode): Baked {
  const res = mode === "accept" ? acceptAllSuggestions(doc, review) : rejectAllSuggestions(doc, review);
  return withOps({ doc, review: { ...review, suggestions: [] }, mapPosition: (at) => at }, res.ops);
}

// resolveAll emits ops back-to-front in document order, so applying them in
// sequence keeps every op's coordinates valid (later edits don't shift earlier).
export function withOps({ doc, review, mapPosition }: Baked, ops: readonly Op[]): Baked {
  const mappers = [mapPosition];
  for (const op of ops) {
    const edited = tryApplyEdit(doc, op); // bookmarks go along
    if (!edited) continue;
    doc = edited.doc;
    mappers.push(edited.mapPosition);
    review = mapReviewAnchors(review, edited.mapPosition);
  }
  return { doc, review, mapPosition: (at) => mappers.reduce((p, map) => map(p), at) };
}
