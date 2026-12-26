import type { Document, ReviewLayer } from "@cw/shared";

/** The document without footnotes and endnotes that nothing points to. Deleting the text a
 *  note belongs to leaves the note behind, so that undo brings it back; it isn't shown, but
 *  whoever gets the document could read it. `review` can hold deleted text that points to one. */
export function withoutLostNotes(doc: Document, review: ReviewLayer): Document {
  if (!doc.footnotes && !doc.endnotes) return doc;
  const used = { footnotes: new Set<unknown>(), endnotes: new Set<unknown>() };
  const visit = (value: unknown): void => {
    if (!value || typeof value !== "object") return;
    const { footnoteRef, endnoteRef } = value as { footnoteRef?: unknown; endnoteRef?: unknown };
    if (footnoteRef !== undefined) used.footnotes.add(footnoteRef);
    if (endnoteRef !== undefined) used.endnotes.add(endnoteRef);
    for (const child of Object.values(value)) visit(child);
  };
  visit([doc.blocks, doc.section, review.suggestions]);
  const kept = { ...doc };
  for (const kind of ["footnotes", "endnotes"] as const) {
    if (doc[kind]) kept[kind] = Object.fromEntries(Object.entries(doc[kind]).filter(([id]) => used[kind].has(id)));
  }
  return kept;
}
