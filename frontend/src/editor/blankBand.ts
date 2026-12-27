// A header or footer that is open and has nothing to write in yet. The editor shows a paragraph
// there, which gets into the document only with the first thing that is put into it.

import type { BandContainer, Document, Op, Paragraph } from "@cw/shared";
import { applyOp, containerBlocks, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, defaultStylesheet, freshId, resolveStyle } from "@cw/shared";

export interface BlankBand {
  where: BandContainer;
  block: Paragraph;
}

/** In the style for headers or footers if the document has one, as Word does, else in that of the text. */
export function blankBand(doc: Document, where: BandContainer): BlankBand {
  const sheet = doc.stylesheet ?? defaultStylesheet();
  const kind = where.startsWith("header") ? "header" : "footer";
  const own = sheet.styles.find((s) => s.name.toLowerCase() === kind);
  const id = own?.id ?? sheet.defaultStyleId;
  const { char, para } = resolveStyle(sheet, id);
  const style = { ...DEFAULT_PARA_STYLE, ...para, ...(own ? {} : { spaceBeforePx: 0, spaceAfterPx: 0 }), namedStyle: id };
  return { where, block: { kind: "paragraph", id: freshId(), revision: 0, runs: [{ text: "", style: { ...DEFAULT_CHAR_STYLE, ...char } }], style } };
}

const insertion = (doc: Document, { where, block }: BlankBand): Op => ({ type: "insertBlock", index: containerBlocks(doc, where).length, block, where });

/** The document with the paragraph, or null if the header or footer has one already. */
export const withBlank = (doc: Document, blank: BlankBand): Document | null =>
  containerBlocks(doc, blank.where).some((b) => b.kind === "paragraph" || b.kind === "table") ? null : applyOp(doc, insertion(doc, blank)).doc;

/** What an edit does with the paragraph: nothing, only change its look, or put something there. */
export function useOfBlank(ops: readonly Op[], { where, block }: BlankBand): "none" | "look" | "content" {
  if (!ops.some((op) => ("where" in op && op.where === where) || JSON.stringify(op).includes(block.id))) return "none";
  return ops.every((op) => (op.type === "setParaStyle" || op.type === "setRuns") && op.blockId === block.id) ? "look" : "content";
}

/** The same edit for `doc`, which doesn't have the paragraph yet. An insertion rather than the
 *  whole header at once: of two people who begin one at the same time, both keep what they wrote. */
export const withInsertion = (doc: Document, ops: readonly Op[], blank: BlankBand): Op[] => [insertion(doc, blank), ...ops];
