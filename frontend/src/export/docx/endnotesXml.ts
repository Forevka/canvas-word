// endnotes.xml — the standard separator pseudo-notes plus one w:endnote per
// real note. Mirrors footnotesXml.ts.

import type { Paragraph } from "@cw/shared";
import { emitBlocks, type PartCtx } from "./documentXml";
import { numbered, withoutPlaces } from "./noteNumber";
import { el, WML_NS, XML_DECL } from "./xmlWrite";

export function endnotesXml(endnotes: Record<string, Paragraph[]>, ctx: PartCtx): string {
  const sep =
    el("w:endnote", { "w:type": "separator", "w:id": -1 }, el("w:p", undefined, el("w:r", undefined, el("w:separator")))) +
    el("w:endnote", { "w:type": "continuationSeparator", "w:id": 0 }, el("w:p", undefined, el("w:r", undefined, el("w:continuationSeparator"))));
  const notes = Object.entries(endnotes)
    .map(([noteId, paras]) => {
      const text = paras.length > 0 ? emitBlocks(paras, 0, ctx) : "<w:p></w:p>";
      const body = ctx.ownMarks?.has(noteId) ? withoutPlaces(text) : numbered(text, "w:endnoteRef", noteId);
      return el("w:endnote", { "w:id": ctx.noteIds?.get(noteId) }, body);
    })
    .join("");
  return XML_DECL + el("w:endnotes", WML_NS, sep + notes);
}
