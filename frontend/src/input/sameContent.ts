// Whether what is selected is still what was copied, after a browser took its time for it.

import { containerBlocks, type Container } from "../../../shared/src/model/ops";
import { BAND_CONTAINERS, type Block, type Document } from "../../../shared/src/model/document";

/** All from the block with the one id to that with the other, with what floats there and its notes,
 *  as a text to compare. Null if there is no such place. */
export function contentBetween(doc: Document, from: string, to: string): string | null {
  const holds = (b: Block, id: string): boolean => b.id === id || (b.kind !== "paragraph" && JSON.stringify(b).includes(JSON.stringify(id)));
  const stories: Block[][] = [...(["body", ...BAND_CONTAINERS] as Container[]).map((c) => containerBlocks(doc, c)), ...Object.values(doc.footnotes ?? {}), ...Object.values(doc.endnotes ?? {})];
  for (const blocks of stories) {
    const [a, b] = [from, to].map((id) => blocks.findIndex((x) => holds(x, id))) as [number, number];
    if (a < 0 || b < 0) continue;
    const text = JSON.stringify(blocks.slice(Math.min(a, b), Math.max(a, b) + 1));
    const notes = [doc.footnotes, doc.endnotes].map((all) => Object.entries(all ?? {}).filter(([id]) => text.includes(JSON.stringify(id))));
    return text + JSON.stringify(notes);
  }
  return null;
}
