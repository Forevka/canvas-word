// What a document says, for a search index. A paragraph is a line and so is a row of a
// table, its cells separated by tabs. Text boxes come where they are anchored, footnotes and
// endnotes at the end. Headers and footers, hidden text and the numbers that point to notes
// are left out.
import { isHiddenParagraph, joinLines } from "./model/text";
import type { Block, Document, Paragraph } from "./model/document";
import { displayDocument } from "./display";
import { bakeReview, type BakeMode } from "./review/bake";
import type { ReviewLayer } from "./review/model";
import { countText } from "./wordCount";

/** `words` are counted the way the editor's status bar does. With `review`, `tracked` says
 *  what becomes of its suggestions. */
export function documentText(model: Document, review?: ReviewLayer, tracked: BakeMode = "accept"): { text: string; words: number } {
  const { doc } = displayDocument(review ? bakeReview(model, review, tracked) : model); // captions, citations and so on as they read
  const noted = { footnotes: new Set<string>(), endnotes: new Set<string>() };
  const paragraph = (p: Paragraph): string[] => {
    if (isHiddenParagraph(p)) return [];
    const text = p.runs.map((r) => {
      if (r.style.hidden) return "";
      if (r.style.footnoteRef) noted.footnotes.add(r.style.footnoteRef);
      else if (r.style.endnoteRef) noted.endnotes.add(r.style.endnoteRef);
      else return r.text;
      return "";
    });
    // A line break within the paragraph, and what stands for an equation.
    return [joinLines(text.join(""), " ", /[\n\v]/).replaceAll("\uFFFC", "")];
  };
  const lines = (blocks: readonly Block[]): string[] =>
    blocks.flatMap((b) => {
      if (b.kind === "paragraph") return paragraph(b);
      if (b.kind === "table") return b.rows.map((row) => row.cells.map((c) => lines(c.blocks).filter(Boolean).join(" ")).join("\t"));
      if (b.kind === "shape") return [...lines(b.text?.blocks ?? []), ...lines((b.group?.children ?? []).map((c) => c.shape))];
      return [];
    });
  const out = lines(doc.blocks);
  for (const kind of ["footnotes", "endnotes"] as const) for (const id of noted[kind]) out.push(...lines(doc[kind]?.[id] ?? []));
  const text = out.join("\n");
  return { text, words: countText(text).words };
}
