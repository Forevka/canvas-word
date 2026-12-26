// What a document says, for a host's search index. A paragraph is a line and so is a row
// of a table, its cells separated by tabs. Text boxes come where they are anchored,
// footnotes and endnotes at the end. Headers and footers, hidden text and the numbers that
// point to notes are left out.
import { bakeReview, countText, isHiddenParagraph, resolveReferences, type BakeMode, type Block, type Document, type Paragraph } from "@cw/shared";
import type { ChangeStore } from "../store/ChangeStore";
import { loadWithReview } from "../store/history";

/** At most `max` characters, and never half of one. */
export const cut = (text: string, max: number): string => (text.length <= max ? text : text.slice(0, max).replace(/[\uD800-\uDBFF]$/, ""));

export function plainText(model: Document): string {
  const { doc } = resolveReferences(model); // captions and cross-references as they read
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
    return [text.join("").replace(/\s*\n\s*/g, " ").replaceAll("\uFFFC", "")];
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
  return out.join("\n");
}

export interface DocumentText {
  version: number;
  text: string;
  /** Counted the way the editor's status bar does. */
  words: number;
}

/** Remembers the texts asked for last, as long as nothing happens to those documents. */
export class DocumentTexts {
  private readonly known = new Map<string, DocumentText & { revision: string }>();
  private size = 0;

  constructor(private readonly maxChars = 20_000_000) {}

  /** Null if there is no such document. */
  async get(store: ChangeStore, namespace: string, docId: string, tracked: BakeMode): Promise<DocumentText | null> {
    // First, so that what is remembered can be newer than the revision says, but never older.
    const revision = (await store.getBrief(docId))?.revision;
    if (revision === undefined) return null;
    const key = JSON.stringify([namespace, docId, tracked]);
    const old = this.known.get(key);
    if (old) this.forget(key, old);
    if (old?.revision === revision) return this.keep(key, old);
    const now = await loadWithReview(store, docId);
    if (!now) return null;
    const text = plainText(bakeReview(now.doc, now.review, tracked));
    return this.keep(key, { version: now.version, text, words: countText(text).words, revision });
  }

  private keep(key: string, entry: DocumentText & { revision: string }): DocumentText {
    const other = this.known.get(key); // asked for twice at once
    if (other) this.forget(key, other);
    this.known.set(key, entry);
    this.size += entry.text.length;
    for (const [k, e] of this.known) {
      if (this.size <= this.maxChars) break;
      this.forget(k, e);
    }
    return entry;
  }

  private forget(key: string, entry: DocumentText): void {
    this.known.delete(key);
    this.size -= entry.text.length;
  }
}
