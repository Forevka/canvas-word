// The places of a document that have text of their own, for both review adapters.
import { BAND_CONTAINERS, type Block, type Document, type Paragraph } from "@cw/shared";

/** What has text of its own: the body, the headers and footers of the last section, the notes and the text boxes. */
export function storiesOf(doc: Document): Block[][] {
  const pages = [doc.blocks, ...BAND_CONTAINERS.flatMap((band) => (doc.section[band] ? [doc.section[band]] : []))];
  const boxes = pages.flatMap((list) => list.flatMap((b) => (b.kind === "shape" && b.text ? [b.text.blocks] : [])));
  return [...pages, ...Object.values(doc.footnotes ?? {}), ...Object.values(doc.endnotes ?? {}), ...boxes];
}
/** The document with other blocks in each of these. */
export function withStories(doc: Document, to: (blocks: Block[]) => Block[]): Document {
  const page = (blocks: Block[]): Block[] => to(blocks).map((b) => (b.kind === "shape" && b.text ? { ...b, text: { ...b.text, blocks: to(b.text.blocks) as Paragraph[] } } : b));
  const notes = (all: Record<string, Paragraph[]>): Record<string, Paragraph[]> => Object.fromEntries(Object.entries(all).map(([id, blocks]) => [id, to(blocks) as Paragraph[]]));
  const bands = Object.fromEntries(BAND_CONTAINERS.flatMap((band) => (doc.section[band] ? [[band, page(doc.section[band])]] : [])));
  return { ...doc, blocks: page(doc.blocks), section: { ...doc.section, ...bands }, ...(doc.footnotes ? { footnotes: notes(doc.footnotes) } : {}), ...(doc.endnotes ? { endnotes: notes(doc.endnotes) } : {}) };
}
/** These blocks, and those of every cell in them, in document order. */
export function* listsIn(blocks: Block[]): Generator<Block[]> {
  yield blocks;
  for (const b of blocks) if (b.kind === "table") for (const r of b.rows) for (const c of r.cells) yield* listsIn(c.blocks);
}
/** Every list of blocks in the document. */
export function* lists(doc: Document): Generator<Block[]> {
  for (const story of storiesOf(doc)) yield* listsIn(story);
}
