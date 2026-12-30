// Server-side .docx / .pdf export: reconstruct a document's head version and run
// the (pure, Node-safe) export pipeline, in a worker (isolate/pool.ts).
//
// Media bridge: the stored snapshot dropped image src (kept mediaId). The exporter
// keys embedded images by ImageBlock.src, so we set src = mediaId and feed an
// images map keyed by the same id, pulling bytes from the media table.

import type { ResolvedFontsConfig } from "@forevka/wordcanvas/export";
import { forEachImage, forEachReviewImage, soundDocument, soundReview, withoutLeftovers, type BakeMode, type Document, type ImageSource, type ReviewLayer, type TocOptions } from "@cw/shared";
import type { ChangeStore } from "../store/ChangeStore";
import { loadTagged } from "../store/history";
import { files } from "../isolate/pool";
import { resolveCustomFontBytes } from "./fontCache";

export type ExportFormat = "docx" | "pdf";

export interface ExportedDoc {
  bytes: Uint8Array;
  title: string | null;
  /** Which version of the document it is. */
  version: number;
  /** Stands for this version and its suggestions as they are here (see replaceWithDocx). */
  tag: string;
  /** Codes of what could not be written as it is in the document. */
  warnings: string[];
}

/** Reconstruct + export. Returns null if the document doesn't exist. */
export async function exportDoc(
  docId: string,
  format: ExportFormat,
  store: ChangeStore,
  /** What becomes of suggestions. "keep" is for a .docx: Word's tracked changes and comments. */
  tracked: BakeMode | "keep" = "reject",
  fetcher?: typeof fetch,
  /** What whoever asks may not have (see Principal). */
  without: { history?: false; comments?: false } = {},
): Promise<ExportedDoc | null> {
  const now = await loadFor(store, docId, without);
  if (!now) return null;
  return { ...(await writeDoc(docId, now, format, store, tracked, fetcher)), version: now.version, tag: now.tag, title: await store.getDocumentTitle(docId) };
}

/** The document as it may be written for somebody. */
export async function loadFor(store: ChangeStore, docId: string, without: { history?: false; comments?: false }): Promise<{ doc: Document; review: ReviewLayer; version: number; tag: string } | null> {
  const stored = await loadTagged(store, docId);
  if (!stored) return null;
  const now = { doc: soundDocument(stored.doc), review: soundReview(stored.review), version: stored.version, tag: stored.tag };
  if (without.comments === false) now.review = { ...now.review, threads: [] };
  if (without.history === false) now.doc = withoutLeftovers(now.doc, now.review.suggestions);
  return now;
}

/** Has every image of the document say its media id as its source, and gives those ids. */
export function imageIds({ doc, review }: { doc: Document; review: ReviewLayer }): Set<string> {
  const ids = new Set<string>();
  const hydrate = (img: ImageSource): void => {
    if (!img.mediaId) return;
    img.src = img.mediaId;
    ids.add(img.mediaId);
  };
  forEachImage(doc, hydrate);
  forEachReviewImage(review, hydrate);
  return ids;
}

/** The bytes of an image of the document. A media id in the content is only a claim: the image must
 *  have been stored for this document, as when it is fetched directly. */
export const imageBytes = async (store: ChangeStore, docId: string, id: string): Promise<Uint8Array | undefined> =>
  (await store.documentHasMedia(docId, id)) ? (await store.getMedia(id))?.bytes : undefined;

/** `now`, a version of the document, as a file. */
export async function writeDoc(
  docId: string,
  { doc, review }: { doc: Document; review: ReviewLayer },
  format: ExportFormat,
  store: ChangeStore,
  tracked: BakeMode | "keep",
  fetcher?: typeof fetch,
): Promise<{ bytes: Uint8Array; warnings: string[] }> {
  // The worker folds the review overlay into a clean document so the review-blind writer
  // emits a plain file. Default "reject" = the original baseline (insertions removed,
  // deletions kept); "accept" = the final text. The core writer never sees review.
  const keep = tracked === "keep" && format === "docx";

  // Hydrate media: src = mediaId (stable key), bytes pulled from the store.
  // Including those in what was deleted, which rejecting brings back and a .docx with
  // tracked changes still has.
  const images: Record<string, Uint8Array> = {};
  await Promise.all(
    [...imageIds({ doc, review })].map(async (id) => {
      const bytes = await imageBytes(store, docId, id);
      if (bytes) images[id] = bytes;
    }),
  );

  // The document's saved custom-font config (set at create time) — fetched + cached to
  // bytes so server-side layout/embedding matches the editor.
  const fonts = await resolveCustomFontBytes((await store.getFontsConfig(docId)) ?? undefined, fetcher);
  return files.export({ doc, format, images, fonts, review, ...(keep ? {} : { bake: tracked === "accept" ? "accept" : "reject" }) });
}

/** Stateless headless render: a raw .docx in, a PDF out — the "calculate layout +
 *  fields" path for a renderer-less producer (e.g. a C# pipeline). We import the
 *  bytes (collecting embedded media so images render), BUILD the TOC field's entries
 *  from the document's headings styled by `tocOpts` (page numbers resolve during
 *  layout), then render. Footer PAGE/NUMPAGES are substituted per page by the layout
 *  engine, so "Page X of Y" is correct on every page. Nothing is stored. */
export async function renderPdfFromDocx(
  bytes: Uint8Array,
  tocOpts: TocOptions = {},
  fontsConfig?: ResolvedFontsConfig,
  fetcher?: typeof fetch,
): Promise<Uint8Array> {
  const { doc, media } = await files.import(bytes);
  const images: Record<string, Uint8Array> = {};
  for (const m of media) images[m.src] = m.bytes;

  const fonts = await resolveCustomFontBytes(fontsConfig, fetcher);
  return (await files.export({ doc, format: "pdf", images, fonts, ...(doc.tocInstruction !== undefined ? { toc: tocOpts } : {}) })).bytes;
}
