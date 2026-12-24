// Server-side .docx / .pdf export: reconstruct a document's head version and run
// the (pure, Node-safe) export pipeline. installMeasureHost() injects the DOM-free
// fontkit measurement context, so layout — and PDF rendering — work headless.
//
// Media bridge: the stored snapshot dropped image src (kept mediaId). The exporter
// keys embedded images by ImageBlock.src, so we set src = mediaId and feed an
// images map keyed by the same id, pulling bytes from the media table.

import { runExport, type ResolvedFontsConfig } from "@forevka/wordcanvas/export";
import { installMeasureHost } from "@forevka/wordcanvas/export/measure";
import { runImport } from "@forevka/wordcanvas/import";
import { bakeReview, forEachImage, generateTocIntoDoc, type BakeMode, type TocOptions } from "@cw/shared";
import type { ChangeStore } from "../store/ChangeStore";
import { loadWithReview } from "../store/history";
import { resolveCustomFontBytes } from "./fontCache";

export type ExportFormat = "docx" | "pdf";

export interface ExportedDoc {
  bytes: Uint8Array;
  title: string | null;
}

// A burst of PDF exports is CPU-heavy (full layout per call). Cap concurrency so
// one batch can't starve the event loop / collab traffic.
const MAX_CONCURRENT = Number(process.env.EXPORT_CONCURRENCY ?? 2);
let active = 0;
const queue: (() => void)[] = [];

function acquire(): Promise<void> {
  if (active < MAX_CONCURRENT) {
    active++;
    return Promise.resolve();
  }
  return new Promise<void>((resolve) => queue.push(resolve));
}

function release(): void {
  active--;
  const next = queue.shift();
  if (next) {
    active++;
    next();
  }
}

/** Reconstruct + export. Returns null if the document doesn't exist. */
export async function exportDoc(
  docId: string,
  format: ExportFormat,
  store: ChangeStore,
  bakeMode: BakeMode = "reject",
  fetcher?: typeof fetch,
): Promise<ExportedDoc | null> {
  const now = await loadWithReview(store, docId);
  if (!now) return null;

  // Fold the review overlay into a clean document so the review-blind writer emits
  // a plain file. Default "reject" = the original baseline (insertions removed,
  // deletions kept); "accept" = the final text. The core writer never sees review.
  const doc = bakeReview(now.doc, now.review, bakeMode);

  // Hydrate media: src = mediaId (stable key), bytes pulled from the store.
  const mediaIds = new Set<string>();
  forEachImage(doc, (img) => {
    if (img.mediaId) {
      img.src = img.mediaId;
      mediaIds.add(img.mediaId);
    }
  });
  const images: Record<string, Uint8Array> = {};
  await Promise.all(
    [...mediaIds].map(async (id) => {
      // A mediaId in the content is only a claim. The image must have been stored for
      // this document, as when it is fetched directly.
      if (!(await store.documentHasMedia(docId, id))) return;
      const rec = await store.getMedia(id);
      if (rec) images[id] = rec.bytes;
    }),
  );

  await acquire();
  try {
    // The document's saved custom-font config (set at create time) — fetched +
    // cached to bytes so server-side layout/embedding matches the editor. Resolved
    // under the limiter so remote fetches/cache-writes obey EXPORT_CONCURRENCY.
    const fonts = await resolveCustomFontBytes((await store.getFontsConfig(docId)) ?? undefined, fetcher);
    await installMeasureHost();
    const { bytes } = await runExport(doc, format, images, fonts);
    const title = await store.getDocumentTitle(docId);
    return { bytes, title };
  } finally {
    release();
  }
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
  const { doc, media } = runImport(bytes, undefined, { collectMediaBytes: true });
  // Build the TOC entries in place (no-op when the document has no TOC field).
  const rendered = doc.tocInstruction !== undefined ? generateTocIntoDoc(doc, tocOpts).doc : doc;
  const images: Record<string, Uint8Array> = {};
  for (const m of media) images[m.src] = m.bytes;

  await acquire();
  try {
    // Resolved under the limiter so remote font fetches obey EXPORT_CONCURRENCY.
    const fonts = await resolveCustomFontBytes(fontsConfig, fetcher);
    await installMeasureHost();
    const { bytes: out } = await runExport(rendered, "pdf", images, fonts);
    return out;
  } finally {
    release();
  }
}
