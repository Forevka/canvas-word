// Main-thread export API — the only module the app imports.
//
//   const { bytes, warnings } = await exportDocument(doc, "pdf");
//
// Runs the pipeline in a lazily-created singleton worker (terminated after 30s
// idle). Embedded image bytes are resolved HERE (blob:/data:/http URLs only
// resolve on the main thread) and handed to the worker, which never touches the
// network or the DOM.

import { forEachReviewImage, soundDocument, soundReview, type Block, type Document, type ReviewLayer } from "@cw/shared";
import type { ExportFormat, ExportResult, FromExportWorker, ImageBytes, ToExportWorker } from "./types";
import { hasBlockType } from "../blockRegistry";
import type { Compared } from "../review/ooxml/compared";
import {
  CUSTOM_FONT_STYLES,
  faceUrlForStyle,
  type CustomFontFaceBytes,
  type CustomFontPayload,
  type ResolvedFontsConfig,
} from "../fonts/customRegistry";

import { loadBundledFont } from "./shared/bundledFonts";
import { CJK_FONT_FILE, CJK_MORE_FONT_FILE, FONT_FILES, SINGLE_FACE_FILES } from "../fonts/clones";
import { charactersOf, lacksCjk } from "../fonts/cjkMore";
import { drawable } from "./pdf/drawable";

export type { ExportFormat, ExportResult, ExportWarning } from "./types";

// Intentionally mirrors the same constant in importDocx.ts (both are worker-host files).
const IDLE_TERMINATE_MS = 30_000;

// Bound main-thread custom-font fetches so a slow or oversized URL can't stall an
// export (it blocks Promise.all([resolveImages, resolveFonts])) or balloon memory.
const FONT_FETCH_TIMEOUT_MS = 15_000;
const FONT_FETCH_MAX_BYTES = 10 * 1024 * 1024;

interface Pending {
  resolve: (r: ExportResult) => void;
  reject: (e: Error) => void;
}

let worker: Worker | null = null;
/** Whether the current worker has been sent the bundled fonts, and whether that was all. */
let workerHasFonts = false;
let someFontsMissing = false;
let idleTimer: ReturnType<typeof setTimeout> | undefined;
let nextId = 0;
const pending = new Map<number, Pending>();

export const newExportWorker = (): Worker => new Worker(new URL("./worker.ts", import.meta.url), { type: "module" });

function ensureWorker(): Worker {
  if (idleTimer !== undefined) {
    clearTimeout(idleTimer);
    idleTimer = undefined;
  }
  if (worker) return worker;
  worker = newExportWorker();
  workerHasFonts = false;
  someFontsMissing = false;
  worker.onmessage = (e: MessageEvent<FromExportWorker>): void => {
    const msg = e.data;
    const job = pending.get(msg.id);
    if (!job) return;
    if (msg.type === "done") {
      pending.delete(msg.id);
      job.resolve({ bytes: msg.bytes, warnings: msg.warnings });
    } else if (msg.type === "error") {
      pending.delete(msg.id);
      job.reject(new Error(msg.message));
    }
    if (pending.size === 0) scheduleIdleTerminate();
  };
  worker.onerror = (e): void => {
    const err = new Error(`export worker failed: ${e.message}`);
    for (const job of pending.values()) job.reject(err);
    pending.clear();
    worker?.terminate();
    worker = null;
  };
  return worker;
}

function scheduleIdleTerminate(): void {
  if (idleTimer !== undefined) clearTimeout(idleTimer);
  idleTimer = setTimeout(() => {
    worker?.terminate();
    worker = null;
    idleTimer = undefined;
  }, someFontsMissing ? 0 : IDLE_TERMINATE_MS); // it sets its fonts up once, so the next export needs a new one
}

/** The bundled fonts' bytes. One that fails to load is left out: the worker says so, and
 *  uses another in its place. */
export async function bundledFonts(): Promise<{ bundled: Record<string, Uint8Array>; complete: boolean }> {
  const files = [...FONT_FILES, ...Object.values(SINGLE_FACE_FILES)].filter((f) => f !== CJK_MORE_FONT_FILE); // see cjkMoreFor
  const loaded = await Promise.all(files.map(async (f) => [f, await loadBundledFont(f).catch(() => null)] as const));
  const found = loaded.filter((e): e is [string, Uint8Array<ArrayBuffer>] => e[1] !== null);
  return { bundled: Object.fromEntries(found), complete: found.length === files.length };
}

/** The second CJK font, by itself, if `content` has a character for it: the worker can't fetch it. */
export async function cjkMoreFor(bundled: Record<string, Uint8Array>, content: unknown): Promise<Record<string, Uint8Array>> {
  const first = bundled[CJK_FONT_FILE];
  if (!first || !lacksCjk(content, () => false)) return {};
  const has = charactersOf(first);
  if (!lacksCjk(content, (c) => has.has(c))) return {};
  const bytes = await loadBundledFont(CJK_MORE_FONT_FILE).catch(() => null);
  return bytes ? { [CJK_MORE_FONT_FILE]: bytes } : {};
}

/** Every image src referenced anywhere in the document (body, tables, bands,
 *  section breaks). Footnotes hold only paragraphs, so they carry no images. */
function collectImageSrcs(doc: Document): Set<string> {
  const out = new Set<string>();
  const walk = (blocks: Block[] | undefined): void => {
    if (!blocks) return;
    for (const b of blocks) {
      if (b.kind === "image") out.add(b.src);
      else if (b.kind === "table") for (const row of b.rows) for (const cell of row.cells) walk(cell.blocks);
      else if (b.kind === "paragraph" && b.style.sectionBreak) {
        const p = b.style.sectionBreak.props;
        walk(p.header); walk(p.footer); walk(p.headerFirst);
        walk(p.headerEven); walk(p.footerFirst); walk(p.footerEven);
      }
    }
  };
  walk(doc.blocks);
  const s = doc.section;
  walk(s.header); walk(s.footer); walk(s.headerFirst);
  walk(s.headerEven); walk(s.footerFirst); walk(s.footerEven);
  if (doc.watermark?.kind === "picture") out.add(doc.watermark.src);
  return out;
}

/** Whether the doc has a custom block whose type is REGISTERED here — the only
 *  case where inline (main-thread) export renders more than the worker would.
 *  (An unregistered custom block paints a placeholder either way, so it stays on
 *  the worker.) Walks the body, table cells, and section-break bands. */
export function hasRenderableCustomBlock(doc: Document): boolean {
  let found = false;
  const walk = (blocks: Block[] | undefined): void => {
    if (!blocks || found) return;
    for (const b of blocks) {
      if (found) return;
      if (b.kind === "custom") {
        if (hasBlockType(b.customType)) found = true;
      } else if (b.kind === "table") {
        for (const row of b.rows) for (const cell of row.cells) walk(cell.blocks);
      } else if (b.kind === "paragraph" && b.style.sectionBreak) {
        const p = b.style.sectionBreak.props;
        walk(p.header); walk(p.footer); walk(p.headerFirst);
        walk(p.headerEven); walk(p.footerFirst); walk(p.footerEven);
      }
    }
  };
  walk(doc.blocks);
  if (!found) {
    const s = doc.section;
    walk(s.header); walk(s.footer); walk(s.headerFirst);
    walk(s.headerEven); walk(s.footerFirst); walk(s.footerEven);
  }
  return found;
}

/** True for an external (http/https) image URL — a linked ("Link to File") image
 *  whose bytes live on another host, subject to that host's CORS policy. */
const EXTERNAL_SRC = /^https?:\/\//i;

/** Exported for tests. Fetches every image src's bytes (main thread only) and
 *  reports external (http/https) srcs whose read the browser refused — almost
 *  always CORS. */
export async function resolveImages(doc: Document, review?: ReviewLayer, format?: ExportFormat): Promise<{ images: ImageBytes; failedExternal: string[] }> {
  const all = new Set(collectImageSrcs(doc));
  // A deleted row or table is still in a file that says so, with its images.
  if (review) forEachReviewImage(review, (img) => void (img.src && all.add(img.src)));
  const srcs = [...all];
  const images: ImageBytes = {};
  const failedExternal: string[] = [];
  await Promise.all(
    srcs.map(async (src) => {
      try {
        const res = await fetch(src);
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
        images[src] = new Uint8Array(await res.arrayBuffer());
      } catch {
        // A cross-origin (http/https) image the browser refused to let us READ —
        // almost always CORS: the host must send Access-Control-Allow-Origin for
        // this page's origin. Such an image still DISPLAYS in the editor (drawing
        // needs no CORS) but its bytes can't be embedded, so it exports as a
        // placeholder box. Record it so the caller can warn (see exportDocument).
        if (EXTERNAL_SRC.test(src)) failedExternal.push(src);
        // Non-external failures fall through: the writer/renderer emits a placeholder.
      }
    }),
  );
  return { images: format === "pdf" ? await drawable(images) : images, failedExternal };
}

/** Fetch every custom face's bytes on the main thread (deduped by URL). Missing
 *  optional faces fall back to the regular URL. Returns undefined when there are no
 *  custom fonts. A family whose REQUIRED Regular face fails to fetch is dropped
 *  entirely — keeping it would register custom sizing/metrics with no bytes to
 *  embed, so the export would silently fall back to bundled glyphs and desync from
 *  the editor. A missing optional face just falls back to that family's Regular. */
export async function resolveFonts(cfg: ResolvedFontsConfig | undefined): Promise<CustomFontPayload | undefined> {
  if (!cfg || cfg.fonts.length === 0) return undefined;
  const cache = new Map<string, Promise<Uint8Array | null>>();
  const fetchBytes = (url: string): Promise<Uint8Array | null> => {
    let p = cache.get(url);
    if (!p) {
      p = (async () => {
        const controller = new AbortController();
        const timer = setTimeout(() => controller.abort(), FONT_FETCH_TIMEOUT_MS);
        try {
          const r = await fetch(url, { signal: controller.signal });
          if (!r.ok) return null;
          const declared = Number(r.headers.get("content-length"));
          if (Number.isFinite(declared) && declared > FONT_FETCH_MAX_BYTES) return null;
          const bytes = new Uint8Array(await r.arrayBuffer());
          return bytes.byteLength > FONT_FETCH_MAX_BYTES ? null : bytes;
        } catch {
          return null; // network error / timeout / abort — drop the face (resolveFonts handles it)
        } finally {
          clearTimeout(timer);
        }
      })();
      cache.set(url, p);
    }
    return p;
  };
  const faces: CustomFontFaceBytes[] = [];
  const regularOk = new Set<string>();
  await Promise.all(
    cfg.fonts.flatMap((f) =>
      CUSTOM_FONT_STYLES.map(async (style) => {
        const bytes = await fetchBytes(faceUrlForStyle(f.faces, style));
        if (!bytes) return;
        faces.push({ family: f.family, style, bytes });
        if (style === "Regular") regularOk.add(f.family);
      }),
    ),
  );
  const keptFonts = cfg.fonts.filter((f) => regularOk.has(f.family));
  if (keptFonts.length === 0) return undefined;
  const defs: ResolvedFontsConfig = { disableBuiltin: cfg.disableBuiltin, fonts: keptFonts };
  return { defs, faces: faces.filter((face) => regularOk.has(face.family)) };
}

/** Export a document. Pass the editor instance's resolved `fontConfig` so the worker
 *  embeds exactly that instance's custom faces — the config travels on the call, not
 *  a shared module slot, so two editors with different fonts never cross-export. */
export async function exportDocument(
  model: Document,
  format: ExportFormat,
  fontConfig?: ResolvedFontsConfig,
  cjk?: { locale?: string; fallbackFont?: string },
  layer?: ReviewLayer,
  compared?: Compared,
): Promise<ExportResult> {
  const [doc, review] = [soundDocument(model), layer && soundReview(layer)];
  const [{ images, failedExternal }, fonts] = await Promise.all([resolveImages(doc, review, format), resolveFonts(fontConfig)]);
  let result: ExportResult;
  if (format === "pdf" && hasRenderableCustomBlock(doc)) {
    // A registered custom block's paint() lives in the main-thread block registry,
    // which the worker can't see — run the pipeline inline so it renders into the
    // PDF via the Canvas2D→pdfkit shim. Lazy-imported so non-custom-block exports
    // never pull pdfkit onto the main thread.
    const { runExportInline } = await import("./inlineExport");
    result = await runExportInline(doc, format, images, fonts, cjk);
  } else {
    const { bundled, complete } = await bundledFonts();
    const more = cjk?.fallbackFont === "" ? {} : await cjkMoreFor(bundled, [doc, review, compared]);
    result = await new Promise<ExportResult>((resolve, reject) => {
      const w = ensureWorker();
      const sendFonts = !workerHasFonts;
      workerHasFonts = true;
      if (sendFonts) someFontsMissing = !complete;
      const id = nextId++;
      pending.set(id, { resolve, reject });
      const hasCjk = cjk && (cjk.locale !== undefined || cjk.fallbackFont !== undefined);
      const msg: ToExportWorker = { id, doc, format, images, ...(fonts ? { fonts } : {}), ...(hasCjk ? { cjk } : {}), ...(sendFonts ? { bundled: { ...bundled, ...more } } : more[CJK_MORE_FONT_FILE] ? { bundled: more } : {}), ...(review ? { review } : {}), ...(compared ? { compared } : {}) };
      w.postMessage(msg);
    });
  }
  // Linked (external) images the browser wouldn't let us READ never reached the
  // worker, so surface a main-thread warning the worker's sink can't see: they
  // export as placeholder boxes even though they render fine in the editor. Almost
  // always a CORS restriction on the image host — the fix is on the host, not here.
  if (failedExternal.length > 0) {
    result.warnings = [
      {
        code: "image-external-unfetchable",
        detail:
          `${failedExternal.length} linked image${failedExternal.length === 1 ? "" : "s"} could not be fetched for embedding ` +
          `(the image host did not allow this site's origin to read them — a CORS restriction). ` +
          `They display in the editor but export as placeholder boxes; the image host must send ` +
          `Access-Control-Allow-Origin for this origin.`,
        count: failedExternal.length,
      },
      ...result.warnings,
    ];
  }
  return result;
}

export const exportPdf = (doc: Document, fontConfig?: ResolvedFontsConfig, cjk?: { locale?: string; fallbackFont?: string }): Promise<ExportResult> =>
  exportDocument(doc, "pdf", fontConfig, cjk);
export const exportDocx = (doc: Document, fontConfig?: ResolvedFontsConfig, cjk?: { locale?: string; fallbackFont?: string }): Promise<ExportResult> =>
  exportDocument(doc, "docx", fontConfig, cjk);
