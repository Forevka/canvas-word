// Public types for @forevka/wordcanvas/export — the headless Document → .docx/.pdf
// export pipeline. Hand-written + self-contained (model types from ./model). The
// `node` build embeds the bundled clone fonts (read from disk) and a bundled
// pdfkit; the `default` build is the browser variant. Call (and await)
// installMeasureHost() from "@forevka/wordcanvas/export/measure" before exporting
// so layout/PDF rendering have a DOM-free measurement context.

import type { TocOptions } from "./generate-toc.js";
import type { Document } from "./model.js";
import type { ReviewLayer } from "./wordcanvas.js";

export type { Document } from "./model.js";

export type ExportFormat = "pdf" | "docx";

/** A deduplicated, lossy-mapping note. `count` = how many times it fired. */
export interface ExportWarning {
  code: string;
  detail?: string;
  count: number;
}

export interface ExportResult {
  bytes: Uint8Array;
  warnings: ExportWarning[];
}

/** One page as a PDF of its own. */
export interface PageResult extends ExportResult {
  widthPx: number;
  heightPx: number;
  /** How many pages the document has, if that came to light. */
  pages?: number;
}

/** src → bytes for embedded images, resolved by the caller (blob: URLs are invalid
 *  in the worker / on Node) and passed through to the pipeline. */
export type ImageBytes = Record<string, Uint8Array>;

// ===== Custom fonts =========================================================

/** Per-style face URLs for a custom font (`regular` required; the rest fall back). */
export interface CustomFontFaces {
  regular: string;
  bold?: string;
  italic?: string;
  boldItalic?: string;
}

/** One custom font: family name (model + render name), face URLs, and REQUIRED
 *  `sizing` ({ ascent, descent } as fractions of em) for pagination parity. */
export interface CustomFontDef {
  family: string;
  faces: CustomFontFaces;
  sizing: { ascent: number; descent: number };
  label?: string;
}

/** Fully-populated custom-fonts config. */
export interface ResolvedFontsConfig {
  disableBuiltin: string[];
  fonts: CustomFontDef[];
}

/** One fetched custom face's bytes, ready for fontkit/pdfkit. */
export interface CustomFontFaceBytes {
  family: string;
  style: "Regular" | "Bold" | "Italic" | "BoldItalic";
  bytes: Uint8Array;
}

/** Custom fonts carried into the export pipeline: defs (for resolution/metrics) +
 *  fetched face bytes (for measuring + embedding). */
export interface CustomFontPayload {
  defs: ResolvedFontsConfig;
  faces: CustomFontFaceBytes[];
}

/** Render a document to PDF or DOCX bytes. Pass `fonts` to embed custom faces (the
 *  caller fetches their bytes; on Node use a disk cache to reuse across renders). */
export declare function runExport(
  doc: Document,
  format: ExportFormat,
  images?: ImageBytes,
  fonts?: CustomFontPayload,
  /** Language and fallback font for Chinese, Japanese and Korean text. */
  cjk?: { locale?: string; fallbackFont?: string; arabicFallbackFont?: string; hebrewFallbackFont?: string },
  /** For a .docx: write these as Word's tracked changes and comments. */
  review?: ReviewLayer,
): Promise<ExportResult>;

/** One page of the PDF by itself, as a PDF, or null if there is no such page. Pages count from 1. Of
 *  a long document no more is laid out than that page takes: "of N" then says "…", unless the page
 *  has a table of contents or another number that takes all of it. `images` gets the bytes of
 *  the pictures on the page, by their `src`; one of more than 53 million pixels (a PNG: 20 million) is drawn as an empty box. */
export declare function exportPage(
  doc: Document,
  page: number,
  opts?: {
    fonts?: CustomFontPayload;
    images?: (srcs: string[]) => ImageBytes | Promise<ImageBytes>;
    /** As for runExport. */
    cjk?: { locale?: string; fallbackFont?: string; arabicFallbackFont?: string; hebrewFallbackFont?: string };
  },
): Promise<PageResult | null>;

/** What a document says, for a search index: a line for each paragraph and row of a table,
 *  notes at the end, no headers, footers or hidden text. With `review`, `tracked` says what
 *  becomes of its suggestions (default "accept"). */
export declare function documentText(doc: Document, review?: ReviewLayer, tracked?: "accept" | "reject"): { text: string; words: number };

/** The document with every suggestion accepted or rejected, and the comments that are left. */
export declare function bakeSuggestions(doc: Document, review: ReviewLayer, mode: "accept" | "reject"): { doc: Document; review: ReviewLayer };

/** Fill an empty table of contents from the headings. A filled one stays as it is. */
export declare function generateTocIntoDoc(doc: Document, opts?: TocOptions): { doc: Document; generated: number; headings: number };
