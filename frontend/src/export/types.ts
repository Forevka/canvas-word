// Shared export types — small and transport-friendly (worker postMessage).

import type { Document, ReviewLayer } from "@cw/shared";
import type { CustomFontPayload } from "../fonts/customRegistry";
import type { Compared } from "../review/ooxml/compared";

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

export type ExportPhase = "measure" | "layout" | "render" | "zip";

/** src -> bytes for embedded images, resolved on the main thread (blob: URLs are
 *  invalid in the worker / Node) and passed through to the pipeline. */
export type ImageBytes = Record<string, Uint8Array>;

export interface ToExportWorker {
  id: number;
  doc: Document;
  format: ExportFormat;
  images?: ImageBytes;
  /** Custom fonts (defs + fetched face bytes), resolved on the main thread. */
  fonts?: CustomFontPayload;
  /** CJK locale + fallback-font tuning (mirrors the editor's `cjk` config). The
   *  fallback family must also be among `fonts` to embed. */
  cjk?: { locale?: string; fallbackFont?: string };
  /** The bundled fonts by file name, with a worker's first document. */
  bundled?: Record<string, Uint8Array>;
  /** Tracked changes and comments to write into a .docx. */
  review?: ReviewLayer;
  /** Or what a comparison found, as tracked changes. */
  compared?: Compared;
  /** Make letters of the document. */
  letters?: LettersJob;
}

/** The letters of a mail merge: the document once for each row. */
export interface LettersJob {
  fields: string[];
  rows: string[][];
  /** Names of separate files, to be put in a zip. Without them all letters are in one file. */
  names?: string[];
}

export type FromExportWorker =
  | { id: number; type: "progress"; phase: ExportPhase; pct: number }
  | { id: number; type: "letters"; done: number }
  | { id: number; type: "done"; bytes: Uint8Array; warnings: ExportWarning[] }
  | { id: number; type: "error"; message: string };
