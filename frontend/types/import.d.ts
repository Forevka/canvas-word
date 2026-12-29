// Public types for @forevka/wordcanvas/import — the headless .docx → Document
// import pipeline. Hand-written (like wordcanvas.d.ts) so the published surface
// stays self-contained: the model types come from ./model, never from the private
// @cw/shared workspace package. Runs in the browser (the `default` build) and on
// Node (the `node` build, used by a server to parse uploads).

import type { Document } from "./model.js";

export type { Document } from "./model.js";
import type { ReviewLayer } from "./wordcanvas.js";

export type { ReviewLayer };

export type ImportPhase = "unzip" | "styles" | "parse" | "map";

/** A lossy-mapping decision — surfaced, not swallowed (deduplicated by code). */
export interface ImportWarning {
  code: string;
  message: string;
  /** With the code "changes-accepted", which is there when `tracked` was asked for and some tracked
   *  changes couldn't be kept: how many were accepted, and where. `message` says the same in a
   *  sentence for people. A place is "table-in-table", "text-box", "earlier-header",
   *  "paragraph-break", "page-break", "picture", "equation", "field", "formatting" or "other", or
   *  "whole-file" when none could be read. There may be more of them later. */
  count?: number;
  places?: { place: string; count: number }[];
}

/** A collected embedded image (Node/backend path — see RunImportOpts.collectMediaBytes). */
export interface ImportMedia {
  /** The synthetic src the mapper put on the ImageBlock (e.g. "cw-media:0"). */
  src: string;
  bytes: Uint8Array;
  mime: string;
}

export interface RunImportOpts {
  onProgress?: (phase: ImportPhase, pct: number) => void;
  /** Collect raw image bytes (and skip blob: URL creation) for Node/backend
   *  callers that content-address media themselves. */
  collectMediaBytes?: boolean;
  /** Keep tracked changes as suggestions, and comments, and return them as `review`. The
   *  document then contains the deleted text too, so use it together with them. Without
   *  this, changes are accepted and comments left out, with a warning. */
  tracked?: boolean;
  /** Refuse files that need more than this: `runImport` throws an error with the code
   *  `TOO_LARGE`. Without it, the limits are those of the editor in the browser. */
  limits?: ImportLimits;
}

export interface ImportLimits {
  /** Bytes that may be unpacked. */
  unpacked?: number;
  /** Bytes of JavaScript's heap that reading the XML may take, by a careful guess. */
  heap?: number;
}

export interface ImportResult {
  doc: Document;
  /** Every lossy mapping decision. */
  warnings: ImportWarning[];
  /** blob: URLs created for embedded media; caller revokes when the doc is
   *  discarded (browser path). Empty on the Node path. */
  mediaUrls: string[];
  /** Raw embedded image bytes — populated only with { collectMediaBytes: true }.
   *  Each `src` matches the ImageBlock.src the mapper assigned. */
  media: ImportMedia[];
  /** Tracked changes and comments, with `{ tracked: true }`. */
  review?: ReviewLayer;
}

/** Parse .docx bytes into the document model. Pure / DOM-free. */
export declare function runImport(
  bytes: Uint8Array,
  onProgress?: (phase: ImportPhase, pct: number) => void,
  opts?: RunImportOpts,
): ImportResult;
