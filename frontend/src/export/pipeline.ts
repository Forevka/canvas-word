// Pure export entry — no DOM, no worker. Runs in the worker AND under vitest.
// Image bytes must already be resolved (the main thread does that; blob: URLs are
// invalid here).

import { partMarks, soundDocument, type Block, type Document, type StruckText, getTables, makesRoom } from "@cw/shared";
import type { ExportFormat, ExportResult, ImageBytes, PageResult } from "./types";
import { renderPdf, renderPdfPage, type RenderPageOptions } from "./pdf/renderPdf";
import { writeDocx } from "./docx/writeDocx";
import type { VerticalRoom } from "./docx/documentXml";
import { installMeasureHost, loadCjkFor } from "./shared/measureHost";
import { registerCustomFontBytes, clearCustomFontBytes } from "./shared/fontRegistry";
import {
  createFontRegistry,
  defaultFontRegistry,
  setActiveFontRegistry,
  type CustomFontPayload,
} from "../fonts/customRegistry";
import { createLayoutEngine, type LayoutEngineOptions } from "../layout/engine";
import { ARABIC_FONT_FAMILY, CJK_FONT_FAMILY, HEBREW_FONT_FAMILY } from "../fonts/clones";
import type { LayoutTree, PlacedBlock } from "../layout/layoutTree";
import { pageOfBlockMap } from "../recalc/recalcToc";
import { tablesInUnequalColumns } from "../import/docx/tableWidth";

/** CJK + Arabic tuning for an export job (mirror of the editor's `cjk` config). The
 *  CJK fallback defaults to the bundled `NotoSansSC` face, the Arabic fallback to
 *  `NotoSansArabic`, and the Hebrew fallback to `NotoSansHebrew` — all built-ins that
 *  embed without a `fonts` payload entry. Pass `fallbackFont: ""` /
 *  `arabicFallbackFont: ""` / `hebrewFallbackFont: ""` to opt out per script. */
export interface CjkExportConfig {
  locale?: string;
  fallbackFont?: string;
  arabicFallbackFont?: string;
  hebrewFallbackFont?: string;
}

/** Does it have page numbers in its text, which only the layout knows? */
const hasPageReferences = (doc: Document): boolean => Object.values(doc.fields ?? {}).some((f) => f.spec?.type === "PAGEREF");

/** Does the doc carry a generated table of contents (tocEntry paragraphs)? Their
 *  page numbers are paint-only in the model, so docx export needs a layout pass to
 *  bake the cached PAGEREF numbers. */
function hasTocEntries(doc: Document): boolean {
  const scan = (blocks: Block[]): boolean =>
    blocks.some((b) =>
      b.kind === "paragraph"
        ? !!b.style.tocEntry
        : b.kind === "table" && b.rows.some((r) => r.cells.some((c) => scan(c.blocks))),
    );
  return scan(doc.blocks);
}

/** How wide the column is that a table begins in. */
function columnOfTableMap(tree: LayoutTree): Map<string, number> {
  const out = new Map<string, number>();
  for (const { blocks, regions } of tree.pages)
    for (const b of blocks) {
      if (!b.table || !regions || out.has(b.blockId)) continue;
      const column = regions.find((r) => b.y >= r.top - 1 && b.y < r.bottom)?.columns.find((c) => b.x < c.x + c.width);
      if (column) out.set(b.blockId, column.width);
    }
  return out;
}

/** Does it have vertical text that makes its rows higher, which Word doesn't do by itself? */
const hasRoomForVertical = (doc: Document): boolean => getTables(doc).some(({ rows }) => rows.some((row, r) => row.cells.some((c) => makesRoom(rows, r, c))));

/** How high such rows are, and how wide a cell is where the text has several lines, by the id of their table. */
function verticalRoomMap(tree: LayoutTree): Map<string, VerticalRoom> {
  const out = new Map<string, VerticalRoom>();
  const scan = (blocks: readonly PlacedBlock[] = []): void => {
    for (const { blockId, table } of blocks)
      for (const cell of table?.rows.flatMap((r) => r.cells) ?? []) {
        if (cell.rowRoom) {
          const { heights, widths } = out.get(blockId) ?? out.set(blockId, { heights: [], widths: new Map() }).get(blockId)!;
          cell.rowRoom.forEach((px, i) => (heights[cell.originRow + i] = Math.max(heights[cell.originRow + i] ?? 0, Math.ceil(px * 15 - 0.001) / 15)));
          const at = `${cell.originRow},${cell.originCol}`;
          // A header can be on pages of several widths.
          if (cell.blocks.reduce((n, b) => n + Math.max(1, b.lines.length), 0) > 1 && cell.width > (widths.get(at)?.px ?? 0)) widths.set(at, { px: cell.width, share: cell.width / table!.width });
        }
        scan(cell.blocks);
      }
  };
  for (const { blocks, header, footer } of tree.pages) [blocks, header, footer].forEach((b) => scan(b));
  return out;
}

export async function runExport(
  doc: Document,
  format: ExportFormat,
  images: ImageBytes = {},
  fonts?: CustomFontPayload,
  cjk?: CjkExportConfig,
  /** For a .docx that keeps its suggestions: see writeDocx. */
  struck?: StruckText,
  /** And it is changed before it is saved: see writeDocx. */
  wholeLook?: boolean,
): Promise<ExportResult> {
  // Resolve the CJK config once and THREAD it into every layout this job runs
  // (renderPdf's layout + the docx live-TOC pass). No process-global state and no
  // lock: each layout engine re-asserts its own fallback/locale synchronously at the
  // top of each (await-free) layout pass, so concurrent exports never cross-
  // contaminate. The fallback defaults to the bundled CJK face so a consumer that
  // calls runExport without a cjk config still gets Chinese glyphs (not tofu);
  // `fallbackFont: ""` opts out (the engine treats empty as "no fallback").
  return runExportInner(partMarks(soundDocument(doc)), format, images, layoutOptions(cjk), fonts, struck, wholeLook);
}

/** One page of the PDF by itself (renderPdfPage). */
export const exportPage = (doc: Document, page: number, { cjk, ...opts }: Pick<RenderPageOptions, "fonts" | "images"> & { cjk?: CjkExportConfig } = {}): Promise<PageResult | null> =>
  renderPdfPage(partMarks(soundDocument(doc)), page, { ...opts, cjk: layoutOptions(cjk) });

export const layoutOptions = (cjk?: CjkExportConfig): LayoutEngineOptions => ({
  cjkFallback: cjk?.fallbackFont ?? CJK_FONT_FAMILY,
  arabicFallback: cjk?.arabicFallbackFont ?? ARABIC_FONT_FAMILY,
  hebrewFallback: cjk?.hebrewFallbackFont ?? HEBREW_FONT_FAMILY,
  ...(cjk?.locale !== undefined ? { cjkLocale: cjk.locale } : {}),
});

async function runExportInner(
  doc: Document,
  format: ExportFormat,
  images: ImageBytes,
  cjkOpts: LayoutEngineOptions,
  fonts?: CustomFontPayload,
  struck?: StruckText,
  /** And it is changed before it is saved: see writeDocx. */
  wholeLook?: boolean,
): Promise<ExportResult> {
  // Each job owns its custom-font state: renderPdf builds + tears down a per-job
  // CustomFontRegistry internally, so a later export that omits a family can't
  // inherit an earlier job's fonts.
  if (format === "pdf") return renderPdf(doc, { images, cjk: cjkOpts, ...(fonts ? { fonts } : {}) });

  // DOCX writes family names verbatim, but a live TOC field export still needs a
  // layout pass for each heading's real page (cached PAGEREF result). Scope that
  // pass's custom fonts to a per-job registry, just like the PDF path.
  if (!hasTocEntries(doc) && !hasPageReferences(doc) && !tablesInUnequalColumns(doc) && !hasRoomForVertical(doc)) return writeDocx(doc, images, undefined, undefined, undefined, struck, wholeLook);
  await installMeasureHost(); // idempotent; awaited BEFORE the synchronous font span
  if (cjkOpts.cjkFallback !== "") await loadCjkFor(doc);
  const fontReg = createFontRegistry();
  if (fonts) fontReg.register(fonts.defs);
  setActiveFontRegistry(fontReg);
  if (fonts) registerCustomFontBytes(fonts.faces);
  try {
    const tree = createLayoutEngine(fontReg, cjkOpts).layout(doc);
    return writeDocx(doc, images, pageOfBlockMap(tree), columnOfTableMap(tree), verticalRoomMap(tree), struck, wholeLook);
  } finally {
    clearCustomFontBytes(fontReg);
    setActiveFontRegistry(defaultFontRegistry());
  }
}
