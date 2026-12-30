// LayoutTree -> PDF via pdfkit. Page-accurate: it lays the document out with the
// SAME engine the editor uses (over the fontkit measure host, so widths match the
// embedded fonts), then paints each page with paintBlock — the inverse of the
// canvas renderer. Output is vector + selectable text, fonts subset-embedded.
//
// Coordinates: the model is CSS px (96dpi); PDF is points (72dpi). Each page is
// sized in points and the whole page is scaled by 72/96, so paintBlock keeps
// drawing in document px, unaware of the unit change.

import PDFDocument from "pdfkit";
import type { Document } from "@cw/shared";
import { detectTocHeadings, soundDocument, saidByRuns } from "@cw/shared";
import type { LayoutTree, Page, PlacedBlock, PlacedShape } from "../../layout/layoutTree";
import type { LayoutEngineOptions } from "../../layout/engine";
import type { ExportResult, ImageBytes, PageResult } from "../types";
import { WarningSink } from "../warnings";
import { isHuge } from "../../media/imageSize";
import { installMeasureHost, loadCjkFor } from "../shared/measureHost";
import { languageOf } from "../shared/language";
import { headlineOf, propertiesOf, type DocumentProperties } from "../shared/properties";
import { resolveFont, registerCustomFontBytes, clearCustomFontBytes, type ResolvedFont } from "../shared/fontRegistry";
import {
  createFontRegistry,
  defaultFontRegistry,
  setActiveFontRegistry,
  type CustomFontPayload,
  type CustomFontRegistry,
} from "../../fonts/customRegistry";
import { paintBlock, paintLineNumbers, paintWatermark, type PaintCtx } from "./paintBlock";
import { dividedAtKerns, segmentByFace, segmentWidth } from "../shared/glyphFallback";
import {
  COLUMN_SEPARATOR_COLOR,
  FOOTNOTE_RULE_COLOR,
  FOOTNOTE_RULE_WIDTH_FRACTION,
  pageBorderSegments,
} from "../../paint/paintStyle";

const PT = 72 / 96; // px -> pt

export interface RenderPdfOptions {
  images?: ImageBytes;
  /** This export job's custom fonts (defs + fetched face bytes). Scoped to the
   *  render so concurrent jobs never share custom-font state. */
  fonts?: CustomFontPayload;
  /** CJK fallback family + analyzer locale for this render's layout. Threaded into
   *  the layout engine (re-asserted per pass), so concurrent renders never share CJK
   *  state. Absent / empty `cjkFallback` = no CJK fallback. */
  cjk?: LayoutEngineOptions;
  /** For documents that have no title of their own. */
  title?: string;
  /** Called after each document of several. */
  onDocument?: (done: number) => void | Promise<void>;
}

/** pdfkit's outline addItem accepts these at runtime (@types only declares
 *  `expanded`); fit:false + top makes the destination an XYZ at that y. */
interface OutlineItemOptions {
  pageNumber?: number;
  top?: number;
  fit?: boolean;
  expanded?: boolean;
}

/** Public entry: own a per-job CustomFontRegistry for the whole render so concurrent
 *  exports never share custom-font state, register this job's custom defs+bytes and
 *  make the registry active, then render. The registry's bytes are dropped (and the
 *  process default restored) in finally. */
export async function renderPdf(model: Document, opts: RenderPdfOptions = {}): Promise<ExportResult> {
  const doc = soundDocument(model);
  const title = headlineOf(doc);
  return renderPdfOf([doc], { ...(title ? { title } : {}), ...opts });
}

/** Several documents one after the other in one file, each with its own page numbers. */
export const renderPdfOf = (docs: Iterable<Document>, opts: RenderPdfOptions = {}): Promise<ExportResult> =>
  withFonts(opts.fonts, (fontReg) => renderPdfInner(docs, opts, fontReg));

async function withFonts<T>(fonts: CustomFontPayload | undefined, work: (fontReg: CustomFontRegistry) => Promise<T>): Promise<T> {
  const fontReg = createFontRegistry();
  try {
    // Inside the try so the finally still restores the active registry and clears
    // this job's bytes if registerCustomFontBytes throws on an invalid face.
    setActiveFontRegistry(fontReg);
    if (fonts) {
      fontReg.register(fonts.defs);
      registerCustomFontBytes(fonts.faces);
    }
    return await work(fontReg);
  } finally {
    clearCustomFontBytes(fontReg);
    setActiveFontRegistry(defaultFontRegistry());
  }
}

/** One page is for a look at it, so it doesn't get the memory for the largest pictures. 53 million
 *  pixels are enough for a photograph. A PNG is taken apart here, all of it at once: 20 million. */
const tooLarge = (picture: Uint8Array): boolean => isHuge(picture, picture[0] === 0x89 ? 52 : 20);

export interface RenderPageOptions extends Pick<RenderPdfOptions, "fonts" | "cjk"> {
  /** Asked once for the pictures on the page, by their `src`. What it leaves out is drawn as an empty box. */
  images?: (srcs: string[]) => ImageBytes | Promise<ImageBytes>;
}

/** One page by itself, looking as it does in the whole PDF, or null if there is no such page. Pages
 *  count from 1. No more is laid out than that takes (see LayoutOptions.upTo). */
export async function renderPdfPage(model: Document, number: number, opts: RenderPageOptions = {}): Promise<PageResult | null> {
  const doc = soundDocument(model);
  return withFonts(opts.fonts, async (fontReg) => {
    await installMeasureHost();
    const { createLayoutEngine } = await import("../../layout/engine");
    if (opts.cjk?.cjkFallback !== "") await loadCjkFor(doc);
    const engine = createLayoutEngine(fontReg, opts.cjk);
    const layout = (): LayoutTree => engine.layout(doc, undefined, { upTo: number });
    let tree = layout();
    const wanted = tree.pages[number - 1] && picturesOn(tree.pages[number - 1]!);
    if (!wanted) return null;
    const images = wanted.size > 0 ? { ...(await opts.images?.([...wanted])) } : {};
    for (const [src, picture] of Object.entries(images)) if (tooLarge(picture)) delete images[src];
    if (wanted.size > 0) tree = layout(); // meanwhile another job can have set its own fonts
    const page = tree.pages[number - 1]!;
    const warnings = new WarningSink();
    const pdf = new PDFDocument({ autoFirstPage: false, compress: false, font: false } as unknown as ConstructorParameters<typeof PDFDocument>[0]);
    const bytes = collect(pdf);
    const { fontName, textSegments } = fontsOf(pdf, warnings);
    paintPage({ doc: pdf, font: fontName, textSegments, image: (src) => images[src], warn: (code, detail) => warnings.warn(code, detail), destName: () => undefined }, page);
    pdf.end();
    return { bytes: await bytes, warnings: warnings.list(), widthPx: page.widthPx, heightPx: page.heightPx, ...(tree.partial ? {} : { pages: tree.pages.length }) };
  });
}

/** The pictures that a page is drawn with. */
function picturesOn({ blocks, header, footer, watermark }: Page): Set<string> {
  const out = new Set<string>();
  const inBlocks = (all: readonly PlacedBlock[] = []): void => {
    for (const b of all) {
      if (b.image) out.add(b.image.src);
      if (b.shape) inShape(b.shape);
      for (const row of b.table?.rows ?? []) for (const cell of row.cells) inBlocks(cell.blocks);
    }
  };
  const inShape = (s: PlacedShape): void => {
    inBlocks(s.text?.blocks);
    for (const child of s.children ?? []) inShape(child.shape);
  };
  for (const all of [blocks, header, footer]) inBlocks(all);
  if (watermark?.src) out.add(watermark.src);
  return out;
}

/** Puts the fonts into the file that its text needs. */
function fontsOf(pdf: PDFKit.PDFDocument, warnings: WarningSink): { fontName: PaintCtx["font"]; textSegments: DrawTo["textSegments"]; missing: Set<string> } {
  const registered = new Set<string>();
  const register = (r: ResolvedFont, family: string): string => {
    if (!registered.has(r.file)) {
      pdf.registerFont(r.file, toBuffer(r.bytes));
      registered.add(r.file);
      if (r.substituted) warnings.warn("font-substituted", family);
    }
    return r.file;
  };
  const fontName: PaintCtx["font"] = (family, bold, italic) => register(resolveFont(family, bold, italic), family);
  const missing = new Set<string>();
  const textSegments: DrawTo["textSegments"] = (text, family, bold, italic) => {
    const primary = resolveFont(family, bold, italic);
    register(primary, family);
    return segmentByFace(text, primary).flatMap(dividedAtKerns).map((seg) => {
      if (seg.missing) missing.add(seg.missing);
      return { text: seg.text, pdfkitName: register(seg.face, family), widthAt: (sizePx) => segmentWidth(seg, sizePx) };
    });
  };
  return { fontName, textSegments, missing };
}

async function renderPdfInner(docs: Iterable<Document>, opts: RenderPdfOptions, fontReg: CustomFontRegistry): Promise<ExportResult> {
  await installMeasureHost();
  // Imported after the host is installed: the engine measures lazily at layout(),
  // but this keeps the ordering contract explicit and avoids any module-load DOM.
  const { createLayoutEngine } = await import("../../layout/engine");
  const engine = createLayoutEngine(fontReg, opts.cjk);
  // layout() re-asserts fontReg + this job's CJK fallback/locale (no await between it
  // and the paint loop), so the whole resolution span sees this job's config even if
  // another job swapped the active state during the awaits above.
  const warnings = new WarningSink();
  const images = opts.images ?? {};
  // font:false skips pdfkit's eager Helvetica.afm load (a Node `fs` read that
  // throws in the browser worker, where fs is unavailable) — we always register
  // and select bundled fonts before drawing any text.
  const rest = docs[Symbol.iterator]();
  let next = rest.next();
  // The first speaks for all: letters are made of one document.
  const { author, subject, keywords, title = opts.title } = next.done ? {} as DocumentProperties : propertiesOf(next.value);
  const lang = next.done ? undefined : languageOf(next.value);
  const info = { ...(title ? { Title: title } : {}), ...(author ? { Author: author } : {}), ...(subject ? { Subject: subject } : {}), ...(keywords ? { Keywords: keywords } : {}) };
  const about = { info, displayTitle: title !== undefined, ...(lang ? { lang } : {}) };
  const pdf = new PDFDocument({ autoFirstPage: false, compress: true, font: false, ...about } as unknown as ConstructorParameters<
    typeof PDFDocument
  >[0]);
  const bytesPromise = collect(pdf);

  const { fontName, textSegments, missing } = fontsOf(pdf, warnings);

  let pages = 0;
  let done = 0;
  for (; !next.done; next = rest.next()) {
    const doc = next.value;
    if (opts.cjk?.cjkFallback !== "") await loadCjkFor(doc);
    pages += drawDocument(pdf, doc, engine.layout(doc), { pages, letter: done, images, warnings, fontName, textSegments });
    await opts.onDocument?.(++done);
  }

  for (let i = 0; i < missing.size; i++) warnings.warn("character-missing", [...missing].join(" "));
  pdf.end();
  const bytes = await bytesPromise;
  return { bytes, warnings: warnings.list() };
}

interface DrawTo {
  /** Pages and documents that are in the file already. */
  pages: number;
  letter: number;
  images: ImageBytes;
  warnings: WarningSink;
  fontName: PaintCtx["font"];
  textSegments: NonNullable<PaintCtx["textSegments"]>;
}

/** Adds the pages of one document, and says how many. */
function drawDocument(pdf: PDFKit.PDFDocument, doc: Document, tree: LayoutTree, { pages: before, letter, images, warnings, fontName, textSegments }: DrawTo): number {
  // --- internal navigation -------------------------------------------------
  // Targets = every bookmark-start block ∪ every TOC entry's heading. Each gets
  // a named destination at its top (keyed by blockId); TOC targets and "#anchor"
  // links resolve to those names so the PDF jumps like Ctrl+click in the editor.
  const targetBlockIds = new Set<string>();
  for (const r of Object.values(doc.bookmarks ?? {})) targetBlockIds.add(r.start.blockId);
  for (const b of doc.blocks) {
    if (b.kind === "paragraph" && b.style.tocEntry) targetBlockIds.add(b.style.tocEntry.targetId);
  }

  // First-occurrence page index + top-Y (px) of every laid-out block (incl. cells).
  const pos = new Map<string, { pageIndex: number; y: number }>();
  const indexPositions = (blocks: PlacedBlock[], pageIndex: number): void => {
    for (const b of blocks) {
      if (!pos.has(b.blockId)) pos.set(b.blockId, { pageIndex, y: b.y });
      if (b.table) for (const row of b.table.rows) for (const cell of row.cells) indexPositions(cell.blocks, pageIndex);
    }
  };
  for (const page of tree.pages) indexPositions(page.blocks, page.index);

  const prefix = letter > 0 ? `b${letter}_` : "b_"; // letters have the same ids
  const destName = (blockId: string): string | undefined =>
    targetBlockIds.has(blockId) && pos.has(blockId) ? `${prefix}${blockId}` : undefined;

  // Destinations grouped by the page they live on — registered while that page
  // is current (addNamedDestination anchors to pdf.page and ignores the CTM).
  const destsByPage = new Map<number, { name: string; y: number }[]>();
  for (const id of targetBlockIds) {
    const p = pos.get(id);
    if (!p) continue;
    let list = destsByPage.get(p.pageIndex);
    if (!list) destsByPage.set(p.pageIndex, (list = []));
    list.push({ name: `${prefix}${id}`, y: p.y });
  }

  const ctx: PaintCtx = {
    doc: pdf,
    font: fontName,
    textSegments,
    image: (src) => images[src],
    warn: (code, detail) => warnings.warn(code, detail),
    destName: (ref) => {
      const id = ref.blockId ?? (ref.anchor ? doc.bookmarks?.[ref.anchor]?.start.blockId : undefined);
      return id ? destName(id) : undefined;
    },
  };

  for (const page of tree.pages) paintPage(ctx, page, destsByPage.get(page.index));

  addOutline(pdf, doc, pos, before);
  return tree.pages.length;
}

/** Adds a page to the file. `dests`: the places on it that links lead to. */
function paintPage(ctx: PaintCtx, page: Page, dests: readonly { name: string; y: number }[] = []): void {
  const pdf = ctx.doc;
  pdf.addPage({ size: [page.widthPx * PT, page.heightPx * PT], margin: 0 });
  // Register this page's named destinations (points; pdfkit flips y by page height).
  for (const d of dests) {
    pdf.addNamedDestination(d.name, "XYZ", null, d.y * PT, null);
  }
  pdf.save();
  pdf.scale(PT); // every subsequent draw is in document px

  pdf.rect(0, 0, page.widthPx, page.heightPx).fill(page.pageColorHex ?? "#ffffff");

  // page borders (w:pgBorders) — behind content, identical geometry to canvas.
  if (page.pageBorders) {
    for (const s of pageBorderSegments(page.pageBorders, page.widthPx, page.heightPx, page.marginPx)) {
      pdf.lineWidth(s.widthPx).strokeColor(s.color);
      if (s.dash.length) pdf.dash(s.dash[0]!, { space: s.dash[1] ?? s.dash[0]! });
      else pdf.undash();
      pdf.moveTo(s.x1, s.y1).lineTo(s.x2, s.y2).stroke();
    }
    pdf.undash();
  }

  if (page.watermark) paintWatermark(ctx, page.watermark);

  // Word has headers and footers under the text of the page.
  for (const b of [...(page.header ?? []), ...(page.footer ?? [])]) paintBlock(ctx, b);

  for (const block of page.blocks) paintBlock(ctx, block);

  // column separator rules (w:cols/@w:sep).
  for (const rule of page.columnRules ?? []) {
    pdf.undash().lineWidth(1).strokeColor(COLUMN_SEPARATOR_COLOR);
    pdf.moveTo(rule.x + 0.5, rule.top).lineTo(rule.x + 0.5, rule.bottom).stroke();
  }

  for (const ruleY of [page.footnoteRuleY, page.endnoteRuleY]) {
    if (ruleY === undefined) continue;
    const cw = page.widthPx - page.marginPx.left - page.marginPx.right;
    pdf.undash().lineWidth(1).strokeColor(FOOTNOTE_RULE_COLOR);
    pdf
      .moveTo(page.marginPx.left, ruleY + 0.5)
      .lineTo(page.marginPx.left + cw * FOOTNOTE_RULE_WIDTH_FRACTION, ruleY + 0.5)
      .stroke();
  }

  if (page.lineNumbers) paintLineNumbers(ctx, page.lineNumbers);

  pdf.restore();
}

/** Build the PDF document outline (bookmarks panel) from the document's headings,
 *  nesting by level. Called after every page exists so item destinations can
 *  reference pages by index. Headings never laid out are skipped. */
function addOutline(
  pdf: PDFKit.PDFDocument,
  doc: Document,
  pos: Map<string, { pageIndex: number; y: number }>,
  before: number,
): void {
  const headings = detectTocHeadings(doc, undefined, 9);
  if (headings.length === 0) return;
  const stack: { level: number; item: PDFKit.PDFOutline }[] = [];
  for (const { block, level } of headings) {
    const p = pos.get(block.id);
    if (!p) continue;
    while (stack.length > 0 && stack[stack.length - 1]!.level >= level) stack.pop();
    const parent = stack.length > 0 ? stack[stack.length - 1]!.item : pdf.outline;
    const title = saidByRuns(block.runs).replace(/\v/g, " ").trim() || "(untitled)";
    const opts: OutlineItemOptions = { pageNumber: before + p.pageIndex, top: p.y * PT, fit: false, expanded: true };
    const item = parent.addItem(title, opts);
    stack.push({ level, item });
  }
}

function collect(pdf: PDFKit.PDFDocument): Promise<Uint8Array> {
  return new Promise((resolve, reject) => {
    const chunks: Uint8Array[] = [];
    pdf.on("data", (c: Uint8Array) => chunks.push(c));
    pdf.on("end", () => {
      let total = 0;
      for (const c of chunks) total += c.length;
      const out = new Uint8Array(total);
      let off = 0;
      for (const c of chunks) {
        out.set(c, off);
        off += c.length;
      }
      resolve(out);
    });
    pdf.on("error", reject);
  });
}

function toBuffer(bytes: Uint8Array): Buffer {
  return Buffer.isBuffer(bytes) ? bytes : Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
}
