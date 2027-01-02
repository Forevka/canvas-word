// Layer 2: layout engine — the ONLY module tree that imports @chenglou/pretext.
//
// Per paragraph:  runs -> RichInlineItem[] -> prepareRichInline()   (cached by revision)
//                 then layoutNextRichInlineLineRange() loop -> LineBox[]
// Then block flow + pagination -> LayoutTree with page-absolute coordinates.

import { listPlace } from "../import/docx/carry";
import {
  layoutNextRichInlineLineRange,
  materializeRichInlineLineRange,
  type RichInlineLine,
  type RichInlineCursor,
  type RichInlineLineRange,
} from "@chenglou/pretext/rich-inline";
import type { Block, CellBorder, CharStyle, CustomBlock, Document, EquationBlock, ImageBlock, LineNumbering, ObjectSpacing, PageNumFmt, Paragraph, ParaStyle, Run, SectionBreakType, SectionProps, ShapeBlock, TableBlock, TableCell, TabStop, Token } from "@cw/shared";
import { getBlockType } from "../blockRegistry";
import { AUTO_PARA_SPACING_PX, CARRIED_OBJECT, continuesPage, effectiveFractions, fullPageToken, isHiddenParagraph, isMergeField, isPageBreakOnly, isPageStart, resolveSections, sameSheet, sliceRuns, turnedBox } from "@cw/shared";
import { displayDocument, isCaptionStyle, modelRange, paraBorderSpacePx, toModelOffset, type DisplayDocument, type References, type ShownRange, type StruckText, noteFromFile, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, resolveStyle, textOfRuns, makesRoom, verticalRowHeights, withTableLines, numberedParagraph, TOKEN } from "@cw/shared";
import { pagedBands, type PagedBands } from "./pageReferences";
import { placeLists } from "./derivedText";
// Section resolution moved to the shared model core; re-export so existing
// importers of these from "./engine" (and the layout tests) keep working.
export { effectiveSection, resolveSections } from "@cw/shared";
import { countListItem, markerText, numberStops, numberSuffix, pageNumberText, type ListDefinition, type ListLevel } from "@cw/shared";
import { isFloating } from "./layoutTree";
import type { InlineFragment, LayoutTree, LineBox, Page, PlacedBlock, PlacedImage, PlacedShape, PlacedTableCell, PlacedWatermark } from "./layoutTree";
import { standingOf, type Standing } from "./standing";
import { dividesWord, longestWord, PrepareCache, prepareRunSegment, setActiveCjkFallback, setActiveArabicFallback, setActiveHebrewFallback, applyCjkLocale, type PreparedSegment, type Spaces } from "./prepareCache";
import { charStyleToFont, measureTextWidth } from "./metrics";
import { placeWatermark } from "./watermark";
import { innerSpacingPx, widthScale, PARA_DECOR_OUTSET_PX } from "../paint/paintStyle";
import { baseLevelFor, effectiveAlign, visualOrder, paragraphLevels } from "./bidi";
import { setActiveFontRegistry, type CustomFontRegistry } from "../fonts/customRegistry";
import { equationBox, EQUATION_DISPLAY_PX } from "./math/equationLayout";
import type { MathBox } from "./math/mathBox";
import { WORD_MATH } from "./math/wordMath";
import { firstFamilyToken, MATH_FONT_FAMILY } from "../fonts/clones";
import { naturalHeight } from "../fonts/naturalHeights";

/** Display equations are typeset with the bundled math font (STIX Two Math). The
 *  block's `scale` (drag-to-resize, default 1) rides on the font size, so the whole
 *  equation — glyphs, fractions, spacing — grows/shrinks uniformly and its measured
 *  box tracks the resize with no extra geometry work. */
const eqBox = (b: EquationBlock, width?: number): MathBox =>
  equationBox(b.equation, MATH_FONT_FAMILY, EQUATION_DISPLAY_PX * (b.scale ?? 1), width);

/** Fallback box height for a custom block whose type isn't registered (a visible
 *  placeholder is painted so a missing `registerBlockType` is obvious). */
export const CUSTOM_BLOCK_PLACEHOLDER_H = 28;

/** Measure a custom block: the registered type's height for the content width,
 *  or a placeholder height when the type isn't registered. */
const measureCustom = (b: CustomBlock, width: number): number => {
  const type = getBlockType(b.customType);
  if (!type) return CUSTOM_BLOCK_PLACEHOLDER_H;
  try {
    const h = type.measure(b.data, { width }).height;
    return Number.isFinite(h) && h > 0 ? h : 0;
  } catch (err) {
    // A bug in an embedder's measure() must not crash the layout engine (blank
    // document) — fall back to the placeholder height, like paint()/toOOXML().
    console.error(`[canvas-word] custom block "${b.customType}" measure() threw`, err);
    return CUSTOM_BLOCK_PLACEHOLDER_H;
  }
};

/** Word's default tab interval when a `\t` runs past the last explicit stop
 *  (0.5 inch at 96 dpi). */
const DEFAULT_TAB_STOP_PX = 48;

/** Active default tab interval for the current layout pass — set from the
 *  document's w:defaultTabStop (settings.xml) at the top of layout(), mirroring
 *  the await-free module-level config the CJK fallback/font registry use. Falls
 *  back to DEFAULT_TAB_STOP_PX for documents that don't override it. */
let activeDefaultTabStopPx = DEFAULT_TAB_STOP_PX;

/** The lists of the document being laid out, set like the tab interval: they say how far in
 *  a paragraph of a list starts, and tab stops are measured from the margin. */
let activeLists: NonNullable<Document["lists"]> = {};

const listLevelIn = (lists: NonNullable<Document["lists"]>, style: ParaStyle): ListLevel | null => {
  const ref = style.list;
  const def: ListDefinition | undefined = ref ? lists[ref.listId] : undefined;
  return (ref && def?.levels?.[Math.min(ref.level, def.levels.length - 1)]) ?? null;
};

/** A paragraph's number or bullet. `hangingPx`: how far before its text it starts. `inLine`: no tab comes after it, so
 *  the first line goes on right behind it. */
interface Marker {
  text: string;
  style: CharStyle;
  hangingPx: number;
  inLine?: true;
}

/** By block id: the numbers that are in the first line, which goes on behind them. `width` is what they move it by. */
let activeInLine = new Map<string, NoteMark>();

/** By block id: whether a paragraph's box goes on from the one above it, or into the one below.
 *  Set like the lists. */
let activeJoins = new Map<string, { above?: true; below?: true }>();

/** By block id: the space over and under each paragraph, without its borders, and each object
 *  between them. Set like the lists. */
let activeSpaces = new Map<string, { over: number; under: number }>();
/** Whether the space after a paragraph and the space before the next are added up, and
 *  whether a paragraph that begins a page by itself keeps its space before there. */
let activeSpacing = { sum: false, atPageBreak: true };

/** Whether the spaces of a justified line may become narrower: in Word from version 15 of a file on. */
let activeSqueeze = false;
/** The document says that it is one of Word 2010 or before: a table's width in percent doesn't count
 *  the margins of its outer cells, which stand out from the text. */
let activeStandOut = false;

/** Word's automatic space between paragraphs: 14 pt. */
const AUTO_SPACE_PX = (14 * 96) / 72;

/** Whether a block has a place of its own between those above and below it, and doesn't float. */
const standsInFlow = (b: Block): boolean =>
  b.kind === "image" ? !b.anchor && (b.wrap !== "square" || b.align === "center") : b.kind !== "shape" || (!b.anchor && b.wrap !== "square");

const NO_SPACING: ObjectSpacing = { spaceBeforePx: 0, spaceAfterPx: 0 };

/** The spacing of a paragraph, or of an object that has the place of one. Tables have none, and
 *  the blocks of the host have a fixed one. */
const spacingOf = (b: Block | undefined): ObjectSpacing | undefined => {
  if (!b || b.kind === "table" || (b.kind === "custom" && b.customType !== CARRIED_OBJECT)) return undefined;
  return b.kind === "paragraph" ? b.style : (b.spacing ?? NO_SPACING);
};

/** The space around a block of the host: beside text, and below it in a cell. */
const HOST_BLOCK_GAP_PX = 12;
const HOST_BLOCK_CELL_GAP_PX = 4;

/** Notes the space around the paragraphs and objects of a story, and of the cells of its tables.
 *  As in Word it is the larger of the space after one and the space before the next. `place`:
 *  the text of the pages, a cell, or a header, footer, note or text box. */
function spaceParagraphs(blocks: Block[], place: "page" | "cell" | "band" = "band"): void {
  const flow = blocks.filter((b) => standsInFlow(b) && !(b.kind === "paragraph" && isHiddenLayoutSkip(b)));
  const listed = (b: Block | undefined): boolean => b?.kind === "paragraph" && b.style.list !== undefined;
  // One that was given another space since is no longer automatic.
  const auto = (on: boolean | undefined, px: number): boolean => !activeSpacing.sum && on === true && px === AUTO_PARA_SPACING_PX;
  const after = (b: Block, s: ObjectSpacing, next: Block | undefined): number => {
    if (!auto(s.spaceAfterAuto, s.spaceAfterPx)) return s.spaceAfterPx;
    return (listed(b) && listed(next)) || (place === "cell" && !next && !listed(b)) ? 0 : AUTO_SPACE_PX;
  };
  const before = (b: Block, s: ObjectSpacing, prev: Block | undefined): number => {
    if (!auto(s.spaceBeforeAuto, s.spaceBeforePx)) return s.spaceBeforePx;
    return !prev || (listed(b) && listed(prev)) ? 0 : AUTO_SPACE_PX;
  };
  flow.forEach((b, i) => {
    if (b.kind === "table") {
      for (const row of b.rows) for (const cell of row.cells) spaceParagraphs(cell.blocks, "cell");
      return;
    }
    const prev = flow[i - 1];
    const next = flow[i + 1];
    const own = spacingOf(b);
    if (!own) {
      const beside = (other: Block | undefined): number => (place === "page" && (!other || other.kind === "paragraph") ? HOST_BLOCK_GAP_PX : 0);
      activeSpaces.set(b.id, { over: beside(prev), under: place === "cell" ? HOST_BLOCK_CELL_GAP_PX : beside(next) });
      return;
    }
    // Contextual spacing (w:contextualSpacing): none on the side of a paragraph of the same style.
    const tight = (other: Block | undefined): boolean =>
      b.kind === "paragraph" && b.style.contextualSpacing === true && other?.kind === "paragraph" && other.style.namedStyle === b.style.namedStyle;
    const above = spacingOf(prev);
    const covered = prev && above && !activeSpacing.sum ? after(prev, above, b) : 0;
    activeSpaces.set(b.id, { over: tight(prev) ? 0 : Math.max(0, before(b, own, prev) - covered), under: tight(next) ? 0 : after(b, own, next) });
  });
}

const spaceOf = (b: Block): { over: number; under: number } =>
  activeSpaces.get(b.id) ?? (b.kind === "paragraph" ? { over: b.style.spaceBeforePx, under: b.style.spaceAfterPx } : { over: 0, under: 0 });

/** Whether two neighbours share one box, as in Word: the same borders between the same edges. */
function sharesBox(a: Paragraph, b: Paragraph): boolean {
  const boxed = (p: Paragraph): boolean => p.style.borders !== undefined || p.style.shading !== undefined;
  if (!boxed(a) || !boxed(b) || a.style.sectionBreak || b.style.pageBreakBefore || b.style.columnBreakBefore) return false;
  if ((["top", "right", "bottom", "left", "between"] as const).some((e) => JSON.stringify(a.style.borders?.[e]) !== JSON.stringify(b.style.borders?.[e]))) return false;
  const edges = ({ style }: Paragraph): string => {
    const level = listLevelIn(activeLists, style);
    const hanging = Math.max(0, -style.indentFirstLinePx, level?.hangingPx ?? 0);
    const rtl = style.direction === "rtl";
    const left = style.indentLeftPx + (level?.indentLeftPx ?? 0) - (rtl ? 0 : hanging);
    return `${Math.round(left)} ${Math.round((style.indentRightPx ?? 0) - (rtl ? hanging : 0))}`;
  };
  return edges(a) === edges(b);
}

/** Notes which paragraphs of a story share a box, in the cells of its tables too. */
function joinBoxes(blocks: Block[]): void {
  let above: Paragraph | null = null;
  for (const b of blocks) {
    if (b.kind === "table") for (const row of b.rows) for (const cell of row.cells) joinBoxes(cell.blocks);
    if ((b.kind === "image" || b.kind === "shape") && b.anchor) continue; // it isn't between them
    if (b.kind === "paragraph" && isHiddenLayoutSkip(b)) continue;
    if (b.kind === "paragraph" && above && sharesBox(above, b)) {
      activeJoins.set(above.id, { ...activeJoins.get(above.id), below: true });
      activeJoins.set(b.id, { above: true });
    } else if (b.kind === "paragraph") activeJoins.delete(b.id);
    above = b.kind === "paragraph" ? b : null;
  }
}

/** How far a paragraph's fill and borders reach out of its text on each side, lines included.
 *  Beside the text they go to where its first line or its number starts, and a little further
 *  (1.5 pt), as in Word. */
function paraDecorPad(style: ParaStyle): { top: number; right: number; bottom: number; left: number } {
  const room = (edge: "top" | "right" | "bottom" | "left"): number => {
    const border = style.borders?.[edge];
    return border ? paraBorderSpacePx(edge, border) + border.widthPx : 0;
  };
  const hanging = Math.max(0, -style.indentFirstLinePx, listLevelIn(activeLists, style)?.hangingPx ?? 0);
  const rtl = style.direction === "rtl";
  return {
    top: room("top"),
    right: room("right") + PARA_DECOR_OUTSET_PX + (rtl ? hanging : 0),
    bottom: room("bottom"),
    left: room("left") + PARA_DECOR_OUTSET_PX + (rtl ? 0 : hanging),
  };
}

/** Vertical space a paragraph's border claims above its text, and below: the line and the
 *  room between them. Nothing where it has no line. Between two that share a box there is only
 *  the line for that, if they have one. */
function paraBorderReserveTop(p: Paragraph): number {
  if (!p.style.borders) return 0;
  const between = p.style.borders.between;
  if (activeJoins.get(p.id)?.above) return between ? paraBorderSpacePx("top", between) + between.widthPx : 0;
  return paraDecorPad(p.style).top;
}
function paraBorderReserveBottom(p: Paragraph): number {
  if (!p.style.borders) return 0;
  const between = p.style.borders.between;
  if (activeJoins.get(p.id)?.below) return between ? paraBorderSpacePx("bottom", between) : 0;
  return paraDecorPad(p.style).bottom;
}

/** The space over and under a paragraph of a cell, a header or a footer, borders included. */
const spaceAbove = (p: Paragraph): number => spaceOf(p).over + paraBorderReserveTop(p);
const spaceBelow = (p: Paragraph): number => spaceOf(p).under + paraBorderReserveBottom(p);

/** Gives a placed paragraph, or the part of it on one page, its fill (w:shd) and its borders
 *  (w:pBdr), which are only painted. `boxWidth` is the content width between the paragraph's
 *  indents at this placement site; `height` is that of its lines here. A box that it shares
 *  also covers the space `above` and `below` it. Where it goes on, on this page or the next, it
 *  is open. Shared by every paragraph-placement path (body flow, floats, table cells, bands,
 *  footnotes) so borders/shading render consistently everywhere a paragraph lands. */
function decorate(placed: PlacedBlock, p: Paragraph, boxWidth: number, height: number, above = spaceOf(p).over, below = spaceOf(p).under): void {
  const { borders, shading } = p.style;
  if (!borders && !shading) return;
  const join = activeJoins.get(p.id);
  const first = placed.firstLineIndex === 0;
  const last = placed.lines[placed.lines.length - 1]?.paragraphEnd === true;
  const { top, bottom, between, ...sides } = borders ?? {};
  const upper = first ? (join?.above ? between : top) : undefined;
  const lower = last && !join?.below ? bottom : undefined;
  placed.paraDecor = {
    width: Math.max(0, boxWidth),
    height,
    pad: {
      ...paraDecorPad(p.style),
      top: first ? paraBorderReserveTop(p) + (join?.above ? above : 0) : 0,
      bottom: last ? paraBorderReserveBottom(p) + (join?.below ? below : 0) : 0,
    },
    ...(shading ? { shading } : {}),
    ...(borders ? { borders: { ...(upper ? { top: upper } : {}), ...(lower ? { bottom: lower } : {}), ...sides } } : {}),
  };
}

/** The lowest y that the blocks in [from, to) reach. What floats over the text doesn't count. */
function lowestOf(blocks: PlacedBlock[], from: number, to = blocks.length): number {
  let lowest = 0;
  for (let i = from; i < to; i++) {
    const b = blocks[i]!;
    const object = b.image ?? b.table ?? b.shape ?? b.equation ?? b.custom;
    if (isFloating(b)) continue;
    const last = b.lines[b.lines.length - 1];
    lowest = Math.max(lowest, b.y + (object ? object.height : last ? last.y + last.height : 0));
  }
  return lowest;
}

export interface LayoutOptions {
  /** Band being story-edited: rendered RAW ({page} tokens literal, real block
   *  ids) so geometry offsets align with the model during editing. */
  rawBand?: "header" | "footer" | null;
  /** Shows more than there is in the document. */
  arrange?: Arrange | undefined;
  /** What is suggested to go. It is laid out, but what refers to it leaves it out. */
  struck?: StruckText | undefined;
  /** Only this many pages are wanted: of a long document no more is laid out than they need, and
   *  the tree is `partial`. "of N" then says "…". */
  upTo?: number | undefined;
}

/** The first blocks of a document, in the sections that they have in it. */
function beginningOf(doc: Document, count: number): Document {
  if (count >= doc.blocks.length) return doc;
  const end = doc.blocks.slice(count).find((b): b is Paragraph => b.kind === "paragraph" && !!b.style.sectionBreak);
  const { endnotes: _, ...rest } = doc; // they come after the last of the text
  // Only what it says of the section, under another name: its text can take pages, which aren't those
  // that come next.
  const { sectionBreak } = end?.style ?? {};
  const ending: Paragraph[] = end && sectionBreak ? [{ kind: "paragraph", id: `${end.id} end`, revision: 0, runs: [{ text: "", style: DEFAULT_CHAR_STYLE }], style: { ...DEFAULT_PARA_STYLE, sectionBreak } }] : [];
  return { ...rest, blocks: [...doc.blocks.slice(0, count), ...ending] };
}

/** Is there something on these pages that says which page something else is on? */
function namesPages(doc: Document, pages: readonly Page[]): boolean {
  const entries = new Set(doc.blocks.filter((b) => b.kind === "paragraph" && b.style.tocEntry).map((b) => b.id));
  const isReference = ({ style }: InlineFragment): boolean => style.fieldId !== undefined && doc.fields?.[style.fieldId]?.spec?.type === "PAGEREF";
  const inBlocks = (blocks: readonly PlacedBlock[]): boolean =>
    blocks.some((b) => entries.has(b.blockId) || b.lines.some((l) => l.fragments.some(isReference)) || b.table?.rows.some((r) => r.cells.some((c) => inBlocks(c.blocks))) || (b.shape && inShape(b.shape)));
  const inShape = (s: PlacedShape): boolean => inBlocks(s.text?.blocks ?? []) || !!s.children?.some((c) => inShape(c.shape));
  return pages.some((page) => inBlocks(page.blocks));
}

/** Gives a document to lay out for the one that is shown. */
export type Arrange = (shown: DisplayDocument) => {
  doc: Document;
  /** Only shown: its number in a list is the one it had, and doesn't count for those after it. */
  isGone: (blockId: string) => boolean;
  /** What is new doesn't count for the numbers that there were. */
  isNew: (blockId: string) => boolean;
  /** Told where everything is, with offsets in the text as shown. */
  place: (tree: LayoutTree) => void;
};

export interface LayoutEngine {
  /** Full or incremental relayout. Pass dirty ids from ApplyResult; omit for full. */
  layout(doc: Document, dirtyBlockIds?: string[], options?: LayoutOptions): LayoutTree;
  evict(blockId: string): void;
  /** Drop ALL cached layout — call when swapping in a wholly different document.
   *  The importer re-mints block ids from i0 at revision 0, so without a reset the
   *  new document's paragraphs hit the previous document's cached lines (same
   *  id+revision+width) and the two documents render merged. */
  reset(): void;
}

/** Per-engine script-fallback config, re-asserted at the top of every layout pass so
 *  it's never read across an `await` (concurrency-safe without a lock — see
 *  prepareCache.ts). */
export interface LayoutEngineOptions {
  /** CJK fallback family: script-split CJK runs render with it. `""`/whitespace or
   *  omitted = no fallback (browser system fallback renders CJK on screen). */
  cjkFallback?: string | null;
  /** pretext analyzer locale (CJK line-break tuning) for this engine's layouts. */
  cjkLocale?: string;
  /** Arabic fallback family: script-split Arabic runs render with it. `""`/whitespace
   *  or omitted = no fallback (browser system fallback renders Arabic on screen). */
  arabicFallback?: string | null;
  /** Hebrew fallback family: script-split Hebrew runs render with it. `""`/whitespace
   *  or omitted = no fallback (browser system fallback renders Hebrew on screen). */
  hebrewFallback?: string | null;
}

/** What was worked out for a block at each of the widths last asked for. */
type WidthCache<T> = Map<string, { revision: number; widths: Map<number | string, T> }>;

function atWidth<T>(cache: WidthCache<T>, block: Paragraph | TableBlock, width: number | string, keep: number, make: () => T): T {
  let hit = cache.get(block.id);
  if (hit?.revision !== block.revision) cache.set(block.id, (hit = { revision: block.revision, widths: new Map() }));
  let value = hit.widths.get(width);
  if (value === undefined) {
    value = make();
    if (hit.widths.size >= keep) hit.widths.delete(hit.widths.keys().next().value!);
    hit.widths.set(width, value);
  }
  return value;
}

/** @param fontRegistry custom-font registry to make active for this engine's layout
 *  passes (editor mount / export job). Omit to leave the active registry untouched
 *  (tests + recalc paths that use the process-default global).
 *  @param opts per-engine CJK fallback + locale (defaults: no fallback, neutral). */
export function createLayoutEngine(fontRegistry?: CustomFontRegistry, opts?: LayoutEngineOptions): LayoutEngine {
  const cjkFallback = opts?.cjkFallback ?? null;
  const cjkLocale = opts?.cjkLocale;
  const arabicFallback = opts?.arabicFallback ?? null;
  const hebrewFallback = opts?.hebrewFallback ?? null;
  const prepCache = new PrepareCache();
  // Second cache tier: LineBox[] per (block revision, width). A keystroke
  // re-breaks ONE paragraph; every other block's lines are reused as-is and
  // re-layout degenerates to the pagination walk (pure arithmetic).
  const linesCache: WidthCache<LineBox[]> = new Map();
  const marksCache: WidthCache<NoteMark> = new Map();
  let listsMeasured: Document["lists"];
  const tocNumbers: TocNumbers = { of: new Map(), moved: false };
  // How many widths of a block the caches keep: columns of different widths ask for each.
  let widthsKept = 2;

  // Third cache tier: the full measureTable result per (table revision, width).
  // measureTable re-walks every cell (1191 cells / ~9ms on a 98-page report) on
  // EVERY layout pass, even for unrelated edits. Its output depends only on the
  // table + the column width: any edit to the table OR a cell paragraph bumps
  // table.revision (replaceParagraphAt/replaceCellBlocks/replaceTable all do), and
  // the result is position-independent (placement assigns page coords afterwards),
  // so an unchanged table at the same width reuses its measurement verbatim.
  const tableCache: WidthCache<ReturnType<typeof measureTable>> = new Map();

  // Ids visited during the current FULL layout (null during a partial rawBand
  // pass, which only touches one band and must not evict the rest). After a full
  // layout we prune both caches to this set, so deleted blocks can't leak.
  let touched: Set<string> | null = null;

  const getLines: GetLines = Object.assign((p: Paragraph, width: number, mark: NoteMark | undefined = activeInLine.get(p.id)): LineBox[] => {
    touched?.add(p.id);
    return atWidth(linesCache, p, mark ? `${width} ${mark.width} ${mark.closer}` : width, widthsKept, () => {
      const room = mark?.closer === undefined ? "enough" : roomBehind(p, width, mark);
      const closer = room === "enough" ? 0 : (mark?.closer ?? 0);
      const lines = paragraphLines(p, width, prepCache, mark && closer ? { ...mark, width: mark.width - closer } : mark, room === "none");
      return closer && lines[0] ? [{ ...lines[0], closer }, ...lines.slice(1)] : lines;
    });
  }, {
    longestWord: longestWordIn(prepCache),
    noteMark: (text: string, p: Paragraph, id: string) => atWidth(marksCache, p, `${text} ${id}`, 1, () => noteMark(text, p, id)),
  });

  // Memoized top-level table measurement (body flow only; nested/band tables stay
  // direct — their width is derived inside an ancestor solve and their revision may
  // not bump independently).
  const getMeasuredTable = (
    t: TableBlock,
    width: number,
    getLinesF: GetLines,
    listCtx: CellListCtx,
  ): ReturnType<typeof measureTable> => {
    touched?.add(t.id);
    return atWidth(tableCache, t, activeInLine.size > 0 ? [width, ...inLineIn(t)].join(" ") : width, widthsKept, () => measureTable(t, width, getLinesF, listCtx, activeStandOut));
  };

  // Fourth cache tier: per-page header/footer layout. On a 98-page report this is
  // ~196 layoutBand calls (header+footer × page) re-shaped from scratch EVERY pass
  // — ~20ms, and a body keystroke never touches a band. layoutBand's output is a
  // pure function of (band blocks, width, originX, pageNum, pageCount, rawMode) +
  // the active font registry, and the result is shiftPlaced into fresh objects
  // before use, so cache it. Band blocks are keyed by array identity: a body edit
  // keeps doc.section.header's reference (cache hit); a band edit mints a new array
  // (miss). Page-count / page-number changes vary the key (correct: {numpages} /
  // {page} must re-render).
  const bandArrayId = new WeakMap<object, number>();
  let bandArraySeq = 0;
  const idOfBandArray = (blocks: Block[]): number => {
    let id = bandArrayId.get(blocks);
    if (id === undefined) { id = ++bandArraySeq; bandArrayId.set(blocks, id); }
    return id;
  };
  // {date}/{time} resolve against `new Date()` at layout time (not in the cache
  // key), so a band carrying them must never be cached — otherwise a footer clock
  // would freeze. Detected once per band-array identity.
  const bandVolatile = new WeakMap<object, boolean>();
  const hasVolatileToken = (blocks: Block[]): boolean => {
    let v = bandVolatile.get(blocks);
    if (v === undefined) {
      v = blockTexts(blocks).some((t) => /\{(date|time)\}/.test(t));
      bandVolatile.set(blocks, v);
    }
    return v;
  };
  const bandLayoutCache = new Map<string, BandLayout>();
  let touchedBands: Set<string> | null = null;
  const getBandLayout = (
    blocks: Block[],
    width: number,
    originX: number,
    page: PageNumber,
    pageCount: number,
    bandCache: PrepareCache,
    rawMode: boolean,
    sectionPages: number,
    fields: Document["fields"], // not in the key: a field is changed together with its text
    sheet?: Sheet,
  ): BandLayout => {
    if (hasVolatileToken(blocks)) return layoutBand(blocks, width, originX, page, pageCount, bandCache, rawMode, sectionPages, fields, sheet);
    const key = `${idOfBandArray(blocks)}|${width}|${originX}|${page.number}:${page.label}|${pageCount}|${sectionPages}|${rawMode ? 1 : 0}|${sheet ? [sheet.s.pageWidthPx, sheet.s.pageHeightPx, sheet.s.marginPx.top, sheet.s.marginPx.bottom, sheet.top] : ""}`;
    touchedBands?.add(key);
    const hit = bandLayoutCache.get(key);
    if (hit) return hit;
    const res = layoutBand(blocks, width, originX, page, pageCount, bandCache, rawMode, sectionPages, fields, sheet);
    bandLayoutCache.set(key, res);
    return res;
  };

  return {
    layout(doc: Document, _dirtyBlockIds?: string[], options?: LayoutOptions): LayoutTree {
      // Assert this engine's font registry for the whole (synchronous) layout pass
      // so cloneFamilyFor/metricsFor resolve against the right custom fonts. Safe
      // for concurrent editors/jobs: layout() never awaits, so nothing can swap the
      // active registry mid-pass.
      if (fontRegistry) setActiveFontRegistry(fontRegistry);
      // Same await-free re-assert for this engine's script-fallback config (see
      // prepareCache.ts): scriptSplitRuns reads both fallbacks during this pass.
      setActiveCjkFallback(cjkFallback);
      setActiveArabicFallback(arabicFallback);
      setActiveHebrewFallback(hebrewFallback);
      applyCjkLocale(cjkLocale);
      // Honor the document's w:defaultTabStop (settings.xml) for this pass; a `\t`
      // past the last explicit stop advances by this interval (Word's behavior).
      activeDefaultTabStopPx = doc.defaultTabStopPx && doc.defaultTabStopPx > 0 ? doc.defaultTabStopPx : DEFAULT_TAB_STOP_PX;
      activeLists = doc.lists ?? {};
      // Caption numbers, cross-references and citations are laid out as they read now, not as stored.
      const display = displayDocument(doc, options?.struck);
      const said = display.doc.compatSettings?.find((c) => c.name === "compatibilityMode")?.val;
      const mode = Number(said ?? 12);
      const standOut = said !== undefined && mode < 15;
      if (doc.lists !== listsMeasured || activeSqueeze !== mode >= 15 || activeStandOut !== standOut) {
        // A number or bullet counts in the height of its line.
        linesCache.clear();
        tableCache.clear();
        listsMeasured = doc.lists;
      }
      activeSqueeze = mode >= 15;
      activeStandOut = standOut;
      activeInLine = new Map();
      activeJoins = new Map();
      activeSpaces = new Map();
      activeSpacing = { sum: display.doc.sumParagraphSpacing === true, atPageBreak: mode < 15 };
      const rawBand = options?.rawBand ?? null;
      const arranged = options?.arrange?.(display);
      doc = arranged?.doc ?? display.doc;
      const paged = display.pages && pagedBands(display.pages);
      joinBoxes(doc.blocks);
      spaceParagraphs(doc.blocks, "page");
      widthsKept = resolveSections(doc).reduce((n, s) => Math.max(n, s.props.columns?.cols?.length ?? 0), 2);
      touched = rawBand === null ? new Set<string>() : null;
      touchedBands = rawBand === null ? new Set<string>() : null;
      try {
        const pass = (): LayoutTree => {
          tocNumbers.moved = false;
          return layoutDocument(doc, getLines, (p) => {
            touched?.add(p.id);
            return prepCache.get(p);
          }, rawBand, getMeasuredTable, getBandLayout, paged, arranged, tocNumbers, doc !== whole);
        };
        const whole = doc;
        const { upTo } = options ?? {};
        let tree: LayoutTree;
        // How tall a header with the name of a chapter is follows from all the names that it can show, and
        // which that is before the first of them from where that one is: such a document is laid out whole.
        for (let count = upTo === undefined || paged ? Infinity : 30 * (upTo + 2); ; count *= 4) {
          doc = beginningOf(whole, count);
          try {
            tree = pass();
            for (let again = 0; tocNumbers.moved && again < 2; again++) tree = pass();
          } catch (e) {
            if (doc === whole) throw e;
            count = Infinity; // it can still be fine as a whole
            continue;
          } finally {
            if (doc !== whole) tocNumbers.of.clear(); // of a contents entry whose heading wasn't there
          }
          if (doc === whole) break;
          tree.partial = true;
          // What stays together with the next can take a page of its own, so one more has to follow.
          if (tree.pages.length < upTo! + 2) continue;
          // How many lines a number takes moves what comes after it.
          if (!namesPages(doc, tree.pages.slice(0, upTo))) break;
          count = Infinity;
        }
        arranged?.place(tree);
        if (touched) {
          for (const id of tocNumbers.of.keys()) if (!touched.has(id)) tocNumbers.of.delete(id);
          for (const id of linesCache.keys()) if (!touched.has(id)) linesCache.delete(id);
          for (const id of marksCache.keys()) if (!touched.has(id)) marksCache.delete(id);
          for (const id of tableCache.keys()) if (!touched.has(id)) tableCache.delete(id);
          prepCache.retainOnly(touched);
        }
        if (touchedBands) {
          for (const k of bandLayoutCache.keys()) if (!touchedBands.has(k)) bandLayoutCache.delete(k);
        }
        if (display.ranges.size > 0 || paged) toModelOffsets(tree, display.ranges, paged);
        if (display.entries.size > 0) placeLists(tree, display.entries);
        return tree;
      } finally {
        touched = null;
        touchedBands = null;
      }
    },
    evict(blockId: string): void {
      prepCache.evict(blockId);
      linesCache.delete(blockId);
      marksCache.delete(blockId);
      tableCache.delete(blockId);
    },
    reset(): void {
      prepCache.clear();
      linesCache.clear();
      marksCache.clear();
      tableCache.clear();
      bandLayoutCache.clear();
    },
  };
}

// ---------------------------------------------------------------------------
// Paragraph -> LineBox[]

function countSpaces(text: string): number {
  let n = 0;
  for (let i = 0; i < text.length; i++) if (text.charCodeAt(i) === 0x20) n++;
  return n;
}

const isCollapsibleWS = (c: string | undefined): boolean =>
  c === " " || c === "\t" || c === "\n" || c === "\r";

/** Map a pretext fragment's text back onto the model run text. Pretext collapses
 *  consecutive whitespace (white-space: normal), so the rendered fragment can be
 *  SHORTER than its model range — a naive indexOf fails and every offset after
 *  the collapse drifts (caret lands on the wrong character; the "backspace
 *  deletes 'd' instead of 'o'" bug). The tolerant walk skips extra model
 *  whitespace and emits an offset map only when the mapping is non-identity. */
function mapFragmentToRun(
  runText: string,
  from: number,
  fragText: string,
): { start: number; end: number; map?: number[] } {
  const exact = runText.indexOf(fragText, from);
  if (exact >= 0) return { start: exact, end: exact + fragText.length };

  const map: number[] = [];
  let i = from;
  let j = 0;
  let start = -1;
  while (j < fragText.length && i < runText.length) {
    if (runText[i] === fragText[j]) {
      if (start < 0) start = i;
      map.push(i - start);
      i++;
      j++;
      continue;
    }
    if (isCollapsibleWS(runText[i])) {
      i++; // model whitespace with no rendered counterpart (collapsed or eaten)
      continue;
    }
    start = -1; // hard mismatch
    break;
  }
  if (start >= 0 && j === fragText.length) {
    // Trailing eaten whitespace belongs to the line break / next gap, not to
    // this fragment — the range ends at the last rendered character.
    map.push(i - start);
    const identity = i - start === fragText.length;
    return identity ? { start, end: i } : { start, end: i, map };
  }
  // Last resort (should not happen): keep the old advancing fallback.
  return { start: from, end: from + fragText.length };
}

interface RawFrag {
  frag: InlineFragment;
  hadGap: boolean; // eaten separator whitespace preceded this fragment
  gap: number; // width (px) of that separator gap — needed to rebuild x after bidi reorder
  spaces: number; // U+0020 count inside the fragment text, but for those at the end of the line
}

interface BrokenLine {
  frags: RawFrag[]; // fragments with line-LOCAL x (no alignment applied)
  width: number;
  extent: Extent;
  end: RichInlineCursor;
  /** It ends within a word, or is wider than it may be: nothing before that fits. */
  cut: boolean;
  /** It is a little too wide: its spaces are to become narrower. */
  squeezed?: boolean;
}

function segRunOffsets(runs: Run[], base: number): number[] {
  const runStarts: number[] = [];
  let acc = base;
  for (const run of runs) {
    runStarts.push(acc);
    acc += run.text.length;
  }
  return runStarts;
}

/** Whether a paragraph goes to a new page, and isn't the last line of the one before it. */
const startsPage = (p: Paragraph): boolean => p.style.pageBreakBefore === true && !isPageBreakOnly(p);

/** An empty paragraph that ends a section. As in Word it doesn't begin a page: it stays on the one
 *  that the section's text ends on, even when that is full. */
const endsSection = (p: Paragraph): boolean => p.style.sectionBreak !== undefined && p.runs.every((r) => BLANK.test(r.text));

/** A fully-hidden paragraph takes ZERO space — unless it carries a structural
 *  break, which we keep so the break isn't lost. */
function isHiddenLayoutSkip(p: Paragraph): boolean {
  return isHiddenParagraph(p) && !p.style.markShown && !p.style.sectionBreak && !p.style.pageBreakBefore;
}

/** What the text of a line takes above and below its baseline, and its highest font, from
 *  which a line spacing adds its part. As in Word a font is as high as the one that the
 *  document names (see naturalHeight), and spaces and tabs don't count beside other text. */
interface Extent {
  above: number;
  below: number;
  font: number;
}

type LineSpacing = Pick<ParaStyle, "lineHeight" | "lineRule" | "lineHeightPx">;

const NO_EXTENT: Extent = { above: 0, below: 0, font: 0 };

const highest = (a: Extent, b: Extent): Extent => ({
  above: Math.max(a.above, b.above),
  below: Math.max(a.below, b.below),
  font: Math.max(a.font, b.font),
});

/** A line spacing below single takes its part of the font's height away from each thing in
 *  the line, but nothing of what a picture or a raised text has more than that. */
const spacingCut = (p: LineSpacing): number =>
  p.lineRule === undefined ? Math.max(0, 1 - p.lineHeight) : 0;

/** A font size as it is in Word, in half points: it is kept rounded, 11 pt as 14.67 px, which adds
 *  up over a page. */
const exactSize = (px: number): number => {
  const exact = Math.round(px * 1.5) / 1.5;
  return Math.abs(exact - px) < 0.006 ? exact : px;
};

/** A length as it is in Word, in twentieths of a point: 20 pt are kept as 26.67 px. */
const exactLength = (px: number): number => {
  const exact = Math.round(px * 15) / 15;
  return Math.abs(exact - px) < 0.006 ? exact : px;
};

/** How far (px) rounded lengths may take text past the end of a page that it fills in Word. */
const ROUNDING = 0.1;

function textExtent(p: ParaStyle, style: CharStyle, text = ""): Extent {
  const { ascent, descent } = naturalHeight(firstFamilyToken(style.fontFamily), text);
  const raise = style.positionPx ?? 0;
  const size = exactSize(style.fontSizePx);
  const cut = spacingCut(p) * size;
  return {
    above: Math.max(0, ascent * size + raise) - cut * ascent,
    below: Math.max(0, descent * size - raise) - cut * descent,
    font: (ascent + descent) * size,
  };
}

/** Word's lines are as high as this for the letters of an equation (Cambria Math). */
const EQUATION_HEIGHT = { ascent: WORD_MATH.lineAscent, descent: WORD_MATH.lineDescent };

function equationExtent(p: ParaStyle, box: { ascent: number; descent: number }, size: number): Extent {
  const { ascent, descent } = EQUATION_HEIGHT;
  const cut = spacingCut(p) * size;
  return {
    above: Math.max(box.ascent + WORD_MATH.leading * size, ascent * size) - cut * ascent,
    below: Math.max(box.descent, descent * size) - cut * descent,
    font: (ascent + descent) * size,
  };
}

/** The look of a paragraph's number or bullet. */
const markerStyleOf = (p: Paragraph, level: ListLevel): CharStyle | undefined => {
  const base = p.runs[0]?.style;
  return base && { ...base, ...(level.markerStyle ?? {}) };
};

/** Where the number of a paragraph whose text starts at `x` stands: that far before its first line, which needn't start
 *  there if it is centred or on the right. `width` is that of a line. */
function markerLeft({ id, style, runs }: Paragraph, x: number, line: LineBox | undefined, { text, style: look, hangingPx: behind, inLine }: Marker, width: number): number {
  if (!inLine) return x - behind;
  const { closer = 0 } = line ?? {};
  const indent = (activeInLine.get(id)?.width ?? 0) - closer;
  const hangingPx = behind - closer;
  const at = line?.fragments ?? [];
  const alone = style.align === "center" ? (indent + width) / 2 : style.align === "right" ? width : indent;
  // From right to left it is after the first letter, which is the last from the left.
  if (style.direction === "rtl") return x + (at.length > 0 ? Math.max(...at.map((f) => f.x + f.width)) : width - alone) + hangingPx - measureTextWidth(text, charStyleToFont(look));
  // A tab at the start of the text comes between them.
  if (style.align !== "center" && style.align !== "right" && textOfRuns(runs).startsWith("\t")) return x + style.indentFirstLinePx + indent - hangingPx;
  return x + (at.length > 0 ? Math.min(...at.map((f) => f.x)) : alone) - hangingPx;
}

/** How far the text is behind the start of its number if a tab is between them: at its level's indent, or behind a longer
 *  number at the next tab stop. One that is far away or aligns the text otherwise would leave it no room: then it's a space. */
function tabbedFrom({ style }: Paragraph, level: ListLevel, width: number, space: number): number {
  if (width <= level.hangingPx) return level.hangingPx;
  const start = style.indentLeftPx + style.indentFirstLinePx + level.indentLeftPx - level.hangingPx;
  const own = style.tabStops ?? [];
  const cleared = (at: number): boolean => own.some((t) => t.cleared && Math.abs(t.posPx - at) < 0.1);
  const stops = [...numberStops(level), ...own].filter((t) => !cleared(t.posPx)).sort((a, b) => a.posPx - b.posPx);
  const stop = resolveTabStop(start + width, stops, Infinity, 0);
  return stop.align === "left" && stop.posPx - start - width <= 2 * DEFAULT_TAB_STOP_PX ? stop.posPx - start : width + space;
}

/** Whether the first word fits behind a number with its tab. In a narrow cell it may fit only behind a space, or not at all:
 *  then it goes below the number, as long as it isn't longer than a whole line. */
function roomBehind(p: Paragraph, width: number, { width: moved, closer = 0 }: NoteMark): "enough" | "closer" | "none" {
  const word = /^[^\s\-\u2e80-\uffff]+-?/.exec(textOfRuns(p.runs))?.[0];
  if (!word) return "enough";
  const wide = sliceRuns(p.runs, 0, word.length).reduce((sum, r) => sum + measureTextWidth(r.text, charStyleToFont(r.style)), 0);
  const over = wide - (width - p.style.indentFirstLinePx - moved);
  if (over <= 0) return "enough";
  if (over <= closer) return "closer";
  return wide <= width ? "none" : "enough";
}

/** A list level as it counts for one of its paragraphs: where it doesn't let the number hang, the paragraph's own w:ind may. */
function levelFor({ style }: Paragraph, level: ListLevel): ListLevel {
  const own = level.hangingPx <= 0 && style.carried?.["w:numPr"] === listPlace(style.list!) ? / w:hanging="(\d+)"/.exec(style.carried["w:ind"] ?? "") : null;
  return own ? { ...level, hangingPx: Number(own[1]) / 15 } : level;
}

/** How much longer than its place a number of our own lists may be without moving the text: "10." has always been a little. */
const OVERHANG = 1.3;

/** What those of a table move their lines by. */
const inLineIn = (t: TableBlock): number[] => t.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.flatMap((b) => (b.kind === "table" ? inLineIn(b) : [activeInLine.get(b.id)?.width ?? 0, activeInLine.get(b.id)?.closer ?? 0]))));

/** What the number or bullet takes, which stands in the paragraph's first line. In Word that
 *  is only what it has above the baseline. */
function markerExtent(p: Paragraph): Extent {
  const level = listLevelIn(activeLists, p.style);
  const style = level && (level.format !== "bullet" || level.bulletChar) ? markerStyleOf(p, level) : undefined;
  return style ? { ...NO_EXTENT, above: textExtent(p.style, style).above } : NO_EXTENT;
}

/** The number of a footnote or an endnote. As in Word it is raised, and the note's first line goes on right after it, and
 *  after a space if the note was made here. The text of one from a file has its own, if there is any. A note with a
 *  mark of its own has no number: `text` is "". */
interface NoteMark {
  text: string;
  style: CharStyle;
  /** Together with the space. */
  width: number;
  /** How much nearer the text may come, where it has no room else. */
  closer?: number;
}

function noteMark(text: string, p: Paragraph, id: string): NoteMark {
  const { fontFamily, fontSizePx, color, kerningMinPx } = p.runs[0]?.style ?? DEFAULT_CHAR_STYLE;
  const own: CharStyle = { fontFamily, fontSizePx, color, bold: false, italic: false, underline: false, strikethrough: false, ...(kerningMinPx === undefined ? {} : { kerningMinPx }) };
  const style: CharStyle = { ...own, verticalAlign: "super" };
  const space = !text || noteFromFile(id) || p.runs.some((r) => r.style.noteMark) || /^\s/.test(textOfRuns(p.runs)) ? 0 : measureTextWidth(" ", charStyleToFont(own));
  return { text, style, width: measureTextWidth(text, charStyleToFont(style)) + space };
}

/** What stands before a note's number, such as a bracket, on the note's first line. Nothing if it
 *  has a tab in it or goes on on the next line: then the number comes first. */
function beforeNumber(p: Paragraph, line: readonly InlineFragment[]): InlineFragment[] {
  const before = p.runs.filter((r) => r.style.noteMark && r.text !== "");
  if (before.length === 0 || before.some((r) => /[\t\v]/.test(r.text))) return [];
  const those = line.filter((f) => f.style.noteMark);
  return those.length < line.length || p.runs.every((r) => r.style.noteMark || r.text === "") ? those : [];
}

/** Where it stands: before the first letter, or after it in text from right to left. If a tab
 *  comes between them, where the line begins. */
function noteMarkX(mark: NoteMark, x: number, line: LineBox | undefined, p: Paragraph, width: number): number {
  const before = beforeNumber(p, line?.fragments ?? []);
  if (before.length > 0) return x + (baseLevelFor(p.style.direction) === 1 ? Math.min(...before.map((f) => f.x)) - mark.width : Math.max(...before.map((f) => f.x + f.width)));
  const at = textOfRuns(p.runs).startsWith("\t") ? [] : (line?.fragments ?? []);
  if (baseLevelFor(p.style.direction) === 1) return x + (at.length > 0 ? Math.max(...at.map((f) => f.x + f.width)) + mark.width : width) - measureTextWidth(mark.text, charStyleToFont(mark.style));
  return x + (at.length > 0 ? Math.min(...at.map((f) => f.x)) - mark.width : p.style.indentFirstLinePx);
}

/** The box of a line, as Word makes it (w:spacing's w:line and w:lineRule). "auto": the line
 *  spacing times the font's height, what is more than single below the text. "atLeast": what
 *  it lacks is added above. "exact": that height, whatever is in it, four fifths of it above
 *  the baseline. */
function lineBoxOf(p: LineSpacing, { above, below, font }: Extent): { height: number; ascent: number; leading?: number } {
  const natural = above + below;
  if (p.lineRule === "exact") {
    const height = p.lineHeightPx !== undefined ? exactLength(p.lineHeightPx) : natural;
    return { height, ascent: height * 0.8 };
  }
  if (p.lineRule === "atLeast") {
    const height = Math.max(natural, exactLength(p.lineHeightPx ?? 0));
    return { height, ascent: height - below };
  }
  const leading = Math.max(0, p.lineHeight - 1) * font;
  return { height: natural + leading, ascent: above, ...(leading > 0 ? { leading } : {}) };
}

/** How many lines of a paragraph, from line `from` on, fit into `room`, keeping two together where it begins and ends. */
function linesWithin(p: Paragraph, lines: LineBox[], from: number, room: number): number {
  let take = 0;
  let height = 0;
  while (from + take < lines.length && height + neededHeight(lines[from + take]!) <= room) height += lines[from + take++]!.height;
  const left = lines.length - from - take;
  if (left === 0 || p.style.widowControl === false) return take;
  if (left === 1) take -= WIDOW_MIN - 1;
  return from === 0 && take < ORPHAN_MIN ? 0 : Math.max(0, take);
}

/** The line of an object that stands by itself. */
interface ObjectLine {
  height: number;
  /** Where the object begins, from the line's top. Above it where the line is lower than the object. */
  top: number;
  leading?: number;
  /** An exact line height that is lower than the object cuts it off, as in Word. */
  cut?: true;
}

/** The line that holds an object with so much above and below its baseline. */
function objectLine(b: ImageBlock | ShapeBlock | EquationBlock | CustomBlock, above: number, below = 0): ObjectLine {
  const spacing = standsInFlow(b) ? spacingOf(b) : undefined;
  // The line of a small picture or shape is as high as one of text, with the object at its bottom.
  const small = standsInFlow(b) && (b.kind === "image" || b.kind === "shape");
  if (!spacing && !small) return { height: above + below, top: 0 };
  const p: LineSpacing = { ...spacing, lineHeight: spacing?.lineHeight ?? 1 };
  const { ascent, descent } = b.kind === "equation" ? EQUATION_HEIGHT : naturalHeight(firstFamilyToken(spacing?.fontFamily ?? "Calibri"));
  const size = b.kind === "equation" ? EQUATION_DISPLAY_PX * (b.scale ?? 1) : exactSize(spacing?.fontSizePx ?? OBJECT_FONT_PX);
  const cut = spacingCut(p) * size;
  let { effectAbovePx = 0, effectBelowPx = 0 } = spacing ?? {};
  if ((b.kind === "image" || b.kind === "shape") && b.rotation) {
    const turned = turnedBox(b);
    const scale = above / (b.heightPx || 1); // smaller in a cell that is too narrow for it
    const more = ((turned.heightPx - b.heightPx) * scale) / 2;
    effectAbovePx = more + Math.max(effectAbovePx, turned.overPx * scale);
    effectBelowPx = more + Math.max(effectBelowPx, turned.overPx * scale);
  }
  above += effectAbovePx + effectBelowPx;
  // The line of an equation is as high as one of text at least.
  const least = b.kind === "equation" ? size : 0;
  const box = lineBoxOf(p, { above: Math.max(above + least * WORD_MATH.leading, least * ascent, small ? size * (ascent + descent) : 0) - cut * ascent, below: Math.max(below, least * descent) - cut * descent, font: (ascent + descent) * size });
  const top = box.ascent - above;
  return { height: box.height, top: top + effectAbovePx, ...(box.leading ? { leading: box.leading } : {}), ...(p.lineRule === "exact" && top < 0 ? { cut: true } : {}) };
}

/** The size of the font in an object's line where it isn't known: 11 pt. */
const OBJECT_FONT_PX = (11 * 96) / 72;

/** What must fit on the page of a line: the leading below its text may reach past the end. */
const neededHeight = (line: { height: number; leading?: number }): number => line.height - (line.leading ?? 0);

/** What a line without text takes (an empty paragraph, or between two line breaks). */
const emptyExtent = (p: Paragraph, style: CharStyle | undefined): Extent =>
  textExtent(p.style, style ?? ({ fontFamily: "serif", fontSizePx: 16 } as CharStyle));

const BLANK = /^[ \t]*$/;

/** The widest line that ends where Word would end it, which isn't at every place that pretext
 *  offers. Only a word that is wider than the line is cut. */
function nextLineRange(seg: PreparedSegment, maxWidth: number, cursor: RichInlineCursor | undefined): RichInlineLineRange | null {
  const range = layoutNextRichInlineLineRange(seg.prepared, maxWidth, cursor);
  let line = range;
  while (line && line.fragments.length > 0 && endsInWord(seg, line)) {
    const last = line.fragments.at(-1)!;
    const shorter = layoutNextRichInlineLineRange(seg.prepared, line.width - (line.end.graphemeIndex > 0 ? last.occupiedWidth : 0.1), cursor);
    if (!shorter || shorter.width >= line.width || (shorter.fragments.length === 1 && shorter.end.graphemeIndex > 0)) return range;
    line = shorter;
  }
  return line;
}

const endsInWord = (seg: PreparedSegment, { end, fragments }: RichInlineLineRange): boolean =>
  end.graphemeIndex > 0 ? fragments.length > 1 : dividesWord(seg, end);

/** Spaces that pretext didn't lay out, from `x` on. */
function spaceFrags(p: Paragraph, seg: PreparedSegment, spaces: Spaces[], runStarts: number[], x: number): RawFrag[] {
  return spaces.map(({ run, start, end, width }) => {
    const { text, style } = seg.runs[run]!;
    x += width;
    return {
      frag: { blockId: p.id, startOffset: runStarts[run]! + start, endOffset: runStarts[run]! + end, text: text.slice(start, end), style, x: x - width, width },
      hadGap: false,
      gap: 0,
      spaces: end - start,
    };
  });
}

/** The spaces that justifying a line changes: how many they are and how wide together. */
function innerSpaces(seg: PreparedSegment, line: RichInlineLine): { count: number; width: number; last: number } {
  let [count, width, last] = [0, 0, 0];
  line.fragments.forEach((f, i) => {
    const { style } = seg.runs[f.itemIndex]!;
    last = measureTextWidth(" ", charStyleToFont(style)) * widthScale(style) + (style.letterSpacingPx ?? 0);
    const own = countSpaces(i === line.fragments.length - 1 ? f.text.trimEnd() : f.text);
    if (f.gapBefore > 0) count += seg.spaces?.get(f.itemIndex)?.reduce((n, s) => n + s.end - s.start, 0) ?? 1;
    count += own;
    width += f.gapBefore + own * last;
  });
  return { count, width, last };
}

/** A line of justified text with more on it than fits, as Word does when that changes its spaces
 *  less: each gives up to a quarter of its width, and at most half of what it would gain when the
 *  line ended where it fits. */
function squeezedLine(seg: PreparedSegment, maxWidth: number, cursor: RichInlineCursor | undefined, fitting: RichInlineLine): RichInlineLine | null {
  const inner = innerSpaces(seg, fitting);
  for (let width = maxWidth + (inner.width + inner.last) / 4; ; ) {
    const range = nextLineRange(seg, width, cursor);
    if (!range || range.width <= Math.max(maxWidth, fitting.width) || range.end.graphemeIndex > 0) return null;
    const line = materializeRichInlineLineRange(seg.prepared, range);
    const spaces = innerSpaces(seg, line);
    const less = range.width - maxWidth;
    if (less <= spaces.width / 4 + 0.01 && 2 * less * inner.count <= (maxWidth - fitting.width) * spaces.count) return line;
    width = range.width - 0.1;
  }
}

/** Break ONE line of a SEGMENT at maxWidth. With `squeeze` a justified line may be a little
 *  wider, see squeezedLine. Mutates runCursors (snapshot before
 *  calling if the line might be rejected and re-broken at another width). */
function breakNextLine(
  p: Paragraph,
  seg: PreparedSegment,
  maxWidth: number,
  cursor: RichInlineCursor | undefined,
  runStarts: number[],
  runCursors: number[],
  squeeze = false,
): BrokenLine | null {
  // The spaces at the start are no part of what pretext lays out.
  const lead = (cursor === undefined && seg.lead) || [];
  const leadWidth = lead.reduce((sum, s) => sum + s.width, 0);
  maxWidth = Math.max(1, maxWidth - leadWidth);
  const range = nextLineRange(seg, maxWidth, cursor);
  if (range === null) return null;
  const fitting = materializeRichInlineLineRange(seg.prepared, range);
  const squeezed = squeeze ? squeezedLine(seg, maxWidth, cursor, fitting) : null;
  const line = squeezed ?? fitting;

  // As in Word, justifying doesn't stretch the spaces at the start.
  const frags: RawFrag[] = spaceFrags(p, seg, lead, runStarts, 0).map((rf) => ({ ...rf, spaces: 0 }));
  let x = leadWidth;
  let extent = NO_EXTENT;

  for (const f of line.fragments) {
    const spaces = f.gapBefore > 0 ? seg.spaces?.get(f.itemIndex) : undefined;
    if (spaces) frags.push(...spaceFrags(p, seg, spaces, runStarts, x));
    const gap = spaces ? 0 : f.gapBefore;
    x += f.gapBefore;
    const run = seg.runs[f.itemIndex]!;
    // Inline equation: the math box drives the line's vertical metrics (not the
    // sentinel font), and the box rides on the fragment for paint/geometry.
    if (run.style.equation) {
      const box = equationBox(run.style.equation, MATH_FONT_FAMILY, run.style.fontSizePx);
      extent = highest(extent, equationExtent(p.style, box, run.style.fontSizePx));
      const m = mapFragmentToRun(run.text, runCursors[f.itemIndex]!, f.text);
      runCursors[f.itemIndex] = m.end;
      frags.push({
        frag: {
          blockId: p.id,
          startOffset: runStarts[f.itemIndex]! + m.start,
          endOffset: runStarts[f.itemIndex]! + m.end,
          text: f.text,
          style: run.style,
          x,
          width: f.occupiedWidth,
          equation: box,
        },
        hadGap: gap > 0,
        gap,
        spaces: 0,
      });
      x += f.occupiedWidth;
      continue;
    }
    if (!BLANK.test(f.text)) extent = highest(extent, textExtent(p.style, run.tall ?? run.style, f.text));
    const occupied = f.occupiedWidth; // scaled text (w:w) was measured as wide as it is drawn, see scaleWidths
    if (f.text.length > 0) {
      const m = mapFragmentToRun(run.text, runCursors[f.itemIndex]!, f.text);
      runCursors[f.itemIndex] = m.end;
      const frag: InlineFragment = {
        blockId: p.id,
        startOffset: runStarts[f.itemIndex]! + m.start,
        endOffset: runStarts[f.itemIndex]! + m.end,
        text: f.text,
        style: run.style,
        x,
        width: occupied,
      };
      if (m.map) frag.offsetMap = m.map;
      frags.push({ frag, hadGap: gap > 0, gap, spaces: countSpaces(f.text) });
    }
    x += occupied;
  }

  const last = frags.at(-1);
  if (last) last.spaces = countSpaces(last.frag.text.trimEnd());
  if (extent.font === 0) extent = emptyExtent(p, seg.endStyle ?? p.runs[0]?.style);
  return { frags, width: leadWidth + line.width, extent, end: line.end, ...(squeezed ? { squeezed: true, cut: false } : { cut: range.end.graphemeIndex > 0 || endsInWord(seg, range) || range.width > maxWidth + 0.01 }) };
}

/** The lines of a paragraph with the part of it that each is in, and how far its text can reach. */
interface EndedLine { box: LineBox; seg: PreparedSegment; left: number; right: number }

/** How far beyond the margin spaces take the caret. In Word they do without an end, also off the page. */
const TRAIL_BEYOND = 48;

/** Give the lines the places of the caret behind their text (LineBox.trail). */
function setTrails(p: Paragraph, lines: EndedLine[]): void {
  const rtl = baseLevelFor(p.style.direction) === 1;
  const align = effectiveAlign(p.style.align, p.style.direction);
  const offsets = lines.map(({ box, seg }) => ({
    seg,
    start: box.fragments.length > 0 ? Math.min(...box.fragments.map((f) => f.startOffset)) : (box.emptyOffset ?? seg.startOffset),
    end: box.fragments.length > 0 ? Math.max(...box.fragments.map((f) => f.endOffset)) : (box.emptyOffset ?? seg.startOffset),
  }));
  lines.forEach(({ box, seg, left, right }, i) => {
    const start = offsets[i]!.end;
    const next = offsets[i + 1];
    // The place before the next line's text is on that line.
    const end = next?.seg === seg ? next.start - 1 : seg.startOffset + seg.runs.reduce((n, r) => n + r.text.length, 0);
    const empty = box.fragments.length === 0;
    let x = empty
      ? align === "center" ? (left + right) / 2 : (align === "right") !== rtl ? (rtl ? left : right) : rtl ? right : left
      : rtl ? Math.min(...box.fragments.map((f) => f.x)) : Math.max(...box.fragments.map((f) => f.x + f.width));
    if (end <= start && !(empty && x !== 0)) return;
    box.trail = [{ offset: start, x }];
    let at = seg.startOffset;
    for (const { text, style } of seg.runs) {
      const from = Math.max(0, start - at);
      const to = Math.min(text.length, end - at);
      if (from < to) {
        const space = style.hidden ? 0 : measureTextWidth(" ", charStyleToFont(style)) * widthScale(style) + (style.letterSpacingPx ?? 0);
        for (let k = from; k < to; k++) {
          if (text[k] === " ") x = rtl ? Math.min(x, Math.max(left - TRAIL_BEYOND, x - space)) : Math.max(x, Math.min(right + TRAIL_BEYOND, x + space));
          else if (text[k] === "\t") {
            const ends = (box.tabArrows ?? []).map((a) => (rtl ? a.x1 : a.x2)).filter((to) => (rtl ? to < x - 0.01 : to > x + 0.01));
            if (ends.length > 0) x = rtl ? Math.max(...ends) : Math.min(...ends);
          }
          box.trail.push({ offset: at + k + 1, x });
        }
      }
      at += text.length;
    }
  });
}

interface RawLine {
  frags: RawFrag[];
  width: number;
  indent: number;
  lineMaxWidth: number;
  height: number;
  ascent: number;
  leading?: number;
  lastOfSegment: boolean;
  emptyOffset?: number;
  numberOnly?: true;
  leaders?: LineBox["leaders"];
  tabArrows?: LineBox["tabArrows"];
  paragraphEnd?: boolean;
  lineBreak?: boolean;
  squeezed?: boolean;
  /** Only a formula: see PreparedSegment.apart. */
  centred?: boolean;
  /** Tab-stop line with absolute fragment x baked in — never bidi-reordered. */
  tabbed?: boolean;
}

/** Next tab stop strictly past `curX`: the first explicit stop, else the next
 *  default-interval multiple. Both count from the margin, `indent` px before x = 0. */
function resolveTabStop(curX: number, stops: TabStop[], contentWidth: number, indent: number): TabStop {
  for (const s of stops) if (s.posPx > curX + 0.05) return s;
  const interval = activeDefaultTabStopPx;
  let pos = (Math.floor((curX + indent) / interval + 0.01) + 1) * interval - indent;
  if (pos <= curX) pos = curX + interval;
  return { posPx: Math.min(pos, Math.max(curX + 1, contentWidth)), align: "left", leader: "none" };
}

/** Width of a piece's text up to its decimal separator, whose left edge Word puts at a decimal
 *  tab stop. Measured with the piece's leading run font. */
function decimalPrefixWidth(runs: Run[]): number {
  const text = runs.map((r) => r.text).join("");
  const font = charStyleToFont(runs[0]?.style ?? DEFAULT_DECIMAL_STYLE);
  // The decimal separator is "." (en-US); fall back to "," only if there's no
  // period, so a thousands comma in "$1,234.50" doesn't hijack the alignment.
  let m = text.indexOf(".");
  if (m < 0) m = text.indexOf(",");
  return measureTextWidth(m < 0 ? text : text.slice(0, m), font) * widthScale(runs[0]?.style ?? DEFAULT_DECIMAL_STYLE);
}
const DEFAULT_DECIMAL_STYLE = { fontFamily: "Georgia, serif", fontSizePx: 16 } as CharStyle;

/** Paint style for margin line numbers (w:lnNumType) — small, muted, like Word. */
const LINE_NUMBER_STYLE = { fontFamily: "Georgia, serif", fontSizePx: 12, color: "#9aa0a6" } as CharStyle;
/** Default gap (px) between the line numbers and the text edge when w:distance is absent. */
const LINE_NUMBER_DISTANCE = 18;

/** Lay out a `\t`-containing segment. Each tab-delimited piece is positioned at
 *  the next tab stop (left/center/right/decimal, with optional leaders); the
 *  piece's text then WRAPS normally — its first line continues from the stop and
 *  any overflow flows to new full-width lines at the left margin (so a common
 *  leading-tab first-line indent wraps like Word instead of running off the
 *  page). Returns one RawLine per visual line. */
function layoutTabbedSegment(
  p: Paragraph,
  segRuns: Run[],
  segStart: number,
  contentWidth: number,
  firstIndent: number,
  marker: Extent,
): RawLine[] {
  // Split runs at "\t" into pieces, tracking each piece's global start offset
  // (the "\t" itself occupies one offset — caret can land between pieces).
  const pieces: { runs: Run[]; start: number }[] = [];
  let cur: Run[] = [];
  let pieceStart = segStart;
  let pos = segStart;
  for (const r of segRuns) {
    let local = 0;
    for (;;) {
      const idx = r.text.indexOf("\t", local);
      if (idx < 0) break;
      const piece = r.text.slice(local, idx);
      if (piece.length > 0) cur.push({ text: piece, style: r.style });
      pos += idx - local;
      pieces.push({ runs: cur, start: pieceStart });
      pos += 1;
      pieceStart = pos;
      cur = [];
      local = idx + 1;
    }
    const rest = r.text.slice(local);
    if (rest.length > 0) cur.push({ text: rest, style: r.style });
    pos += rest.length;
  }
  pieces.push({ runs: cur, start: pieceStart });

  // Cleared stops (issue #154) are removal markers, not real stops — drop them here;
  // they exist only so export can re-emit the clear.
  // They are measured from the margin, and x from the paragraph's indent.
  const indent = p.style.indentLeftPx + (listLevelIn(activeLists, p.style)?.indentLeftPx ?? 0);
  // One that aligns to the right doesn't reach past the other margin.
  const margin = contentWidth + (p.style.indentRightPx ?? 0);
  const stops: TabStop[] = (p.style.tabStops ?? [])
    .filter((t) => !t.cleared)
    .map((t) => ({ ...t, posPx: t.align === "right" ? Math.min(t.posPx - indent, margin) : t.posPx - indent }));
  // A first line that starts before the others has a stop where they start.
  if (firstIndent < 0) stops.push({ posPx: 0 });
  stops.sort((a, b) => a.posPx - b.posPx);
  const baseStyle = segRuns.find((r) => r.text.length > 0)?.style ?? p.runs[0]?.style;
  const out: RawLine[] = [];

  // The current visual line being assembled.
  let curFrags: RawFrag[] = [];
  let curLeaders: NonNullable<RawLine["leaders"]> = [];
  let curArrows: NonNullable<RawLine["tabArrows"]> = [];
  let curX = firstIndent;
  let extent = NO_EXTENT;
  let hasTab = false;
  let squeezed = false;
  let lineStart = segStart;

  const flush = (isLast: boolean): void => {
    if (extent.font === 0) extent = emptyExtent(p, baseStyle);
    if (out.length === 0) extent = highest(extent, marker);
    out.push({
      frags: curFrags,
      width: curX,
      indent: 0, // fragment x is already absolute (tab/indent baked in)
      lineMaxWidth: contentWidth,
      ...lineBoxOf(p.style, extent),
      // A tab-positioned line stays ragged (its manual x must not be re-justified);
      // pure wrapped continuation lines justify normally when the paragraph does.
      lastOfSegment: isLast || hasTab,
      ...(hasTab ? { tabbed: true } : {}),
      ...(squeezed && !hasTab ? { squeezed } : {}),
      ...(curFrags.length === 0 && lineStart > 0 ? { emptyOffset: lineStart } : {}),
      ...(curLeaders.length > 0 ? { leaders: curLeaders } : {}),
      ...(curArrows.length > 0 ? { tabArrows: curArrows } : {}),
    });
    curFrags = [];
    curLeaders = [];
    curArrows = [];
    curX = 0;
    extent = NO_EXTENT;
    hasTab = false;
    squeezed = false;
  };

  pieces.forEach((pc, i) => {
    // Use the CJK-split runs the prepare actually saw so itemIndex/offset/cursor stay in sync.
    const prep = prepareRunSegment(pc.runs);
    const pseg: PreparedSegment = { ...prep, startOffset: pc.start };
    const runStarts = segRunOffsets(prep.runs, pc.start);
    const runCursors = prep.runs.map(() => 0);
    /** The piece's first line, when it has this much room. */
    const begin = (room: number): BrokenLine | null => {
      runCursors.fill(0);
      return breakNextLine(p, pseg, Math.max(1, room), undefined, runStarts, runCursors);
    };
    let bl: BrokenLine | null = null;
    // Position this piece at its tab stop (relative to the running x cursor).
    for (let placed = i === 0; !placed; ) {
      // As in Word, a tab goes to the next line together with the word after it.
      const begun = curFrags.length > 0 || hasTab;
      const wrap = (): void => {
        flush(false);
        lineStart = pc.start - 1;
      };
      if (begun && curX >= contentWidth - 0.5) {
        wrap();
        continue;
      }
      const stop = resolveTabStop(curX, stops, contentWidth, indent);
      const align = stop.align ?? "left";
      const fullW = measureTextWidth(pc.runs.map((r) => r.text).join(""), charStyleToFont(pc.runs[0]?.style ?? baseStyle ?? DEFAULT_DECIMAL_STYLE));
      const fits = curX + fullW <= contentWidth;
      let targetX = stop.posPx;
      // A stop between the right indent and the margin is used as well.
      const edge = align === "right" || stop.posPx > contentWidth ? margin : contentWidth;
      if (align !== "left") {
        // Of a piece that is too long, the words that fit on this line are aligned.
        if (!fits) bl = begin(contentWidth - curX);
        const w = fits ? fullW : (bl?.width ?? 0);
        targetX -= align === "right" ? w : align === "center" ? w / 2 : decimalPrefixWidth(pc.runs);
        targetX = Math.min(targetX, edge - w);
      }
      if (targetX < curX) targetX = curX;
      if (align === "left" || fits) bl = begin(edge - targetX);
      const cut = bl?.cut === true;
      if (cut && begun) {
        wrap();
        continue;
      }
      if ((stop.leader ?? "none") !== "none" && targetX > curX + 1 && baseStyle) {
        curLeaders.push({ x1: curX, x2: targetX, kind: stop.leader ?? "none", color: baseStyle.color, fontSizePx: baseStyle.fontSizePx });
      }
      // Formatting-marks overlay: remember the gap this tab opened (drawn as "→").
      curArrows.push({ x1: curX, x2: Math.max(targetX, curX) });
      curX = targetX;
      hasTab = true;
      placed = true;
      if (cut) {
        // Nor is there room after a tab at the start of a line: the word goes to the line below.
        const below = begin(Math.max(24, contentWidth));
        if (!below?.cut || contentWidth - targetX < 24) {
          curX = Math.min(curX, contentWidth);
          flush(false);
          bl = below;
        } else bl = begin(contentWidth - targetX);
      }
    }
    if (pc.runs.length === 0) return; // empty piece (e.g. text before a leading tab)

    // Lay the piece out with wrapping: its first line continues from curX; any
    // overflow opens new full-width lines at the left margin.
    bl ??= begin(Math.max(24, contentWidth - curX));
    for (let shift = curX; bl; shift = 0) {
      for (const rf of bl.frags) {
        rf.frag.x += shift;
        curFrags.push(rf);
      }
      curX = shift + bl.width;
      extent = highest(extent, bl.extent);
      squeezed = bl.squeezed === true;
      bl = breakNextLine(p, pseg, Math.max(24, contentWidth), bl.end, runStarts, runCursors, mayBeSqueezed(p));
      if (bl) flush(false); // previous line complete; this piece wrapped to a new line
    }
    if (i === pieces.length - 1) return;
    // The spaces before a tab take their room.
    for (const rf of spaceFrags(p, pseg, prep.trail ?? [], runStarts, curX)) {
      curFrags.push(rf);
      curX += rf.frag.width;
    }
  });

  flush(true);
  return out;
}

/** Justify a line: distribute `slack` px across every inter-word space (painted
 *  via ctx.wordSpacing, so the fragment stays ONE fillText) and every eaten
 *  inter-fragment gap. A squeezed line gives instead of getting. Mutates each fragment's x / width / wordSpacing in place;
 *  the caller applies any left-edge offset (indent / float box) separately. */
function justifyLine(frags: RawFrag[], slack: number, squeezed = false): void {
  if (slack <= 0 && !squeezed) return;
  const totalGaps = frags.reduce((s, rf) => s + rf.spaces + (rf.hadGap ? 1 : 0), 0);
  if (totalGaps <= 0) return;
  const extra = slack / totalGaps;
  let shift = 0;
  for (const rf of frags) {
    if (rf.hadGap) shift += extra;
    rf.frag.x += shift;
    if (rf.spaces > 0) {
      rf.frag.wordSpacingPx = extra;
      rf.frag.width += rf.spaces * extra;
      shift += rf.spaces * extra;
    }
  }
}

const graphemes = new Intl.Segmenter(undefined, { granularity: "grapheme" });

/** Split a fragment whose model range spans more than one embedding level into
 *  per-level sub-fragments (each becomes a single-direction fillText). Skips the
 *  collapsed-whitespace case (offsetMap present), tagging the whole fragment with
 *  its start level — mixed-script inside a single collapsed run is vanishingly
 *  rare. Returns sub-RawFrags in LOGICAL order; only the first keeps the gap. */
function splitFragByLevel(rf: RawFrag, levels: Int8Array): RawFrag[] {
  const { frag } = rf;
  const s = frag.startOffset;
  const e = frag.endOffset;
  const startLevel = levels[s] ?? 0;
  const hang = rf.spaces < countSpaces(frag.text) ? frag.text.length - frag.text.trimEnd().length : 0;
  if (hang) frag.hang = hang;
  // Keep collapsed-whitespace fragments and field results (PAGE/{page} tokens are
  // resolved as ONE fragment by a later post-pass — splitting "{page}" across the
  // brace/letter level boundary would stop the token from ever matching) atomic.
  if (frag.offsetMap || frag.style.fieldId !== undefined || frag.text.length !== e - s) {
    frag.level = startLevel;
    return [rf];
  }
  // Find level-change boundaries within [s, e).
  const bounds: number[] = [0];
  for (let i = s + 1; i < e; i++) if (levels[i] !== levels[i - 1]) bounds.push(i - s);
  if (bounds.length === 1) {
    frag.level = startLevel;
    return [rf];
  }
  bounds.push(e - s);
  const font = charStyleToFont(frag.style);
  // Letter spacing is counted per character, as pretext does; the measure alone omits it.
  const spacing = innerSpacingPx(frag.style);
  const natural = (text: string): number => measureTextWidth(text, font) + (spacing && spacing * [...graphemes.segment(text)].length);
  const shown = frag.text.length - hang;
  const fullW = natural(frag.text.slice(0, shown)) || frag.width;
  const out: RawFrag[] = [];
  let spaces = rf.spaces;
  for (let k = 0; k < bounds.length - 1; k++) {
    const a = bounds[k]!;
    const b = bounds[k + 1]!;
    const sub = frag.text.slice(a, b);
    // Proportional width keeps the sub-pieces summing to the fragment's measured width.
    // Guard fullW===0 (zero-width control/combining runs) so we never emit NaN.
    const w = fullW > 0 ? (natural(frag.text.slice(a, Math.min(b, shown))) / fullW) * frag.width : 0;
    const own = Math.min(spaces, countSpaces(sub));
    spaces -= own;
    out.push({
      hadGap: k === 0 ? rf.hadGap : false,
      gap: k === 0 ? rf.gap : 0,
      spaces: own,
      frag: {
        ...frag,
        text: sub,
        startOffset: s + a,
        endOffset: s + b,
        width: w,
        level: levels[s + a] ?? startLevel,
        ...(hang ? { hang: Math.max(0, b - Math.max(a, shown)) } : {}),
      },
    });
  }
  return out;
}

/** Reorder a line's fragments into VISUAL (left-to-right) order per UAX#9 L2 and
 *  rebuild their line-local x. Returns the reordered frags and the new line width.
 *  Pure-LTR lines never reach here (paragraphLevels returns null). The space before
 *  a fragment is ordered as a character of its own, with its own level: reordered,
 *  it needn't be to that fragment's left. */
function bidiReorderLine(frags: RawFrag[], levels: Int8Array): { frags: RawFrag[]; width: number } {
  const items: { level: number; rf?: RawFrag; gap: number }[] = [];
  for (const whole of frags) {
    for (const rf of splitFragByLevel(whole, levels)) {
      if (rf.gap > 0) items.push({ level: levels[rf.frag.startOffset - 1] ?? 0, gap: rf.gap });
      items.push({ level: rf.frag.level ?? 0, rf, gap: 0 });
    }
  }
  const visual: RawFrag[] = [];
  let x = 0;
  let gap = 0;
  for (const i of visualOrder(items.map((item) => item.level))) {
    const item = items[i]!;
    const rf = item.rf;
    if (!rf) {
      gap += item.gap;
      x += item.gap;
      continue;
    }
    // From here on the gap is the one to the fragment's left, as justifying needs it.
    rf.gap = gap;
    rf.hadGap = gap > 0;
    gap = 0;
    rf.frag.x = x;
    x += rf.frag.width;
    visual.push(rf);
  }
  return { frags: visual, width: x };
}

/** Mirror a tab-stopped line for an RTL base-direction paragraph. `layoutTabbedSegment`
 *  always lays tab stops out in LOGICAL-advance space (the cursor starts at the start
 *  edge and grows in reading order, stop positions measured from that edge). For an
 *  RTL paragraph the start edge is the RIGHT margin, so the line is reflected about the
 *  content box: a piece at logical distance `d` from the start edge ends up `d` from the
 *  right edge, and the tab cells fill right-to-left.
 *
 *  Reflecting fragments in their LOGICAL order also yields the correct VISUAL order for
 *  free (the first logical cell lands on the right), so no extra L2 reorder is needed.
 *  Embedding levels are assigned (from `levels`, splitting mixed-level fragments; else
 *  the RTL base) so the renderer anchors each fragment on the correct edge and caret /
 *  hit-testing take the bidi (non-monotonic-x) path. Leaders and tab arrows mirror too. */
function mirrorTabbedLineRtl(rl: RawLine, levels: Int8Array | null, contentWidth: number): void {
  const split: RawFrag[] = [];
  for (const rf of rl.frags) {
    if (levels) {
      // splitFragByLevel copies the parent x onto every sub-piece, so re-spread the
      // sub-pieces sequentially across the parent's box before the reflection below.
      let x = rf.frag.x;
      for (const sub of splitFragByLevel(rf, levels)) {
        sub.frag.x = x;
        x += sub.frag.width;
        split.push(sub);
      }
    } else {
      rf.frag.level = 1; // pure base-direction RTL line — every fragment is RTL
      split.push(rf);
    }
  }
  for (const rf of split) rf.frag.x = contentWidth - rf.frag.x - rf.frag.width;
  rl.frags = split;
  // The reflected fragments already span the content box anchored at the right edge,
  // so neutralize phase-2 alignment (slack === 0 → no further shift).
  rl.width = contentWidth;
  if (rl.leaders) rl.leaders = rl.leaders.map((l) => ({ ...l, x1: contentWidth - l.x2, x2: contentWidth - l.x1 }));
  if (rl.tabArrows) rl.tabArrows = rl.tabArrows.map((a) => ({ x1: contentWidth - a.x2, x2: contentWidth - a.x1 }));
}

const mayBeSqueezed = (p: Paragraph): boolean => activeSqueeze && p.style.align === "justify";

function paragraphLines(p: Paragraph, contentWidth: number, cache: PrepareCache, mark?: NoteMark, markAlone = false): LineBox[] {
  const segments = cache.get(p);
  const lines: LineBox[] = [];
  const levels = paragraphLevels(p);
  const dir = p.style.direction;

  // Phase 1: break lines per SEGMENT (segments = soft-break "\v" pieces).
  // Fragments are line-LOCAL; justification needs to know each segment's last
  // line (it stays ragged, like a paragraph's final line), so alignment is a
  // second pass.
  const raw: RawLine[] = [];

  let first = true; // first line of the PARAGRAPH (first-line indent)
  const firstIndent = p.style.indentFirstLinePx + (mark?.width ?? 0);
  const marker = mark ? { ...NO_EXTENT, above: textExtent(p.style, mark.style).above } : markerExtent(p);
  // Index of the last raw line each segment contributed — the segment boundary
  // where a formatting mark lands (¶ for the paragraph's end, ↵ for a soft break
  // between segments). Set after every segment so each one always has an entry.
  const segLastLine: number[] = [];
  if (mark && markAlone) {
    const indent = firstIndent;
    raw.push({ frags: [], width: 0, indent, lineMaxWidth: contentWidth - indent, ...lineBoxOf(p.style, highest(emptyExtent(p, segments[0]!.endStyle), marker)), lastOfSegment: true, emptyOffset: 0, numberOnly: true });
    first = false;
  }
  for (let si = 0; si < segments.length; si++) {
    const seg = segments[si]!;
    // Tab path: a segment with hard tabs lays out as one tab-stopped line (the
    // pretext collapse path would otherwise eat the tabs). Dormant unless run
    // text actually carries "\t".
    if (seg.runs.some((r) => r.text.includes("\t"))) {
      raw.push(...layoutTabbedSegment(p, seg.runs, seg.startOffset, contentWidth, first ? firstIndent : 0, first ? marker : NO_EXTENT));
      first = false;
      segLastLine[si] = raw.length - 1;
      continue;
    }

    const runStarts = segRunOffsets(seg.runs, seg.startOffset);
    const runCursors: number[] = seg.runs.map(() => 0);
    let cursor: RichInlineCursor | undefined = undefined;
    let produced = false;

    for (;;) {
      const indent = first && (!seg.apart || mark) ? firstIndent : 0;
      const lineMaxWidth = contentWidth - indent;
      const bl = breakNextLine(p, seg, lineMaxWidth, cursor, runStarts, runCursors, mayBeSqueezed(p));
      if (bl === null) break;
      raw.push({
        ...(bl.squeezed ? { squeezed: true } : {}),
        frags: bl.frags,
        width: bl.width,
        indent,
        lineMaxWidth,
        ...lineBoxOf(p.style, first ? highest(bl.extent, marker) : bl.extent),
        lastOfSegment: false,
        ...(seg.apart ? { centred: true } : {}),
      });
      cursor = bl.end;
      first = false;
      produced = true;
    }

    if (!produced) {
      // Empty segment ("\v" at paragraph end, or "\v\v"): a blank line the
      // caret can land on — its offset is the segment start.
      const extent = emptyExtent(p, seg.endStyle);
      raw.push({
        frags: [],
        width: 0,
        indent: first && mark ? mark.width : 0,
        lineMaxWidth: contentWidth - (first && mark ? mark.width : 0),
        ...lineBoxOf(p.style, first ? highest(extent, marker) : extent),
        lastOfSegment: true,
        emptyOffset: seg.startOffset,
      });
      first = false;
    } else {
      raw[raw.length - 1]!.lastOfSegment = true;
    }
    segLastLine[si] = raw.length - 1;
  }

  // Formatting marks: each segment boundary carries a pilcrow (the paragraph's
  // final segment) or a line-break arrow (a soft return separating segments).
  for (let si = 0; si < segLastLine.length; si++) {
    const idx = segLastLine[si];
    if (idx === undefined) continue;
    if (si === segments.length - 1) raw[idx]!.paragraphEnd = true;
    else raw[idx]!.lineBreak = true;
  }

  // Phase 2: bidi reorder (RTL/mixed only), alignment + justification, final boxes.
  const align = effectiveAlign(p.style.align, dir);
  const rtlBase = baseLevelFor(dir) === 1;
  let y = 0;
  const ended: EndedLine[] = [];
  for (const rl of raw) {
    // Tabbed lines bake absolute x at tab stops, so the generic edge-to-edge bidi
    // reorder (which discards those x positions) can't run on them. An RTL paragraph
    // instead REFLECTS the line about the content box: tab stops then measure from
    // the right (start) edge and cells fill right-to-left, the Word w:bidi behavior.
    if (rl.tabbed) {
      // Mirror any RTL tabbed line that carries geometry — text, leaders, or just a
      // tab-arrow overlay (a "\t"-only line has arrows but no fragments/leaders).
      const hasGeometry =
        rl.frags.length > 0 || (rl.leaders?.length ?? 0) > 0 || (rl.tabArrows?.length ?? 0) > 0;
      if (rtlBase && hasGeometry) mirrorTabbedLineRtl(rl, levels, contentWidth);
    } else if (levels !== null && rl.frags.length > 0) {
      const r = bidiReorderLine(rl.frags, levels);
      rl.frags = r.frags;
      rl.width = r.width;
    }
    const slack = rl.lineMaxWidth - rl.width;
    let startX = rl.indent;
    if (mark && rtlBase && lines.length === 0) startX -= mark.width; // the mark is on the right
    if (align === "center" || rl.centred) startX += slack / 2;
    else if (align === "right") startX += slack;
    // Justify works on the VISUAL fragment order (bidi reorder already ran), so it
    // distributes slack across the line's gaps edge-to-edge regardless of direction.
    else if (align === "justify" && (rl.squeezed || !rl.lastOfSegment)) justifyLine(rl.frags, slack, rl.squeezed);
    for (const rf of rl.frags) rf.frag.x += startX;
    // The room for the number is where the line begins.
    if (mark && lines.length === 0) for (const f of beforeNumber(p, rl.frags.map((rf) => rf.frag))) f.x += rtlBase ? mark.width : -mark.width;
    const box: LineBox = { y, height: rl.height, ascent: rl.ascent, fragments: rl.frags.map((rf) => rf.frag) };
    if (rl.leading !== undefined) box.leading = rl.leading;
    if (rl.emptyOffset !== undefined) box.emptyOffset = rl.emptyOffset;
    if (rl.numberOnly) box.numberOnly = true;
    if (rl.leaders && rl.leaders.length > 0) {
      box.leaders = rl.leaders.map((l) => ({ ...l, x1: l.x1 + startX, x2: l.x2 + startX }));
    }
    if (rl.tabArrows && rl.tabArrows.length > 0) {
      box.tabArrows = rl.tabArrows.map((a) => ({ x1: a.x1 + startX, x2: a.x2 + startX }));
    }
    if (rl.paragraphEnd) box.paragraphEnd = true;
    if (rl.lineBreak) box.lineBreak = true;
    lines.push(box);
    ended.push({ box, seg: segments[segLastLine.findIndex((last) => last >= ended.length)]!, left: rl.indent, right: rl.indent + rl.lineMaxWidth });
    y += rl.height;
  }
  setTrails(p, ended);

  return lines;
}

// ---------------------------------------------------------------------------
// Block flow + pagination (line-level page breaks: a paragraph may span pages).
// Word-default break rules: orphan control (≥2 lines stay at the bottom of the
// page where a paragraph starts, else the whole paragraph moves), widow control
// (≥2 lines reach the paragraph's final page), keep-with-next for headings.

const ORPHAN_MIN = 2; // min lines kept on the starting page when breaking
// A block over many pages whose later columns bring notes is laid out again for each such page, after some
// times for all of them at once, and after many no more.
const SINGLE_REDOS = 20;
const MOST_REDOS = 100;
const IDLE_PAGES = 100; // after so many pages without any content the layout stops adding more
const WIDOW_MIN = 2; // min lines carried onto the paragraph's last page

// ---------------------------------------------------------------------------
// Sections: a section-break paragraph TERMINATES a section (OOXML sectPr
// placement); blocks after the last break belong to `doc.section`. Absent
// patch fields inherit from doc.section ("link to previous").

const BAND_KEYS = ["header", "footer", "headerFirst", "headerEven", "footerFirst", "footerEven"] as const;

/** Between a picture and the text beside it, and the narrowest text there. */
const FLOAT_GUTTER = 10;
const BESIDE_MIN_PX = 40;
/** Word has text on both sides of a picture where each is wider than an inch. */
const BOTH_SIDES_PX = 96;
/** The least height for text between a header and a footer. */
const MIN_TEXT_HEIGHT_PX = 24;
/** How much of the page a header or footer takes at most when both leave less. Word shows no more
 *  of it either then, but lets the text run off the page. */
const BAND_SHARE = 0.4;

/** Where a picture or shape in front of or behind the text stands. `x` and `y`: its column and
 *  how far the text has come. */
function anchoredAt(a: Standing, s: SectionProps, page: Pick<Page, "heightPx" | "marginPx">, x: number, y: number): { x: number; y: number } {
  const { left, right } = s.marginPx;
  const { top, bottom } = page.marginPx;
  const across = new Map<string, [from: number, width: number]>([["page", [0, s.pageWidthPx]], ["leftMargin", [0, left]], ["rightMargin", [s.pageWidthPx - right, right]], ["column", [x, s.pageWidthPx - left - right]]]);
  const down = new Map<string, [from: number, height: number]>([["page", [0, page.heightPx]], ["topMargin", [0, top]], ["bottomMargin", [page.heightPx - bottom, bottom]], ["paragraph", [y, 0]], ["line", [y, 0]]]);
  const [fromX, width] = across.get(a.relFromH) ?? [left, s.pageWidthPx - left - right];
  const [fromY, height] = down.get(a.relFromV) ?? [top, page.heightPx - top - bottom];
  const free = a.aligned && { x: (width - a.aligned.width) * a.aligned.across, y: height > 0 ? (height - a.aligned.height) * a.aligned.down : 0 };
  return { x: fromX + a.offsetXPx + (free?.x ?? 0), y: fromY + a.offsetYPx + (free?.y ?? 0) };
}

/** How far a header or footer that doesn't say so is from the edge of the paper, as in Word. */
const BAND_DISTANCE_PX = 48;

/** Top Y of the header band. Word anchors the header's TOP edge at w:header from
 *  the page top (the band grows down). */
const headerBandTop = (s: SectionProps, _bandHeight: number): number => s.headerDistancePx ?? BAND_DISTANCE_PX;

const headerSheet = (s: SectionProps): Sheet => ({ s, top: s.headerDistancePx });

/** Top Y of the footer band. Word anchors the footer's BOTTOM edge at w:footer
 *  from the page bottom (the band grows up), so a tall footer sits higher than a
 *  bottom-flush one. */
const footerBandTop = (s: SectionProps, bandHeight: number): number => s.pageHeightPx - (s.footerDistancePx ?? BAND_DISTANCE_PX) - bandHeight;

/** The page number of each entry of a table of contents: its width, and the room that the entry's last line leaves for it. */
interface TocNumbers {
  of: Map<string, { width: number; room: number }>;
  /** The last layout took one for wider or narrower, and gave it a line of its own in vain, or none. */
  moved: boolean;
}

function layoutDocument(
  doc: Document,
  getLines: GetLines,
  getPrepared: (p: Paragraph) => PreparedSegment[],
  rawBand: "header" | "footer" | null,
  measureTableCached: (
    t: TableBlock,
    width: number,
    getLinesF: GetLines,
    listCtx: CellListCtx,
  ) => ReturnType<typeof measureTable> = measureTable,
  layoutBandCached: (
    blocks: Block[],
    width: number,
    originX: number,
    page: PageNumber,
    pageCount: number,
    bandCache: PrepareCache,
    rawMode: boolean,
    sectionPages: number,
    fields: Document["fields"],
    sheet?: Sheet,
  ) => BandLayout = layoutBand,
  paged?: PagedBands,
  arranged?: ReturnType<Arrange>,
  tocNumbers: TocNumbers = { of: new Map(), moved: false },
  /** There is more of the document than this. */
  partial = false,
): LayoutTree {
  // Tall bands PUSH the content box (Word): a header taller than its margin
  // moves contentTop down; a tall footer raises contentBottom. Heights are
  // estimated per section by pre-laying each band variant once with
  // representative page numbers (the real per-page band layout happens after
  // the walk — actual heights can only be ≤ the estimate's digit width).
  // `bandLimit` is there if they would leave no room for the text: no more of each is shown then.
  // The text of a page begins below that page's own header, as in Word: `shown` is what the page
  // has of the first-page, even-page and ordinary ones. Without it: the room there is on every page.
  type Shown = readonly (typeof BAND_KEYS)[number][];
  const bandBoxCache = new Map<SectionProps, Map<string, { top: number; bottom: number; bandLimit?: number }>>();
  let bandProbeCache: PrepareCache | null = null;
  const contentBoxOf = (s: SectionProps, shown: Shown = BAND_KEYS): { top: number; bottom: number; bandLimit?: number } => {
    const boxes = bandBoxCache.get(s) ?? new Map<string, { top: number; bottom: number; bandLimit?: number }>();
    bandBoxCache.set(s, boxes);
    const hit = boxes.get(shown.join());
    if (hit) return hit;
    let top = s.marginPx.top;
    let bottom = s.pageHeightPx - s.marginPx.bottom;
    let bandLimit: number | undefined;
    const all = (bands: (Block[] | undefined)[]): Block[][] => bands.flatMap((b) => (!b ? [] : paged ? paged.tallest(b, sections, s) : [b]));
    const headers = all(shown.filter((k) => k.startsWith("header")).map((k) => s[k]));
    const footers = all(shown.filter((k) => k.startsWith("footer")).map((k) => s[k]));
    if (headers.length > 0 || footers.length > 0) {
      bandProbeCache ??= new PrepareCache();
      const cw = s.pageWidthPx - s.marginPx.left - s.marginPx.right;
      const cx = s.marginPx.left;
      const heightOf = (blocks: Block[], sheet: Sheet): number =>
        layoutBandCached(blocks, cw, cx, PROBE_PAGE, 999, bandProbeCache!, false, 999, undefined, sheet).height;
      const headerH = headers.reduce((m, b) => Math.max(m, heightOf(b, headerSheet(s))), 0);
      const footerH = footers.reduce((m, b) => Math.max(m, heightOf(b, { s })), 0);
      const reserve = (header: number, footer: number): void => {
        top = Math.max(s.marginPx.top, header > 0 ? headerBandTop(s, header) + header : 0);
        bottom = Math.min(s.pageHeightPx - s.marginPx.bottom, footer > 0 ? footerBandTop(s, footer) : Infinity);
      };
      reserve(headerH, footerH);
      if (bottom - top < MIN_TEXT_HEIGHT_PX) {
        const share = s.pageHeightPx * BAND_SHARE;
        const between = footerBandTop(s, share) + share - headerBandTop(s, share);
        bandLimit = Math.max(0, Math.min(share, (between - MIN_TEXT_HEIGHT_PX) / 2));
        reserve(Math.min(headerH, bandLimit), Math.min(footerH, bandLimit));
      }
      bottom = Math.max(bottom, top + MIN_TEXT_HEIGHT_PX); // the margins alone can leave no room either
    }
    const box = { top, bottom, ...(bandLimit !== undefined ? { bandLimit } : {}) };
    boxes.set(shown.join(), box);
    return box;
  };

  // Page geometry is PER SECTION — mutable, swapped as the walk crosses
  // section boundaries. (Single-section documents never reassign.)
  const sections = resolveSections(doc);
  let sec: SectionProps = sections[0]!.props;
  let contentX = 0;
  let contentTop = 0;
  let contentBottom = 0;
  let contentWidth = 0;
  // Newspaper columns: flow fills column boxes left-to-right before paging.
  // colBoxes holds each column's x + width; colWidth is the width of the column being
  // filled. With columns of different widths (`unequal`) a paragraph or table that goes
  // on in the next one is broken again to fit it. colSeparatorsX are the gap midpoints
  // when a separator line is requested. fullHeight is what an empty page of the
  // section offers.
  let unequal = false;
  let fullHeight = 0;
  let colCount = 1;
  let colWidth = 0;
  let colBoxes: { x: number; width: number }[] = [];
  let colSeparatorsX: number[] = [];
  const applySection = (props: SectionProps): void => {
    sec = props;
    const box = contentBoxOf(sec);
    contentX = sec.marginPx.left;
    contentTop = box.top;
    contentBottom = box.bottom;
    contentWidth = sec.pageWidthPx - sec.marginPx.left - sec.marginPx.right;
    fullHeight = contentBottom - contentTop;
    unequal = false;
    colCount = Math.max(1, sec.columns?.count ?? 1);
    const gap = sec.columns?.gapPx ?? 24;
    const cols = sec.columns?.cols;
    if (colCount > 1 && cols && cols.length === colCount) {
      // Explicit per-column widths + per-column trailing gap (Word honors literally).
      let x = contentX;
      colBoxes = cols.map((c, i) => {
        const b = { x, width: c.widthPx };
        x += c.widthPx + (i < colCount - 1 ? c.spaceAfterPx : 0);
        return b;
      });
      colWidth = cols[0]!.widthPx;
      unequal = cols.some((c) => Math.abs(c.widthPx - colWidth) > 0.5);
    } else if (colCount > 1) {
      colWidth = (contentWidth - (colCount - 1) * gap) / colCount;
      colBoxes = Array.from({ length: colCount }, (_, i) => ({
        x: contentX + i * (colWidth + gap),
        width: colWidth,
      }));
    } else {
      colWidth = contentWidth;
      colBoxes = [{ x: contentX, width: contentWidth }];
    }
    colSeparatorsX = sec.columns?.sep
      ? colBoxes.slice(0, -1).map((b, i) => (b.x + b.width + colBoxes[i + 1]!.x) / 2)
      : [];
  };
  applySection(sec);

  // List support: per-paragraph effective indent (style + level) and the
  // NUMBERING PASS — counters per (listId, level) in document order, emitting
  // paint-only markers. Counter state is pure string arithmetic; line caches
  // are untouched (markers can't change line breaking).
  const lists = doc.lists ?? {};
  const listLevelOf = (p: Paragraph): ListLevel | null => listLevelIn(lists, p.style);
  // Indents are mirrored for RTL paragraphs: the "start" indent (left + list) moves
  // to the RIGHT edge — which also opens the right-side gutter the list marker hangs
  // in — and the "end" indent (right) moves to the left. LTR is unchanged.
  const startIndentOf = (p: Paragraph): number => p.style.indentLeftPx + (listLevelOf(p)?.indentLeftPx ?? 0);
  const indentOf = (p: Paragraph): number =>
    p.style.direction === "rtl" ? (p.style.indentRightPx ?? 0) : startIndentOf(p);
  const rightIndentOf = (p: Paragraph): number =>
    p.style.direction === "rtl" ? startIndentOf(p) : (p.style.indentRightPx ?? 0);
  // The list-level indent alone (table cells add it ON TOP of the paragraph's
  // own indent, which their placement already applies).
  const listIndentOf = (p: Paragraph): number => listLevelOf(p)?.indentLeftPx ?? 0;

  const counters = new Map<string, number[]>();
  // Marker x is resolved at PLACEMENT time (placed.x - hangingPx) — with
  // columns, the numbering pass can't know which column the paragraph lands in.
  const markers = new Map<string, Marker>();
  const countersBefore = new Map<string, number[]>();
  const numberParagraph = (p: Paragraph): void => {
    const before = arranged && !arranged.isNew(p.id) ? countListItem(countersBefore, lists, p.style.list) : undefined;
    const item = arranged?.isGone(p.id) ? before : countListItem(counters, lists, p.style.list);
    if (!item) return;
    const lvl = levelFor(p, item.own);
    const text = markerText(item.def, item.level, item.numbers);
    if (text.length === 0) return;
    const style = markerStyleOf(p, lvl);
    if (!style) return;
    const suffix = numberSuffix(lvl);
    const taken = measureTextWidth(suffix === "space" ? `${text} ` : text, charStyleToFont(style));
    // With a tab, a number has a place of its own before the text, if it fits there. Else, and where the text is centred or
    // on the right, both are in one line.
    const { direction, align } = p.style;
    if (suffix === "tab" && (direction === "rtl" || (taken <= lvl.hangingPx * (lvl.carried ? 1 : OVERHANG) && align !== "center" && align !== "right"))) {
      markers.set(p.id, { text, style, hangingPx: lvl.hangingPx });
      return;
    }
    const space = measureTextWidth(" ", charStyleToFont(style));
    const width = suffix === "tab" ? tabbedFrom(p, lvl, taken, space) : taken;
    markers.set(p.id, { text, style, hangingPx: width, inLine: true });
    activeInLine.set(p.id, { text, style, width: width - lvl.hangingPx, closer: Math.max(0, width - taken - space) });
  };

  // Numbering runs over the whole body in reading order BEFORE measurement —
  // recursing into table cells so a list continues straight through them (Word
  // counts 1,2,3 down a column of cells, not restarting per cell). Markers are
  // then read at placement time for both body and cell paragraphs.
  const numberBlocks = (blocks: Block[]): void => {
    for (const b of blocks) {
      if (b.kind === "paragraph") numberParagraph(b);
      else if (b.kind === "table") for (const row of b.rows) for (const cell of row.cells) numberBlocks(cell.blocks);
    }
  };
  numberBlocks(doc.blocks);
  const cellListCtx: CellListCtx = { indentOf: listIndentOf, markers };

  // Measure every block first (prepare/line caches make re-runs cheap); break
  // rules need full sizes before placement decisions.
  type Measured =
    | { kind: "para"; block: Paragraph; lines: LineBox[] }
    | { kind: "image"; block: ImageBlock; line: ObjectLine }
    | { kind: "shape"; block: ShapeBlock; line: ObjectLine }
    | { kind: "equation"; block: EquationBlock; box: MathBox; line: ObjectLine }
    | { kind: "custom"; block: CustomBlock; line: ObjectLine }
    | { kind: "table"; block: TableBlock; rows: MeasuredRow[]; colWidths: number[]; height: number; tableWidth: number; xOffset: number };

  /** The width a paragraph's lines have in the current column. */
  const textWidthOf = (p: Paragraph): number =>
    colWidth - indentOf(p) - rightIndentOf(p);
  /** Its lines there. As in Word an entry of a table of contents is as wide as other text, and
   *  its page number stands in a line of its own where the last one has no room for it. */
  const linesOf = (p: Paragraph): LineBox[] => {
    const width = textWidthOf(p);
    const lines = getLines(p, width);
    const last = lines.at(-1);
    if (!p.style.tocEntry || !last?.fragments.length) return lines;
    const style = p.runs[0]!.style;
    const number = { width: tocNumbers.of.get(p.id)?.width ?? measureTextWidth("00", charStyleToFont(style)), room: width - Math.max(...last.fragments.map((f) => f.x + f.width)) };
    tocNumbers.of.set(p.id, number);
    if (number.width <= number.room) return lines;
    const { paragraphEnd, trail, ...rest } = last;
    const end = Math.max(...last.fragments.map((f) => f.endOffset));
    return [...lines.slice(0, -1), { ...rest, ...(trail ? { trail } : {}) }, { y: last.y + last.height, height: last.height, ascent: last.ascent, fragments: [], emptyOffset: end, numberOnly: true, ...(last.leading === undefined ? {} : { leading: last.leading }), ...(paragraphEnd ? { paragraphEnd } : {}) }];
  };

  // Measured at each block's OWN section width (the section pointer advances
  // through the same block order the walk uses).
  const measured: Measured[] = [];
  // Doc-block index for each measured entry. Hidden-layout-skip paragraphs are
  // dropped below, so measured[] is SHORTER than doc.blocks — its indices no
  // longer align with the doc-index-based section boundaries (sections[].endBlock).
  // The placement walk reads this to advance sections at the right block.
  const measuredDoc: number[] = [];
  let secIdx = 0;
  for (let bi = 0; bi < doc.blocks.length; bi++) {
    while (bi > sections[secIdx]!.endBlock) applySection(sections[++secIdx]!.props);
    const block = doc.blocks[bi]!;
    const beforeLen = measured.length;
    if (block.kind === "paragraph") {
      if (isHiddenLayoutSkip(block)) continue; // fully-hidden anchor: contributes no layout
      // Indented paragraphs (quotes, list levels) measure at the narrowed width;
      // colWidth IS contentWidth in single-column sections.
      measured.push({ kind: "para", block, lines: linesOf(block) });
    } else if (block.kind === "image") {
      // Anchored (out-of-flow) images contribute no flow height.
      measured.push({ kind: "image", block, line: objectLine(block, block.anchor ? 0 : block.heightPx) });
    } else if (block.kind === "shape") {
      // Anchored (out-of-flow) shapes contribute no flow height; in-flow shapes
      // occupy their box height (issue #217).
      measured.push({ kind: "shape", block, line: objectLine(block, block.anchor ? 0 : block.heightPx) });
    } else if (block.kind === "equation") {
      const box = eqBox(block, colWidth);
      measured.push({ kind: "equation", block, box, line: objectLine(block, box.ascent, box.descent) });
    } else if (block.kind === "custom") {
      measured.push({ kind: "custom", block, line: objectLine(block, measureCustom(block, colWidth)) });
    } else {
      const t = measureTableCached(block, colWidth, getLines, cellListCtx);
      measured.push({ kind: "table", block, ...t });
    }
    if (measured.length > beforeLen) measuredDoc.push(bi);
  }
  secIdx = 0;
  applySection(sections[0]!.props);

  // Which section governs each page — bands and paint read per-page geometry.
  const pageSections: SectionProps[] = [];
  // The sections on each page, top to bottom, with the block each one starts at.
  interface Region { sec: SectionProps; index: number; top: number; from: number; boxes: { x: number; width: number }[]; rules: number[] }
  const pageRegions: Region[][] = [];
  const regionAt = (top: number, from: number): Region => ({ sec, index: secIdx, top, from, boxes: colBoxes, rules: colSeparatorsX });
  // Sections that began below another one, so that the next page isn't their first.
  const startedMidPage = new Set<SectionProps>();
  let noteWidth = 0; // notes are as wide as the page's text, whichever section they come from
  /** The number of a page that begins in the active section. A section counts from its "start
   *  at"; when it begins below another one, that page keeps its number but counts as the first. */
  const numberOf = (index: number): number => {
    const above = index > 0 ? pageRegions[index - 1]! : [];
    if (above.at(-1)?.sec !== sec && sec.pageNumberStart !== undefined) return sec.pageNumberStart;
    const restarted = above.slice(1).filter((r) => r.sec.pageNumberStart !== undefined).at(-1);
    return 1 + (restarted?.sec.pageNumberStart ?? pages[index - 1]?.number ?? 0);
  };
  const pages: Page[] = [];
  /** How many there are, for "of N". */
  const total = (): number => (partial ? UNKNOWN : pages.length);
  /** Is it the first page of the section it has, which can have a header of its own? */
  const isFirstOf = (s: SectionProps, index: number): boolean => (index === 0 || pageSections[index - 1] !== s) && !startedMidPage.has(s);
  const shownOn = (s: SectionProps, index: number, number: number): Shown =>
    (["header", "footer"] as const).flatMap((kind) => pickBand(s, kind, isFirstOf(s, index), number % 2 === 0)?.source ?? []);
  /** Between what header and footer the text of a page of this section is. */
  const openPage = (index: number, number = numberOf(index)): void => {
    const box = contentBoxOf(sec, shownOn(sec, index, number));
    contentTop = box.top;
    contentBottom = box.bottom;
  };
  const mkPage = (): Page => {
    openPage(pageSections.length);
    pageSections.push(sec);
    pageRegions.push([regionAt(contentTop, 0)]);
    noteWidth = contentWidth;
    const p: Page = {
      index: pageSections.length - 1,
      number: numberOf(pageSections.length - 1),
      label: "",
      blocks: [],
      widthPx: sec.pageWidthPx,
      heightPx: sec.pageHeightPx,
      marginPx: sec.marginPx,
      contentTopPx: contentTop,
      contentBottomPx: contentBottom,
    };
    if (sec.pageColorHex !== undefined) p.pageColorHex = sec.pageColorHex;
    if (sec.pageBorders !== undefined) p.pageBorders = sec.pageBorders;
    return p;
  };

  const pickBand = (
    ps: SectionProps,
    kind: "header" | "footer",
    firstOfSection: boolean,
    even: boolean,
  ): { blocks: Block[]; source: (typeof BAND_KEYS)[number] } | null => {
    const first = kind === "header" ? ps.headerFirst : ps.footerFirst;
    const evenB = kind === "header" ? ps.headerEven : ps.footerEven;
    if (firstOfSection && first) return { blocks: first, source: kind === "header" ? "headerFirst" : "footerFirst" };
    if (even && evenB) return { blocks: evenB, source: kind === "header" ? "headerEven" : "footerEven" };
    const base = ps[kind];
    return base ? { blocks: base, source: kind } : null;
  };

  let page = mkPage();
  pages.push(page);
  let y = contentTop;

  // TOC entries: last placed chunk per entry block — the page-number
  // decoration is attached there in a post-pass once page numbers exist.
  const tocPlacements = new Map<string, { chunk: PlacedBlock; rightEdge: number; para: Paragraph }>();

  // ---- footnotes ----------------------------------------------------------
  // A note reserves space at the bottom of the page its REFERENCE lands on:
  // `reserved` shrinks the effective bottom for everything placed after, and
  // the chunk carrying the ref is shrunk until chunk + notes co-fit. As in Word
  // the last note may go on at the bottom of the next page, if it begins here.
  // The separator stands in a line of its own, in the default style and single-spaced.
  const separator = ((): { height: number; rule: number } => {
    const own = doc.stylesheet ? resolveStyle(doc.stylesheet, doc.stylesheet.defaultStyleId).char : {};
    const style: CharStyle = { ...DEFAULT_CHAR_STYLE, ...own };
    const { above, below } = textExtent({ ...DEFAULT_PARA_STYLE, lineHeight: 1 }, style);
    return { height: above + below, rule: above - 0.22 * style.fontSizePx };
  })();
  const noteWidthOf = (p: Paragraph, width = noteWidth): number => Math.max(40, width - indentOf(p) - rightIndentOf(p));
  const fns = doc.footnotes ?? {};
  const hasNotes = Object.keys(fns).length > 0;
  let reserved = 0;
  // What a page is known to need for notes before its columns are filled (see `overrun`).
  const reservedAhead = new Map<number, number>();
  let ahead = 0;
  // The bottom that columns of equal height must keep to (see `balance`).
  let limitY = Infinity;
  // The brake. If page after page is added and nothing gets on them, all that is left is placed where it
  // is: whatever the measures in a document are, laying it out comes to an end.
  let idle = 0;
  let stopped = false;
  /** Whether there is anything in it but the header of a table again, or the height of a row. */
  const holds = (b: PlacedBlock): boolean =>
    b.table ? !b.table.repeated && b.table.rows.some((r) => r.cells.some((c) => c.blocks.some(holds))) : true;
  /** The lowest y for text once `more` px of notes are added. */
  const bottomWith = (more: number): number => stopped ? Infinity : Math.min(contentBottom + ROUNDING - Math.max(reserved + more, ahead), limitY);
  const bottomY = (): number => bottomWith(0);
  /** What must fit of a line, and of the space after it. In Word both may only reach past the end
   *  of a page that has no notes. */
  const neededOf = (line: { height: number; leading?: number }, under = 0): number =>
    pageNotes[page.index]!.length > 0 ? line.height + under : neededHeight(line);
  const placedNotes = new Set<string>();
  /** Lines of a note, counted through its paragraphs, broken at the page width where it began. */
  interface NotePart {
    id: string;
    text: string;
    width: number;
    from: number;
    to: number;
  }
  const pageNotes: NotePart[][] = [[]];
  let carried: NotePart[] = []; // what goes on at the bottom of the next page
  const pageReserved: number[] = [0];
  interface NoteMeasure {
    paras: { p: Paragraph; lines: LineBox[] }[];
    mark: NoteMark;
    /** The one that the number is in. */
    numbered: Paragraph;
  }
  const noteMeasure = (id: string, numText: string, width = noteWidth): NoteMeasure | null => {
    const paras = fns[id];
    if (!paras || paras.length === 0) return null;
    const numbered = numberedParagraph(paras);
    const mark = getLines.noteMark(numText, paras[numbered]!, id);
    spaceParagraphs(paras);
    const out = paras.map((p, i) => {
      const lines = getLines(p, noteWidthOf(p, width), i === numbered ? mark : undefined);
      return { p, lines };
    });
    return { paras: out, mark, numbered: paras[numbered]! };
  };
  /** Its lines from `from` up to `to`, by paragraph. */
  const linesOfPart = (m: NoteMeasure, from: number, to: number): { p: Paragraph; lines: LineBox[]; first: number; over: number; under: number }[] => {
    let end = 0;
    return m.paras.flatMap(({ p, lines }) => {
      const start = end;
      end += lines.length;
      const [a, b] = [Math.max(from, start), Math.min(to, end)];
      return a < b ? [{ p, lines: lines.slice(a - start, b - start), first: a - start, over: a === start ? spaceOf(p).over : 0, under: b === end ? spaceOf(p).under : 0 }] : [];
    });
  };
  const partHeight = (m: NoteMeasure, from: number, to: number): number => {
    const parts = linesOfPart(m, from, to);
    const goesOn = to < m.paras.reduce((n, p) => n + p.lines.length, 0);
    // The space under the last line on a page may be cut, see `endOfPart`.
    return parts.reduce((h, x) => h + x.over + totalHeight(x.lines) + x.under, 0) - (goesOn ? (parts.at(-1)?.lines.at(-1)?.leading ?? 0) : 0);
  };
  /** Up to which line a note goes that begins with `from` and has `room`. */
  const endOfPart = (m: NoteMeasure, from: number, room: number): number => {
    let end = 0;
    let left = room;
    for (const { p, lines } of m.paras) {
      const start = end;
      end += lines.length;
      if (end <= from) continue;
      const first = Math.max(0, from - start);
      if (first === 0) left -= spaceOf(p).over;
      const take = linesWithin(p, lines, first, left);
      if (first + take < lines.length) return start + first + take;
      left -= totalHeight(lines.slice(first)) + spaceOf(p).under;
    }
    return end;
  };
  /** Begin a page with the rest of the notes of the one before. */
  const carryNotes = (): void => {
    const parts = carried;
    carried = [];
    let room = contentBottom - contentTop - separator.height;
    for (const part of parts) {
      const m = noteMeasure(part.id, part.text, part.width);
      if (!m) continue;
      const to = carried.length > 0 ? part.from : Math.max(endOfPart(m, part.from, room), pageNotes[page.index]!.length === 0 ? part.from + 1 : 0);
      if (to < part.to) carried.push({ ...part, from: Math.max(part.from, to) });
      if (to <= part.from) continue;
      const height = partHeight(m, part.from, to);
      commitNotes({ parts: [{ ...part, to }], rest: [], H: height + (reserved === 0 ? separator.height : 0) });
      room -= height;
    }
  };
  /** Add a fragment's note to `out`, unless it is placed already: [refId, markerText] */
  const addRef = (out: [string, string][], f: InlineFragment): void => {
    const id = f.style.footnoteRef;
    if (id && fns[id] && !placedNotes.has(id) && !out.some(([o]) => o === id)) out.push([id, f.style.noteMark ? "" : f.text]);
  };
  /** New (unplaced) refs inside lines[i..i+take): [refId, markerText][] */
  const refsInLines = (lines: LineBox[], i: number, take: number): [string, string][] => {
    const out: [string, string][] = [];
    for (let k = i; k < i + take; k++) for (const f of lines[k]!.fragments) addRef(out, f);
    return out;
  };

  // Column cursor: blocks place at colX(); flow-driven breaks advance the
  // column first, then the page. "Empty page" guards become "empty COLUMN"
  // guards (forced progress, atomic placement) — tracked by where the current
  // column started in page.blocks.
  let colIdx = 0;
  let colStartCount = 0;
  let regionTop = contentTop; // where the section's columns begin on this page
  const colX = (): number => colBoxes[colIdx]?.x ?? contentX;
  /** Whether going on to the next column or page can help: not from an empty column of
   *  full height, but always from one that is cut short. */
  const colHasContent = (): boolean => page.blocks.length > colStartCount || pageNotes[page.index]!.length > 0 || regionTop > contentTop || limitY < Infinity;
  const setColumn = (i: number): void => {
    colIdx = i;
    colStartCount = page.blocks.length;
    if (unequal) colWidth = colBoxes[i]!.width;
  };

  /** Explicit page break / section start: always a fresh page, column 1. */
  const hardPage = (): void => {
    if (tracked && !limit && (!redo || again > SINGLE_REDOS) && overrun()) redo = true;
    idle = pageNotes[page.index]!.length > 0 || page.blocks.some(holds) ? 0 : idle + 1;
    if (idle >= IDLE_PAGES) stopped = true;
    const regions = pageRegions[page.index]!;
    if (regions.length > 1 && regions[regions.length - 1]!.from === page.blocks.length) {
      regions.pop(); // no room was left for it: the section begins on the new page
      startedMidPage.delete(sec);
    }
    page = mkPage();
    pages.push(page);
    setColumn(0);
    pageNotes.push([]);
    pageReserved.push(0);
    reserved = 0; // footnote reservations are per PAGE (columns share the area)
    ahead = reservedAhead.get(page.index) ?? 0;
    if (carried.length > 0) carryNotes();
    if (carried.length > 0) return hardPage(); // they fill this page
    y = regionTop = contentTop; // note: space-before is suppressed at the top of a page (Word behavior)
    limitY = limit?.page === page.index ? regionTop + limit.height : Infinity;
    columnsEnd = textEnd = 0;
    floats = headerFloats(); // floats never cross pages (or columns)
  };

  /** Flow advance: next column, or next page when columns are exhausted. What an empty
   *  column is too short for won't fit the next one either. */
  const newPage = (): void => {
    if (colIdx + 1 < colCount && page.blocks.length > colStartCount) {
      if (tracked) columnsEnd = Math.max(columnsEnd, lowestOf(page.blocks, colStartCount));
      setColumn(colIdx + 1);
      // Where the columns begin at the top of the page, space there is left out, as in Word.
      y = regionTop + (regionTop > contentTop ? toCome : 0);
      floats = headerFloats();
    } else {
      hardPage();
    }
    if (leastBelow !== undefined) goBelowFloats(leastBelow);
  };

  /** Re-stamp the current (empty) page with the active section's geometry instead
   *  of leaving a blank page when a section starts at a fresh page boundary. */
  const restampEmptyPage = (): void => {
    openPage(page.index);
    page.number = numberOf(page.index);
    page.widthPx = sec.pageWidthPx;
    page.heightPx = sec.pageHeightPx;
    page.marginPx = sec.marginPx;
    page.contentTopPx = contentTop;
    page.contentBottomPx = contentBottom;
    if (sec.pageColorHex !== undefined) page.pageColorHex = sec.pageColorHex;
    else delete page.pageColorHex;
    if (sec.pageBorders !== undefined) page.pageBorders = sec.pageBorders;
    else delete page.pageBorders;
    pageSections[page.index] = sec;
    pageRegions[page.index] = [regionAt(contentTop, 0)];
    noteWidth = contentWidth;
    setColumn(0);
    y = regionTop = contentTop;
    floats = headerFloats();
  };

  /** Section boundary: start the next section's first page. An EMPTY current
   *  page is re-stamped with the new geometry instead of leaving a blank page.
   *  For an evenPage/oddPage break the section's first content page must land on
   *  an even/odd page number: a blank filler page is inserted when the running
   *  number is the other kind, but one that the section starts at goes up by one
   *  (Word's behavior). */
  const startSectionPage = (breakType: SectionBreakType): void => {
    if (page.blocks.length === 0) restampEmptyPage();
    else hardPage();
    if (breakType === "evenPage" || breakType === "oddPage") {
      const wantEven = breakType === "evenPage";
      if ((page.number % 2 === 0) !== wantEven) {
        // Current page is the wrong parity: leave it blank (the filler) and push a
        // fresh page (hardPage stamps it from the active section) for the content.
        if (sec.pageNumberStart === undefined) hardPage();
        else {
          page.number++;
          openPage(page.index, page.number);
          page.contentTopPx = contentTop;
          page.contentBottomPx = contentBottom;
          pageRegions[page.index] = [regionAt(contentTop, 0)];
          setColumn(0);
          y = regionTop = contentTop;
          floats = headerFloats();
        }
      }
    }
  };

  // ---- columns that end together -------------------------------------------
  // A section with columns is sometimes laid out more than once: its last page when the
  // next section follows on the same page (Word makes its columns equally tall), and a
  // page where a later column brought a footnote that the first column left no room for.
  // Both go back to a `Mark` from before the page and place the blocks again.
  interface Mark {
    bi: number; pages: number; blocks: number; y: number; colIdx: number; colStart: number; floats: Float[];
    reserved: number; notes: number; placed: number; contentTop: number; contentBottom: number; regionTop: number; columnsEnd: number; textEnd: number; flowsUntil: number; regions: Region[]; carried: NotePart[];
  }
  let tracked = false; // the section may need it
  let pageMark: Mark | null = null; // before the block that started the current page
  let limit: { page: number; height: number } | null = null;
  let redo = false;
  let again = 0; // how often it went back to `pageMark`
  let columnsEnd = 0; // the lowest text of the columns already filled on this page
  let textEnd = 0; // the lowest y a block ended at, its space after included
  let flowsUntil = 0; // the end of a keep-chain that is longer than a page: as in Word, it isn't kept together

  const markAt = (bi: number): Mark => ({
    bi, pages: pages.length, blocks: page.blocks.length, y, colIdx, colStart: colStartCount, floats: floats.slice(),
    reserved, notes: pageNotes[page.index]!.length, placed: placedNotes.size, contentTop, contentBottom, regionTop, columnsEnd, textEnd, flowsUntil, regions: pageRegions[page.index]!.slice(), carried,
  });
  const backTo = (m: Mark): void => {
    for (const list of [pages, pageSections, pageRegions, pageNotes, pageReserved]) list.length = m.pages;
    page = pages[m.pages - 1]!;
    page.blocks.length = m.blocks;
    pageNotes[page.index]!.length = m.notes;
    pageRegions[page.index] = m.regions.slice();
    if (m.regions.length > 1) startedMidPage.add(m.regions[m.regions.length - 1]!.sec);
    ({ contentTop, contentBottom, regionTop, columnsEnd, textEnd, flowsUntil, y, reserved, carried } = m);
    pageReserved[page.index] = reserved;
    [...placedNotes].slice(m.placed).forEach((id) => placedNotes.delete(id));
    setColumn(m.colIdx);
    colStartCount = m.colStart;
    floats = m.floats.slice();
    ahead = reservedAhead.get(page.index) ?? 0;
    limitY = limit?.page === page.index ? regionTop + limit.height : Infinity;
    noteWidth = pageSections[page.index]!.pageWidthPx - page.marginPx.left - page.marginPx.right;
    redo = false;
  };

  /** Whether text in a column filled earlier stands where the page's notes have to go.
   *  Remembers the room they need, so that the next attempt leaves it free. */
  const overrun = (): boolean => {
    if (again > MOST_REDOS || columnsEnd <= contentBottom - reserved + 0.5 || reserved <= ahead) return false;
    reservedAhead.set(page.index, reserved);
    return true;
  };

  const placeTracked = (bi: number): void => {
    placeEntry(bi);
    textEnd = Math.max(textEnd, y);
  };

  /** Lay the section's last page out again with the lowest columns that hold its text. */
  const balance = (end: number): void => {
    const from = pageMark!;
    const last = page.index;
    const full = Math.ceil(contentBottom - regionTop);
    const fits = (height: number): boolean => {
      // At full height nothing is cut short: that is the layout there was, which fits.
      limit = { page: last, height: height < full ? height : Infinity };
      backTo(from);
      for (let bi = from.bi; bi < end; bi++) {
        placeTracked(bi);
        if (page.index > last) return false;
      }
      return true;
    };
    let low = 0;
    let high = full;
    while (high - low > 1) {
      const middle = Math.floor((low + high) / 2);
      if (fits(middle)) high = middle;
      else low = middle;
    }
    fits(high);
    limit = null;
    limitY = Infinity;
  };

  const goesOnBelow = (i: number): boolean => continuesPage(sections, i + 1);
  const trackSection = (bi: number): void => {
    tracked = colCount > 1 && (hasNotes || goesOnBelow(secIdx));
    columnsEnd = textEnd = 0;
    [pageMark, again] = [tracked ? markAt(bi) : null, 0];
  };

  /** Start the next section below what is on the page, or on a new page. */
  const startSection = (breakType: SectionBreakType): void => {
    if (breakType !== "continuous" || page.blocks.length === 0 || !sameSheet(pageSections[page.index]!, sec)) {
      startSectionPage(breakType === "continuous" ? "nextPage" : breakType);
      return;
    }
    contentTop = page.contentTopPx;
    contentBottom = page.contentBottomPx;
    y = Math.max(y, lowestOf(page.blocks, pageRegions[page.index]!.at(-1)!.from));
    pageRegions[page.index]!.push(regionAt(y, page.blocks.length));
    startedMidPage.add(sec);
    setColumn(0);
    regionTop = y;
    floats = [];
  };

  /** Absolute x of a list marker. LTR: it hangs `hangingPx` left of the text
   *  start (placedX). RTL: the indent gutter is on the RIGHT, so the marker hangs
   *  just past the line's (right-aligned) right edge, pushed to the far side of the
   *  gutter to mirror the LTR gap. */
  const markerX = (block: Paragraph, placedX: number, line: LineBox | undefined, marker: Marker): number => {
    if (block.style.direction !== "rtl") return markerLeft(block, placedX, line, marker, textWidthOf(block));
    let rightEdge = 0;
    for (const f of line?.fragments ?? []) rightEdge = Math.max(rightEdge, f.x + f.width);
    const markerW = measureTextWidth(marker.text, charStyleToFont(marker.style));
    return placedX + rightEdge + Math.max(0, marker.hangingPx - markerW);
  };

  // The space around the paragraph that is being placed; that before it only counts where it began.
  let spaceOver = 0;
  /** The space over what is about to be placed, until some of it is. */
  let toCome = 0;
  let spaceUnder = 0;
  let spaceOn: Page | null = null;
  let spaceIn = 0;

  /** `before` is how many of the paragraph's lines were placed before `lines` begins. */
  const placeRun = (block: Paragraph, lines: LineBox[], from: number, count: number, before: number): void => {
    const placed: PlacedBlock = {
      blockId: block.id,
      x: colX() + indentOf(block),
      y,
      firstLineIndex: before + from,
      lines: [],
    };
    const marker = before + from === 0 ? markers.get(block.id) : undefined;
    if (marker) {
      placed.marker = { text: marker.text, style: marker.style, x: markerX(block, placed.x, lines[from], marker) };
    }
    if (block.style.tocEntry) {
      // The number decorates the LAST chunk's last line; right edge = this column's.
      tocPlacements.set(block.id, { chunk: placed, rightEdge: colX() + colWidth, para: block });
    }
    page.blocks.push(placed);
    toCome = 0;
    let chunkHeight = 0;
    for (let k = from; k < from + count; k++) {
      const line = lines[k]!;
      placed.lines.push({ ...line, y: y - placed.y });
      y += line.height;
      chunkHeight += line.height;
    }
    // Paragraph shading / border box (w:shd / w:pBdr): the box spans this column's
    // content edges between the paragraph's indents, and this chunk's lines tall.
    // Painted behind the text in renderer.ts / pdf paintBlock.ts.
    decorate(placed, block, colWidth - indentOf(block) - rightIndentOf(block), chunkHeight, page === spaceOn && colIdx === spaceIn ? spaceOver : 0, spaceUnder);
  };

  /** How many lines starting at `from` fit above the effective bottom at the current y. */
  const countFit = (lines: LineBox[], from: number): number => {
    let fit = 0;
    let yy = y;
    const bottom = bottomY();
    while (from + fit < lines.length && yy + neededOf(lines[from + fit]!, from + fit === lines.length - 1 ? spaceUnder : 0) <= bottom) {
      yy += lines[from + fit]!.height;
      fit++;
    }
    return fit;
  };

  /** Notes for the bottom of a page: `parts` stand on this one and take `H` px with what is
   *  above them, and `rest` goes on on the next. */
  interface PageNotes {
    parts: NotePart[];
    rest: NotePart[];
    H: number;
  }

  /** The notes of the given refs, and the separator if they are the first on the page. With
   *  `room` they get no more than that, and the last goes on on the next page. Null when that
   *  isn't enough for it to begin here, or the page ends with a note that goes on already. */
  const measureNotes = (refs: [string, string][], room?: number): PageNotes | null => {
    const last = pageNotes[page.index]!.at(-1);
    if (carried.length > 0 && room !== undefined) return null;
    const notes: PageNotes = { parts: [], rest: [], H: last ? 0 : separator.height };
    let above = last && fns[last.id];
    for (const [i, [id, text]] of refs.entries()) {
      const m = noteMeasure(id, text);
      if (!m) continue;
      // The space before it is measured from the note above it.
      const first = m.paras[0]!.p;
      if (above) spaceParagraphs([above[above.length - 1]!, first]);
      above = fns[id];
      const all = m.paras.reduce((n, p) => n + p.lines.length, 0);
      const to = room !== undefined && i === refs.length - 1 ? endOfPart(m, 0, room - notes.H) : all;
      if (to === 0) return null;
      const part: NotePart = { id, text, width: noteWidth, from: 0, to };
      notes.parts.push(part);
      if (to < all) notes.rest.push({ ...part, from: to, to: all });
      notes.H += partHeight(m, 0, to);
    }
    return room !== undefined && notes.H > room + ROUNDING ? null : notes;
  };
  /** The notes of text that ends at `bottom` and can't go to another page: what fits below it, and
   *  the rest on the next pages. */
  const notesFrom = (bottom: number, refs: [string, string][]): PageNotes => {
    const notes = measureNotes(refs)!;
    const parts = notes.parts;
    let room = contentBottom + ROUNDING - reserved - bottom - (pageNotes[page.index]!.length > 0 ? 0 : separator.height);
    if (stopped) return notes;
    Object.assign(notes, { parts: [], H: 0 });
    for (const part of parts) {
      const m = noteMeasure(part.id, part.text)!;
      const to = carried.length > 0 || notes.rest.length > 0 ? 0 : endOfPart(m, 0, room);
      if (to < part.to) notes.rest.push({ ...part, from: to });
      if (to === 0) continue;
      const height = Math.min(partHeight(m, 0, to), room);
      if (notes.parts.length === 0 && pageNotes[page.index]!.length === 0) notes.H = separator.height;
      notes.parts.push({ ...part, to });
      notes.H += height;
      room -= height;
    }
    return notes;
  };

  /** Reserve their room at this page's bottom and mark the notes placed. */
  const commitNotes = ({ parts, rest, H }: PageNotes): void => {
    for (const part of [...parts, ...rest]) placedNotes.add(part.id);
    pageNotes[page.index]!.push(...parts);
    carried = [...carried, ...rest];
    reserved += H;
    pageReserved[page.index] = reserved;
  };

  /** The notes of text that ends at `bottom`, if they fit below it. `own`: those of its last line, one of
   *  which may go on on the next page. */
  const notesBelow = (bottom: number, refs: [string, string][], own: [string, string][]): PageNotes | null => {
    const notes = carried.length > 0 ? null : measureNotes(refs);
    if (!notes || bottom <= bottomWith(notes.H)) return notes;
    return own.length > 0 && bottom <= bottomY() ? measureNotes(refs, contentBottom + ROUNDING - reserved - bottom) : null;
  };

  /** New (unplaced) footnote refs in a set of table rows and the tables in them,
   *  document order: [refId, markerText][]. */
  const refsInRows = (rows: MeasuredRow[]): [string, string][] => {
    const out: [string, string][] = [];
    const visit = (rs: MeasuredRow[]): void => {
      for (const row of rs) for (const cell of row.cells) for (const it of cell.items) {
        if (it.kind === "para") for (const line of it.lines) for (const f of line.fragments) addRef(out, f);
        if (it.kind === "table") visit(it.rows);
      }
    };
    visit(rows);
    return out;
  };

  /** Reserve footnote space for the new refs in lines[i..i+take), shrinking
   *  `take` until the chunk and its notes co-fit on this page. `mayEnd`: the page may
   *  end after so many. Mutates the reservation state when it commits. */
  const fitChunkWithNotes = (lines: LineBox[], i: number, take: number, mayEnd: (take: number) => boolean): number => {
    for (const strict of [true, false]) {
      for (let n = take; n > 0; n--) {
        if (strict && n < take && !mayEnd(n)) continue;
        const refs = refsInLines(lines, i, n);
        if (refs.length === 0) return n;
        const bottom = y + totalHeight(lines.slice(i, i + n)) + (i + n === lines.length ? spaceUnder : 0);
        const notes = notesBelow(bottom, refs, refsInLines(lines, i + n - 1, 1));
        if (!notes) continue;
        commitNotes(notes);
        return n;
      }
      if (colHasContent()) return 0;
    }
    commitNotes(notesFrom(y + lines[i]!.height, refsInLines(lines, i, 1))); // no room even on a page of its own
    return 1;
  };

  let cut = false; // the lines from `linesFrom` are not all there are

  /** The rest of a paragraph, from line `i` on, broken for a column of another width: as
   *  many lines as fill this column at least, for the next one may have yet another. `begun`:
   *  a line of it is placed, be it only the one of its number. */
  const linesFrom = (block: Paragraph, lines: LineBox[], i: number, begun: boolean): LineBox[] => {
    cut = false;
    const line = lines[i]!;
    const at = line.fragments.length > 0 ? Math.min(...line.fragments.map((f) => f.startOffset)) : (line.emptyOffset ?? 0);
    if (!begun) return linesOf(block);
    const style = { ...block.style, indentFirstLinePx: 0 };
    const column = Math.max(fullHeight, contentBottom - contentTop);
    let rest: LineBox[] = [];
    for (let size = 4000; ; size *= 4) {
      const runs = sliceRuns(block.runs, at, at + size);
      rest = getLines({ ...block, id: `${block.id}@${at}+${size}`, runs, style }, textWidthOf(block));
      cut = runs.reduce((n, r) => n + r.text.length, 0) >= size;
      if (!cut) break;
      // The last lines would be others if the text went on, and two more than fit have to
      // be left for the rules about single lines.
      rest = rest.slice(0, -2);
      if (totalHeight(rest.slice(0, -2)) >= column) break;
    }
    return rest.map((l) => ({
      ...l,
      ...(l.emptyOffset !== undefined ? { emptyOffset: l.emptyOffset + at } : {}),
      ...(l.trail ? { trail: l.trail.map((t) => ({ ...t, offset: t.offset + at })) } : {}),
      fragments: l.fragments.map((f) => ({ ...f, blockId: block.id, startOffset: f.startOffset + at, endOffset: f.endOffset + at })),
    }));
  };

  const placeParagraph = (block: Paragraph, lines: LineBox[]): void => {
    // No closures here or in placeEntry: they would slow down every paragraph.
    let before = 0;
    let width = colWidth; // `lines` are broken for this width
    cut = false;
    let i = 0;
    // keep-lines-together: a paragraph that would split moves WHOLE to the
    // next column/page — unless it can't fit on an empty one (then it splits
    // normally, like Word).
    if (block.style.keepLinesTogether === true) {
      while (colHasContent()) {
        const total = neededTotal(lines, spaceUnder);
        if (y + total <= bottomY() || total > fullHeight) break;
        newPage();
        if (unequal && colWidth !== width) {
          width = colWidth;
          lines = linesFrom(block, lines, 0, false);
        }
      }
    }
    while (i < lines.length) {
      const remaining = lines.length - i;
      const fit = countFit(lines, i);

      let take: number;
      if (fit >= remaining) {
        take = remaining;
      } else {
        take = fit;
        // Widow/orphan control is Word's default (ON); w:widowControl="0" disables it,
        // letting a lone first/last line break across the page boundary.
        const widow = block.style.widowControl !== false;
        // Widow: never push a single last line to the next page — give it company.
        if (widow && remaining - take === 1) take -= WIDOW_MIN - 1;
        // Orphan: at the paragraph's start, keep ≥2 lines here or move it whole.
        if (widow && before + i === 0 && take > 0 && take < ORPHAN_MIN) take = 0;
        // Forced progress: in an empty column the rules yield (a line taller than
        // the page, or a 3-line paragraph that can't satisfy 2+2) — place what fits.
        if (take <= 0) take = !colHasContent() ? Math.max(1, fit) : 0;
      }

      // Footnotes referenced by the chunk reserve page-bottom space; the chunk
      // shrinks until both co-fit (a smaller chunk references fewer notes).
      if (take > 0 && hasNotes) {
        const [atStart, strict] = [before + i === 0, block.style.widowControl !== false];
        take = fitChunkWithNotes(lines, i, take, (n) => !strict || (remaining - n >= WIDOW_MIN && (!atStart || n >= ORPHAN_MIN)));
      }

      if (take > 0) {
        placeRun(block, lines, i, take, before);
        i += take;
      }
      if (i >= lines.length) return;
      newPage();
      if (unequal && (cut || colWidth !== width)) {
        width = colWidth;
        before += i;
        lines = linesFrom(block, lines, i, before > 0);
        i = 0;
      }
    }
  };

  const totalHeight = (lines: LineBox[]): number => {
    let h = 0;
    for (const l of lines) h += l.height;
    return h;
  };
  const neededTotal = (lines: LineBox[], under: number): number => {
    const last = lines.at(-1);
    return last ? totalHeight(lines) - last.height + neededOf(last, under) : 0;
  };

  // Active floats on the CURRENT page (wrap:'square' images/shapes). Cleared on
  // page break — floats never cross pages. A "center" float (a centered square-wrap
  // shape, issue #232) carves the MIDDLE of the column: text flows in the two gaps
  // that flank it, so lineBoxAt returns a second segment for its band.
  interface Float {
    left: number;
    right: number;
    /** Only for one that begins below the text there is. */
    top?: number;
    bottom: number;
    side: "left" | "right" | "center";
  }
  /** What of the header the text of the page, or of the one after it, runs round, as in Word. */
  const headerFloats = (next = 0): Float[] => {
    const first = !next && isFirstOf(sec, page.index);
    const blocks = pickBand(sec, "header", first, (page.number + next) % 2 === 0)?.blocks;
    if (!blocks?.some((b) => (b.kind === "image" || b.kind === "shape") && b.wrap === "square")) return [];
    const band = layoutBandCached(blocks, contentWidth, contentX, PROBE_PAGE, 999, bandProbeCache!, false, 999, undefined, headerSheet(sec));
    const y0 = headerBandTop(sec, band.height);
    const textTop = next ? contentBoxOf(sec, shownOn(sec, page.index + 1, page.number + 1)).top : contentTop;
    let inMiddle = false; // the text can have only one on both of its sides
    return [...band.beside].flatMap((b): Float[] => {
      const a = band.anchors.get(b);
      const at = a ? anchoredAt(a, sec, page, b.x, b.y + y0) : { x: b.x, y: b.y + y0 };
      const { width, height } = (b.image ?? b.shape)!;
      const [right, bottom] = [at.x + width, at.y + height];
      if (bottom <= textTop || at.x >= contentX + contentWidth || right <= contentX) return [];
      const [before, after] = [at.x - contentX, contentX + contentWidth - right];
      const side = !inMiddle && Math.min(before, after) > BOTH_SIDES_PX ? "center" : before > after ? "right" : "left";
      inMiddle ||= side === "center";
      return [{ left: at.x, right, top: at.y - MIN_LINE, bottom, side }];
    });
  };
  const MIN_LINE = 24; // the narrowest line beside a picture
  let floats: Float[] = headerFloats();

  /** Line box available at vertical position yy within the CURRENT column, shrunk by
   *  active floats. Left/right floats shrink one edge; a centered float carves the
   *  middle and yields a `right` gap too (text wraps on both sides). Falls back to a
   *  single gap when only one side of a centered float is wide enough for text. */
  const lineBoxAt = (yy: number): { x0: number; width: number; right?: { x0: number; width: number } } => {
    let x0 = colX();
    let x1 = colX() + colWidth;
    let center: Float | undefined;
    for (const f of floats) {
      if (yy >= f.bottom || yy < (f.top ?? 0)) continue;
      if (f.side === "left") x0 = Math.max(x0, f.right + FLOAT_GUTTER);
      else if (f.side === "right") x1 = Math.min(x1, f.left - FLOAT_GUTTER);
      else center = f; // at most one centered float carves the middle
    }
    if (center && center.bottom > yy) {
      const leftW = center.left - FLOAT_GUTTER - x0;
      const rightX0 = center.right + FLOAT_GUTTER;
      const rightW = x1 - rightX0;
      const leftOk = leftW >= 40;
      const rightOk = rightW >= 40;
      if (leftOk && rightOk) return { x0, width: leftW, right: { x0: rightX0, width: rightW } };
      if (leftOk) return { x0, width: leftW };
      if (rightOk) return { x0: rightX0, width: rightW };
      return { x0, width: 0 }; // the shape spans (nearly) the whole column
    }
    return { x0, width: Math.max(0, x1 - x0) };
  };

  const floatsAt = (yy: number): Float[] => floats.filter((f) => f.bottom > yy && yy >= (f.top ?? 0));
  /** While something is placed that can't flow beside a float as text does: the height it needs
   *  below one on the page that it goes on to. */
  let leastBelow: number | undefined;
  /** Below any float that is still there, or they would lie on top of each other (#201), unless
   *  one of the header leaves less than `least` under it. */
  const goBelowFloats = (least: number): void => {
    for (const f of floatsAt(y)) if (f.top === undefined || f.bottom + least < contentBottom) y = Math.max(y, f.bottom);
  };

  /** wp:anchor + wp:wrapNone: an absolutely-positioned behind/in-front image.
   *  Positioned at its offset from the relativeFrom origin; it does NOT advance
   *  the flow cursor and registers NO float (text flows OVER it, not around).
   *  Z-order falls out of document order — a background image precedes the body
   *  in the block list, so it paints first (behind). */
  const placeAnchoredImage = (img: ImageBlock): void => {
    const a = img.anchor!;
    const placedImage: PlacedImage = { src: img.src, width: img.widthPx, height: img.heightPx, z: a.z ?? 0, ...(img.crop ? { crop: img.crop } : {}), ...(img.rotation ? { rotation: img.rotation } : {}) };
    if (a.behind) placedImage.behind = true;
    else placedImage.front = true;
    page.blocks.push({
      blockId: img.id,
      ...anchoredAt(a, sec, page, colX(), y),
      firstLineIndex: 0,
      lines: [],
      image: placedImage,
    });
  };

  const placeImage = (img: ImageBlock, line: ObjectLine): void => {
    if (img.anchor) { placeAnchoredImage(img); return; }
    while (y + neededOf(line) > bottomY() && colHasContent()) newPage();
    const floating = img.wrap === "square" && img.align !== "center";
    const slack = colWidth - img.widthPx;
    const x =
      colX() + (img.align === "center" ? slack / 2 : img.align === "right" ? slack : 0);
    page.blocks.push({
      blockId: img.id,
      x,
      y: y + line.top,
      firstLineIndex: 0,
      lines: [],
      image: { src: img.src, width: img.widthPx, height: img.heightPx, ...(line.cut ? { clip: { x, y, width: img.widthPx, height: line.height } } : {}), ...(img.crop ? { crop: img.crop } : {}), ...(img.rotation ? { rotation: img.rotation } : {}) },
    });
    if (floating) {
      // Text flows beside the image: register the float, do NOT advance y.
      floats.push({ left: x, right: x + img.widthPx, bottom: y + img.heightPx, side: img.align === "right" ? "right" : "left" });
    } else {
      y += line.height;
    }
  };

  const placeEquation = (eqb: EquationBlock, box: MathBox, line: ObjectLine): void => {
    while (y + neededOf(line) > bottomY() && colHasContent()) newPage();
    if (unequal) box = eqBox(eqb, colWidth);
    const align = eqb.align ?? "center";
    const slack = Math.max(0, colWidth - box.width); // a wide one begins at the margin
    const x = colX() + (align === "center" ? slack / 2 : align === "right" ? slack : 0);
    page.blocks.push({
      blockId: eqb.id,
      x,
      y: y + line.top,
      firstLineIndex: 0,
      lines: [],
      equation: { box, width: box.width, height: box.ascent + box.descent, baseline: box.ascent },
    });
    y += line.height;
  };

  /** Place a custom block: atomic + full content width (like an image spanning
   *  the column). Breaks to the next page if it doesn't fit. */
  const placeCustom = (cb: CustomBlock, line: ObjectLine): void => {
    const here = (): number => measureCustom(cb, colWidth);
    if (unequal) line = objectLine(cb, here());
    while (y + neededOf(line) > bottomY() && colHasContent()) {
      newPage();
      if (unequal) line = objectLine(cb, here());
    }
    page.blocks.push({
      blockId: cb.id,
      x: colX(),
      y: y + line.top,
      firstLineIndex: 0,
      lines: [],
      custom: { customType: cb.customType, data: cb.data, width: colWidth, height: here() },
    });
    y += line.height;
  };

  /** Absolutely-positioned anchored shape (wp:anchor + wp:wrapNone) — mirrors
   *  placeAnchoredImage. Positioned at its offset from the relativeFrom origin; it
   *  does NOT advance the flow cursor and registers NO float (text flows OVER it).
   *  Z-order is resolved by the reorderAnchoredLayers pass. */
  const placeAnchoredShape = (sb: ShapeBlock): void => {
    const a = sb.anchor!;
    const placedShape = placedShapeOf(sb);
    placedShape.z = a.z ?? 0;
    if (a.behind) placedShape.behind = true;
    else placedShape.front = true;
    page.blocks.push({
      blockId: sb.id,
      ...anchoredAt(a, sec, page, colX(), y),
      firstLineIndex: 0,
      lines: [],
      shape: placedShape,
    });
  };

  /** In-flow drawing shape: block (advances the flow cursor) or square-wrap (floats
   *  at the margin per align, text flows beside — like placeImage). Anchored shapes
   *  go through placeAnchoredShape instead (issue #217). */
  const placeShape = (sb: ShapeBlock, line: ObjectLine): void => {
    if (sb.anchor) { placeAnchoredShape(sb); return; }
    while (y + neededOf(line) > bottomY() && colHasContent()) newPage();
    // A square-wrap shape floats at any alignment: left/right hug the margin (text on
    // one side); center sits mid-column with text wrapping on BOTH sides (issue #232).
    const floating = sb.wrap === "square";
    const slack = colWidth - sb.widthPx;
    const x = colX() + (sb.align === "center" ? slack / 2 : sb.align === "right" ? slack : 0);
    page.blocks.push({ blockId: sb.id, x, y: y + line.top, firstLineIndex: 0, lines: [], shape: placedShapeOf(sb) });
    if (floating) {
      // Text flows beside the shape: register the float, do NOT advance y.
      const side = sb.align === "center" ? "center" : sb.align === "right" ? "right" : "left";
      floats.push({ left: x, right: x + sb.widthPx, bottom: y + sb.heightPx, side });
    } else {
      y += line.height;
    }
  };

  /** Float-affected paragraphs: re-break per line with the float-shrunk width
   *  at the line's own y (pretext's per-line maxWidth makes this cheap). A line
   *  that doesn't fit the page is ROLLED BACK (runCursors snapshot) and
   *  re-broken at full width on the next page. Justify is applied with a
   *  one-line buffer (a line is justified once the NEXT line proves it isn't the
   *  segment's last — which stays ragged, like a paragraph's final line). */
  const placeParagraphFloating = (p: Paragraph): void => {
    const segments = getPrepared(p);
    const levels = paragraphLevels(p);
    const palign = effectiveAlign(p.style.align, p.style.direction);
    const markerIn = markerExtent(p);
    let first = true;
    let lineIdx = 0;
    let placed: PlacedBlock | null = null;

    // Attach the paragraph's shading/border box to the chunk currently being
    // built — once before each page-break reset and once at the end — so a boxed
    // paragraph beside a float still renders its decoration (per chunk).
    const decorateFloat = (): void => {
      const last = placed?.lines[placed.lines.length - 1];
      if (placed && last) {
        decorate(placed, p, colWidth - indentOf(p) - rightIndentOf(p), last.y + last.height, page === spaceOn && colIdx === spaceIn ? spaceOver : 0, spaceUnder);
      }
    };

    const ended: EndedLine[] = [];
    const pushLine = (
      frags: RawFrag[],
      line: ReturnType<typeof lineBoxOf>,
      seg: PreparedSegment,
      right: number,
      emptyOffset?: number,
    ): void => {
      if (placed === null) {
        placed = { blockId: p.id, x: colX() + indentOf(p), y, firstLineIndex: lineIdx, lines: [] };
        const marker = lineIdx === 0 ? markers.get(p.id) : undefined;
        if (marker) {
          // Beside a float the line text is shifted right (frag.x carries the float
          // offset); hang the marker off the FIRST line's actual start so it tracks
          // the text instead of stranding at the left margin ON TOP of the float.
          // Equals placed.x - hangingPx when there's no shift (frag.x === 0).
          // RTL: hang past the line's right edge instead (mirrored gutter).
          let mx: number;
          if (p.style.direction === "rtl") {
            let rightEdge = 0;
            for (const rf of frags) rightEdge = Math.max(rightEdge, rf.frag.x + rf.frag.width);
            const markerW = measureTextWidth(marker.text, charStyleToFont(marker.style));
            mx = placed.x + rightEdge + Math.max(0, marker.hangingPx - markerW);
          } else {
            mx = frags.length > 0 ? placed.x + frags[0]!.frag.x - marker.hangingPx : markerLeft(p, placed.x, undefined, marker, colWidth - indentOf(p) - rightIndentOf(p));
          }
          placed.marker = { text: marker.text, style: marker.style, x: mx };
        }
        page.blocks.push(placed);
        toCome = 0;
      }
      const box: LineBox = { y: y - placed.y, ...line, fragments: frags.map((rf) => rf.frag) };
      if (emptyOffset !== undefined) box.emptyOffset = emptyOffset;
      placed.lines.push(box);
      ended.push({ box, seg, left: 0, right });
      y += line.height;
      lineIdx++;
    };

    for (const seg of segments) {
      const runStarts = segRunOffsets(seg.runs, seg.startOffset);
      const runCursors: number[] = seg.runs.map(() => 0);
      let cursor: RichInlineCursor | undefined = undefined;
      let produced = false;
      // Buffered previous line for justify: held until the next line confirms it
      // isn't the segment's last (the last line stays ragged). Reset per segment.
      let justifyPrev: { frags: RawFrag[]; slack: number } | null = null;

      for (;;) {
        const snapshot = runCursors.slice();
        const indent = (first && !seg.apart ? p.style.indentFirstLinePx : 0) + (first ? (activeInLine.get(p.id)?.width ?? 0) : 0);
        const indents = indentOf(p) + indent + rightIndentOf(p);
        let top = y;
        let box = lineBoxAt(top);
        // Too narrow for a few letters: the text goes on below the picture.
        while (box.width - indents < MIN_LINE && floatsAt(top).length > 0) {
          const below = Math.min(...floatsAt(top).map((f) => f.bottom));
          if (below + MIN_LINE > bottomY() && !colHasContent()) floats = []; // it fills the page: the text runs over it
          else top = below;
          box = lineBoxAt(top);
        }
        const bl = breakNextLine(
          p,
          seg,
          Math.max(MIN_LINE, box.width - indents),
          cursor,
          runStarts,
          runCursors,
          mayBeSqueezed(p) && !box.right,
        );
        if (bl === null) break;
        y = top;
        // Centered-float band (issue #232): continue the SAME visual line into the
        // right-hand gap that flanks the shape, so text wraps on both sides. Broken
        // from the same runCursors right after the left gap, so reading order is
        // left-of-shape then right-of-shape — matching Word's wrapText="bothSides".
        const right = box.right
          ? breakNextLine(
              p,
              seg,
              Math.max(MIN_LINE, box.right.width - rightIndentOf(p)),
              bl.end,
              runStarts,
              runCursors,
            )
          : null;
        let extent = right ? highest(bl.extent, right.extent) : bl.extent;
        if (first) extent = highest(extent, markerIn);
        const line = lineBoxOf(p.style, extent);
        const refs: [string, string][] = [];
        if (hasNotes) for (const rf of right ? [...bl.frags, ...right.frags] : bl.frags) addRef(refs, rf.frag);
        const bottom = y + (refs.length > 0 ? line.height : neededOf(line));
        let notes = refs.length > 0 ? notesBelow(bottom, refs, refs) : null;
        if ((refs.length > 0 ? !notes : bottom > bottomY()) && colHasContent()) {
          for (let k = 0; k < runCursors.length; k++) runCursors[k] = snapshot[k]!;
          decorateFloat();
          newPage(); // floats cleared; the line re-breaks at full width
          placed = null;
          continue;
        }
        if (refs.length > 0) notes ??= measureNotes(refs);
        if (notes) commitNotes(notes);
        if (levels !== null && bl.frags.length > 0) {
          const r = bidiReorderLine(bl.frags, levels);
          bl.frags = r.frags;
          bl.width = r.width;
        }
        const slack = box.width - indents - bl.width;
        let startX = box.x0 - colX() + indent;
        if (palign === "center" || seg.apart) startX += slack / 2;
        else if (palign === "right") startX += slack;
        for (const rf of bl.frags) rf.frag.x += startX;
        let frags = bl.frags;
        if (right) {
          if (levels !== null && right.frags.length > 0) {
            const r = bidiReorderLine(right.frags, levels);
            right.frags = r.frags;
            right.width = r.width;
          }
          const rSlack = box.right!.width - rightIndentOf(p) - right.width;
          // placed.x already bakes in the paragraph's left indent (colX + indentOf),
          // and the left gap adds it on top; the right gap must NOT — subtract it back
          // so right-gap text lands at box.right.x0, not box.right.x0 + indent (#232).
          let rStartX = box.right!.x0 - colX() - indentOf(p);
          if (palign === "center") rStartX += rSlack / 2;
          else if (palign === "right") rStartX += rSlack;
          for (const rf of right.frags) rf.frag.x += rStartX;
          frags = bl.frags.concat(right.frags);
        }
        // Justify the PREVIOUS line now that this one exists (so it's non-last);
        // buffer this line for the same decision next iteration. Justify runs on the
        // visual fragment order, so bidi-reordered lines justify too. A two-gap
        // centered-float line stays ragged (justifying a narrow gap looks unnatural)
        // and flushes any buffered line — it's now confirmed non-last.
        if (palign === "justify") {
          if (justifyPrev) justifyLine(justifyPrev.frags, justifyPrev.slack);
          justifyPrev = right || bl.squeezed ? null : { frags: bl.frags, slack };
          if (bl.squeezed) justifyLine(bl.frags, slack, true);
        }
        const end = box.right ?? box;
        pushLine(frags, line, seg, end.x0 - colX() - indentOf(p) + end.width - rightIndentOf(p));
        cursor = right ? right.end : bl.end;
        first = false;
        produced = true;
      }

      if (!produced) {
        const extent = emptyExtent(p, seg.endStyle);
        const line = lineBoxOf(p.style, first ? highest(extent, markerIn) : extent);
        if (y + neededOf(line) > bottomY() && colHasContent()) {
          decorateFloat();
          newPage();
          placed = null;
        }
        pushLine([], line, seg, colWidth - indentOf(p) - rightIndentOf(p), seg.startOffset);
        first = false;
      }
    }
    const end = (placed as PlacedBlock | null)?.lines.at(-1);
    if (end) end.paragraphEnd = true;
    setTrails(p, ended);
    decorateFloat();
  };

  /** Whether a row stays with the next one: as in Word, the first paragraph of its first
   *  cell decides. */
  const keepsNextRow = (row: TableBlock["rows"][number] | undefined): boolean => {
    const first = row?.cells[0]?.blocks[0];
    return first?.kind === "paragraph" && first.style.keepWithNext === true;
  };

  /** How many rows at the top of a table are its header, which is repeated on every page. */
  const headerRowsOf = (t: TableBlock): number => {
    const n = t.rows.findIndex((r) => !r.props?.repeatHeader);
    return n < 0 ? t.rows.length : n;
  };
  /** Whether a row that fits on an empty page is divided, as in Word: not a header, one of an
   *  exact height or one that is kept with the next. Nor here in columns of unequal widths. */
  const breaksWithin = (t: TableBlock, i: number): boolean => {
    const { cantSplit, height } = t.rows[i]!.props ?? {};
    return !unequal && !cantSplit && height?.rule !== "exact" && i >= headerRowsOf(t) && !keepsNextRow(t.rows[i]);
  };

  /** Tables go on on the next page between two rows or within one (see divideRows). */
  const placeTableChunked = (m: Measured & { kind: "table" }, bi: number): void => {
    // A merged cell goes on in the next chunk. In columns of unequal widths a table with one
    // moves whole if it fits in a column, for it couldn't be measured again once it is divided.
    const hasRowSpan = m.block.rows.some((r) => r.cells.some((c) => (c.rowSpan ?? 1) > 1));
    let width = -1;
    let divided = false;
    let all = m.rows; // `m.rows` has the rest of what was divided
    /** Measure the table again when the column has another width than the last. One that is
     *  divided within a row or a merged cell has the width of the narrowest column throughout. */
    const refit = (): void => {
      if (!unequal || divided || colWidth === width) return;
      const measureAt = (w: number): void => {
        width = w;
        m = { kind: "table", block: m.block, ...measureTableCached(m.block, w, getLines, cellListCtx) };
        all = m.rows;
      };
      measureAt(colWidth);
      divided = (hasRowSpan && m.height > fullHeight) || m.rows.some((r) => tableHeight([r]) > fullHeight);
      if (divided) measureAt(Math.min(...colBoxes.map((b) => b.width)));
    };
    refit();
    while (hasRowSpan && unequal && colHasContent() && y + m.height > bottomY() && m.height <= fullHeight) {
      newPage();
      refit();
    }
    // Repeat-header rows (w:tblHeader): the LEADING contiguous header rows are
    // re-drawn at the top of every continuation chunk. They appear normally inside
    // the first chunk (rows 0..); on later pages we place them as a SEPARATE table
    // block above the data chunk, which keeps each placed block's rows contiguous
    // (the invariant geometry/cellRangeRects rely on). Disabled when a merged cell of
    // the header reaches into the rows below it, or when every row is a header
    // (nothing left to continue).
    const headerCount = headerRowsOf(m.block);
    const repeatHeader = headerCount > 0 && headerCount < m.rows.length && !m.block.rows.slice(0, headerCount).some((r, i) => r.cells.some((c) => i + (c.rowSpan ?? 1) > headerCount));
    // A row is divided where it stands, if something of every cell fits there. One that isn't
    // (see `breaksWithin`) only is if it doesn't fit on an empty page either.
    let ri = 0;
    let bare = false; // the header leaves no room for the next row on this page
    while (ri < m.rows.length) {
      refit();
      const headerRows = repeatHeader ? all.slice(0, headerCount) : [];
      const headerHeight = rowsHeight(headerRows);
      // Once we are past the original header band, every continuation chunk reserves
      // space for the repeated header at the top.
      const repeat = repeatHeader && ri >= headerCount && !bare;
      const topUsed = repeat ? headerHeight : 0;
      let fit = 0;
      let yy = y + topUsed;
      while (ri + fit < m.rows.length && yy + tableHeight([m.rows[ri + fit]!]) <= bottomY()) {
        yy += m.rows[ri + fit]!.height;
        fit++;
      }
      // Don't part a kept row from the next one, or a kept last row from the text below,
      // unless they are too tall even for an empty column.
      const whole = (n: number): number => {
        let k = n;
        if (k > 0 && ri + k === m.rows.length && keepsNextRow(m.block.rows[ri + k - 1])) {
          const next = measured[bi + 1];
          const flows = next && measuredDoc[bi + 1]! <= sections[secIdx]!.endBlock && !(next.kind === "para" && startsPage(next.block));
          if (flows && !chainFits(bi, y + topUsed + tableHeight(m.rows.slice(ri)))) k--;
        }
        while (k > 0 && ri + k < m.rows.length && (ri + k <= headerCount || keepsNextRow(m.block.rows[ri + k - 1]))) k--;
        return k > 0 || colHasContent() ? k : n;
      };
      /** The next `n` rows, with `part` also what fits of the one after them, and their
       *  notes. Null when that is nothing, or no room is left for the notes. */
      const cutAt = (n: number, part: boolean, force = false, every = false): (Divided & { notes: PageNotes | null }) | null => {
        // The notes of the rows before it are on this page in any case.
        const sure = n > 0 && hasNotes ? refsInRows(m.rows.slice(ri, ri + n)) : [];
        let room = bottomWith(sure.length > 0 && carried.length === 0 ? measureNotes(sure)!.H : 0) - y - topUsed;
        for (;;) {
          const cut = divideRows(m.rows.slice(ri), ri, n, part ? room : null, { full: fullHeight, force, every });
          if (!cut) return null;
          const refs = hasNotes ? refsInRows(cut.head) : [];
          if (refs.length === 0) return { ...cut, notes: null };
          const height = tableHeight(cut.head);
          const notes = notesBelow(y + topUsed + height, refs, refsInRows(cut.head.slice(-1))) ?? (force && height > room ? notesFrom(y + topUsed + height, refs) : null);
          if (notes) return { ...cut, notes };
          if (!part) return null;
          room = Math.min(room, height) - 0.5; // one line less
        }
      };
      /** The next row as it is, when nothing of it can be divided off. */
      const wholeRow = (): NonNullable<ReturnType<typeof cutAt>> => {
        const cut = divideRows(m.rows.slice(ri), ri, 1, null, { full: fullHeight, force: true, every: false })!;
        const refs = hasNotes ? refsInRows(cut.head) : [];
        return { ...cut, notes: refs.length > 0 ? notesFrom(y + topUsed + tableHeight(cut.head), refs) : null };
      };
      let chunk: ReturnType<typeof cutAt> = null;
      /** The first `n` rows, and what fits of the one after them. */
      const partly = (n: number): ReturnType<typeof cutAt> => {
        if (ri + n >= m.rows.length) return null;
        const tall = tableHeight([all[ri + n]!]) > fullHeight;
        return (tall ? !(m.block.rows[ri + n]!.props?.cantSplit && (n > 0 || colHasContent())) : breaksWithin(m.block, ri + n)) ? cutAt(n, true, false, !tall) : null;
      };
      while (!(chunk = partly(fit))) {
        const n = whole(fit);
        if (n === 0 || (chunk = cutAt(n, false))) break;
        fit = n - 1; // its notes leave less room
      }
      if (!chunk) {
        if (colHasContent()) {
          newPage();
          continue;
        }
        if (repeat) {
          bare = true;
          continue;
        }
        chunk = cutAt(0, true) ?? cutAt(0, true, true) ?? wholeRow();
      }
      if (chunk.notes) commitNotes(chunk.notes);
      if (repeat) {
        // Repeated header band — its own contiguous placed block at logical rows 0..
        const header = placeTable(m.block, headerRows, m.colWidths, colX() + m.xOffset, y, m.tableWidth, 0, cellListCtx);
        header.table!.repeated = true;
        page.blocks.push(header);
        y += headerHeight;
      }
      page.blocks.push(placeTable(m.block, chunk.head, m.colWidths, colX() + m.xOffset, y, m.tableWidth, ri, cellListCtx));
      y += tableHeight(chunk.head);
      toCome = 0;
      ri = m.rows.length - chunk.rest.length;
      if (ri < m.rows.length && chunk.rest[0] !== m.rows[ri]) {
        m = { ...m, rows: [...m.rows.slice(0, ri), ...chunk.rest] };
        divided = true;
      }
      bare = false;
      if (ri < m.rows.length) newPage();
    }
  };

  /** Keep-with-next: whether the keep-CHAIN hanging off block `bi` fits below `yy`, where
   *  that block and its gap end (each keepWithNext member must fit WHOLE, and the first non-keep
   *  successor must keep ≥ its orphan/widow take — mirroring placeParagraph's rules). */
  const chainFits = (bi: number, yy: number): boolean => {
    let ok = yy <= bottomY();
    for (let k = bi + 1; ok; k++) {
      const m2 = measured[k];
      if (m2 === undefined || (m2.kind === "para" && endsSection(m2.block))) break;
      // Columns that end together must not grow for what comes below them.
      if (colCount > 1 && measuredDoc[k]! > sections[secIdx]!.endBlock) break;
      if (m2.kind !== "para") {
        // Atomic chain end: images need to fit entirely; tables only their first
        // row and those it is kept with (they chunk at row boundaries).
        if (m2.kind !== "table") {
          ok = yy + spaceOf(m2.block).over + neededOf(m2.line) <= bottomY();
          break;
        }
        if (m2.rows.length === 0) break;
        const room = bottomY() - yy;
        let r = 0;
        while (r < m2.rows.length - 1 && tableHeight([m2.rows[r]!]) <= fullHeight && (r < headerRowsOf(m2.block) || keepsNextRow(m2.block.rows[r]))) r++;
        const tall = tableHeight([m2.rows[r]!]) > fullHeight;
        ok = !tall && tableHeight(m2.rows.slice(0, r + 1)) <= room
          || (tall || breaksWithin(m2.block, r)) && divideRows(m2.rows, 0, r, room, { full: fullHeight, force: false, every: !tall }) !== null; // a part of it will do
        break;
      }
      const m2Lines = unequal ? linesOf(m2.block) : m2.lines;
      const { over, under: afterGap } = spaceOf(m2.block);
      yy += over;
      const inChain = m2.block.style.keepWithNext === true && !isPageBreakOnly(m2.block) && measured[k + 1] !== undefined;
      if (inChain || m2.block.style.keepLinesTogether === true) {
        // Chain member (or keep-lines paragraph): must fit WHOLE.
        const h = totalHeight(m2Lines);
        if (yy + neededTotal(m2Lines, afterGap) > bottomY()) {
          ok = false;
          break;
        }
        yy += h + afterGap;
        if (!inChain) break;
        continue;
      }
      // An empty spacer paragraph (e.g. a blank line between a "keep with next"
      // heading and its table) must NOT satisfy the keep — otherwise the heading
      // sticks to the blank line and orphans from the content it belongs with.
      // Bridge through it (fit it whole) to the real next block.
      if (measured[k + 1] !== undefined && m2.block.runs.every((r) => r.text.trim().length === 0)) {
        const h = totalHeight(m2Lines);
        if (yy + neededTotal(m2Lines, afterGap) > bottomY()) {
          ok = false;
          break;
        }
        yy += h + afterGap;
        continue;
      }
      // Chain terminator: needs its orphan/widow-legal first take.
      let fit = 0;
      let fy = yy;
      while (fit < m2Lines.length && fy + neededOf(m2Lines[fit]!) <= bottomY()) {
        fy += m2Lines[fit]!.height;
        fit++;
      }
      let take = fit;
      // Apply the orphan/widow take only when the terminator has widow control on
      // (default); widowControl:false lets a lone line stand, so don't force a page.
      if (fit < m2Lines.length && m2.block.style.widowControl !== false) {
        if (m2Lines.length - take === 1) take -= WIDOW_MIN - 1; // widow
        if (take < ORPHAN_MIN) take = 0; // orphan
      }
      if (take <= 0) ok = false;
      break;
    }
    return ok;
  };

  /** The block that the keep-chain from block `bi` leads to. */
  const chainEnd = (bi: number): number => {
    for (let k = bi + 1; ; k++) {
      const next = measured[k];
      if (next?.kind !== "para" || next.block.style.pageBreakBefore || measuredDoc[k]! > sections[secIdx]!.endBlock) return k;
      if (next.block.style.keepWithNext !== true && next.block.runs.some((r) => r.text.trim().length > 0)) return k;
    }
  };

  const placeEntry = (bi: number): void => {
    const m = measured[bi]!;
    const above = measured[bi - 1];
    const broken = above?.kind === "para" && isPageBreakOnly(above.block);
    if (broken && (page.blocks.length > 0 || colIdx > 0)) hardPage();

    if (m.kind !== "para") {
      if ((m.kind === "image" || m.kind === "shape") && m.block.anchor) {
        // Out of the flow: placed absolutely, and takes no room.
        if (m.kind === "image") placeImage(m.block, m.line);
        else placeShape(m.block, m.line);
        return;
      }
      const { over, under } = spaceOf(m.block);
      // An object and the caption under it stay on one page, if one page can hold both.
      const below = measured[bi + 1];
      if (below?.kind === "para" && isCaptionStyle(doc, below.block.style.namedStyle)) {
        const both = over + (m.kind === "table" ? m.height : m.line.height) + under + spaceOf(below.block).over + neededTotal(below.lines, spaceOf(below.block).under);
        if (y + both > bottomY() && both <= contentBottom - contentTop && colHasContent()) newPage();
      }
      y += over;
      toCome = over;
      goBelowFloats(MIN_LINE);
      leastBelow = m.kind === "table" ? MIN_LINE : neededOf(m.line);
      if (m.kind === "image") placeImage(m.block, m.line);
      else if (m.kind === "shape") placeShape(m.block, m.line);
      else if (m.kind === "equation") placeEquation(m.block, m.box, m.line);
      else if (m.kind === "custom") placeCustom(m.block, m.line);
      else placeTableChunked(m, bi);
      leastBelow = undefined;
      toCome = 0;
      y += under;
      return;
    }

    const { block } = m;
    let lines = m.lines;
    // Page break = fresh PAGE (even from column 2); column break = next column.
    ({ over: spaceOver, under: spaceUnder } = spaceOf(block));
    const breaks = startsPage(block) && (page.blocks.length > 0 || colIdx > 0);
    if (breaks) hardPage();
    if ((breaks || broken) && !activeSpacing.atPageBreak) spaceOver = 0;
    else if (block.style.columnBreakBefore === true && page.blocks.length > colStartCount) newPage();
    spaceOn = page;
    spaceIn = colIdx;
    const full = limitY === Infinity && endsSection(block) && y + spaceOver + neededTotal(lines, 0) > bottomY() && colHasContent();
    if (full || isPageStart(block) || (block.style.pageBreakOnly === "end" && isPageBreakOnly(block))) {
      const under = y;
      const atTop = isPageStart(block) && !colHasContent();
      y = Math.min(y, bottomY());
      placeParagraph(block, lines.map((l) => ({ ...l, height: 0 })));
      y = under;
      if (atTop) colStartCount = page.blocks.length; // there is still nothing on this page
      return;
    }
    y += spaceOver;
    toCome = spaceOver;
    while (y >= bottomY() && colHasContent()) newPage();
    if (unequal) lines = linesOf(block);

    // Float-affected paragraphs re-break per line with float-shrunk widths —
    // bypassing the precomputed full-width lines (and widow/orphan rules).
    const end = y + totalHeight(lines);
    if (floats.some((f) => f.bottom > y && (f.top ?? 0) < end) || (end > bottomY() && headerFloats(1).length > 0)) {
      // Room for the borders beside a float too.
      y += paraBorderReserveTop(block);
      placeParagraphFloating(block);
      y += paraBorderReserveBottom(block);
      y += spaceUnder;
      return;
    }

    // If the block fits here but the chain that hangs off it doesn't, break before it.
    if (block.style.keepWithNext === true && !isPageBreakOnly(block) && measured[bi + 1] !== undefined) {
      // Mirror the contextual-spacing suppression the real placement applies, so
      // a same-style contextual run isn't over-measured and broken when it fits.
      while (bi >= flowsUntil && !chainFits(bi, y + totalHeight(lines) + spaceUnder)) {
        if (!colHasContent()) {
          flowsUntil = chainEnd(bi);
          break;
        }
        newPage();
        if (unequal) lines = linesOf(block);
      }
    }

    // Room for the borders, or they would lie over the text around the paragraph.
    y += paraBorderReserveTop(block);
    placeParagraph(block, lines);
    y += paraBorderReserveBottom(block);
    y += spaceUnder;
  };

  trackSection(0);
  for (let bi = 0; ; bi++) {
    // Crossing into a new section: swap geometry, start its columns or first page. Compare
    // the entry's DOC index (not the measured index bi — hidden-skip paragraphs
    // make the two diverge) against the doc-index-based section boundaries, or the
    // break fires late and strands the section's first block on its own page (#TOC).
    const di = bi < measured.length ? measuredDoc[bi]! : Infinity;
    const crossing = di > sections[secIdx]!.endBlock;
    if (tracked && crossing) {
      if (overrun()) {
        again++;
        backTo(pageMark!);
        bi = pageMark!.bi - 1;
        continue;
      }
      if (goesOnBelow(secIdx)) {
        balance(bi);
        y = Math.max(textEnd, columnsEnd);
      }
    }
    if (di === Infinity) break;
    if (crossing) {
      let breakType: SectionBreakType = "continuous";
      while (di > sections[secIdx]!.endBlock) {
        const next = sections[++secIdx]!;
        if (next.breakType !== "continuous" || breakType === "continuous") breakType = next.breakType;
        applySection(next.props);
      }
      startSection(breakType);
      trackSection(bi);
    }
    if (!tracked) {
      placeEntry(bi);
      continue;
    }
    const before = markAt(bi);
    placeTracked(bi);
    if (redo) {
      again++;
      backTo(pageMark!);
      bi = pageMark!.bi - 1;
    } else if (pages.length !== before.pages) {
      if (pageMark?.bi !== bi) again = 0;
      pageMark = before;
    }
  }
  // Where the text ends, for the endnotes. Columns are followed by a new page.
  const textEnds = colCount === 1 && page.blocks.length > 0 ? Math.max(y, ...floats.map((f) => f.bottom)) : undefined;
  const lastTextPage = page;
  while (carried.length > 0) hardPage();

  if (sections.length > 1) {
    const ends = new Map(sections.slice(0, -1).map((s, i) => [doc.blocks[s.endBlock]!.id, sections[i + 1]!.breakType]));
    for (const pg of pages) {
      for (const b of pg.blocks) {
        const type = ends.get(b.blockId);
        if (type === undefined || !b.lines[b.lines.length - 1]?.paragraphEnd) continue;
        const boxes = pageRegions[pg.index]!.filter((r) => r.top <= b.y + 0.5).at(-1)!.boxes;
        const box = boxes.filter((c) => c.x <= b.x + 0.5).at(-1) ?? boxes[0]!;
        b.sectionBreak = { type, right: box.x + box.width };
      }
    }
  }

  for (const pg of pages) {
    const regions = pageRegions[pg.index]!;
    if (regions.length === 1 && regions[0]!.boxes.length === 1) continue;
    pg.regions = regions.map((r, i) => ({ sectionIndex: r.index, top: r.top, bottom: regions[i + 1]?.top ?? pg.contentBottomPx, columns: r.boxes }));
    // As in Word: as long as the longest column, and none where nothing is to the right of it.
    const rules = regions.flatMap((r, i) => {
      const blocks = pg.blocks.slice(r.from, regions[i + 1]?.from);
      const bottom = lowestOf(blocks, 0);
      return r.rules.filter((x) => lowestOf(blocks.filter((b) => b.x > x), 0) > 0).map((x) => ({ x, top: r.top, bottom }));
    });
    if (rules.length > 0) pg.columnRules = rules;
  }

  // Margin line numbers (w:lnNumType): walk pages in order and number each body
  // text line of every line-numbered section. Runs BEFORE footnote paragraphs are
  // appended below, so notes are never numbered, and reads page.blocks in flow
  // order (which is vertical order within a column). `countBy` selects which
  // numbers show; `restart` controls when the counter resets — "newPage" (Word's
  // default), "newSection", or "continuous" (straight through). Numbers are
  // paint-only, pre-measured and right-aligned into the left margin so both the
  // canvas renderer and PDF painter just fillText at (x, baseline).
  if (sections.some((s) => s.props.lineNumbering)) {
    const font = charStyleToFont(LINE_NUMBER_STYLE);
    let counter = 1;
    let started = false; // "continuous": initialise the counter only once
    let numberedPage = -1;
    let prevSection: SectionProps | null = null;
    for (const pg of pages) {
      const labels: NonNullable<Page["lineNumbers"]> = [];
      const regions = pageRegions[pg.index]!;
      regions.forEach((r, i) => {
        const sameSection = prevSection === r.sec;
        prevSection = r.sec;
        const ln: LineNumbering | undefined = r.sec.lineNumbering;
        if (!ln) return;
        const start = ln.start ?? 1;
        const countBy = Math.max(1, Math.round(ln.countBy ?? 1));
        const restart = ln.restart ?? "newPage";
        if (restart === "newPage" ? numberedPage !== pg.index : restart === "newSection" ? !sameSection : !started) counter = start;
        started = true;
        numberedPage = pg.index;
        for (const b of pg.blocks.slice(r.from, regions[i + 1]?.from)) {
          if (b.lines.length === 0 || b.image || b.table || b.equation) continue; // body paragraphs only
          const column = r.boxes.filter((c) => b.x >= c.x - 0.5).at(-1) ?? r.boxes[0]!;
          for (const line of b.lines) {
            if (counter % countBy === 0) {
              const text = String(counter);
              labels.push({
                x: column.x - (ln.distancePx ?? LINE_NUMBER_DISTANCE) - measureTextWidth(text, font),
                baseline: b.y + line.y + line.ascent,
                text,
                style: LINE_NUMBER_STYLE,
              });
            }
            counter++;
          }
        }
      });
      if (labels.length > 0) pg.lineNumbers = labels;
    }
  }

  // Footnote areas: each page's notes stack at the bottom under a separator
  // rule, inside the space reserved during the walk. Note paragraphs are REAL
  // model paragraphs pushed as page blocks — geometry indexes them, so caret,
  // selection, and typing inside notes work with zero special cases. The
  // number marker (the ref run's text) is paint-only, in front of the first line.
  for (const pg of pages) {
    const parts = pageNotes[pg.index];
    if (!parts || parts.length === 0) continue;
    const ps = pageSections[pg.index]!;
    applySection(ps); // contentWidth for noteMeasure + placement
    contentBottom = pg.contentBottomPx;
    noteWidth = contentWidth;
    let ny = contentBottom - pageReserved[pg.index]!;
    pg.footnoteRuleY = ny + separator.rule;
    ny += separator.height;
    const nx = ps.marginPx.left;
    const measures = parts.map((part) => noteMeasure(part.id, part.text, part.width));
    spaceParagraphs(parts.flatMap((part) => fns[part.id] ?? []));
    for (const [i, m] of measures.entries()) {
      if (!m) continue;
      const { from, to, width } = parts[i]!;
      for (const np of linesOfPart(m, from, to)) {
        ny += np.over;
        const placed: PlacedBlock = {
          blockId: np.p.id,
          x: nx + indentOf(np.p),
          y: ny,
          firstLineIndex: np.first,
          lines: np.lines.map((l) => ({ ...l, y: l.y - np.lines[0]!.y })),
        };
        if (m.mark.text && np.first === 0 && np.p === m.numbered) placed.marker = { text: m.mark.text, style: m.mark.style, x: noteMarkX(m.mark, placed.x, np.lines[0], np.p, noteWidthOf(np.p, width)) };
        decorate(
          placed,
          np.p,
          noteWidthOf(np.p, width),
          totalHeight(np.lines),
        );
        pg.blocks.push(placed);
        ny += totalHeight(np.lines) + np.under;
      }
    }
  }

  // Endnotes: collected right after the END of the text, under a separator rule, in
  // reference order (Word's "end of document" placement — the counterpart to the
  // page-bottom footnote area above). Like footnotes, note paragraphs are REAL
  // model paragraphs pushed as page blocks so caret/selection work; the number
  // marker (the ref run's text) is paint-only, in front of the first line. Notes flow
  // onto continuation pages, and are split like other paragraphs.
  const ens = doc.endnotes ?? {};
  if (Object.keys(ens).length > 0) {
    // References in document order → [noteId, markerText], deduped.
    const enRefs: [string, string][] = [];
    const seenEn = new Set<string>();
    const collectEn = (blocks: Block[]): void => {
      for (const b of blocks) {
        if (b.kind === "paragraph") {
          for (const r of b.runs) {
            const id = r.style.endnoteRef;
            if (id && ens[id]?.length && !seenEn.has(id)) {
              seenEn.add(id);
              enRefs.push([id, r.style.noteMark ? "" : r.text]);
            }
          }
        } else if (b.kind === "table") {
          for (const row of b.rows) for (const cell of row.cells) collectEn(cell.blocks);
        }
      }
    };
    collectEn(doc.blocks);
    if (enRefs.length > 0) {
      // Endnotes use the document-end (last) section geometry, single column.
      applySection(sections[sections.length - 1]!.props);
      noteWidth = contentWidth;
      const enx = sec.marginPx.left;
      let epage = pages[pages.length - 1]!;
      const newEndnotePage = (): void => {
        epage = mkPage();
        pages.push(epage);
        pageNotes.push([]);
        pageReserved.push(0);
      };
      let ey = epage.contentTopPx;
      let bottom = epage.contentBottomPx;
      if (epage === lastTextPage && textEnds !== undefined) [ey, bottom] = [textEnds, bottom - reserved];
      else if (epage.blocks.length > 0 || pageNotes[epage.index]!.length > 0) newEndnotePage();
      let begun = false; // the separator is on the page
      spaceParagraphs(enRefs.flatMap(([id]) => ens[id]!));
      for (const [id, numText] of enRefs) {
        const numbered = ens[id]![numberedParagraph(ens[id]!)]!;
        const mark = getLines.noteMark(numText, numbered, id);
        for (const p of ens[id]!) {
          const first = p === numbered;
          const lines = getLines(p, noteWidthOf(p), first ? mark : undefined);
          for (let i = 0; i < lines.length; ) {
            const over = i === 0 ? spaceOf(p).over : 0;
            const top = ey + (begun ? 0 : separator.height) + over;
            let take = linesWithin(p, lines, i, bottom + ROUNDING - top);
            if (take === 0) {
              if (begun || ey > epage.contentTopPx) {
                newEndnotePage();
                [ey, bottom, begun] = [epage.contentTopPx, epage.contentBottomPx, false];
                continue;
              }
              take = 1; // it fits on no page
            }
            if (!begun) epage.endnoteRuleY = ey + separator.rule;
            begun = true;
            const some = lines.slice(i, i + take);
            const placed: PlacedBlock = {
              blockId: p.id,
              x: enx + indentOf(p),
              y: top,
              firstLineIndex: i,
              lines: some.map((l) => ({ ...l, y: l.y - some[0]!.y })),
            };
            if (first && i === 0 && mark.text) placed.marker = { text: mark.text, style: mark.style, x: noteMarkX(mark, placed.x, lines[0], p, noteWidthOf(p)) };
            decorate(placed, p, noteWidthOf(p), totalHeight(some));
            epage.blocks.push(placed);
            ey = top + totalHeight(some);
            i += take;
          }
          ey += spaceOf(p).under;
        }
      }
    }
  }

  // Z-order: anchored images are lifted out of the flow into a behind-text or
  // in-front-of-text layer. Both the canvas renderer and the PDF painter draw
  // blocks in array order, so the FINAL paint order IS this array order —
  // making this the single source of truth means the two renderers can never
  // drift. Block lists with no anchored images are left untouched (byte-identical
  // output for every ordinary document — no PDF drift risk). Recurses into table
  // cells (and nested tables) so behind/front layering works inside cells too.
  const reorderAnchoredLayers = (blocks: PlacedBlock[]): PlacedBlock[] => {
    for (const b of blocks) {
      if (b.table) for (const row of b.table.rows) for (const cell of row.cells) cell.blocks = reorderAnchoredLayers(cell.blocks);
    }
    // An anchored image OR shape carries the behind/front + z stacking info; both
    // share one z-space (issue #217). Returns it for whichever payload the block has.
    const anchoredLayer = (b: PlacedBlock): { behind?: boolean; front?: boolean; z?: number } | undefined =>
      b.image?.behind || b.image?.front ? b.image : b.shape?.behind || b.shape?.front ? b.shape : undefined;
    if (!blocks.some((b) => anchoredLayer(b))) return blocks;
    // Stable layer partition (behind → flow/text → front); within an anchored
    // layer, higher z paints later (on top). Flow blocks keep document order.
    const layer = (b: PlacedBlock): number => {
      const a = anchoredLayer(b);
      return a?.behind ? 0 : a?.front ? 2 : 1;
    };
    return blocks
      .map((b, i) => ({ b, i }))
      .sort((p, q) => {
        const dl = layer(p.b) - layer(q.b);
        if (dl !== 0) return dl;
        if (layer(p.b) !== 1) {
          const dz = (anchoredLayer(p.b)!.z ?? 0) - (anchoredLayer(q.b)!.z ?? 0);
          if (dz !== 0) return dz;
        }
        return p.i - q.i; // stable within a layer / equal z
      })
      .map((x) => x.b);
  };
  for (const pg of pages) pg.blocks = reorderAnchoredLayers(pg.blocks);

  // {page} tokens and the even/odd band variant pick both read the displayed
  // number (`numberOf`), not the physical index.
  for (const pg of pages) pg.label = pageNumberText(pg.number, pageSections[pg.index]!.pageNumberFormat);

  // Inline body PAGE/NUMPAGES fields: their result run carries a {page}/{pages}
  // token (the marker that tells a real field from literal text). The body is
  // laid out ONCE, so — unlike per-page header/footer bands — these tokens were
  // never substituted and would paint literally ("page {page}"). Resolve them
  // here against the final page map, paint-only: the token run is isolated by its
  // fieldId so it's its own fragment — rewrite that fragment's text, re-measure
  // its (always shorter) width, map the shorter text back onto the model range via
  // offsetMap so caret/hit-testing stay exact, and slide the rest of the line left
  // to close the gap the wider token left. Resolution is clone-on-write per line
  // (resolveBlockTokens) so it never mutates the shared line/table caches — the
  // cached {page} token survives, so the number re-resolves every pass even when
  // the cache is reused (no relayout, no painter change). Untagged literal "{page}"
  // body text is left alone (fieldId-gated).
  // PAGEREF (a cross-reference to a page) goes the same way: its run holds the number it
  // had when it was inserted.
  let pagesOfBlocks: Map<string, { num: string; from: number }[]> | null = null;
  const pageOfPlace = (at: { blockId: string; offset: number }): string | undefined => {
    if (!pagesOfBlocks) {
      const map = (pagesOfBlocks = new Map<string, { num: string; from: number }[]>());
      const visit = (blocks: PlacedBlock[], num: string): void => {
        for (const b of blocks) {
          const chunks = map.get(b.blockId) ?? [];
          chunks.push({ num, from: b.lines[0]?.fragments[0]?.startOffset ?? 0 });
          map.set(b.blockId, chunks);
          if (b.table) for (const row of b.table.rows) for (const cell of row.cells) visit(cell.blocks, num);
        }
      };
      for (const pg of pages) visit(pg.blocks, pg.label);
    }
    const chunks = pagesOfBlocks.get(at.blockId);
    return (chunks?.filter((c) => c.from <= at.offset).pop() ?? chunks?.[0])?.num;
  };
  const fieldDefs = doc.fields;
  if (fieldDefs) {
    const isPageNumField = (fid: string | undefined): boolean => {
      if (fid === undefined) return false;
      const def = fieldDefs[fid];
      const t = def && def.kind === "builtin" ? def.spec?.type : undefined;
      return t === "PAGE" || t === "NUMPAGES" || (t === "PAGEREF" && doc.bookmarks?.[(def!.spec as { bookmark: string }).bookmark]?.start != null);
    };
    const pageFieldText = (frag: InlineFragment, page: PageNumber): string => {
      const spec = fieldDefs[frag.style.fieldId!]!.spec!;
      if (spec.type !== "PAGEREF") return substituteTokens(fullPageToken(frag.text, spec), page, total());
      const at = pageOfPlace(doc.bookmarks![spec.bookmark]!.start);
      return at ?? frag.text;
    };
    const resolveLineTokens = (line: LineBox, page: PageNumber): void => {
      let dx = 0;
      for (const frag of line.fragments) {
        if (dx !== 0) frag.x += dx; // close the gap left by an earlier token on this line
        if (!isPageNumField(frag.style.fieldId)) continue;
        const sub = pageFieldText(frag, page);
        if (sub === frag.text) continue;
        const modelLen = frag.endOffset - frag.startOffset;
        const oldWidth = frag.width;
        frag.text = sub;
        frag.width = measureTextWidth(sub, charStyleToFont(frag.style)) * widthScale(frag.style) + (frag.style.letterSpacingPx ?? 0) * [...sub].length;
        // Displayed text ({page} -> "3") is shorter than the model run: collapse
        // every displayed cluster onto the field's model range so a caret lands at
        // the field's start/end, never mid-token (reuses the pretext offsetMap path).
        frag.offsetMap = Array.from({ length: sub.length + 1 }, (_v, i) => (i === sub.length ? modelLen : 0));
        dx += frag.width - oldWidth;
      }
    };
    const lineHasPageField = (line: LineBox): boolean =>
      line.fragments.some((f) => isPageNumField(f.style.fieldId));
    const resolveBlockTokens = (b: PlacedBlock, page: PageNumber): void => {
      // resolveLineTokens MUTATES fragment text/width/x/offsetMap. A placed block's
      // `lines` ALIAS cached LineBoxes (linesCache for body paragraphs, tableCache's
      // measured cells for table content), so resolving in place would bake the
      // resolved number INTO the cache. A later layout that reuses that cache
      // verbatim — e.g. a table pushed to a new page by a page break, its
      // revision+width unchanged — then keeps the stale number, because the cached
      // fragment text is already "1" (not "{page}") and substituteTokens no-ops.
      // (A column resize changes the width, busting the cache, which is why it
      // "fixed" the number — #48.) Clone-on-write: copy any line that carries a page
      // field, and its fragments, before resolving — the cached {page} token stays
      // pristine for the next pass. Lines with no page field are a no-op, so skip.
      let out: LineBox[] | null = null;
      for (let i = 0; i < b.lines.length; i++) {
        const line = b.lines[i]!;
        if (!lineHasPageField(line)) continue;
        const copy: LineBox = { ...line, fragments: line.fragments.map((f) => ({ ...f })) };
        resolveLineTokens(copy, page);
        (out ??= b.lines.slice())[i] = copy;
      }
      if (out) b.lines = out;
      if (b.table) for (const row of b.table.rows) for (const cell of row.cells) for (const cb of cell.blocks) resolveBlockTokens(cb, page);
      if (b.shape) b.shape = resolveShapeTokens(b.shape, page);
    };
    // The fields of a text box, copied as above.
    const resolveShapeTokens = (shape: PlacedShape, page: PageNumber): PlacedShape => {
      const out = { ...shape };
      if (shape.text) {
        const blocks = shape.text.blocks.map((b) => ({ ...b }));
        for (const b of blocks) resolveBlockTokens(b, page);
        out.text = { ...shape.text, blocks };
      }
      if (shape.children) out.children = shape.children.map((c) => ({ ...c, shape: resolveShapeTokens(c.shape, page) }));
      return out;
    };
    for (const pg of pages) for (const b of pg.blocks) resolveBlockTokens(b, pg);
  }

  // TOC page numbers: PAINT-ONLY decorations resolved against the final page
  // map, so they can never go stale. Layout is repeated if one turns out to need
  // a line of its own, or none (see `linesOf`).
  if (tocPlacements.size > 0) {
    const firstPageOf = new Map<string, string>(); // blockId -> displayed number
    const mapPage = (blocks: PlacedBlock[], num: string): void => {
      for (const b of blocks) {
        if (!firstPageOf.has(b.blockId)) firstPageOf.set(b.blockId, num);
        // Headings (TOC targets) can live inside table cells — recurse so their
        // page number resolves just like body paragraphs.
        if (b.table) for (const row of b.table.rows) for (const cell of row.cells) mapPage(cell.blocks, num);
      }
    };
    for (const pg of pages) mapPage(pg.blocks, pg.label);
    for (const rec of tocPlacements.values()) {
      const target = rec.para.style.tocEntry!.targetId;
      const numText = firstPageOf.get(target);
      const style = rec.para.runs[0]?.style;
      const width = numText === undefined || !style ? 0 : measureTextWidth(numText, charStyleToFont(style));
      const number = tocNumbers.of.get(rec.para.id);
      if (number) {
        if (width > number.room !== number.width > number.room) tocNumbers.moved = true;
        number.width = width;
      }
      if (numText === undefined) continue; // dangling entry: heading was deleted
      if (!style || rec.chunk.lines.length === 0) continue;
      rec.chunk.toc = {
        numText,
        numX: rec.rightEdge - width,
        lineIndex: rec.chunk.lines.length - 1,
        style,
        targetId: target,
      };
    }
  }

  // Margin-band stories: full blocks (paragraphs/images/tables) laid out per
  // page so {page}/{pages} tokens resolve. Band cache is per-relayout; the
  // substituted clones get per-page ids so prepares never collide. Each page
  // uses ITS section's bands and geometry (sections inherit doc.section bands
  // unless their patch overrides them); the First variant overrides on a
  // section's first page, the Even variant on even page NUMBERS (Word).
  if (pageSections.some((s) => BAND_KEYS.some((k) => s[k]))) {
    const bandCache = new PrepareCache();
    const sectionPages = new Map<SectionProps, number>();
    for (const s of pageSections) sectionPages.set(s, partial ? UNKNOWN : (sectionPages.get(s) ?? 0) + 1);
    paged?.place(pages);
    /** A band on its page. While it is edited it is there in full. */
    const placeBand = (band: BandLayout, topOf: typeof headerBandTop, ps: SectionProps, pg: Page, raw: boolean): PlacedBlock[] => {
      const limit = raw ? undefined : contentBoxOf(ps, shownOn(ps, pg.index, pg.number)).bandLimit;
      const cut = limit !== undefined && band.height > limit;
      const y0 = topOf(ps, cut ? limit : band.height);
      return reorderAnchoredLayers(
        (cut ? cutBand(band, limit) : band.placed).map((b) => {
          const a = band.anchors.get(b);
          return a ? { ...b, ...anchoredAt(a, ps, pg, b.x, b.y + y0) } : shiftPlaced(b, y0);
        }),
      );
    };
    for (const pg of pages) {
      const ps = pageSections[pg.index]!;
      if (sectionPages.size > 1) pg.sectionPages = sectionPages.get(ps)!;
      const cw = ps.pageWidthPx - ps.marginPx.left - ps.marginPx.right;
      const cx = ps.marginPx.left;
      const firstOfSection = isFirstOf(ps, pg.index);
      const even = pg.number % 2 === 0;
      const header = pickBand(ps, "header", firstOfSection, even);
      if (header) {
        const raw = rawBand === "header";
        const band = layoutBandCached(paged?.on(pg, "header", header.blocks) ?? header.blocks, cw, cx, pg, total(), bandCache, raw, sectionPages.get(ps)!, doc.fields, headerSheet(ps));
        pg.header = placeBand(band, headerBandTop, ps, pg, raw);
        pg.headerSource = header.source;
      }
      const footer = pickBand(ps, "footer", firstOfSection, even);
      if (footer) {
        const raw = rawBand === "footer";
        const band = layoutBandCached(paged?.on(pg, "footer", footer.blocks) ?? footer.blocks, cw, cx, pg, total(), bandCache, raw, sectionPages.get(ps)!, doc.fields, { s: ps });
        pg.footer = placeBand(band, footerBandTop, ps, pg, raw);
        pg.footerSource = footer.source;
      }
    }
  }

  if (doc.watermark) {
    const placed = new Map<SectionProps, PlacedWatermark>();
    for (const pg of pages) {
      if (doc.watermark.notOnFirst && pg.headerSource === "headerFirst") continue;
      const ps = pageSections[pg.index]!;
      if (!placed.has(ps)) placed.set(ps, placeWatermark(doc.watermark, ps));
      pg.watermark = placed.get(ps)!;
    }
  }

  const mergeFields = Object.values(doc.fields ?? {}).filter(isMergeField).map((def) => def.id);
  return {
    pages,
    ...(mergeFields.length > 0 ? { mergeFields: new Set(mergeFields) } : {}),
    pageWidthPx: sections.at(-1)!.props.pageWidthPx,
    pageHeightPx: sections.at(-1)!.props.pageHeightPx,
    marginPx: sections.at(-1)!.props.marginPx,
  };
}

/** The tree was laid out from the text as it reads, but carets, selections and marks are
 *  places in the model: give the fragments of paragraphs that differ the model's offsets.
 *  What shows a worked-out text counts as one piece, as a page number does. The lines may
 *  be in a cache, so they are copied. */
function toModelOffsets(tree: LayoutTree, ranges: References["ranges"], paged?: PagedBands): void {
  const fragment = (f: InlineFragment, differ: ShownRange[]): InlineFragment => {
    const { start, end, inRange } = modelRange(differ, f.startOffset, f.endOffset);
    if (!inRange) return { ...f, startOffset: start, endOffset: end };
    const offsetMap = Array.from({ length: f.text.length + 1 }, (_, i) => (i === f.text.length ? end - start : 0));
    return { ...f, startOffset: start, endOffset: end, offsetMap };
  };
  const visit = (blocks: PlacedBlock[] | undefined, shown = ranges): void => {
    for (const b of blocks ?? []) {
      const differ = shown.get(b.blockId);
      if (differ) {
        b.lines = b.lines.map((line) => ({
          ...line,
          fragments: line.fragments.map((f) => fragment(f, differ)),
          ...(line.emptyOffset !== undefined ? { emptyOffset: toModelOffset(differ, line.emptyOffset) } : {}),
          ...(line.trail ? { trail: line.trail.map((t) => ({ ...t, offset: toModelOffset(differ, t.offset) })) } : {}),
        }));
      }
      if (b.table) for (const row of b.table.rows) for (const cell of row.cells) visit(cell.blocks, shown);
      if (b.shape?.text) visit(b.shape.text.blocks, shown);
    }
  };
  for (const page of tree.pages) {
    visit(page.blocks);
    visit(page.header, paged?.ranges(page, "header"));
    visit(page.footer, paged?.ranges(page, "footer"));
  }
}

// ---------------------------------------------------------------------------
// Margin-band layout: simple vertical stacking (no pagination — a band that
// outgrows its margin overlaps; Word would push content instead, TODO).

type PageNumber = Pick<Page, "number" | "label">;
const PROBE_PAGE: PageNumber = { number: 999, label: "999" };

/** What stands on a page for a token. */
export const tokenShown = ({ text, spec }: Token, page: Page, pages: number): string => substituteTokens(fullPageToken(text, spec), page, pages, page.sectionPages);

/** A number of pages that isn't known, as only the first ones were laid out. */
const UNKNOWN = NaN;
const pagesText = (n: number): string => (Number.isNaN(n) ? "…" : String(n));

function substituteTokens(s: string, page: PageNumber, pages: number, sectionPages = pages): string {
  return s
    .replace(/\{page(?::(arabic|roman|Roman|alpha|Alpha))?\}/g, (_, fmt: PageNumFmt | undefined) => (fmt ? pageNumberText(page.number, fmt) : page.label))
    .replace(/\{pages\}/g, pagesText(pages))
    .replace(/\{sectionpages\}/g, pagesText(sectionPages))
    .replace(/\{date\}/g, () => new Date().toLocaleDateString())
    .replace(/\{time\}/g, () => new Date().toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" }));
}

/** All run texts in a band's blocks (paragraphs + cell paragraphs at any table
 *  nesting depth) — used to detect volatile {date}/{time} tokens that must bypass
 *  the band cache. */
function blockTexts(blocks: Block[]): string[] {
  const out: string[] = [];
  const visit = (bs: Block[]): void => {
    for (const b of bs) {
      if (b.kind === "paragraph") for (const r of b.runs) out.push(r.text);
      else if (b.kind === "table") for (const row of b.rows) for (const cell of row.cells) visit(cell.blocks);
      else if (b.kind === "shape") visitShape(b);
    }
  };
  const visitShape = (s: ShapeBlock): void => {
    if (s.text) visit(s.text.blocks);
    for (const child of s.group?.children ?? []) visitShape(child.shape);
  };
  visit(blocks);
  return out;
}

/** By the id that a paragraph has on one page: its own, and where its text differs there. */
type OnPage = Map<string, { id: string; ranges: ShownRange[] }>;

function substituteBlock(b: Block, page: PageNumber, pages: number, sectionPages: number, fields: Document["fields"], onPage: OnPage): Block {
  const subPara = (p: Paragraph): Paragraph => {
    if (!p.runs.some((r) => r.text.includes("{"))) return p;
    const id = `${p.id}@p${page.number}-${page.label}/${sectionPages}`; // per-page identity keeps the band prepare-cache honest
    const join = activeJoins.get(p.id);
    if (join) activeJoins.set(id, join);
    activeSpaces.set(id, spaceOf(p));
    const ranges: ShownRange[] = [];
    let at = 0;
    const runs = p.runs.map((r) => {
      const spec = r.style.fieldId ? fields?.[r.style.fieldId]?.spec : undefined;
      const text = r.text.replace(TOKEN, (token, start: number) => {
        const shown = substituteTokens(fullPageToken(token, spec), page, pages, sectionPages);
        ranges.push({ start: at + start, end: at + start + token.length, text: shown });
        return shown;
      });
      at += r.text.length;
      return { ...r, text };
    });
    onPage.set(id, { id: p.id, ranges });
    return { ...p, id, runs };
  };
  const sub = (inner: Block): Block => substituteBlock(inner, page, pages, sectionPages, fields, onPage);
  // The text of a text box is on the page as much as the text around it.
  const subShape = (s: ShapeBlock): ShapeBlock => ({
    ...s,
    ...(s.text ? { text: { ...s.text, blocks: s.text.blocks.map(sub) as Paragraph[] } } : {}),
    ...(s.group ? { group: { ...s.group, children: s.group.children.map((c) => ({ ...c, shape: subShape(c.shape) })) } } : {}),
  });
  if (b.kind === "paragraph") return subPara(b);
  if (b.kind === "shape") return subShape(b);
  if (b.kind === "table") {
    return {
      ...b,
      rows: b.rows.map((row) => ({
        ...row,
        cells: row.cells.map((cell) => ({
          ...cell,
          blocks: cell.blocks.map(sub),
        })),
      })),
    };
  }
  return b;
}

/** What is placed gets its own ids and the model's offsets back, or no caret and no mark would find
 *  its place there. The lines may be in a cache, so they are copied. */
function backToModel(blocks: PlacedBlock[], onPage: OnPage): void {
  for (const b of blocks) {
    const own = onPage.get(b.blockId);
    if (own) {
      const { id, ranges } = own;
      const place = (offset: number): number => modelRange(ranges, offset, offset).start;
      b.blockId = id;
      b.lines = b.lines.map((line) => ({
        ...line,
        fragments: line.fragments.map((f) => {
          const [startOffset, endOffset] = [place(f.startOffset), place(f.endOffset)];
          const offsetMap = Array.from({ length: f.text.length + 1 }, (_, i) =>
            i === f.text.length ? endOffset - startOffset : Math.max(0, toModelOffset(ranges, f.startOffset + (f.offsetMap?.[i] ?? i)) - startOffset));
          return { ...f, blockId: id, startOffset, endOffset, ...(offsetMap.some((o, i) => o !== i) ? { offsetMap } : {}) };
        }),
        ...(line.emptyOffset !== undefined ? { emptyOffset: place(line.emptyOffset) } : {}),
        ...(line.trail ? { trail: line.trail.map((t) => ({ ...t, offset: place(t.offset) })) } : {}),
      }));
    }
    if (b.table) for (const row of b.table.rows) for (const cell of row.cells) backToModel(cell.blocks, onPage);
    if (b.shape) shapesBack(b.shape, onPage);
  }
}

function shapesBack(shape: PlacedShape, onPage: OnPage): void {
  if (shape.text) backToModel(shape.text.blocks, onPage);
  for (const child of shape.children ?? []) shapesBack(child.shape, onPage);
}

/** A header or footer from its top on. `anchors` are its pictures and shapes in front of or behind
 *  the text: they stand on the page, so they are placed there. */
interface BandLayout {
  placed: PlacedBlock[];
  height: number;
  /** The pictures and shapes that text runs beside. They take no height. */
  beside: Set<PlacedBlock>;
  anchors: Map<PlacedBlock, Standing>;
}

/** The page that a header or footer is for. `top`: where it begins there, if that is known before. */
interface Sheet {
  s: SectionProps;
  top?: number | undefined;
}

function layoutBand(
  blocks: Block[],
  width: number,
  originX: number,
  page: PageNumber,
  pageCount: number,
  bandCache: PrepareCache,
  rawMode: boolean,
  sectionPages = pageCount,
  fields?: Document["fields"],
  sheet?: Sheet,
): BandLayout {
  const getBandLines: GetLines = Object.assign((p: Paragraph, w: number) => paragraphLines(p, w, bandCache), { longestWord: longestWordIn(bandCache), noteMark });
  const placed: PlacedBlock[] = [];
  const anchors: BandLayout["anchors"] = new Map();
  const beside = new Set<PlacedBlock>();
  /** Those of them that this column's text stands beside; `inner` is how far they go into it. */
  const floats: { side: "left" | "right"; inner: number; top: number; bottom: number }[] = [];
  const standAt = (y: number): typeof floats => floats.filter((f) => f.bottom > y && f.top < y + FLOAT_GUTTER);
  /** What those that stand at `y` take from the left and the right of the band. */
  const taken = (side: "left" | "right"): number => standAt(y).reduce((px, f) => (f.side === side ? Math.max(px, f.inner + FLOAT_GUTTER) : px), 0);
  const runBeside = (x: number, top: number, b: ImageBlock | ShapeBlock): void => {
    const side = x + b.widthPx / 2 > width / 2 ? "right" : "left";
    const inner = side === "left" ? x + b.widthPx : width - x;
    if (inner > 0) floats.push({ side, inner, top, bottom: top + b.heightPx });
  };
  let y = 0;
  joinBoxes(blocks);
  spaceParagraphs(blocks);
  const onPage: OnPage = new Map();
  for (const original of blocks) {
    const b = rawMode ? original : substituteBlock(original, page, pageCount, sectionPages, fields, onPage);
    const standing = b.kind === "image" || b.kind === "shape" ? standingOf(b) : undefined;
    if (b.kind === "paragraph") {
      y += spaceAbove(b);
      const roomHere = (): number => width - taken("left") - taken("right") - b.style.indentLeftPx - (b.style.indentRightPx ?? 0);
      // Too narrow for text: below the first of them that ends.
      while (roomHere() < BESIDE_MIN_PX && standAt(y).length > 0) y = Math.min(...standAt(y).map((f) => f.bottom));
      const room = roomHere();
      const lines = getBandLines(b, room);
      const bandPara: PlacedBlock = { blockId: b.id, x: originX + taken("left") + b.style.indentLeftPx, y, firstLineIndex: 0, lines };
      decorate(bandPara, b, room, totalLinesHeight(lines));
      placed.push(bandPara);
      y += totalLinesHeight(lines) + spaceBelow(b);
    } else if ((b.kind === "image" || b.kind === "shape") && standing) {
      // It takes no room.
      const layer = { z: standing.z ?? 0, ...(standing.behind ? { behind: true } : { front: true }) };
      const float: PlacedBlock = { blockId: b.id, x: originX, y, firstLineIndex: 0, lines: [] };
      if (b.kind === "shape") float.shape = { ...placedShapeOf(b), ...layer };
      else float.image = { src: b.src, width: b.widthPx, height: b.heightPx, ...layer, ...(b.crop ? { crop: b.crop } : {}), ...(b.rotation ? { rotation: b.rotation } : {}) };
      anchors.set(float, standing);
      placed.push(float);
      if (b.wrap === "square") {
        beside.add(float);
        const top = standing.relFromV === "paragraph" || standing.relFromV === "line" ? 0 : sheet?.top;
        if (sheet && top !== undefined) {
          const at = anchoredAt(standing, sheet.s, { heightPx: sheet.s.pageHeightPx, marginPx: sheet.s.marginPx }, originX, top + y);
          runBeside(at.x - originX, at.y - top, b);
        }
      }
    } else if ((b.kind === "image" || b.kind === "shape") && b.wrap === "square" && b.align !== "center") {
      const x = b.align === "right" ? width - b.widthPx - taken("right") : taken("left");
      const block: PlacedBlock = { blockId: b.id, x: originX + x, y, firstLineIndex: 0, lines: [] };
      if (b.kind === "shape") block.shape = placedShapeOf(b);
      else block.image = { src: b.src, width: b.widthPx, height: b.heightPx, ...(b.crop ? { crop: b.crop } : {}), ...(b.rotation ? { rotation: b.rotation } : {}) };
      beside.add(block);
      runBeside(x, y, b);
      placed.push(block);
    } else if (b.kind === "image") {
      const slack = width - b.widthPx;
      const x = originX + (b.align === "center" ? slack / 2 : b.align === "right" ? slack : 0);
      const line = objectLine(b, b.heightPx);
      y += spaceOf(b).over;
      placed.push({
        blockId: b.id,
        x,
        y: y + line.top,
        firstLineIndex: 0,
        lines: [],
        image: { src: b.src, width: b.widthPx, height: b.heightPx, ...(line.cut ? { clip: { x, y, width: b.widthPx, height: line.height } } : {}), ...(b.crop ? { crop: b.crop } : {}), ...(b.rotation ? { rotation: b.rotation } : {}) },
      });
      y += line.height + spaceOf(b).under;
    } else if (b.kind === "equation") {
      const box = eqBox(b, width);
      const align = b.align ?? "center";
      const slack = Math.max(0, width - box.width);
      const x = originX + (align === "center" ? slack / 2 : align === "right" ? slack : 0);
      const line = objectLine(b, box.ascent, box.descent);
      y += spaceOf(b).over;
      placed.push({ blockId: b.id, x, y: y + line.top, firstLineIndex: 0, lines: [], equation: { box, width: box.width, height: box.ascent + box.descent, baseline: box.ascent } });
      y += line.height + spaceOf(b).under;
    } else if (b.kind === "custom") {
      const h = measureCustom(b, width);
      const line = objectLine(b, h);
      y += spaceOf(b).over;
      placed.push({ blockId: b.id, x: originX, y: y + line.top, firstLineIndex: 0, lines: [], custom: { customType: b.customType, data: b.data, width, height: h } });
      y += line.height + spaceOf(b).under;
    } else if (b.kind === "shape") {
      const slack = width - b.widthPx;
      const x = originX + (b.align === "center" ? slack / 2 : b.align === "right" ? slack : 0);
      const line = objectLine(b, b.heightPx);
      y += spaceOf(b).over;
      placed.push({ blockId: b.id, x, y: y + line.top, firstLineIndex: 0, lines: [], shape: placedShapeOf(b) });
      y += line.height + spaceOf(b).under;
    } else {
      const m = measureTable(b, width, getBandLines, EMPTY_LIST_CTX, activeStandOut);
      placed.push(placeTable(b, m.rows, m.colWidths, originX + m.xOffset, y, m.tableWidth, 0, EMPTY_LIST_CTX));
      y += m.height;
    }
  }
  backToModel(placed, onPage);
  return { placed, height: y, beside, anchors };
}

/** What of a band lies above `limit`. */
function cutBand({ placed, beside }: BandLayout, limit: number): PlacedBlock[] {
  return placed.flatMap((b) => (isFloating(b) || beside.has(b) ? [b] : cutBlock(b, limit)));
}

function cutBlock(b: PlacedBlock, limit: number): PlacedBlock[] {
  const fits = (bottom: number): boolean => bottom <= limit + 0.5;
  if (b.lines.length > 0) {
    const lines = b.lines.filter((l) => fits(b.y + l.y + l.height));
    if (lines.length === b.lines.length) return [b];
    if (lines.length === 0) return [];
    const { bottom: _, ...borders } = b.paraDecor?.borders ?? {};
    const decor = b.paraDecor && { ...b.paraDecor, height: lines.at(-1)!.y + lines.at(-1)!.height, borders, ...(b.paraDecor.pad ? { pad: { ...b.paraDecor.pad, bottom: 0 } } : {}) };
    return [{ ...b, lines, ...(decor ? { paraDecor: decor } : {}) }];
  }
  if (b.table) {
    const { table } = b;
    if (fits(table.y + table.height)) return [b];
    // A cell goes on to where the band is cut, whether that is within its row or below one that it is merged with.
    const rows = table.rows
      .filter((r) => r.y < limit - 1)
      .map((r) => ({ ...r, height: Math.min(r.height, limit - r.y), cells: r.cells.map((c) => (fits(c.y + c.height) ? c : cutCell(c, limit))) }));
    return rows.length > 0 ? [{ ...b, table: { ...table, rows, height: rows.at(-1)!.y + rows.at(-1)!.height - table.y } }] : [];
  }
  if (b.image && b.y < limit) return [{ ...b, image: { ...b.image, clip: { x: b.x, y: b.y, width: b.image.width, height: Math.min(b.image.height, limit - b.y) } } }];
  return fits(b.y + ((b.shape ?? b.equation ?? b.custom)?.height ?? 0)) ? [b] : [];
}

function cutCell(cell: PlacedTableCell, limit: number): PlacedTableCell {
  const height = limit - cell.y;
  const clip = cell.contentClip ?? { x: cell.x, y: cell.y, width: cell.width, height };
  // Vertical text has a frame of its own, so it is only clipped.
  return { ...cell, height, contentClip: { ...clip, height: Math.min(clip.height, limit - clip.y) }, blocks: cell.rotation ? cell.blocks : cell.blocks.flatMap((b) => cutBlock(b, limit)) };
}

/** Default wps:bodyPr text insets in px — the padding between the shape box and
 *  its text body (lIns/rIns 91440 EMU, tIns/bIns 45720 EMU, ÷ 9525 EMU/px). */
const SHAPE_TEXT_INSET_X = 9.6;
const SHAPE_TEXT_INSET_Y = 4.8;
/** Word's largest page, in px. */
const MAX_INSET = 2112;

/** The bottom of the last PAINTED content in a laid-out band (shape text sub-flow):
 *  the deepest line/object bottom, in the band's local frame. Unlike the band's
 *  returned height it excludes trailing paragraph spacing (which paints nothing), so
 *  the overflow check doesn't fire on a box whose glyphs actually fit. */
function bandContentBottom(blocks: PlacedBlock[]): number {
  let bottom = 0;
  for (const pb of blocks) {
    for (const l of pb.lines) bottom = Math.max(bottom, pb.y + l.y + l.height);
    if (pb.image) bottom = Math.max(bottom, pb.y + pb.image.height);
    if (pb.shape) bottom = Math.max(bottom, pb.y + pb.shape.height);
    if (pb.equation) bottom = Math.max(bottom, pb.y + pb.equation.height);
    if (pb.table) for (const row of pb.table.rows) for (const cell of row.cells) bottom = Math.max(bottom, bandContentBottom(cell.blocks));
  }
  return bottom;
}

/** Build the PlacedShape payload for a shape block (shared by the main flow layout
 *  and the band/cell layout paths). `width`/`height` default to the block's box but
 *  can be overridden when a cell scales the shape down to fit. */
function placedShapeOf(sb: ShapeBlock, width = sb.widthPx, height = sb.heightPx): PlacedShape {
  const shape: PlacedShape = { preset: sb.geometry.preset, width, height };
  // Group container (wpg:wgp): map each child's local rect from the child coordinate
  // space (childOffset/childExtent) into this box (width×height) — so resizing the
  // group scales the members — and place it recursively (nested groups just recurse).
  if (sb.group) {
    const g = sb.group;
    const sx = g.childExtentXPx > 0 ? width / g.childExtentXPx : 1;
    const sy = g.childExtentYPx > 0 ? height / g.childExtentYPx : 1;
    shape.children = g.children.map((c) => {
      const cw = c.shape.widthPx * sx;
      const ch = c.shape.heightPx * sy;
      return {
        x: (c.xPx - g.childOffsetXPx) * sx,
        y: (c.yPx - g.childOffsetYPx) * sy,
        shape: placedShapeOf(c.shape, cw, ch),
      };
    });
    // The group as a whole can be rotated (a:xfrm@rot on wpg:grpSpPr); the painters
    // rotate the whole child cluster about the group-box center.
    if (sb.rotation) shape.rotation = sb.rotation;
    return shape;
  }
  if (sb.geometry.custom) shape.custom = sb.geometry.custom;
  if (sb.geometry.adjust) shape.adjust = sb.geometry.adjust;
  if (sb.fill) shape.fill = sb.fill;
  if (sb.stroke) shape.stroke = sb.stroke;
  if (sb.rotation) shape.rotation = sb.rotation;
  // Text box body (editable for a top-level shape, read-only when cell-nested,
  // #235): lay the paragraphs out as a fixed-width sub-flow inside the box (minus
  // its insets), reusing the band/cell sub-flow layout, then place them as its anchor
  // says; without one they are centered, as the export says of such a box. Coords stay LOCAL
  // to the shape box; painters translate into place. When the text is taller than
  // the box it's hard-clipped — flag `overflow` so the canvas painter can show an
  // indicator (F3), since there's no shrink-to-fit / auto-grow.
  if (sb.text && sb.text.blocks.length > 0) {
    const { insetsPx, anchor = "ctr" } = sb.text;
    const inset = (v: number | undefined, usual: number): number => (v !== undefined && Number.isFinite(v) ? Math.max(-MAX_INSET, Math.min(MAX_INSET, v)) : usual);
    const left = inset(insetsPx?.left, SHAPE_TEXT_INSET_X);
    const top = inset(insetsPx?.top, SHAPE_TEXT_INSET_Y);
    const bottom = inset(insetsPx?.bottom, SHAPE_TEXT_INSET_Y);
    const innerW = Math.max(1, width - left - inset(insetsPx?.right, SHAPE_TEXT_INSET_X));
    const { placed, height: textH, anchors } = layoutBand(sb.text.blocks, innerW, 0, PROBE_PAGE, 1, new PrepareCache(), true);
    for (const [b, a] of anchors) {
      b.x += a.offsetXPx;
      b.y += a.offsetYPx;
    }
    const spare = Math.max(0, height - top - bottom - textH);
    const offsetY = top + (anchor === "ctr" ? spare / 2 : anchor === "b" ? spare : 0);
    // Overflow = the PAINTED text is clipped by the box (painters clip to the full box,
    // [0, height]). Measure the last painted line's bottom — not `textH`, which also
    // counts trailing paragraph spacing that paints nothing — so a box whose glyphs fit
    // (but whose text height, incl. that spacing, exceeds the box) shows no false
    // indicator. The epsilon absorbs float noise at the edge.
    const clipped = offsetY + bandContentBottom(placed) > height + 0.5;
    shape.text = { blocks: placed, offsetX: left, offsetY, ...(clipped ? { overflow: true } : {}) };
  }
  return shape;
}

function shiftPlaced(p: PlacedBlock, dy: number): PlacedBlock {
  const out: PlacedBlock = { ...p, y: p.y + dy };
  if (p.image?.clip) out.image = { ...p.image, clip: { ...p.image.clip, y: p.image.clip.y + dy } };
  if (p.table) {
    out.table = {
      ...p.table,
      y: p.table.y + dy,
      rows: p.table.rows.map((row) => ({
        ...row,
        y: row.y + dy,
        cells: row.cells.map((cell) => ({
          ...cell,
          y: cell.y + dy,
          ...(cell.contentClip ? { contentClip: { ...cell.contentClip, y: cell.contentClip.y + dy } } : {}),
          // The blocks of a turned cell stand by its origin.
          ...(cell.rotation ? { rotation: { ...cell.rotation, originY: cell.rotation.originY + dy } } : { blocks: cell.blocks.map((cb) => shiftPlaced(cb, dy)) }),
        })),
      })),
    };
  }
  return out;
}

// ---------------------------------------------------------------------------
// Tables: equal column widths, padded cells of stacked paragraphs, atomic on
// the page. TODO: row-level page breaking for long tables.

// Cell inner padding. Word's default cell margins (TableNormal) are 0 top/bottom
// and 108 twips (~7.2px) left/right — vertical is NOT symmetric with horizontal,
// so a single-line row is only as tall as its line, not line + fixed pad. The
// importer resolves the w:tcMar/w:tblCellMar cascade onto cell.margin; cells
// without one (native/programmatic tables) fall back to these Word defaults.
const DEFAULT_CELL_MARGIN = { top: 0, right: 7.2, bottom: 0, left: 7.2 } as const;
const cellMargin = (c: TableCell): { top: number; right: number; bottom: number; left: number } =>
  c.margin ?? DEFAULT_CELL_MARGIN;

/** The margins above and below the content in every row. As in Word, the cells of a row share the
 *  largest that one of them has, or a merged cell that reaches into the row. */
export const rowMargins = (t: TableBlock): { top: number; bottom: number }[] => {
  const all = t.rows.map(() => ({ top: 0, bottom: 0 }));
  t.rows.forEach((row, ri) => {
    for (const cell of row.cells) {
      const { top, bottom } = cellMargin(cell);
      for (const m of all.slice(ri, ri + Math.max(1, cell.rowSpan ?? 1))) {
        m.top = Math.max(m.top, top);
        m.bottom = Math.max(m.bottom, bottom);
      }
    }
  });
  return all;
};

// ---------------------------------------------------------------------------
// Autofit (content-driven) column sizing — only exercised when a table's
// widthMode is "autofitContents"/"autofitWindow". The fixed path (the default)
// never touches any of this.

/** A column's content-width demand: `min` = it cannot be painted narrower than
 *  this without clipping its widest unbreakable token; `max` = its natural width
 *  if nothing wraps. */
interface ColMinMax {
  min: number;
  max: number;
  /** What of it are the margins of the cells. */
  pad: number;
  /** Its part of the table's width, where the document sets one in percent. */
  share?: number;
}

/** The parts of a line are added up and taken away again to see whether they fit, which must not
 *  fail by the last digit where a column is exactly as wide as its text. */
const FIT = 0.01;

/** The lines of a paragraph at a width, and the least width that no word of it is cut at. */
interface GetLines {
  (p: Paragraph, width: number, mark?: NoteMark): LineBox[];
  longestWord(p: Paragraph): number;
  noteMark(text: string, p: Paragraph, id: string): NoteMark;
}
const longestWordIn = (cache: PrepareCache) => (p: Paragraph): number => Math.max(0, ...cache.get(p).map(longestWord)) + FIT;

/** Width pretext lays the paragraph out at when we want it effectively
 *  unwrapped (one line per hard break) — its natural max content width. */
const AUTOFIT_NATURAL_W = 1_000_000;
/** Floor a solved column at this px so an empty/degenerate column never collapses. */
const AUTOFIT_MIN_COL = 16;

/** Content width of a laid-out line = Σ fragment widths. Alignment-independent
 *  (we sum widths rather than read fragment x), so a centered/right cell measures
 *  the same as a left one. Tab gaps (gapBefore) are not captured — a known minor
 *  gap for tab-heavy autofit cells. */
function lineContentWidth(l: LineBox): number {
  let w = 0;
  for (const f of l.fragments) w += f.width;
  return w;
}

/** The width of the paragraph when nothing wraps. */
function naturalExtent(p: Paragraph, getLines: GetLines): number {
  let m = 0;
  for (const l of getLines(p, AUTOFIT_NATURAL_W)) m = Math.max(m, lineContentWidth(l));
  return m + FIT;
}

/** Content min/max of one cell BLOCK, in column-width terms (paragraph indents
 *  count toward the required column width; images are treated as unbreakable;
 *  nested tables contribute their own solved-grid min/max). */
function blockMinMax(
  b: Block,
  listCtx: CellListCtx,
  getLines: GetLines,
  available: number,
): Pick<ColMinMax, "min" | "max"> {
  if (b.kind === "paragraph") {
    const indent = b.style.indentLeftPx + listCtx.indentOf(b) + (b.style.indentRightPx ?? 0);
    const number = Math.max(0, activeInLine.get(b.id)?.width ?? 0);
    return {
      min: getLines.longestWord(b) + indent + number,
      max: naturalExtent(b, getLines) + indent + number,
    };
  }
  if (b.kind === "image") {
    // Anchored images are out of flow; in-flow images are unbreakable blocks
    // (the renderer scales them DOWN if a column ends up narrower, so this never
    // forces an overflow — it only expresses the natural-size preference).
    if (b.anchor) return { min: 0, max: 0 };
    return { min: b.widthPx, max: b.widthPx };
  }
  // A drawing shape is an unbreakable box, like an in-flow image.
  if (b.kind === "shape") return { min: b.widthPx, max: b.widthPx };
  if (b.kind === "equation") {
    const w = eqBox(b).width;
    return { min: w, max: w };
  }
  // A custom block is atomic and flexes to the content width — it exerts no
  // column-width demand (like an anchored image).
  if (b.kind === "custom") return { min: 0, max: 0 };
  const cols = autofitColMinMax(b, listCtx, getLines, available);
  return { min: cols.reduce((s, c) => s + c.min, 0), max: naturalTableWidth(cols, available) };
}

/** The line of an object in a cell. `scale`: what it is made smaller by to fit. */
function cellObjectLine(b: ImageBlock | ShapeBlock | EquationBlock | CustomBlock, width: number, scale = 1): ObjectLine {
  if (b.kind === "custom") return objectLine(b, measureCustom(b, width));
  if (b.kind !== "equation") return objectLine(b, b.heightPx * scale);
  const box = eqBox(b);
  return objectLine(b, box.ascent, box.descent);
}

/** Content min/max of a whole cell: the widest block sets each (cell blocks stack
 *  vertically), plus L/R padding. A preferred width (w:tcW) is what the cell wants instead, or
 *  its share in percent. As in Word it is not the least. */
function cellMinMax(
  cell: TableCell,
  listCtx: CellListCtx,
  getLines: GetLines,
  available: number,
  /** The height that vertical text in it is broken to. */
  high: number,
): ColMinMax {
  const mgn = cellMargin(cell);
  const pad = mgn.left + mgn.right;
  const pref = cell.preferredWidth;
  const share = pref?.type === "pct" ? { share: pref.px } : {};
  const rot = cellRotation(cell.textDirection);
  if (rot) {
    // Vertical-text cell: its column demand is the stack of line heights (the page
    // WIDTH after rotation), independent of the column width — so min === max (the
    // text doesn't wrap into the column). The text LENGTH lands on the row height.
    let cross = 0;
    for (const b of cell.blocks) {
      if (b.kind === "paragraph") {
        cross += spaceAbove(b) + totalLinesHeight(getLines(b, Math.max(8, high - b.style.indentLeftPx - listCtx.indentOf(b) - (b.style.indentRightPx ?? 0)))) + spaceBelow(b);
      } else if (b.kind === "table") {
        cross += measureTable(b, available, getLines, listCtx).height;
      } else if (!((b.kind === "image" || b.kind === "shape") && b.anchor)) {
        const { over, under } = spaceOf(b);
        cross += over + cellObjectLine(b, available).height + under;
      }
    }
    const w = Math.max(cross + pad, pref?.type === "abs" ? pref.px : 0);
    return { min: w, max: w, pad, ...share };
  }
  let min = 0;
  let max = 0;
  for (const b of cell.blocks) {
    const mm = blockMinMax(b, listCtx, getLines, available);
    if (mm.min > min) min = mm.min;
    if (mm.max > max) max = mm.max;
  }
  min += pad;
  max += pad;
  if (pref?.type === "abs") max = Math.max(min, pref.px);
  return { min, max, pad, ...share };
}

/** Push `demand` into a group of columns, growing each proportionally to its
 *  current width (so wider columns absorb more), but never shrinking. */
function distributeDemand(arr: number[], cols: number[], demand: number): void {
  let cur = 0;
  for (const c of cols) cur += arr[c]!;
  if (demand <= cur) return;
  const extra = demand - cur;
  let wsum = 0;
  for (const c of cols) wsum += arr[c]! + 1;
  for (const c of cols) arr[c]! += extra * ((arr[c]! + 1) / wsum);
}

/** Per-column {min,max} for a table, walking the span-aware grid exactly like
 *  the height pass: span-1 cells set their column directly; spanning cells are
 *  deferred and their demand distributed across the columns they cover. */
function autofitColMinMax(
  t: TableBlock,
  listCtx: CellListCtx,
  getLines: GetLines,
  available: number,
): ColMinMax[] {
  const ncols = effectiveFractions(t).length;
  const colMin = new Array<number>(ncols).fill(0);
  const colMax = new Array<number>(ncols).fill(0);
  const pads = new Array<number>(ncols).fill(0);
  const shares = new Array<number>(ncols).fill(0);
  const spans: { cols: number[]; mm: ColMinMax }[] = [];
  const rowsRemaining = new Array<number>(ncols).fill(0);
  for (const [ri, row] of t.rows.entries()) {
    let col = 0;
    for (const cell of row.cells) {
      while (col < ncols && rowsRemaining[col]! > 0) col++;
      const span = Math.max(1, cell.colSpan ?? 1);
      const rowSpan = Math.max(1, cell.rowSpan ?? 1);
      const colStart = col;
      const mm = cellMinMax(cell, listCtx, getLines, available, makesRoom(t.rows, ri, cell) ? VERTICAL_MAX_PX : AUTOFIT_NATURAL_W);
      if (span === 1) {
        if (colStart < ncols) {
          if (mm.min > colMin[colStart]!) colMin[colStart] = mm.min;
          if (mm.max > colMax[colStart]!) colMax[colStart] = mm.max;
          pads[colStart] = Math.max(pads[colStart]!, mm.pad);
          shares[colStart] = Math.max(shares[colStart]!, mm.share ?? 0);
        }
      } else {
        const cols: number[] = [];
        for (let k = 0; k < span && colStart + k < ncols; k++) cols.push(colStart + k);
        if (cols.length > 0) spans.push({ cols, mm });
      }
      if (rowSpan > 1) for (let k = 0; k < span && colStart + k < ncols; k++) rowsRemaining[colStart + k] = rowSpan;
      col = colStart + span;
    }
    for (let c = 0; c < ncols; c++) if (rowsRemaining[c]! > 0) rowsRemaining[c]!--;
  }
  // Narrower spans first, so a 2-col span settles before a 3-col span layered on it.
  spans.sort((a, b) => a.cols.length - b.cols.length);
  for (const s of spans) {
    distributeDemand(colMin, s.cols, s.mm.min);
    distributeDemand(colMax, s.cols, s.mm.max);
    // The columns without a share of their own get what the others leave of this one.
    const open = s.cols.filter((c) => shares[c] === 0);
    const left = (s.mm.share ?? 0) - s.cols.reduce((sum, c) => sum + shares[c]!, 0);
    const wide = open.reduce((sum, c) => sum + colMax[c]!, 0);
    if (left > 0) for (const c of open) shares[c] = left * (wide > 0 ? colMax[c]! / wide : 1 / open.length);
  }
  const out: ColMinMax[] = [];
  for (let c = 0; c < ncols; c++) {
    const min = Math.max(AUTOFIT_MIN_COL, colMin[c]!);
    out.push({ min, max: Math.max(min, colMax[c]!), pad: Math.min(min, pads[c]!), ...(shares[c]! > 0 ? { share: shares[c]! } : {}) });
  }
  return out;
}

/** How wide a table is when nothing wraps: wide enough that every column has its natural width
 *  with its share, and those without one with what is left. */
function naturalTableWidth(perCol: ColMinMax[], available: number): number {
  const rest = perCol.reduce((sum, c) => sum + (c.share ? 0 : c.max), 0);
  const left = 1 - perCol.reduce((sum, c) => sum + (c.share ?? 0), 0);
  if (left === 1) return rest;
  return Math.max(rest === 0 ? 0 : left > 0.001 ? rest / left : available, ...perCol.map((c) => (c.share ? c.max / c.share : 0)));
}

/** Solve final column widths from per-column min/max and the available width.
 *  CSS automatic-table-layout rules; "autofitWindow" always fills `available`,
 *  "autofitContents" lets the table end up narrower. */
function solveColumns(perCol: ColMinMax[], available: number, mode: "autofitContents" | "autofitWindow", room = available): number[] {
  const ncols = perCol.length;
  if (ncols === 0) return [];
  const min = perCol.map((c) => c.min);
  const max = perCol.map((c) => c.max);
  const sumMin = min.reduce((s, v) => s + v, 0);
  const sumMax = max.reduce((s, v) => s + v, 0);
  if (sumMin >= available) {
    if (sumMin <= room) return min;
    // As in Word, words are cut only when they don't fit all together: each column gives up the
    // same part of what it has besides its margins.
    const pads = perCol.reduce((s, c) => s + c.pad, 0);
    return pads < room ? perCol.map((c) => c.pad + ((c.min - c.pad) * (room - pads)) / (sumMin - pads)) : min.map((m) => (m * room) / sumMin);
  }
  if (perCol.some((c) => c.share)) {
    const width = mode === "autofitWindow" ? available : Math.min(available, Math.max(sumMin, naturalTableWidth(perCol, available)));
    return solveShares(perCol, width);
  }
  if (sumMax <= available) {
    if (mode === "autofitWindow") {
      const slack = available - sumMax;
      const wsum = sumMax > 0 ? sumMax : ncols;
      return max.map((m) => m + slack * ((sumMax > 0 ? m : 1) / wsum));
    }
    return max.slice();
  }
  const slack = available - sumMin;
  const span = sumMax - sumMin;
  return min.map((mn, i) => mn + (span > 0 ? slack * ((max[i]! - mn) / span) : slack / ncols));
}

/** Columns with shares of `width`, at least as wide as their longest words. What the shares leave
 *  is for the others, and without any they take all of it. */
function solveShares(perCol: ColMinMax[], width: number): number[] {
  const others = perCol.filter((c) => !c.share);
  let left = 1;
  const shares = perCol.map((c) => {
    const share = Math.min(left, c.share ?? 0);
    left -= share;
    return share;
  });
  const pinned = new Set<number>();
  for (;;) {
    const open = perCol.map((_, i) => i).filter((i) => perCol[i]!.share && !pinned.has(i));
    const least = others.reduce((sum, c) => sum + c.min, 0);
    const taken = [...pinned].reduce((sum, i) => sum + perCol[i]!.min, 0);
    const sum = open.reduce((s, i) => s + shares[i]!, 0);
    // What the open ones have together: their shares, unless others need or leave more.
    const all = Math.min(width - taken - least, others.length > 0 ? sum * width : Infinity);
    const of = (i: number): number => (sum > 0 ? (all * shares[i]!) / sum : 0);
    const short = open.filter((i) => of(i) < perCol[i]!.min - 0.001);
    if (short.length > 0) {
      short.forEach((i) => pinned.add(i));
      continue;
    }
    const rest = solveColumns(others, width - taken - (open.length > 0 ? all : 0), "autofitWindow");
    return perCol.map((c, i) => (!c.share ? rest.shift()! : pinned.has(i) ? c.min : of(i)));
  }
}

type MeasuredCellItem =
  // `from`: lines of it on the pages before; `closing`: takes no room; `wrap`: vertical text, which is broken to the height that its rows get
  | { kind: "para"; block: Paragraph; lines: LineBox[]; from?: number; closing?: true; wrap?: (width: number) => LineBox[] }
  | { kind: "image"; block: ImageBlock; width: number; height: number; line: ObjectLine } // scaled to fit the cell
  | { kind: "shape"; block: ShapeBlock; width: number; height: number; line: ObjectLine } // scaled to fit the cell
  | { kind: "equation"; block: EquationBlock; box: MathBox; width: number; height: number; line: ObjectLine }
  | { kind: "custom"; block: CustomBlock; width: number; height: number; line: ObjectLine }
  | { kind: "table"; block: TableBlock; rows: MeasuredRow[]; colWidths: number[]; height: number; tableWidth: number; xOffset: number; from?: number }; // `from`: the row that `rows` begins with

interface MeasuredCell {
  cell: TableCell;
  items: MeasuredCellItem[];
  /** With `top` and `bottom`. */
  height: number;
  /** The margins above and below the content: as in Word, the largest of the cells in the row. */
  top: number;
  bottom: number;
  /** Rendered width — colSpan cells cover several columns. */
  width: number;
  /** First grid column this cell occupies (accounts for rowspan holes above). */
  colStart: number;
  /** Vertical merge: rows this cell covers (1 = normal). */
  rowSpan: number;
  /** Vertical text (w:textDirection): the cell's content is laid out in a swapped
   *  frame and is painted rotated 90°. Absent = horizontal. */
  rot?: CellRot;
  rowRoom?: number[];
  /** A merged cell that goes on in a later chunk: the row it began in. */
  originRow?: number;
  /** A part of a cell in a row that is divided between pages. */
  part?: true;
}
interface MeasuredRow {
  cells: MeasuredCell[];
  /** With the line above it, as in Word. */
  height: number;
  /** The room of the line above it, without what lies in the top margins of the cells. */
  line: number;
  /** The thickness of that line. */
  drawn: number;
  /** That of the line below it, which counts where no row follows. */
  under: number;
  /** The height without what a merged cell needs that ends in it. */
  own: number;
  /** The least height the document sets (w:trHeight), with the line above and the margins. 0 without one. */
  min: number;
  /** The margins above and below the content of its cells. */
  margins: number;
}

/** Vertical-text rotation a cell's w:textDirection requests, or null for the
 *  default horizontal flow. `tbRl` (top→bottom, columns right→left) and the
 *  East-Asian upright variants `tbRlV`/`tbLrV` rotate the text 90° CLOCKWISE;
 *  `btLr` (bottom→top, columns left→right) rotates 90° COUNTER-CLOCKWISE. The
 *  upright `*V` variants degrade to the same 90° rotation (no per-glyph
 *  uprighting); `lrTb`/`lrTbV` stay horizontal. */
type CellRot = "cw" | "ccw";
function cellRotation(dir: TableCell["textDirection"]): CellRot | null {
  switch (dir) {
    case "tbRl":
    case "tbRlV":
    case "tbLrV":
      return "cw";
    case "btLr":
      return "ccw";
    default:
      return null;
  }
}
/** Canvas/pdf rotation angle (radians) for a rotated cell: +π/2 = 90° CW, −π/2 = CCW. */
const cellRotAngle = (rot: CellRot): number => (rot === "cw" ? Math.PI / 2 : -Math.PI / 2);

/** List geometry threaded into the table layout so cell paragraphs can carry a
 *  list marker, just like body paragraphs. `indentOf` is the list-level indent
 *  (added on top of the cell paragraph's own indent); `markers` is the shared
 *  per-paragraph marker map filled by the numbering pass. */
interface CellListCtx {
  indentOf: (p: Paragraph) => number;
  markers: Map<string, Marker>;
}

/** Lists are body-only, so band (header/footer) tables carry no list geometry. */
const EMPTY_LIST_CTX: CellListCtx = { indentOf: () => 0, markers: new Map() };

function measureTable(
  table: TableBlock,
  contentWidth: number,
  getLines: GetLines,
  listCtx: CellListCtx,
  standOut = false,
): { rows: MeasuredRow[]; colWidths: number[]; height: number; tableWidth: number; xOffset: number } {
  const t = withTableLines(table);
  const mode = t.widthMode ?? "fixed";
  const outer = standOut && t.rows[0]?.cells.length ? { left: cellMargin(t.rows[0].cells[0]!).left, right: cellMargin(t.rows[0].cells.at(-1)!).right } : { left: 0, right: 0 };
  const whole = contentWidth + (t.preferredWidth?.type === "pct" || mode !== "fixed" ? outer.left + outer.right : 0);
  let colWidths: number[];
  if (mode === "fixed") {
    const fracs = effectiveFractions(t);
    // A preferred width shrinks the whole grid (columns keep their proportions);
    // absent, the table spans the full content width as it historically did.
    const target = resolveTableWidth(t.preferredWidth, whole, fracs.length);
    colWidths = fracs.map((f) => f * target);
  } else {
    // Content-driven: measure each cell's min/max, solve the grid, THEN run the
    // existing height pass below at the solved widths (two passes over the cells;
    // the expensive prepared segments are cached so only re-breaks repeat).
    const available = mode === "autofitWindow" && t.preferredWidth?.type === "pct" ? resolveTableWidth(t.preferredWidth, whole, 1) : whole;
    const perCol = autofitColMinMax(t, listCtx, getLines, available);
    colWidths = solveColumns(perCol, available, mode, whole);
  }
  const ncols = colWidths.length;

  // Grid walk: rowsRemaining[c] > 0 means column c is still covered by a rowspan
  // started in an earlier row, so this row has a "hole" there and its cells shift
  // right past it (HTML-table column assignment). With no rowSpan anywhere this
  // reduces exactly to the old left-to-right placement.
  const rowsRemaining = new Array<number>(ncols).fill(0);
  const rows: MeasuredRow[] = t.rows.map((row, ri) => {
    let col = 0;
    const cells: MeasuredCell[] = row.cells.map((cell) => {
      while (col < ncols && rowsRemaining[col]! > 0) col++;
      const span = Math.max(1, cell.colSpan ?? 1);
      // No more rows than there are, or its text would wait for one to go on in.
      const rowSpan = Math.min(t.rows.length - ri, Math.max(1, cell.rowSpan ?? 1));
      const colStart = col;
      let width = 0;
      for (let k = 0; k < span; k++) width += colWidths[col + k] ?? colWidths[ncols - 1] ?? 40;
      if (rowSpan > 1) for (let k = 0; k < span && col + k < ncols; k++) rowsRemaining[col + k] = rowSpan;
      col += span;
      const mgn = cellMargin(cell);
      const innerWidth = Math.max(8, width - mgn.left - mgn.right);
      const rot = cellRotation(cell.textDirection);
      if (rot) {
        // Vertical text makes its row no higher than a line, as in Word: it is broken to
        // the height that the row has from its other cells or its own setting (but see `readableHeight`). After the 90° rotation
        // the stack of line heights is the cell's content WIDTH (the column demand — see cellMinMax).
        let flow = 0;
        const rotItems: MeasuredCellItem[] = cell.blocks.map((b) => {
          if (b.kind === "paragraph") {
            const lines = getLines(b, AUTOFIT_NATURAL_W);
            flow = Math.max(flow, lines[0]?.height ?? 0);
            const around = b.style.indentLeftPx + listCtx.indentOf(b) + (b.style.indentRightPx ?? 0);
            return { kind: "para", block: b, lines, wrap: (width) => getLines(b, Math.max(8, width - around)) };
          }
          if (b.kind === "image" || b.kind === "shape") {
            if (!b.anchor) flow = Math.max(flow, b.widthPx);
            return { kind: b.kind, block: b, width: b.widthPx, height: b.heightPx, line: cellObjectLine(b, innerWidth) } as MeasuredCellItem;
          }
          if (b.kind === "equation") {
            const box = eqBox(b);
            flow = Math.max(flow, box.width);
            return { kind: "equation", block: b, box, width: box.width, height: box.ascent + box.descent, line: cellObjectLine(b, innerWidth) };
          }
          if (b.kind === "custom") {
            flow = Math.max(flow, innerWidth);
            return { kind: "custom", block: b, width: innerWidth, height: measureCustom(b, innerWidth), line: cellObjectLine(b, innerWidth) };
          }
          const m = measureTable(b, innerWidth, getLines, listCtx);
          flow = Math.max(flow, m.tableWidth);
          return { kind: "table", block: b, ...m };
        });
        return { cell, items: rotItems, height: flow, top: 0, bottom: 0, width, colStart, rowSpan, rot };
      }
      let h = 0;
      const items: MeasuredCellItem[] = cell.blocks.map((b, i) => {
        if (b.kind === "paragraph") {
          // Wrap at the cell's inner width minus the paragraph's own left/right
          // indent and the list-level indent — mirroring the body wrap width
          // (box.width - indentOf - rightIndentOf). Placement shifts the text
          // right by indentLeftPx + the list indent, so omitting them here would
          // measure at a wider box than is painted and the text would overflow
          // (now clipped) by exactly that indent.
          const avail = innerWidth - b.style.indentLeftPx - listCtx.indentOf(b) - (b.style.indentRightPx ?? 0);
          const lines = getLines(b, Math.max(8, avail));
          // Word needs a paragraph after a table that ends a cell, and gives it no room.
          if (i > 0 && i === cell.blocks.length - 1 && cell.blocks[i - 1]!.kind === "table" && !b.style.list && b.runs.every((r) => !r.text && !r.style.footnoteRef)) return { kind: "para", block: b, lines, closing: true };
          h += spaceAbove(b) + totalLinesHeight(lines) + spaceBelow(b);
          return { kind: "para", block: b, lines };
        }
        if (b.kind === "table") {
          const m = measureTable(b, innerWidth, getLines, listCtx); // nested table
          h += m.height;
          return { kind: "table", block: b, ...m };
        }
        if ((b.kind === "image" || b.kind === "shape") && b.anchor) {
          // Behind or in front of the text: takes no room, and is placed by its offsets.
          return { kind: b.kind, block: b, width: b.widthPx, height: b.heightPx, line: cellObjectLine(b, innerWidth) } as MeasuredCellItem;
        }
        // Wide pictures and shapes are scaled down to the cell's inner width.
        const scale = b.kind === "image" || b.kind === "shape" ? Math.min(1, innerWidth / Math.max(1, b.widthPx)) : 1;
        const line = cellObjectLine(b, innerWidth, scale);
        h += spaceOf(b).over + line.height + spaceOf(b).under;
        if (b.kind === "equation") {
          const box = eqBox(b, innerWidth);
          return { kind: "equation", block: b, box, width: box.width, height: box.ascent + box.descent, line };
        }
        if (b.kind === "custom") return { kind: "custom", block: b, width: innerWidth, height: measureCustom(b, innerWidth), line };
        return { kind: b.kind, block: b, width: b.widthPx * scale, height: b.heightPx * scale, line } as MeasuredCellItem;
      });
      return { cell, items, height: h, top: 0, bottom: 0, width, colStart, rowSpan };
    });
    for (let c = 0; c < ncols; c++) if (rowsRemaining[c]! > 0) rowsRemaining[c]!--;
    return { cells, height: 0, line: 0, drawn: 0, under: 0, own: 0, min: 0, margins: 0 };
  });
  // The lines between the rows make them higher: the thickest of a row's cells, or of those above.
  // A cell's own upper line lies above its margin; that of a cell above lies in the margins.
  const own = new Array<number>(rows.length).fill(0);
  const above = new Array<number>(rows.length + 1).fill(0);
  const margins = rowMargins(t);
  const inset = new Array<number>(rows.length).fill(0);
  rows.forEach((r, ri) => {
    for (const { cell, rowSpan } of r.cells) {
      const line = lineThickness(cell.borders?.top);
      const end = Math.min(rows.length, ri + rowSpan);
      own[ri] = Math.max(own[ri]!, line);
      inset[ri] = Math.max(inset[ri]!, line + cellMargin(cell).top);
      above[end] = Math.max(above[end]!, lineThickness(cell.borders?.bottom));
    }
  });
  const lines = above.map((px, i) => Math.max(px, own[i] ?? 0));

  // Row heights: single-row cells fix their row; a rowspan cell only forces extra
  // height (added to its last row) when its content exceeds the rows it covers.
  // Fixed/min row height (w:trHeight): "atLeast" is the least height between the margins;
  // "exact" pins it (content taller than the box is clipped at paint), and has the line
  // above and the upper margin in it, but not the lower one. Applied before the rowspan-overflow pass so a forced-tall row counts
  // toward a span.
  const vertical = verticalRowHeights(t.rows);
  rows.forEach((r, ri) => {
    const height = t.rows[ri]!.props?.height ?? (vertical[ri] !== undefined ? ({ value: vertical[ri], rule: "atLeast" } as const) : undefined);
    const set = height && { ...height, value: exactLength(height.value) };
    r.drawn = lines[ri]!;
    const { top, bottom } = margins[ri]!;
    r.line = Math.max(above[ri]!, inset[ri]!, top) - top;
    r.under = lines[ri + 1]!;
    r.margins = top + bottom;
    for (const c of r.cells) {
      c.top = top;
      c.bottom = margins[Math.min(rows.length, ri + c.rowSpan) - 1]!.bottom;
      c.height += c.top + c.bottom;
    }
    r.min = !set ? 0 : set.rule === "exact" ? set.value + bottom : r.line + set.value + r.margins;
    const heightNow = (): number => (set?.rule === "exact" ? r.min : Math.max(r.min, r.line + Math.max(0, ...r.cells.filter((c) => c.rowSpan === 1).map((c) => c.height))));
    r.height = heightNow();
    for (const mc of r.cells) {
      if (!mc.rot || !makesRoom(t.rows, ri, mc.cell)) continue;
      const around = mc.top + mc.bottom;
      mc.height = Math.max(mc.height, around + readableHeight(mc, (mc.rowSpan > 1 ? 0 : r.height - r.line) - around, getLines, listCtx));
    }
    r.height = r.own = heightNow();
  });
  stretchForMerged(rows);
  rows.forEach((r, ri) => {
    for (const mc of r.cells) if (mc.rot && makesRoom(t.rows, ri, mc.cell)) mc.rowRoom = rows.slice(ri, ri + mc.rowSpan).map(roomOf);
  });

  // Fixed tables render at exactly the box width (fractions sum to 1); autofit
  // tables render at the solved column total, which may be narrower (contents) or
  // exactly the box (window).
  const tableWidth =
    mode === "fixed" && !t.preferredWidth ? contentWidth : colWidths.reduce((s, w) => s + w, 0);
  // As in Word, a table that is wider than its band stands out on both sides when it is
  // centred, and on the left when it is right-aligned. A table indent (w:tblInd) shifts the
  // whole table right, like a paragraph's left indent (issue #61).
  const xOffset = tableAlignOffset(t.align, contentWidth, tableWidth) + (t.align === "right" ? outer.right : 0) + (t.indentPx ?? 0);
  return { rows, colWidths, height: tableHeight(rows), tableWidth, xOffset };
}

/** How high a row is between its margins, as w:trHeight has it. */
const roomOf = (r: MeasuredRow | undefined): number => (r ? r.height - r.line - r.margins : 0);

/** How wide the lines of a cell with vertical text are together: they stand side by side. */
const stackOf = (items: readonly MeasuredCellItem[]): number =>
  items.reduce((sum, it) => {
    if ((it.kind === "image" || it.kind === "shape") && it.block.anchor) return sum;
    if (it.kind === "table") return sum + it.height;
    return sum + (it.kind === "para" ? spaceAbove(it.block) + totalLinesHeight(it.lines) + spaceBelow(it.block) : spaceOf(it.block).over + it.line.height + spaceOf(it.block).under);
  }, 0);
const brokenTo = (items: readonly MeasuredCellItem[], height: number): MeasuredCellItem[] => items.map((it) => (it.kind === "para" && it.wrap ? { ...it, lines: it.wrap(height) } : it));

/** What it gets at most to be readable. */
const VERTICAL_MAX_PX = 600;
/** More than its text needs, which may be a little longer in Word. */
const VERTICAL_SPARE_PX = 2;

/** The least height, from `height` on, at which the text of a cell with vertical text can be read:
 *  its words are whole and its lines all have room beside each other. */
function readableHeight(mc: MeasuredCell, height: number, getLines: GetLines, listCtx: CellListCtx): number {
  const mgn = cellMargin(mc.cell);
  const width = mc.width - mgn.left - mgn.right;
  let [natural, word] = [0, 0];
  for (const it of mc.items) {
    if (it.kind !== "para") continue;
    const around = it.block.style.indentLeftPx + listCtx.indentOf(it.block) + (it.block.style.indentRightPx ?? 0);
    const first = Math.max(0, it.block.style.indentFirstLinePx);
    natural = Math.max(natural, around + first + VERTICAL_SPARE_PX + Math.max(0, ...it.lines.map((l) => l.fragments.reduce((w, f) => w + f.width, 0))));
    word = Math.max(word, around + first + VERTICAL_SPARE_PX + getLines.longestWord(it.block));
  }
  natural = Math.min(natural, VERTICAL_MAX_PX);
  const fits = (px: number): boolean => stackOf(brokenTo(mc.items, px - VERTICAL_SPARE_PX)) <= width + 0.5;
  let low = Math.max(height, Math.min(natural, word));
  if (natural <= low || fits(low)) return low;
  let high = natural;
  while (high - low > 1) {
    const middle = (low + high) / 2;
    if (fits(middle)) high = middle;
    else low = middle;
  }
  return high;
}

/** The widest table in Word: 22 inches. */
const MAX_TABLE_PX = 2112;

/** Resolve a table's preferred total width to px, clamped to a sane floor and what Word
 *  allows. Absent preference → the full content width. */
function resolveTableWidth(
  pref: TableBlock["preferredWidth"],
  contentWidth: number,
  ncols: number,
): number {
  if (!pref) return contentWidth;
  const raw = pref.type === "pct" ? (pref.value / 100) * contentWidth : pref.value;
  const floor = Math.min(contentWidth, Math.max(1, ncols) * 24); // never below ~24px/col
  return Math.max(floor, Math.min(MAX_TABLE_PX, raw));
}

/** Horizontal shift of a table within its band for the given alignment. */
function tableAlignOffset(
  align: TableBlock["align"],
  contentWidth: number,
  tableWidth: number,
): number {
  const slack = contentWidth - tableWidth;
  return align === "center" ? slack / 2 : align === "right" ? slack : 0;
}

/** Make the last row of every merged cell tall enough for what the cell has. */
function stretchForMerged(rows: MeasuredRow[]): void {
  rows.forEach((r, ri) => {
    for (const mc of r.cells) {
      if (mc.rowSpan <= 1) continue;
      const span = rows.slice(ri, ri + mc.rowSpan);
      const height = rowsHeight(span) - r.line;
      if (mc.height > height) span[span.length - 1]!.height += mc.height - height;
    }
  });
}

function totalLinesHeight(lines: LineBox[]): number {
  let h = 0;
  for (const l of lines) h += l.height;
  return h;
}

/** The lines of a paragraph in a cell, from the top of the part that is placed. */
const linesOf = (it: MeasuredCellItem & { kind: "para" }): LineBox[] => {
  const top = it.from ? it.lines[0]!.y : 0;
  return top === 0 ? it.lines : it.lines.map((l) => ({ ...l, y: l.y - top }));
};

const rowsHeight = (rows: readonly MeasuredRow[]): number => rows.reduce((h, r) => h + r.height, 0);
/** The height of a table of these rows, or of the part of one on a page: with its last line. */
const tableHeight = (rows: readonly MeasuredRow[]): number => rowsHeight(rows) + (rows.at(-1)?.under ?? 0);

/** How much room a line of a table takes. A double one is two lines and as much between them. */
const lineThickness = (line: CellBorder | undefined): number => (line ? line.widthPx * (line.style === "double" ? 3 : 1) : 0);

interface Divided { head: MeasuredRow[]; rest: MeasuredRow[] }
interface DivideOptions {
  /** What an empty page holds. Only rows of nested tables that are taller are divided. */
  full: number;
  /** Take something of every cell, even if it doesn't fit. */
  force: boolean;
  /** Only divide the row if something of every cell fits. */
  every?: boolean;
}

/** Divide a cell so that the first part is at most `room` tall. `took`: it has content. */
function divideCell(mc: MeasuredCell, room: number, o: DivideOptions): { head: MeasuredCell; tail: MeasuredCell; took: boolean } {
  const around = mc.top + mc.bottom;
  const nothing = { ...mc, items: [], height: around };
  if (mc.height <= room || mc.items.length === 0) return { head: mc, tail: nothing, took: mc.items.length > 0 };
  if (mc.rot) {
    // Vertical text runs down the page and can't go on in the next one: it is broken to what there is.
    return o.force ? { head: { ...mc, height: room }, tail: nothing, took: true } : { head: nothing, tail: mc, took: false };
  }
  const limit = room - mc.bottom;
  const head: MeasuredCellItem[] = [];
  let rest = mc.items;
  let used = mc.top; // with the space after the last paragraph, which may be cut
  let end = mc.top; // without it
  let took = false;
  while (rest.length > 0) {
    const it = rest[0]!;
    if (it.kind === "para" && it.closing) {
      head.push(it);
      rest = rest.slice(1);
      continue;
    }
    if (it.kind === "para") {
      const top = used + (it.from ? 0 : spaceAbove(it.block));
      let take = 0;
      let y = top;
      while (take < it.lines.length && y + it.lines[take]!.height <= limit) y += it.lines[take++]!.height;
      const fit = take;
      if (take < it.lines.length && it.block.style.widowControl !== false) {
        if (it.lines.length - take === 1) take -= WIDOW_MIN - 1;
        if (!it.from && take < ORPHAN_MIN) take = 0;
      }
      if (o.every && take < it.lines.length && it.block.style.keepLinesTogether) take = 0;
      if (take <= 0) take = o.force && !took ? Math.max(1, fit) : 0;
      if (take === 0) break;
      took = true;
      const lines = take === it.lines.length ? it.lines : it.lines.slice(0, take);
      used = end = top + totalLinesHeight(lines);
      head.push({ ...it, lines });
      rest = rest.slice(1);
      if (take < it.lines.length) {
        rest = [{ ...it, from: (it.from ?? 0) + take, lines: it.lines.slice(take) }, ...rest];
        break;
      }
      used += spaceBelow(it.block);
      end = used - spaceOf(it.block).under;
      continue;
    }
    if ((it.kind === "image" || it.kind === "shape") && it.block.anchor) {
      head.push(it);
      rest = rest.slice(1);
      continue;
    }
    if (it.kind === "table" && used + it.height > limit) {
      let n = 0;
      let y = used;
      while (n < it.rows.length && y + tableHeight([it.rows[n]!]) <= limit) y += it.rows[n++]!.height;
      const inner = { ...o, full: o.full - around, force: o.force && !took && n === 0 };
      const part = n < it.rows.length && (tableHeight([it.rows[n]!]) > inner.full || inner.force);
      const cut = (part ? divideRows(it.rows, it.from ?? 0, n, limit - used, inner) : null) ?? (n > 0 ? divideRows(it.rows, it.from ?? 0, n, null, inner) : null);
      if (!cut) break;
      took = true;
      const height = tableHeight(cut.head);
      used = end = used + height;
      head.push({ ...it, rows: cut.head, height });
      rest = rest.slice(1);
      if (cut.rest.length > 0) {
        const below = { ...it, rows: cut.rest, height: tableHeight(cut.rest), from: (it.from ?? 0) + it.rows.length - cut.rest.length };
        rest = [below, ...rest];
        used -= below.height - (it.height - height); // both parts have the cells' margins
      }
      break;
    }
    const { over, under } = it.kind === "table" ? { over: 0, under: 0 } : spaceOf(it.block);
    const height = it.kind === "table" ? it.height : it.line.height;
    if (used + over + height > limit && !(o.force && !took)) break;
    took = true;
    end = used + over + height;
    used = end + under;
    head.push(it);
    rest = rest.slice(1);
  }
  return {
    head: { ...mc, items: head, height: Math.max(end, Math.min(used, limit)) + mc.bottom },
    tail: rest.length > 0 ? { ...mc, items: rest, height: mc.height - (used - mc.top) } : nothing,
    took,
  };
}

/** Divide a table below its first `n` rows, or with a `room` in the row after them, as low as
 *  all its cells fit above that. Merged cells that reach over the place are divided too, so that
 *  `head` and `rest` are tables of their own. `first` is the number of rows[0] in the table.
 *  Null when nothing of the divided row fits. */
function divideRows(rows: MeasuredRow[], first: number, n: number, room: number | null, o: DivideOptions): Divided | null {
  const head = rows.slice(0, n);
  let rest = rows.slice(n);
  const row = room === null ? undefined : rest[0];
  if (rest.length === 0 || (!row && !head.some((r, i) => r.cells.some((c) => i + c.rowSpan > n)))) return { head, rest };

  // The merged cells from above, with the height of their rows in `head`.
  const merged = head.flatMap((r, i) => r.cells.filter((c) => i + c.rowSpan > n).map((cell) => ({ cell, i, above: rowsHeight(head.slice(i)) - r.line })));
  let height = 0; // of the divided row's first part, with the line above
  let own: ReturnType<typeof divideCell>[] = [];
  if (row) {
    const left = room! - rowsHeight(head) - row.under;
    if (left <= row.line && !o.force) return null;
    own = row.cells.map((c) => divideCell(c, left - row.line, o));
    if (o.every && (row.min > left || own.some((c) => !c.took && c.tail.items.length > 0))) return null;
    const reached = merged.map((m) => divideCell(m.cell, m.above + left, o).head.height - m.above);
    const blank = row.min > 0 && own.every((c) => c.tail.items.length === 0);
    if (!blank && !own.some((c) => c.took) && !reached.some((h) => h > 0)) return null;
    height = Math.max(Math.min(left, row.min), ...own.map((c) => row.line + c.head.height), ...reached);
    // Only its height would go on, and beside the line and the margins there is no room for that.
    const stuck = blank && height <= row.line + row.margins;
    if ((row.min <= height || stuck) && own.every((c) => c.tail.items.length === 0) && merged.every((m, k) => m.i + m.cell.rowSpan > n + 1 || reached[k]! + m.above >= m.cell.height)) {
      if (o.every) return null; // only the space under its text doesn't fit
      return divideRows([...head, { ...row, height }, ...rest.slice(1)], first, n + 1, null, o);
    }
  }

  const goesOn = (c: MeasuredCell, i: number): MeasuredCell => ({ ...c, rowSpan: c.rowSpan - (n - i), originRow: c.originRow ?? first + i });
  const tails = own.map((c) => c.tail);
  let moved = row !== undefined;
  for (const { cell, i, above } of merged) {
    const cut = divideCell(cell, above + height, { ...o, force: false });
    head[i] = { ...head[i]!, cells: head[i]!.cells.map((c) => (c === cell ? cut.head : c)) };
    tails.push(goesOn(cut.tail, i));
    moved ||= cut.tail.items.length > 0;
  }
  const next = rest[0]!;
  const cells = [...(row ? tails : [...next.cells, ...tails])].sort((a, b) => a.colStart - b.colStart);
  rest[0] = { ...next, cells };
  if (row) {
    head.push({ cells: own.map((c) => ({ ...c.head, part: true })), height, line: row.line, drawn: row.drawn, under: row.under, own: height, min: height, margins: row.margins });
    const min = next.min > height ? next.min - height + row.line + row.margins : 0;
    rest[0] = { ...next, cells: cells.map((c) => ({ ...c, part: true })), own: min, min };
  }
  if (moved) {
    rest[0].own = Math.max(rest[0].own, ...cells.filter((c) => c.rowSpan === 1).map((c) => next.line + c.height));
    // Merged cells make the rows higher that they end in, so only as far as one goes on from here.
    let to = 1;
    for (let i = 0; i < to; i++) for (const c of rest[i]!.cells) to = Math.min(rest.length, Math.max(to, i + c.rowSpan));
    const near = rest.slice(0, to).map((r) => ({ ...r, height: r.own }));
    stretchForMerged(near);
    rest = [...near, ...rest.slice(to)];
  }
  return { head, rest };
}

function placeTable(
  t: TableBlock,
  rows: MeasuredRow[],
  colWidths: number[],
  x: number,
  y: number,
  width: number,
  firstRowIndex: number,
  listCtx: CellListCtx,
): PlacedBlock {
  // Cumulative grid-column x offsets, so a cell lands at its colStart regardless
  // of rowspan holes in this row; and cumulative row y within the chunk, so a
  // rowspan cell's height = the sum of the rows it covers (clamped to the chunk
  // if a vertical merge straddles a page break).
  const colX = [0];
  for (const w of colWidths) colX.push(colX[colX.length - 1]! + w);
  const rowY = [y];
  for (const row of rows) rowY.push(rowY[rowY.length - 1]! + row.height);
  // Cells meet in the middle of the line between them, where it is painted. The painters
  // move one of an odd width by half a pixel, to be sharp.
  const edge = rowY.map((top, i) => {
    const line = rows[i]?.drawn ?? rows.at(-1)?.under ?? 0;
    return top + line / 2 - (Math.round(line) % 2 ? 0.5 : 0);
  });
  // RTL visual column order (w:bidiVisual, issue #61): mirror each cell's left edge
  // about the grid so grid column 0 paints at the right. The logical cell order and
  // content are unchanged — only the x placement flips.
  const gridWidth = colX[colX.length - 1] ?? 0;

  const placedRows = [];
  for (let lr = 0; lr < rows.length; lr++) {
    const row = rows[lr]!;
    const ry = edge[lr]!;
    const contentY = rowY[lr]! + row.line;
    const cells = [];
    for (const mc of row.cells) {
      const cxStart = colX[mc.colStart] ?? colX[colX.length - 1]!;
      const cx = x + (t.bidiVisual ? gridWidth - cxStart - mc.width : cxStart);
      const endLr = Math.min(rows.length - 1, lr + mc.rowSpan - 1);
      const cellHeight = edge[endLr + 1]! - ry;
      const contentHeight = rowY[endLr + 1]! - contentY;
      const blocks: PlacedBlock[] = [];
      const mgn = cellMargin(mc.cell);
      const innerWidth = mc.width - mgn.left - mgn.right;
      if (mc.rot) {
        // Vertical-text cell: place the blocks in a LOCAL (pre-rotation) frame whose
        // local x-axis is the text-advance direction and local y-axis is the stacked
        // lines. paint/geometry map local→page via translate(origin)+rotate(angle):
        //   tbRl (CW)  anchors the TOP-RIGHT inner corner, stacking lines leftward;
        //   btLr (CCW) anchors the BOTTOM-LEFT corner, stacking lines rightward.
        const innerH = contentHeight - mc.top - mc.bottom;
        const angle = cellRotAngle(mc.rot);
        const originX = mc.rot === "cw" ? cx + mgn.left + innerWidth : cx + mgn.left;
        const originY = mc.rot === "cw" ? contentY + mc.top : contentY + mc.top + innerH;
        const items = brokenTo(mc.items, innerH);
        const slack = Math.max(0, innerWidth - stackOf(items));
        // local stack axis (→ page width after rotation)
        let ly = mc.cell.vAlign === "center" ? slack / 2 : mc.cell.vAlign === "bottom" ? slack : 0;
        for (const it of items) {
          const { over, under } = it.kind === "table" ? { over: 0, under: 0 } : spaceOf(it.block);
          if (it.kind === "para") {
            if (!it.from) ly += spaceAbove(it.block);
            const lx = it.block.style.indentLeftPx + listCtx.indentOf(it.block);
            const placedPara: PlacedBlock = { blockId: it.block.id, x: lx, y: ly, firstLineIndex: it.from ?? 0, lines: linesOf(it) };
            // Carry list markers and paragraph shading/border the same as the
            // horizontal path — they're painted under the cell's rotation transform,
            // so their local-frame coords map onto the page correctly.
            const marker = it.from ? undefined : listCtx.markers.get(it.block.id);
            if (marker) placedPara.marker = { text: marker.text, style: marker.style, x: Math.max(0, markerLeft(it.block, lx, placedPara.lines[0], marker, innerH - lx - (it.block.style.indentRightPx ?? 0))) };
            decorate(
              placedPara,
              it.block,
              innerH - it.block.style.indentLeftPx - listCtx.indentOf(it.block) - (it.block.style.indentRightPx ?? 0),
              totalLinesHeight(it.lines),
            );
            blocks.push(placedPara);
            ly += totalLinesHeight(it.lines) + spaceBelow(it.block);
          } else if (it.kind === "image") {
            const anchor = it.block.anchor;
            if (anchor) {
              // Anchored (behind/in-front) image: positioned from the cell's content
              // origin by its offsets, carrying behind/front/z — it does NOT advance
              // the stack cursor, mirroring the horizontal cell path.
              const placedImage: PlacedImage = { src: it.block.src, width: it.block.widthPx, height: it.block.heightPx, z: anchor.z ?? 0, ...(it.block.rotation ? { rotation: it.block.rotation } : {}) };
              if (anchor.behind) placedImage.behind = true;
              else placedImage.front = true;
              blocks.push({ blockId: it.block.id, x: anchor.offsetXPx, y: anchor.offsetYPx, firstLineIndex: 0, lines: [], image: placedImage });
              continue;
            }
            ly += over;
            blocks.push({ blockId: it.block.id, x: 0, y: ly + it.line.top, firstLineIndex: 0, lines: [], image: { src: it.block.src, width: it.width, height: it.height, ...(it.block.rotation ? { rotation: it.block.rotation } : {}) } });
            ly += it.line.height + under;
          } else if (it.kind === "equation") {
            ly += over;
            blocks.push({ blockId: it.block.id, x: 0, y: ly + it.line.top, firstLineIndex: 0, lines: [], equation: { box: it.box, width: it.width, height: it.height, baseline: it.box.ascent } });
            ly += it.line.height + under;
          } else if (it.kind === "custom") {
            ly += over;
            blocks.push({ blockId: it.block.id, x: 0, y: ly + it.line.top, firstLineIndex: 0, lines: [], custom: { customType: it.block.customType, data: it.block.data, width: it.width, height: it.height } });
            ly += it.line.height + under;
          } else if (it.kind === "shape") {
            const sAnchor = it.block.anchor;
            if (sAnchor) {
              const ps = placedShapeOf(it.block);
              ps.z = sAnchor.z ?? 0;
              if (sAnchor.behind) ps.behind = true;
              else ps.front = true;
              blocks.push({ blockId: it.block.id, x: sAnchor.offsetXPx, y: sAnchor.offsetYPx, firstLineIndex: 0, lines: [], shape: ps });
              continue;
            }
            ly += over;
            blocks.push({ blockId: it.block.id, x: 0, y: ly + it.line.top, firstLineIndex: 0, lines: [], shape: placedShapeOf(it.block, it.width, it.height) });
            ly += it.line.height + under;
          } else {
            blocks.push(placeTable(it.block, it.rows, it.colWidths, it.xOffset, ly, it.tableWidth, it.from ?? 0, listCtx));
            ly += it.height;
          }
        }
        cells.push({
          x: cx,
          y: ry,
          width: mc.width,
          height: cellHeight,
          originRow: mc.originRow ?? firstRowIndex + lr,
          originCol: mc.colStart,
          blocks,
          ...(mc.cell.shading !== undefined ? { shading: mc.cell.shading } : {}),
          ...(mc.cell.borders !== undefined ? { borders: mc.cell.borders } : {}),
          contentClip: { x: cx + mgn.left, y: ry, width: innerWidth, height: cellHeight },
          rotation: { angle, originX, originY },
          ...(mc.rowRoom ? { rowRoom: mc.rowRoom.map((px, i) => Math.max(px, roomOf(rows[i + (mc.originRow ?? firstRowIndex + lr) - firstRowIndex]))) } : {}),
        });
        continue;
      }
      // Vertical alignment: by default content hugs the top. For center/bottom,
      // offset the whole block stack by the slack between the content height
      // (mc.height already folds in the margins) and the cell's painted box,
      // which is taller when the row is forced up by a sibling or a rowSpan.
      const vAlign = mc.cell.vAlign;
      const vSlack = vAlign === "center" || vAlign === "bottom" ? Math.max(0, contentHeight - mc.height) : 0;
      const vOffset = vAlign === "center" ? vSlack / 2 : vAlign === "bottom" ? vSlack : 0;
      let py = contentY + mc.top + vOffset;
      for (const it of mc.items) {
        const { over, under } = it.kind === "table" ? { over: 0, under: 0 } : spaceOf(it.block);
        if (it.kind === "para") {
          if (!it.from) py += spaceAbove(it.block);
          // List paragraphs shift right by the list indent; the marker hangs in
          // that indent, clamped so it stays inside the cell's left padding.
          const lx = cx + mgn.left + it.block.style.indentLeftPx + listCtx.indentOf(it.block);
          const placedPara: PlacedBlock = {
            blockId: it.block.id,
            x: lx,
            y: py,
            firstLineIndex: it.from ?? 0,
            lines: linesOf(it), // line.y is already block-relative; coords stay consistent
          };
          const marker = it.from ? undefined : listCtx.markers.get(it.block.id);
          if (marker) {
            placedPara.marker = { text: marker.text, style: marker.style, x: Math.max(cx + 1, markerLeft(it.block, lx, placedPara.lines[0], marker, innerWidth - (lx - cx - mgn.left) - (it.block.style.indentRightPx ?? 0))) };
          }
          // Paragraph border/shading box, sized to the cell's content width minus
          // this paragraph's indents (same as body flow, scoped to the cell).
          decorate(
            placedPara,
            it.block,
            innerWidth - it.block.style.indentLeftPx - listCtx.indentOf(it.block) - (it.block.style.indentRightPx ?? 0),
            totalLinesHeight(it.lines),
          );
          blocks.push(placedPara);
          py += totalLinesHeight(it.lines) + spaceBelow(it.block);
        } else if (it.kind === "image") {
          const anchor = it.block.anchor;
          if (anchor) {
            // Anchored (behind/in-front) cell image: positioned absolutely from the
            // cell's content origin by its offsets, carrying behind/front/z so the
            // z-order pass can lift it into the right layer. Does NOT advance py —
            // text flows over/under it, mirroring placeAnchoredImage at body level.
            const placedImage: PlacedImage = {
              src: it.block.src,
              width: it.block.widthPx,
              height: it.block.heightPx,
              z: anchor.z ?? 0,
              ...(it.block.rotation ? { rotation: it.block.rotation } : {}),
            };
            if (anchor.behind) placedImage.behind = true;
            else placedImage.front = true;
            blocks.push({
              blockId: it.block.id,
              x: cx + mgn.left + anchor.offsetXPx,
              y: contentY + mc.top + anchor.offsetYPx,
              firstLineIndex: 0,
              lines: [],
              image: placedImage,
            });
            continue;
          }
          const innerH = contentHeight - mc.top - mc.bottom;
          py += over;
          // A lone photo in a cell taller than it fits (e.g. a rowSpan comp-photo
          // column) is filled object-fit:cover — scaled to cover the cell box,
          // centered, and clipped — instead of sitting at the top over blank space.
          // Not in a cell of a Word file, which always has its margins: Word leaves it as it is.
          if (mc.cell.margin === undefined && mc.items.length === 1 && !mc.part && innerH > over + it.line.height + under + 8) {
            const scale = Math.max(innerWidth / it.block.widthPx, innerH / it.block.heightPx);
            const w = it.block.widthPx * scale;
            const h = it.block.heightPx * scale;
            const ix0 = cx + mgn.left;
            const iy0 = contentY + mc.top;
            blocks.push({
              blockId: it.block.id,
              x: ix0 + (innerWidth - w) / 2,
              y: iy0 + (innerH - h) / 2,
              firstLineIndex: 0,
              lines: [],
              image: { src: it.block.src, width: w, height: h, clip: { x: ix0, y: iy0, width: innerWidth, height: innerH }, ...(it.block.rotation ? { rotation: it.block.rotation } : {}) },
            });
            py += it.line.height + under;
          } else {
            const slack = innerWidth - it.width;
            const ix =
              cx + mgn.left +
              (it.block.align === "center" ? slack / 2 : it.block.align === "right" ? slack : 0);
            blocks.push({
              blockId: it.block.id,
              x: ix,
              y: py + it.line.top,
              firstLineIndex: 0,
              lines: [],
              image: { src: it.block.src, width: it.width, height: it.height, ...(it.line.cut ? { clip: { x: ix, y: py, width: it.width, height: it.line.height } } : {}), ...(it.block.rotation ? { rotation: it.block.rotation } : {}) },
            });
            py += it.line.height + under;
          }
        } else if (it.kind === "equation") {
          const align = it.block.align ?? "center";
          const slack = Math.max(0, innerWidth - it.width);
          const ix = cx + mgn.left + (align === "center" ? slack / 2 : align === "right" ? slack : 0);
          py += over;
          blocks.push({
            blockId: it.block.id,
            x: ix,
            y: py + it.line.top,
            firstLineIndex: 0,
            lines: [],
            equation: { box: it.box, width: it.width, height: it.height, baseline: it.box.ascent },
          });
          py += it.line.height + under;
        } else if (it.kind === "custom") {
          py += over;
          blocks.push({
            blockId: it.block.id,
            x: cx + mgn.left,
            y: py + it.line.top,
            firstLineIndex: 0,
            lines: [],
            custom: { customType: it.block.customType, data: it.block.data, width: it.width, height: it.height },
          });
          py += it.line.height + under;
        } else if (it.kind === "shape") {
          const sAnchor = it.block.anchor;
          if (sAnchor) {
            // Anchored (behind/in-front) cell shape: positioned absolutely from the
            // cell's content origin, carrying behind/front/z; does NOT advance py.
            const ps = placedShapeOf(it.block);
            ps.z = sAnchor.z ?? 0;
            if (sAnchor.behind) ps.behind = true;
            else ps.front = true;
            blocks.push({
              blockId: it.block.id,
              x: cx + mgn.left + sAnchor.offsetXPx,
              y: contentY + mc.top + sAnchor.offsetYPx,
              firstLineIndex: 0,
              lines: [],
              shape: ps,
            });
            continue;
          }
          const slack = innerWidth - it.width;
          const ix = cx + mgn.left + (it.block.align === "center" ? slack / 2 : it.block.align === "right" ? slack : 0);
          py += over;
          blocks.push({ blockId: it.block.id, x: ix, y: py + it.line.top, firstLineIndex: 0, lines: [], shape: placedShapeOf(it.block, it.width, it.height) });
          py += it.line.height + under;
        } else {
          // nested table — placed recursively, read-only inner cells
          blocks.push(placeTable(it.block, it.rows, it.colWidths, cx + mgn.left + it.xOffset, py, it.tableWidth, it.from ?? 0, listCtx));
          py += it.height;
        }
      }
      cells.push({
        x: cx,
        y: ry,
        width: mc.width,
        height: cellHeight,
        originRow: mc.originRow ?? firstRowIndex + lr,
        originCol: mc.colStart,
        blocks,
        ...(mc.cell.shading !== undefined ? { shading: mc.cell.shading } : {}),
        ...(mc.cell.borders !== undefined ? { borders: mc.cell.borders } : {}),
        // Horizontal content band (full cell height): clips over-wide text to the
        // inner box so it never paints onto the border or into the next column.
        contentClip: { x: cx + mgn.left, y: ry, width: innerWidth, height: cellHeight },
      });
    }
    placedRows.push({ y: ry, height: edge[lr + 1]! - ry, cells });
  }
  const top = edge[0]!;
  const height = edge[rows.length]! - top;
  return {
    blockId: t.id,
    x,
    y: top,
    firstLineIndex: firstRowIndex, // for tables this is the chunk's first ROW index
    lines: [],
    table: { x, y: top, width, height, rows: placedRows, colWidths, ...(t.bidiVisual ? { bidiVisual: true } : {}) },
  };
}
