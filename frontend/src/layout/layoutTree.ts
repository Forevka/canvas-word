// Layer 2 output: the LayoutTree — absolutely-positioned geometry the paint and
// input layers consume. Coordinates are CSS px, page-relative.

import type { BandContainer, CellBorders, CharStyle, PageBorders, ParaBorders, SectionBreakType, ShapeFill, ShapePath, ShapePreset, ShapeStroke, TabLeader } from "@cw/shared";
import type { MathBox } from "./math/mathBox";

/** A same-styled slice of text placed on a line. One ctx.fillText call each.
 *  Per-cluster advances for caret math are computed lazily by geometry.ts and
 *  cached per fragment — most fragments are never hit-tested. */
export interface InlineFragment {
  blockId: string;
  startOffset: number; // UTF-16 offsets into the paragraph text
  endOffset: number;
  text: string;
  style: CharStyle;
  x: number;
  width: number;
  /** Justification: extra px per U+0020 (painted via ctx.wordSpacing, measured
   *  identically in geometry). Absent on non-justified lines. */
  wordSpacingPx?: number;
  /** How many characters at its end are spaces beyond the end of the line: `width` is without them. Only in reordered lines. */
  hang?: number;
  /** Present only when pretext collapsed whitespace inside this fragment, making
   *  rendered text shorter than its model range. offsetMap[localIndex] = model
   *  offset delta from startOffset (length text.length + 1). Absent = identity. */
  offsetMap?: number[];
  /** Bidi embedding level (UAX#9). Even = left-to-right, odd = right-to-left.
   *  Absent (treated as 0) on the LTR fast path. Geometry reverses per-cluster
   *  caret math when this is odd, and paint relies on the canvas to shape/render
   *  the (single-level) fragment text in its own direction. */
  level?: number;
  /** Inline equation (OOXML inline m:oMath): this fragment is a single U+FFFC that
   *  paints as the typeset math box instead of text. `width` is the box width; the
   *  box glyphs/rules are relative to the line baseline. */
  equation?: MathBox;
}

export interface LineBox {
  y: number; // top, relative to the placed block
  height: number;
  ascent: number;
  /** How much of `height` a line spacing above single adds below the text. At the end of a
   *  page it needn't fit any more, as in Word. */
  leading?: number;
  fragments: InlineFragment[];
  /** How much nearer than usual the text is to its number, which a tab follows, for want of room. */
  closer?: number;
  /** Caret offset a fragment-less line represents (empty paragraph: 0; empty
   *  soft-break segment: the segment's start offset). Geometry indexes it. */
  emptyOffset?: number;
  /** Only holds the page number of an entry of a table of contents, or a list number that leaves the text no room. No caret. */
  numberOnly?: true;
  /** Where the caret stands at the line's end when spaces or a tab follow its text, which are
   *  no fragments: before the first of them, and after each (x is block-relative). As in Word
   *  they reach into the margin, for half an inch. On an empty line, where its text will begin. */
  trail?: { offset: number; x: number }[];
  /** Tab leaders (dot/dash/underscore fills) to paint in the gap a tab opened.
   *  x is block-relative (alignment already applied); paint draws on the baseline. */
  leaders?: { x1: number; x2: number; kind: TabLeader; color: string; fontSizePx: number }[];
  // ---- formatting-marks overlay (paint-only when the toggle is on) ----------
  /** Tab gaps on this line (block-relative, alignment applied). The marks overlay
   *  draws a "→" arrow in each; independent of `leaders` (a tab can have both). */
  tabArrows?: { x1: number; x2: number }[];
  /** This line is the FINAL line of its paragraph → draw a pilcrow (¶) after it. */
  paragraphEnd?: boolean;
  /** This line ends with a manual line break (soft return) → draw a "↵" after it. */
  lineBreak?: boolean;
}

export interface PlacedImage {
  src: string;
  width: number;
  height: number;
  /** Clip rect (block-absolute) for object-fit:cover — a sole image filling a
   *  tall cell is scaled to cover and clipped to the cell box. Absent = no clip. */
  clip?: { x: number; y: number; width: number; height: number };
  /** Source crop insets (ImageBlock.crop, OOXML a:srcRect) as 0..1 fractions —
   *  paint shows only [left,1-right]×[top,1-bottom] of the source. Absent = none. */
  crop?: { left: number; top: number; right: number; bottom: number };
  /** Clockwise rotation in degrees (ImageBlock.rotation); the painters rotate the
   *  bitmap about the box center. Absent = none. Mirrors PlacedShape.rotation. */
  rotation?: number;
  /** Behind-text anchored image (ImageBlock.anchor.behind): painted under the
   *  text and ignored by hit-testing so the text beneath stays selectable. */
  behind?: boolean;
  /** In-front-of-text anchored image (anchored, not behind): painted ABOVE the
   *  text layer (the engine's z-order pass moves it last in the page block list). */
  front?: boolean;
  /** Stacking order within the behind/front layer (ImageBlock.anchor.z). */
  z?: number;
}

/** A placed display equation — the typeset math box plus where its baseline sits
 *  within the block. Painters draw `box.glyphs`/`box.rules` at (blockX + glyph.x,
 *  blockY + baseline + glyph.y). */
export interface PlacedEquation {
  box: MathBox;
  width: number;
  height: number;
  /** Baseline offset from the placed block's top (= box.ascent). */
  baseline: number;
}

/** A placed embedder custom block (see registerBlockType). Non-editable + atomic:
 *  painted by the registered type's paint() within its box; carries no lines. */
export interface PlacedCustom {
  customType: string;
  data: unknown;
  width: number;
  height: number;
}

/** A placed drawing shape — the preset geometry plus its resolved fill/stroke and
 *  the box (widthPx×heightPx) the painter draws the geometry into. Object-selectable
 *  and resizable like an image. */
export interface PlacedShape {
  preset: ShapePreset;
  /** The handles of the preset (ShapeBlock.geometry.adjust). */
  adjust?: Record<string, number>;
  /** Freeform custom geometry (ShapeBlock.geometry.custom); when present the
   *  painters trace this path instead of the preset (PR 7, issue #220). */
  custom?: ShapePath;
  fill?: ShapeFill;
  stroke?: ShapeStroke;
  width: number;
  height: number;
  /** Clockwise rotation in degrees (ShapeBlock.rotation); the painters rotate the
   *  geometry about the box center. Absent = none. */
  rotation?: number;
  /** Text box body (ShapeBlock.text) — editable for a top-level shape, read-only
   *  when cell-nested (#235) — laid out as a nested paragraph sub-flow in the
   *  shape's LOCAL frame: `blocks` sit at (0,0)-relative coords, and painters
   *  translate by (blockX + offsetX, blockY + offsetY) — the wps:bodyPr left inset
   *  plus the vertical-center offset — then paint each block and clip to the box.
   *  `overflow` is true when the laid-out text is taller than the box (clipped);
   *  the canvas painter draws a small indicator so hidden text isn't invisible
   *  (F3). Absent = no text box. */
  text?: { blocks: PlacedBlock[]; offsetX: number; offsetY: number; overflow?: boolean };
  /** Group container (ShapeBlock.group / OOXML wpg:wgp): the member drawings, each
   *  already mapped through the group transform into this shape's LOCAL box —
   *  `x`/`y` is the child's top-left offset within the box and `shape` its placed
   *  form (recursively, so a nested group carries its own `children`). When present
   *  the painters draw the children (and skip the container's own preset path).
   *  Absent = an ordinary preset/text shape. (issue #221) */
  children?: { x: number; y: number; shape: PlacedShape }[];
  /** Behind-text anchored shape (ShapeBlock.anchor.behind): painted under the text
   *  and ignored by foreground hit-testing so the text on top stays selectable.
   *  Mirrors PlacedImage.behind (issue #217). */
  behind?: boolean;
  /** In-front-of-text anchored shape (anchored, not behind): painted ABOVE the text
   *  layer (the engine's z-order pass moves it last in the page block list). */
  front?: boolean;
  /** Stacking order within the behind/front layer (ShapeBlock.anchor.z). */
  z?: number;
}

export interface PlacedTableCell {
  x: number; // absolute page coords for everything in tables
  y: number;
  width: number;
  height: number;
  /** Grid origin of this (possibly merged) cell — its top row and left column in
   *  the table grid. Hit-testing returns these so a drag stays anchored to one
   *  merged cell instead of flipping columns/rows across its colSpan/rowSpan. */
  originRow: number;
  originCol: number;
  /** Cell paragraphs as regular PlacedBlocks — geometry indexes them, so
   *  click/caret/selection/typing work inside cells with zero special cases. */
  blocks: PlacedBlock[];
  /** Resolved fill (CSS color) carried from the model cell. Absent = no fill. */
  shading?: string;
  /** Resolved per-edge borders; absent = renderer's default light grid. */
  borders?: CellBorders;
  /** Inner content box (absolute coords) the renderer clips cell content to, so
   *  over-wide text never paints onto the border or into the neighbour column —
   *  matches Word. Horizontal band only (full cell height) so descenders and
   *  rowspan-straddling content are never cut. */
  contentClip?: { x: number; y: number; width: number; height: number };
  /** Vertical text (OOXML w:textDirection tbRl/btLr): `blocks` are placed in a
   *  LOCAL pre-rotation frame; paint and geometry map them to the page by
   *  translate(originX, originY) then rotate(angle). angle = +π/2 (tbRl, 90° CW) or
   *  −π/2 (btLr, 90° CCW). Absent = horizontal text (the common case). */
  rotation?: { angle: number; originX: number; originY: number };
  /** The heights (as w:trHeight has them) of the rows that it covers, where its vertical text makes
   *  them higher than Word would. Dividing the table may stretch those on later pages. */
  rowRoom?: number[];
}

export interface PlacedTableRow {
  y: number;
  height: number;
  cells: PlacedTableCell[];
}

export interface PlacedTable {
  x: number;
  y: number;
  width: number;
  height: number;
  rows: PlacedTableRow[];
  /** Per-column widths — column boundary hit-testing reads these (merged cells
   *  make row-cell edges unreliable as column markers). Always in MODEL order
   *  (col 0 first), even when {@link bidiVisual} mirrors the on-screen layout. */
  colWidths: number[];
  /** w:bidiVisual — the grid paints right-to-left (model col 0 at the right).
   *  Column boundary hit-testing mirrors the boundary x about the grid so the
   *  grips line up with the visible separators. */
  bidiVisual?: boolean;
  /** These are the header rows once more, above what goes on here. */
  repeated?: true;
}

export interface Struck {
  id: string;
  color: string;
}

export interface PlacedBlock {
  blockId: string;
  x: number; // content-box position on the page
  y: number;
  /** For paragraphs split across pages: which line range of the block lives here. */
  firstLineIndex: number;
  lines: LineBox[];
  /** List marker ("•", "3.", "b)") — paint-only, drawn in the hanging indent on
   *  the first line. Never measured: markers cannot change line breaking. Or the
   *  number of a foot- or endnote, which the text of its first line makes room for. */
  marker?: { text: string; style: CharStyle; x: number; /** The colour to strike it through in. */ struck?: string };
  /** TOC entry decoration: the target's page number right-aligned at numX with
   *  a dot leader, on line `lineIndex` of this chunk. Paint-only — resolved in
   *  an engine post-pass from the final page map, so it is never stale.
   *  `targetId` is the heading block this entry points at (PDF emits a GoTo link). */
  toc?: { numText: string; numX: number; lineIndex: number; style: CharStyle; targetId: string };
  /** Present when this placed block is an image / table / equation / custom block
   *  (lines stays empty). */
  image?: PlacedImage;
  table?: PlacedTable;
  equation?: PlacedEquation;
  custom?: PlacedCustom;
  shape?: PlacedShape;
  /** The lines are of a list of sources, which is one object of the document: they are
   *  painted, but hold no caret. The size is that of this piece of it. */
  derived?: { x: number; width: number; height: number };
  /** Paragraph shading fill + border box (OOXML w:shd / w:pBdr), painted behind
   *  the text. `width`/`height` are the box extent for THIS placed chunk (a
   *  paragraph split across pages decorates each chunk); `x`/`y` come from the
   *  block. `pad` is how far the box reaches out of the text on each side, with the
   *  lines and the room between them and the text. Absent = no paragraph
   *  background or border. */
  paraDecor?: { shading?: string; borders?: ParaBorders; width: number; height: number; pad?: { top: number; right: number; bottom: number; left: number } };
  /** The paragraph ends a section: how the next one begins, and the x where its column ends.
   *  Shown with the formatting marks. */
  sectionBreak?: { type: SectionBreakType; right: number };
  /** In `Page.struck`: the suggestion that did it, and its author's colour. */
  struck?: Struck;
  /** The last piece of a paragraph that a suggestion joined with the next. */
  joined?: Struck;
}

/** Whether a picture or shape stands in front of or behind the text, taking no room in it. */
export const isFloating = (b: PlacedBlock): boolean => !!(b.image?.behind || b.image?.front || b.shape?.behind || b.shape?.front);

/** A stretch of a page that one section fills: its columns side by side, from `top` to
 *  `bottom`. */
export interface PageRegion {
  /** Position of the section in the document (`resolveSections`). */
  sectionIndex: number;
  top: number;
  bottom: number;
  columns: { x: number; width: number }[];
}

/** A watermark on a page: a box around its middle (`x`, `y`), turned by `angle` degrees. */
export interface PlacedWatermark {
  x: number;
  y: number;
  width: number;
  height: number;
  angle: number;
  opacity: number;
  /** A picture that fills the box. */
  src?: string;
  /** A text, as measured in its style; it is stretched to the box. */
  text?: { text: string; style: CharStyle; width: number; ascent: number; descent: number };
}

export interface Page {
  index: number;
  /** Displayed page number (honors section pageNumberStart) — what {page} shows
   *  in the footer and what "recalculate TOC" reads. Differs from `index` when a
   *  section restarts numbering. */
  number: number;
  /** The number as it is printed, in the section's format: "3", "iii", "C". */
  label: string;
  /** How many pages its section has, if that isn't all. */
  sectionPages?: number;
  blocks: PlacedBlock[];
  /** What suggestions have deleted, struck through where it was. It isn't in the document, so
   *  it is only painted. */
  struck?: PlacedBlock[];
  /** Per-page dimensions — sections can change page size/margins mid-document,
   *  so paint and hit-testing must read THESE, not the tree-level defaults. */
  widthPx: number;
  heightPx: number;
  marginPx: { top: number; right: number; bottom: number; left: number };
  /** The body's content box edges. Differ from the margins when a tall
   *  header/footer pushes the body (band-edit boundary + band hit regions). */
  contentTopPx: number;
  contentBottomPx: number;
  /** w:background page fill ("#rrggbb"); absent = white. */
  pageColorHex?: string;
  /** w:pgBorders page border box; absent = no border. */
  pageBorders?: PageBorders;
  watermark?: PlacedWatermark;
  /** The page's parts, top to bottom. Present when it has columns or more than one section. */
  regions?: PageRegion[];
  /** Separator lines, each as tall as its columns; absent = none. */
  columnRules?: { x: number; top: number; bottom: number }[];
  /** Footnote separator rule (present only on pages carrying notes). */
  footnoteRuleY?: number;
  /** Endnote separator rule (present only on pages with endnotes). */
  endnoteRuleY?: number;
  /** Margin line numbers (w:lnNumType) — paint-only labels already positioned in
   *  page coords (`x` is the pre-measured left edge; `baseline` the text baseline).
   *  Present only on pages whose section enables line numbering. */
  lineNumbers?: { x: number; baseline: number; text: string; style: CharStyle }[];
  /** Margin-band stories, already positioned in page coords. Read-only: the
   *  geometry index deliberately skips them (no caret/selection in bands yet). */
  header?: PlacedBlock[];
  footer?: PlacedBlock[];
  /** WHICH model container produced each band on this page (first/even
   *  variants override the default) — story-edit nav reads the source list. */
  headerSource?: BandContainer;
  footerSource?: BandContainer;
}

export interface LayoutTree {
  pages: Page[];
  /** Dimensions of the FINAL section (`doc.section`) — defaults/fallbacks only;
   *  per-page truth lives on each Page. */
  pageWidthPx: number;
  pageHeightPx: number;
  marginPx: { top: number; right: number; bottom: number; left: number };
  /** The fields that are different for each recipient of a letter: shaded on screen. */
  mergeFields?: ReadonlySet<string>;
  /** Only the beginning was laid out (LayoutOptions.upTo), so nobody knows how many pages there are. */
  partial?: true;
}
