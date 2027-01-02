// Layer 3: paint — dumb and fast. Takes LayoutTree + precomputed selection rects,
// draws pixels. NEVER measures text here (that would defeat pretext), and never
// computes selection geometry (that's geometry.ts, fed through the wiring layer).
//
// Page virtualization: the scroll container holds exact-height placeholder divs
// (heights known from layout without painting). An IntersectionObserver with one
// viewport of overscan mounts a live <canvas> per visible page and unmounts the
// rest. Backing store = CSS size * devicePixelRatio, up to the limits in canvasSize.ts:
// a page that is larger gets a coarse canvas, and a sharp one over what is seen of it.
//
// The caret is a DOM overlay div inside the page placeholder — blinking via CSS
// animation, so it never triggers a canvas repaint.

import { isFloating } from "../layout/layoutTree";
import type { LayoutTree, LineBox, Page, PlacedBlock, PlacedShape, PlacedTableCell, PlacedWatermark } from "../layout/layoutTree";
import type { CaretRect, Rect } from "../layout/geometry";
import { spaceMarkXs, strikesOf } from "../layout/geometry";
import { BADGE_DOT_RADIUS, BADGE_HEIGHT, EMPTY_DECORATIONS, type ResolvedDecorations } from "../decorations";
import { boxFor, getBlockType } from "../blockRegistry";
import { oldPicture } from "../media/oldPictures";
import type { CarriedObject, CellBorder, CharStyle, SectionBreakType } from "@cw/shared";
import { CARRIED_OBJECT, DEFAULT_CHAR_STYLE } from "@cw/shared";
import { objectName } from "../texts/objectName";
import { charStyleToFont } from "../layout/metrics";
import { JOINED_SCRIPT } from "../layout/bidi";
import { paintMathBoxCanvas, paintMathBoxCanvasRaw } from "./paintMath";
import { MATH_FONT_FAMILY } from "../fonts/clones";
import { setActiveFontRegistry, type CustomFontRegistry } from "../fonts/customRegistry";
import {
  cellBorderDash,
  cellBorderWidth,
  decorationThickness,
  doubleBorderGap,
  FOOTNOTE_RULE_WIDTH_FRACTION,
  pageBorderSegments,
  leaderDash,
  leaderWidth,
  normalizeLinkBlue,
  runPaint,
  drawnSize,
  MARK_PX,
  markOffset,
  strikeOffset,
  TOC_LEADER_DASH,
  TOC_LEADER_GAP_PX,
  UNDERLINE_OFFSET_PX,
  underlinePlan,
  doubleUnderlineGap,
  underlineWavePoints,
  runVerticalShift,
  widthScale,
  innerSpacingPx,
  doubleStrikeOffsets,
  bulletShapeFor,
  paraDecorBox,
  resolveShapePaint,
  cornerRadius,
  shapeCorners,
  justifiedWidth,
  fillInColors,
} from "./paintStyle";
import type { RunPaint, BulletShape } from "./paintStyle";
import type { UnderlineStyle } from "@cw/shared";
import { DEFAULT_THEME, type ResolvedTheme } from "../config";
import { ZOOM_MAX, ZOOM_MIN } from "../uiConstants";
import { bringIntoView, seenOf, shadowsAround, type Room } from "./intoView";
import { ALL_PIXELS, coarseScale, detailOf, holds, type Area, type Detail } from "./canvasSize";
import { say } from "../texts/en/canvas";

/** Paint a default-bullet marker as a vector shape (disc / ring / square), the
 *  canvas counterpart of the PDF painter's drawBulletShape — both consume the same
 *  {@link BulletShape} so a bullet looks identical on screen and in the export. */
function paintBulletShape(ctx: CanvasRenderingContext2D, shape: BulletShape, color: string): void {
  ctx.save();
  if (shape.kind === "square") {
    ctx.fillStyle = color;
    ctx.fillRect(shape.x, shape.y, shape.size, shape.size);
  } else {
    ctx.beginPath();
    ctx.arc(shape.cx, shape.cy, shape.r, 0, Math.PI * 2);
    if (shape.kind === "ring") {
      ctx.lineWidth = shape.lineWidth;
      ctx.strokeStyle = color;
      ctx.stroke();
    } else {
      ctx.fillStyle = color;
      ctx.fill();
    }
  }
  ctx.restore();
}

/** Trace a preset geometry into the current path of `ctx`, with its top left at (x,y).
 *  Mirror of the PDF painter's shapePathPdf so a shape looks identical on screen and
 *  in the export. */
function traceShapePath(ctx: CanvasRenderingContext2D, shape: PlacedShape, x: number, y: number): void {
  const { width: w, height: h } = shape;
  ctx.beginPath();
  const corners = shapeCorners(shape, x, y);
  if (corners) {
    corners.forEach(([cx, cy], i) => (i === 0 ? ctx.moveTo(cx, cy) : ctx.lineTo(cx, cy)));
    ctx.closePath();
    return;
  }
  switch (shape.preset) {
    case "ellipse":
      ctx.ellipse(x + w / 2, y + h / 2, w / 2, h / 2, 0, 0, Math.PI * 2);
      return;
    case "line":
      ctx.moveTo(x, y);
      ctx.lineTo(x + w, y + h);
      return;
    case "roundRect": {
      const r = cornerRadius(shape);
      ctx.moveTo(x + r, y);
      ctx.arcTo(x + w, y, x + w, y + h, r);
      ctx.arcTo(x + w, y + h, x, y + h, r);
      ctx.arcTo(x, y + h, x, y, r);
      ctx.arcTo(x, y, x + w, y, r);
      ctx.closePath();
      return;
    }
    default: // rect
      ctx.rect(x, y, w, h);
  }
}

/** Trace a freeform custom geometry (ShapePath) into the current path of `ctx`,
 *  scaling the normalized (0–1) segment coords into the box (x,y,w,h). Mirror of
 *  the PDF painter's customPathPdf so a custom shape looks identical on screen and
 *  in the export (PR 7, issue #220). */
function traceCustomPath(ctx: CanvasRenderingContext2D, path: PlacedShape["custom"] & object, x: number, y: number, w: number, h: number): void {
  ctx.beginPath();
  for (const seg of path.segments) {
    switch (seg.type) {
      case "moveTo": ctx.moveTo(x + seg.x * w, y + seg.y * h); break;
      case "lineTo": ctx.lineTo(x + seg.x * w, y + seg.y * h); break;
      case "cubicBezierTo": ctx.bezierCurveTo(x + seg.x1 * w, y + seg.y1 * h, x + seg.x2 * w, y + seg.y2 * h, x + seg.x * w, y + seg.y * h); break;
      case "close": ctx.closePath(); break;
    }
  }
}

/** Draw a placed drawing shape's geometry into its box at (x,y): the fill path, then
 *  the (optionally dashed) stroke, about the box center when rotated. Constant-for-
 *  constant mirror of the PDF shape painter (export/pdf/paintBlock.ts). A custom
 *  freeform path is traced when present; otherwise the preset (line is the box
 *  diagonal, OOXML prst="line"). */
function paintShapeCanvas(ctx: CanvasRenderingContext2D, shape: PlacedShape, x: number, y: number): void {
  const { fill, stroke } = resolveShapePaint(shape);
  const w = shape.width;
  const h = shape.height;
  const trace = (): void => {
    if (shape.custom) traceCustomPath(ctx, shape.custom, x, y, w, h);
    else traceShapePath(ctx, shape, x, y);
  };
  ctx.save();
  if (shape.rotation) {
    const cx = x + w / 2, cy = y + h / 2;
    ctx.translate(cx, cy);
    ctx.rotate((shape.rotation * Math.PI) / 180);
    ctx.translate(-cx, -cy);
  }
  // A preset line has no interior to fill; a custom path (or any other preset) does.
  if (fill && (shape.custom || shape.preset !== "line")) {
    trace();
    ctx.fillStyle = fill;
    ctx.fill();
  }
  if (stroke) {
    trace();
    ctx.lineWidth = stroke.widthPx;
    ctx.strokeStyle = stroke.color;
    ctx.setLineDash(stroke.dash);
    ctx.stroke();
    ctx.setLineDash([]);
  }
  ctx.restore();
}

/** Paint a run's underline. The plain "single" style keeps the historical
 *  baseline-aligned filled rect (so existing renders don't shift); the richer
 *  styles (double/dotted/dashed/dotDash/wave/thick) stroke per their plan. */
function paintUnderline(
  ctx: CanvasRenderingContext2D,
  x: number,
  yTop: number,
  width: number,
  fontSizePx: number,
  rp: RunPaint,
): void {
  const style: UnderlineStyle = rp.underlineStyle;
  const th = decorationThickness(fontSizePx);
  if (style === "single") {
    ctx.fillStyle = rp.underlineColor;
    ctx.fillRect(x, yTop, width, th);
    return;
  }
  const plan = underlinePlan(style, fontSizePx);
  const yCenter = yTop + plan.thickness / 2;
  ctx.save();
  ctx.strokeStyle = rp.underlineColor;
  ctx.lineWidth = plan.thickness;
  ctx.setLineDash(plan.dash);
  ctx.beginPath();
  if (plan.wave) {
    const pts = underlineWavePoints(x, yCenter, width, fontSizePx);
    pts.forEach((p, i) => (i === 0 ? ctx.moveTo(p.x, p.y) : ctx.lineTo(p.x, p.y)));
  } else {
    ctx.moveTo(x, yCenter);
    ctx.lineTo(x + width, yCenter);
    if (plan.double) {
      const dy = doubleUnderlineGap(plan.thickness);
      ctx.moveTo(x, yCenter + dy);
      ctx.lineTo(x + width, yCenter + dy);
    }
  }
  ctx.stroke();
  ctx.restore();
}

export interface PagePoint {
  pageIndex: number;
  x: number;
  y: number;
  /** False when the click fell OUTSIDE the page rect and x/y were clamped to the
   *  nearest edge. Caret placement still uses the clamp (click-below → caret at
   *  end); object selection must NOT (an off-page click should deselect, never
   *  "hit" a background image snapped onto the edge). */
  inside: boolean;
}

/** A colored rect for review overlays (insertion underline, deletion strike,
 *  comment highlight, margin change-bar). x/y/width/height are page-local. */
export interface ReviewDecoBox extends Rect {
  color: string;
  /** The end of a paragraph without text, shown as "¶". */
  end?: boolean;
}

/** A comment marker drawn in the right margin; threadId drives hit-testing. */
export interface ReviewPin {
  pageIndex: number;
  x: number;
  y: number;
  color: string;
  threadId: string;
  resolved: boolean;
}

/** Paint-only review decorations, computed from the review layer + layout tree.
 *  Metric-neutral (underline/strike/highlight don't change line breaking) → a
 *  repaint, never a relayout, exactly like search highlights. */
export interface ReviewDecorations {
  comments: ReviewDecoBox[];
  inserts: ReviewDecoBox[];
  deletes: ReviewDecoBox[];
  changeBars: ReviewDecoBox[];
  pins: ReviewPin[];
}

/** Behind «Name» in a letter. */
const MERGE_FIELD_SHADE = "rgba(66, 133, 244, 0.16)";

const EMPTY_REVIEW_DECOS: ReviewDecorations = { comments: [], inserts: [], deletes: [], changeBars: [], pins: [] };

export interface PaintScheduler {
  setTree(tree: LayoutTree): void;
  /** Story-edit affordance: dim the body and mark the band boundary (Word's
   *  header/footer mode). Null restores normal painting. */
  setBandEditMode(band: "header" | "footer" | null): void;
  /** Precomputed highlight rects (geometry.selectionRects). Repaints affected pages. */
  setSelectionRects(rects: Rect[]): void;
  /** Find-bar match highlights — painted under the selection. */
  setSearchRects(rects: Rect[]): void;
  /** Where to draw a wavy line on a page. Asked each time the page is painted. */
  setSpelling(marks: (page: Page, seen: boolean) => Rect[]): void;
  /** Track-changes + comment overlays (insertion underline, deletion strike,
   *  comment highlight + margin pins, change bars). Replaces the whole set. */
  setReviewDecorations(decos: ReviewDecorations): void;
  /** Embedder-supplied custom decorations (highlight/underline/box/badge),
   *  already resolved to page-local geometry. Replaces the whole set. */
  setDecorations(decos: ResolvedDecorations): void;
  /** The source-spec index of the topmost INTERACTIVE decoration at a client
   *  point, or null. Drives click dispatch + the hover cursor. */
  decorationAt(clientX: number, clientY: number): number | null;
  /** The comment thread whose margin pin is at a client point, or null. */
  reviewPinAt(clientX: number, clientY: number): string | null;
  /** Content-control adornment as an ordered OUTER→INNER stack of layers, so
   *  nested controls render as concentric frames with a breadcrumb tab. A single
   *  control is just a one-layer stack. Null/empty clears. */
  setSdtAdornment(layers: { rects: Rect[]; label: string }[] | null): void;
  /** Inline/block FIELD focus adornment: gray field-shading fill + a labelled tab
   *  (Word's field highlight). Distinct from the SDT frame. Null clears. */
  setFieldAdornment(adorn: { rects: Rect[]; label: string } | null): void;
  /** Develop-mode Document-tree inspector highlight: a devtools-blue overlay box +
   *  a labelled tab over a hovered node's painted region. Painted ABOVE the other
   *  adornments so it reads as an ephemeral inspection cue. Null clears. */
  setInspectorRects(adorn: { rects: Rect[]; label: string } | null): void;
  /** Develop-mode layout overlay toggle (block/line/fragment boxes, baselines,
   *  margins, cells, page info). Repaints all live pages. */
  setDebugOverlay(kind: string, on: boolean): void;
  /** Highlight the column boundary the pointer is poised to drag (a vertical
   *  accent line + soft grab-zone band over the table chunk). Null clears. */
  setColumnGuide(guide: ColumnGuide | null): void;
  /** Highlight the row boundary the pointer is poised to drag (a horizontal accent
   *  line + soft grab-zone band over the table chunk). Null clears. */
  setRowGuide(guide: RowGuide | null): void;
  setCaret(caret: CaretRect | null): void;
  /** Remote collaborators' carets (DOM overlays with name flags). Replaces the
   *  whole set each call; pass [] to clear. */
  setRemoteCarets(carets: RemoteCaret[]): void;
  /** Coalesce: mark pages dirty now, paint once on the next animation frame. */
  invalidatePages(pageIndexes: number[]): void;
  /** Map a client (viewport) point onto page-local coordinates. Clamps into the
   *  nearest page — drags above/below/between pages still resolve. */
  clientToPage(clientX: number, clientY: number): PagePoint | null;
  /** Container-relative position of a caret rect (for the IME proxy + scrolling). */
  caretToContainer(caret: CaretRect): { left: number; top: number } | null;
  /** Page placeholder element — host for DOM overlays (object selection frame). */
  getPageElement(pageIndex: number): HTMLElement | null;
  /** Scroll the container, and the page around it, to reveal the caret. "nearest" (default)
   *  scrolls only if it can't be seen; "center" vertically centers the target in the container. */
  ensureVisible(caret: CaretRect, align?: "nearest" | "center", room?: () => Room | null): void;
  /** Where a caret is in the window, or null if its page isn't there. */
  caretInWindow(caret: CaretRect): { left: number; right: number; top: number; bottom: number } | null;
  /** Presentational zoom (1 = 100%). Scales pages, canvases, caret — NOT the
   *  layout (document coords are unchanged), so no relayout. Clamped to [.25, 5].
   *  `isMoving`: one of many steps, as while two fingers move. What is painted is
   *  stretched then, and painted anew once it stays. */
  setZoom(zoom: number, isMoving?: boolean): void;
  getZoom(): number;
  /** Drawing-grid overlay: a light gridline mesh painted on every page (for
   *  precise object placement). Presentational only — no layout/model change. */
  setShowGrid(show: boolean): void;
  getShowGrid(): boolean;
  /** Whether dragging an anchored object snaps to the grid. Drag-time only, so
   *  toggling it triggers no repaint. */
  setSnapToGrid(snap: boolean): void;
  getSnapToGrid(): boolean;
  /** Grid step in document px (96dpi). Drives both the drawn mesh and snapping. */
  setGridSpacing(px: number): void;
  getGridSpacing(): number;
  /** Non-printing formatting marks (space dots, tab arrows, pilcrows, line-break
   *  arrows). Pure overlay over existing geometry — repaint, never relayout. */
  setShowFormattingMarks(show: boolean): void;
  getShowFormattingMarks(): boolean;
  /** Paint all pages anew, also those whose layout is the same: a font has arrived. */
  repaint(): void;
  destroy(): void;
}

// Selection is painted with a "difference" blend over a dark-gray source at
// partial alpha — so it adapts to whatever is beneath it: a soft cool tint on
// the white page, a clearly lighter/inverted band on a shaded cell (e.g. a blue
// table header), always visible without burying the text (it paints UNDER the
// glyphs, above cell fills).
const SELECTION_DIFF_COLOR = "rgb(64, 64, 64)";
const SELECTION_DIFF_ALPHA = 0.5;

const SECTION_BREAK_LABEL = {
  nextPage: "canvas.nextPage",
  continuous: "canvas.continuous",
  evenPage: "canvas.evenPage",
  oddPage: "canvas.oddPage",
} as const satisfies Record<SectionBreakType, string>;

// Content-control / field adornment chrome shared geometry. The two adornment
// blocks differ in colour + rect treatment (SDT strokes a frame, fields fill +
// stroke a shade) but share the title-tab height, label font, and text offsets.
const ADORNMENT_TAB_H = 15;
const ADORNMENT_LABEL_FONT = "10px Arial";
/** Horizontal padding added to the measured label width for the tab box. */
const ADORNMENT_LABEL_PAD_X = 10;
/** Label baseline insets within the tab: +x from the tab left, +y from its top. */
const ADORNMENT_LABEL_OFFSET_X = 5;
const ADORNMENT_LABEL_OFFSET_Y = 11;

// Review comment pin (right-margin marker). Radius + vertical offset are shared
// between the painted disc and reviewPinAt's hit-testing so they stay aligned.
const PIN_RADIUS_PX = 5;
const PIN_OFFSET_PX = 6;

/** Stroke a page's w:pgBorders box. Shares geometry with the PDF painter via
 *  pageBorderSegments so the two backends stay in lockstep. */
function paintPageBorders(ctx: CanvasRenderingContext2D, page: Page): void {
  if (!page.pageBorders) return;
  const segs = pageBorderSegments(page.pageBorders, page.widthPx, page.heightPx, page.marginPx);
  for (const s of segs) {
    ctx.strokeStyle = s.color;
    ctx.lineWidth = s.widthPx;
    ctx.setLineDash(s.dash);
    ctx.beginPath();
    ctx.moveTo(s.x1, s.y1);
    ctx.lineTo(s.x2, s.y2);
    ctx.stroke();
  }
  ctx.setLineDash([]);
}

/** A remote collaborator's presence to render: their caret (focus) + any
 *  selection highlight rects, in page-local coords, with their color/name. */
export interface RemoteCaret {
  siteId: string;
  color: string;
  label: string;
  rect: CaretRect | null;
  rects?: Rect[];
}

/** A column-resize hover guide: the boundary x and the table chunk's vertical
 *  span on `pageIndex`, all in page-local document coords. */
export interface ColumnGuide {
  pageIndex: number;
  x: number;
  y: number;
  height: number;
}

/** A row-resize hover guide: the boundary y and the table chunk's horizontal span
 *  on `pageIndex`, all in page-local document coords. */
export interface RowGuide {
  pageIndex: number;
  y: number;
  x: number;
  width: number;
}

let caretCssInjected = false;
function injectCaretCss(): void {
  if (caretCssInjected) return;
  caretCssInjected = true;
  const style = document.createElement("style");
  style.textContent =
    "@keyframes cw-caret-blink{0%,55%{opacity:1}56%,100%{opacity:0}}" +
    // Caret color is set per-instance inline (caretEl.style.background = theme.caret).
    ".cw-caret{position:absolute;width:2px;pointer-events:none;animation:cw-caret-blink 1.06s step-end infinite;}" +
    ".cw-rcaret{position:absolute;width:2px;pointer-events:none;z-index:3;}" +
    ".cw-rcaret .flag{position:absolute;top:-13px;left:-1px;height:13px;display:flex;align-items:center;" +
    "font:600 10px/1 'Segoe UI',Roboto,sans-serif;color:#fff;padding:0 4px;border-radius:3px 3px 3px 0;white-space:nowrap;}" +
    ".cw-rsel{position:absolute;pointer-events:none;z-index:2;opacity:0.36;border-radius:1px;}";
  document.head.appendChild(style);
}

/** Optional render-surface tuning. Defaults reproduce the full editor chrome. */
export interface PaintLayerOptions {
  /** Draw page chrome — the drop shadow, inter-page gap, and wrap padding. Set
   *  false for embedded previews / child documents that should render the bare
   *  page(s) flush in their host element (no shadow, no surrounding gap). */
  chrome?: boolean;
  /** Resolved color theme (omit ⇒ the library default). Per-instance. */
  theme?: ResolvedTheme;
  /** Absolute zoom clamp (omit ⇒ built-in 0.25/5). */
  zoomMin?: number;
  zoomMax?: number;
  /** This editor instance's custom-font registry — asserted active for each paint
   *  pass so charStyleToFont resolves against this instance's fonts (not another
   *  WordCanvas mount's). Omit ⇒ the process-default registry. */
  fontRegistry?: CustomFontRegistry;
}

/** Structural equality of two pages' paint inputs for change detection in
 *  setTree. Covers the whole Page (body blocks, bands, page chrome) — over-
 *  inclusive on purpose: a stray field difference can only trigger a harmless
 *  extra repaint, never a missed one. Overlays (selection, search, review,
 *  adornments) have their own dirty paths, so they are intentionally NOT part
 *  of this comparison.
 *
 *  A relayout rebuilds the LayoutTree (fresh Page/PlacedBlock objects), but the
 *  engine's caches reference-share the heavy innards across passes (LineBox[]
 *  per unchanged paragraph, measured tables, band layouts), so the identity
 *  short-circuit means an unchanged page compares in O(blocks) without ever
 *  descending into fragments — unlike the previous JSON.stringify signature,
 *  which re-serialized every mounted page on every keystroke. */
function paintInputsEqual(a: unknown, b: unknown): boolean {
  if (a === b) return true;
  if (typeof a !== "object" || a === null || typeof b !== "object" || b === null) return false;
  if (Array.isArray(a) || Array.isArray(b)) {
    if (!Array.isArray(a) || !Array.isArray(b) || a.length !== b.length) return false;
    for (let i = 0; i < a.length; i++) if (!paintInputsEqual(a[i], b[i])) return false;
    return true;
  }
  const ka = Object.keys(a) as (keyof typeof a)[];
  const kb = Object.keys(b) as (keyof typeof b)[];
  if (ka.length !== kb.length) return false;
  for (const k of ka) {
    if (!Object.prototype.hasOwnProperty.call(b, k)) return false;
    if (!paintInputsEqual(a[k], b[k])) return false;
  }
  return true;
}

export function createPaintLayer(container: HTMLElement, opts: PaintLayerOptions = {}): PaintScheduler {
  injectCaretCss();
  const theme = opts.theme ?? DEFAULT_THEME;
  const zoomMin = opts.zoomMin ?? ZOOM_MIN;
  const zoomMax = opts.zoomMax ?? ZOOM_MAX;
  // Page chrome (shadow + gaps) is on by default; previews turn it off so the
  // bare page sits flush in its host. The gap also feeds clientToPage hit-testing.
  const chrome = opts.chrome !== false;
  const fontRegistry = opts.fontRegistry;
  const gap = chrome ? theme.pageGapPx : 0;
  // runPaint is pure in (style, linkColor), and linkColor is fixed for this paint
  // layer (theme.externalLink) — memoize per CharStyle object so the fragment loop
  // doesn't re-derive and re-allocate a RunPaint per fragment on every repaint.
  // Object identity is a sound key: model styles are immutable (edits mint new
  // objects — the same contract charStyleToFont's memo relies on).
  const runPaintCache = new WeakMap<CharStyle, RunPaint>();
  const runPaintFor = (s: CharStyle): RunPaint => {
    let rp = runPaintCache.get(s);
    if (!rp) {
      rp = runPaint(s, theme.externalLink);
      runPaintCache.set(s, rp);
    }
    return rp;
  };
  let tree: LayoutTree | null = null;
  let selectionRects: Rect[] = [];
  let searchRects: Rect[] = [];
  let spellingMarks: ((page: Page, seen: boolean) => Rect[]) | null = null;
  let reviewDecos: ReviewDecorations = EMPTY_REVIEW_DECOS;
  let decorations: ResolvedDecorations = EMPTY_DECORATIONS;
  let sdtAdorn: { rects: Rect[]; label: string }[] | null = null;
  let fieldAdorn: { rects: Rect[]; label: string } | null = null;
  let inspectorAdorn: { rects: Rect[]; label: string } | null = null;
  // Develop-mode layout overlays (block/line/fragment boxes, baselines, margins,
  // cells, page info) — a Set of enabled kinds, drawn last on every page.
  const debugOverlays = new Set<string>();
  let bandEditMode: "header" | "footer" | null = null;

  const pagesWrap = document.createElement("div");
  pagesWrap.style.cssText = `display:flex;flex-direction:column;align-items:center;gap:${gap}px;padding:${gap}px 0;` +
    // As wide as the widest page. A page that is wider than what is around it would hang out on
    // the left, where nothing can scroll to.
    "width:max-content;min-width:100%;";
  container.appendChild(pagesWrap);

  const caretEl = document.createElement("div");
  caretEl.className = "cw-caret";
  caretEl.style.background = theme.caret;
  caretEl.style.display = "none";

  const placeholders: HTMLDivElement[] = [];
  /** `scale`: canvas pixels to a document px, or 0 while there is nothing on it. */
  const liveCanvases = new Map<number, { canvas: HTMLCanvasElement; scale: number; detail?: Detail & { canvas: HTMLCanvasElement } }>();
  const dirty = new Set<number>();
  // Each LIVE page as painted by the last setTree. A relayout rebuilds the whole
  // LayoutTree (fresh Page objects), so top-level identity never matches — instead
  // paintInputsEqual compares each live page structurally (with identity short-
  // circuits on the cache-shared innards) and we repaint only the pages whose
  // content actually changed, rather than every mounted canvas. The comparison is
  // strictly over-dirty-safe (an unrelated field change can only cause an extra
  // repaint, never a missed one) and bounded to the few live pages.
  const prevPages = new Map<number, Page>();
  let rafId: number | null = null;
  let zoom = 1;
  let zoomSettles: ReturnType<typeof setTimeout> | undefined;
  let paintedRatio = 0;
  // Drawing-grid view state (mirrors `zoom` — presentational, no model change).
  let showGrid = false;
  let snapToGrid = false;
  let gridSpacingPx = 24; // 1/4 inch @96dpi
  // Show non-printing formatting marks (spaces, tabs, paragraph ends, breaks).
  // Pure overlay over the already-positioned fragments — no relayout.
  let showFormattingMarks = false;
  let lastCaret: CaretRect | null = null;
  let colGuide: ColumnGuide | null = null;
  let rowGuide: RowGuide | null = null;
  // Remote collaborators' presence: per siteId a caret overlay (colored bar +
  // name flag) plus selection-highlight rect overlays, repositioned on zoom.
  const remoteCaretEls = new Map<string, { caret: HTMLDivElement; sels: HTMLDivElement[] }>();
  let lastRemoteCarets: RemoteCaret[] = [];

  const observer = new IntersectionObserver(
    (entries) => {
      for (const entry of entries) {
        const index = Number((entry.target as HTMLElement).dataset["page"]);
        if (entry.isIntersecting) mountPage(index);
        else unmountPage(index);
      }
    },
    { root: container, rootMargin: "100% 0px" }, // one viewport of overscan
  );

  // The pages that can really be seen, without the overscan: only their words are looked up.
  // In the window, as the host may be what scrolls and the container as tall as the document.
  const inView = new WeakSet<Element>();
  const viewObserver = new IntersectionObserver(
    (entries) => {
      for (const { target, isIntersecting } of entries) {
        if (!isIntersecting) inView.delete(target);
        else {
          inView.add(target);
          const page = tree?.pages[Number((target as HTMLElement).dataset["page"])];
          if (page) spellingMarks?.(page, true); // painted before; this asks, and repaints if need be
        }
      }
      lookAround();
    },
  );

  // What is painted depends on what is seen once pages are large, whoever scrolls: this
  // container or something around it.
  const onMove = (): void => {
    if (paintedRatio && paintedRatio !== window.devicePixelRatio) repaintAllLive(); // another screen, or the browser's own zoom
    else lookAround();
  };
  // An event of scrolling doesn't leave a web component, so each one around is asked as well.
  const scrolling: EventTarget[] = [window, container, ...shadowsAround(container)];
  for (const e of scrolling) e.addEventListener("scroll", onMove, { capture: true, passive: true });
  window.addEventListener("resize", onMove);
  // More can be seen without either: a keyboard goes away, a panel beside the editor closes.
  const viewport = window.visualViewport;
  for (const type of ["resize", "scroll"]) viewport?.addEventListener(type, onMove);
  const sizes = typeof ResizeObserver === "undefined" ? null : new ResizeObserver(onMove);
  sizes?.observe(container);

  // A document loaded in a hidden/background tab can paint gray image
  // placeholders (rAF is throttled) before its bitmaps decode; the load events
  // fire while throttled. Repaint everything when the tab comes back to the fore.
  const onVisible = (): void => {
    if (!document.hidden) repaintAllLive();
  };
  document.addEventListener("visibilitychange", onVisible);

  function stylePlaceholder(ph: HTMLDivElement, page: Page): void {
    ph.dataset["page"] = String(page.index);
    const shadow = chrome ? "box-shadow:0 1px 4px rgba(0,0,0,.25);" : "";
    ph.style.cssText = `position:relative;width:${page.widthPx * zoom}px;height:${page.heightPx * zoom}px;background:#fff;${shadow}flex-shrink:0;`;
  }

  // Reconcile the placeholder elements against tree.pages IN PLACE — surplus
  // trimmed from the tail, deficit appended — rather than tearing the whole set
  // down. Surviving placeholders keep their DOM identity (and any overlay child:
  // the caret, an active object-selection frame, remote-presence carets). That
  // matters during an image-resize drag: the resize handle holds pointer
  // capture, and removing its host page from the document would implicitly
  // release that capture and abort the drag. Re-rendering the same page set is
  // also cheaper (no canvas remount / observer churn) than a full rebuild.
  function rebuildPlaceholders(): void {
    if (!tree) {
      observer.disconnect();
      viewObserver.disconnect();
      for (const index of [...liveCanvases.keys()]) unmountPage(index);
      caretEl.remove();
      pagesWrap.textContent = "";
      placeholders.length = 0;
      return;
    }
    const want = tree.pages.length;
    // Trim surplus from the tail (page count shrank).
    while (placeholders.length > want) {
      const index = placeholders.length - 1;
      const ph = placeholders.pop()!;
      observer.unobserve(ph);
      viewObserver.unobserve(ph);
      unmountPage(index); // drop its canvas from liveCanvases + dirty
      ph.remove();
    }
    // Append new placeholders for added pages.
    while (placeholders.length < want) {
      const ph = document.createElement("div");
      stylePlaceholder(ph, tree.pages[placeholders.length]!);
      pagesWrap.appendChild(ph);
      placeholders.push(ph);
      observer.observe(ph);
      viewObserver.observe(ph);
    }
    // Refresh geometry on every surviving placeholder — dims can change without
    // the count changing (a section resizing its pages) — and repaint any page
    // whose canvas is mounted so the new dimensions take effect.
    for (let i = 0; i < placeholders.length; i++) {
      stylePlaceholder(placeholders[i]!, tree.pages[i]!);
      if (liveCanvases.has(i)) dirty.add(i);
    }
  }

  /** The browser may take the memory of a canvas away, as from a tab in the background. */
  function repaintWhenRestored(canvas: HTMLCanvasElement, index: number): void {
    canvas.addEventListener("contextrestored", () => {
      if (!liveCanvases.has(index)) return;
      dirty.add(index);
      schedule();
    });
  }

  function mountPage(index: number): void {
    if (liveCanvases.has(index) || !tree) return;
    const ph = placeholders[index];
    if (!ph) return;
    const canvas = document.createElement("canvas");
    canvas.style.cssText = "position:absolute;inset:0;width:100%;height:100%;";
    repaintWhenRestored(canvas, index);
    ph.prepend(canvas); // under the caret overlay if it lives on this page
    liveCanvases.set(index, { canvas, scale: 0 });
    dirty.add(index);
    // Record the page it's about to be painted at, so the next setTree only
    // repaints it if its content actually changes after this mount.
    prevPages.set(index, tree.pages[index]!);
    schedule();
  }

  function unmountPage(index: number): void {
    const live = liveCanvases.get(index);
    if (!live) return;
    dropDetail(live);
    release(live.canvas);
    liveCanvases.delete(index);
    dirty.delete(index);
    prevPages.delete(index); // don't retain scrolled-away pages' layout objects
  }

  function schedule(): void {
    if (rafId !== null) return;
    rafId = requestAnimationFrame(() => {
      rafId = null;
      flush();
    });
  }

  /** Takes a canvas out and gives its memory back now. Safari would keep it until the next
   *  garbage collection, and has little for all canvases together. */
  function release(canvas: HTMLCanvasElement): void {
    canvas.width = canvas.height = 0;
    canvas.remove();
  }

  function dropDetail(live: { detail?: { canvas: HTMLCanvasElement } }): void {
    if (live.detail) release(live.detail.canvas);
    delete live.detail;
  }

  /** What is seen of each live page, in px of the document, and how far away the page is. */
  function seenPages(): { index: number; seen: Area | null; away: number }[] {
    const box = seenOf(container);
    return [...liveCanvases.keys()].map((index) => {
      const r = placeholders[index]!.getBoundingClientRect();
      const [left, top, right, bottom] = [Math.max(r.left, box.left), Math.max(r.top, box.top), Math.min(r.right, box.right), Math.min(r.bottom, box.bottom)];
      const seen = right > left && bottom > top ? { x: (left - r.left) / zoom, y: (top - r.top) / zoom, width: (right - left) / zoom, height: (bottom - top) / zoom } : null;
      return { index, seen, away: seen ? 0 : Math.max(0, r.top - box.bottom, box.top - r.bottom) };
    });
  }

  let lookRaf: number | null = null;
  /** After something moved: are the pages that are seen painted, and as sharp as they should be? */
  function lookAround(): void {
    if (lookRaf !== null || rafId !== null || zoomSettles !== undefined || !tree) return;
    lookRaf = requestAnimationFrame(() => {
      lookRaf = null;
      flush();
    });
  }

  function flush(): void {
    if (!tree) return;
    // Assert this instance's fonts for the whole (synchronous) paint pass so
    // charStyleToFont resolves against them even if another WordCanvas mount last
    // touched the active registry.
    if (fontRegistry) setActiveFontRegistry(fontRegistry);
    paintedRatio = window.devicePixelRatio || 1;
    const sharp = paintedRatio * zoom;
    let left = ALL_PIXELS;
    for (const { index, seen } of seenPages().sort((a, b) => a.away - b.away)) {
      const [live, page] = [liveCanvases.get(index)!, tree.pages[index]];
      if (!page) continue;
      const scale = coarseScale(page.widthPx, page.heightPx, sharp);
      // Two fingers are still moving: what is there is stretched until they stay.
      const wants = zoomSettles !== undefined && live.scale ? live.scale : scale;
      left -= page.widthPx * page.heightPx * wants * wants;
      if (left < 0 && !seen) {
        // Too much for all of them together: this one is painted when it comes near.
        live.canvas.width = live.canvas.height = live.scale = 0;
        dropDetail(live);
        continue;
      }
      const isDirty = dirty.has(index);
      if (isDirty || live.scale !== wants) {
        const isPainted = paintPage(live.canvas, page, wants, { x: 0, y: 0, width: page.widthPx, height: page.heightPx });
        live.scale = isPainted ? wants : 0;
      }
      if (zoomSettles !== undefined) {
        if (isDirty && live.detail) paintPage(live.detail.canvas, page, live.detail.scale, live.detail.area);
        continue;
      }
      if (scale === sharp || !seen) dropDetail(live);
      else if (isDirty || !live.detail || !holds(live.detail, seen, sharp)) {
        const detail = detailOf(seen, page.widthPx, page.heightPx, sharp);
        const canvas = live.detail?.canvas ?? document.createElement("canvas");
        // In parts of the page, so that it grows with it while two fingers move.
        const [x, y] = [100 / page.widthPx, 100 / page.heightPx];
        const { area } = detail;
        canvas.style.cssText = `position:absolute;pointer-events:none;left:${area.x * x}%;top:${area.y * y}%;width:${area.width * x}%;height:${area.height * y}%;`;
        if (!live.detail) {
          live.canvas.after(canvas);
          repaintWhenRestored(canvas, index);
        }
        live.detail = { ...detail, canvas };
        if (!paintPage(canvas, page, detail.scale, area)) dropDetail(live);
      }
    }
    dirty.clear();
  }

  // Reconcile the remote-presence DOM overlays against the current set (and
  // zoom): per siteId a caret (focus) + selection-highlight rects; drop absent.
  function applyRemoteCarets(carets: RemoteCaret[]): void {
    const seen = new Set<string>();
    for (const c of carets) {
      seen.add(c.siteId);
      let entry = remoteCaretEls.get(c.siteId);
      if (!entry) {
        const caret = document.createElement("div");
        caret.className = "cw-rcaret";
        caret.appendChild(Object.assign(document.createElement("div"), { className: "flag" }));
        entry = { caret, sels: [] };
        remoteCaretEls.set(c.siteId, entry);
      }
      // Caret at the focus position.
      const caret = entry.caret;
      const ph = c.rect ? placeholders[c.rect.pageIndex] : undefined;
      if (c.rect && ph) {
        if (caret.parentElement !== ph) ph.appendChild(caret);
        caret.style.display = "block";
        caret.style.background = c.color;
        caret.style.left = `${c.rect.x * zoom - 1}px`;
        caret.style.top = `${c.rect.y * zoom}px`;
        caret.style.height = `${c.rect.height * zoom}px`;
        const flag = caret.firstElementChild as HTMLElement;
        flag.textContent = c.label;
        flag.style.background = c.color;
        flag.style.display = c.label ? "flex" : "none";
      } else {
        caret.style.display = "none";
      }
      // Selection highlight rects (rebuilt each update — usually a handful).
      for (const s of entry.sels) s.remove();
      entry.sels = [];
      for (const r of c.rects ?? []) {
        const rph = placeholders[r.pageIndex];
        if (!rph) continue;
        const sd = document.createElement("div");
        sd.className = "cw-rsel";
        sd.style.background = c.color;
        sd.style.left = `${r.x * zoom}px`;
        sd.style.top = `${r.y * zoom}px`;
        sd.style.width = `${r.width * zoom}px`;
        sd.style.height = `${r.height * zoom}px`;
        rph.appendChild(sd);
        entry.sels.push(sd);
      }
    }
    for (const [siteId, entry] of remoteCaretEls) {
      if (!seen.has(siteId)) {
        entry.caret.remove();
        for (const s of entry.sels) s.remove();
        remoteCaretEls.delete(siteId);
      }
    }
  }

  /** Paints `area` of a page. False if the browser has no memory left for the canvas. */
  function paintPage(canvas: HTMLCanvasElement, page: Page, scale: number, area: Area): boolean {
    // Backing store scales with zoom so every document px maps to zoom×dpr device
    // px — crisp at any zoom. The ctx transform folds in zoom too, so the paint
    // code keeps drawing in document coords (0…page.widthPx), unaware of zoom.
    const w = Math.round(area.width * scale);
    const h = Math.round(area.height * scale);
    if (canvas.width !== w || canvas.height !== h) {
      canvas.width = w;
      canvas.height = h;
    }
    const ctx = canvas.getContext("2d");
    if (!ctx) return false;
    ctx.setTransform(scale, 0, 0, scale, -area.x * scale, -area.y * scale);

    // 1. page background (w:background page color, else white)
    ctx.fillStyle = page.pageColorHex ?? "#fff";
    ctx.fillRect(0, 0, page.widthPx, page.heightPx);

    // 1·grid. drawing-grid mesh (under content) for precise object placement.
    // Drawn in document coords from the page top-left; hairlines stay 1 device
    // px crisp at any zoom (ctx is already scaled by `scale`).
    if (showGrid && gridSpacingPx > 0) {
      ctx.save();
      ctx.strokeStyle = theme.gridMesh;
      ctx.lineWidth = 1 / scale;
      ctx.beginPath();
      for (let x = gridSpacingPx; x < page.widthPx; x += gridSpacingPx) {
        const px = Math.round(x) + 0.5 / scale;
        ctx.moveTo(px, 0);
        ctx.lineTo(px, page.heightPx);
      }
      for (let y = gridSpacingPx; y < page.heightPx; y += gridSpacingPx) {
        const py = Math.round(y) + 0.5 / scale;
        ctx.moveTo(0, py);
        ctx.lineTo(page.widthPx, py);
      }
      ctx.stroke();
      ctx.restore();
    }

    // 1a. page borders (w:pgBorders) — behind content, inset per offsetFrom.
    if (page.pageBorders) paintPageBorders(ctx, page);

    if (page.watermark) paintWatermark(ctx, page.watermark);

    // Word has headers and footers under the text of the page. While one is edited, its text is
    // over the selection.
    const bands = [...(page.header ?? []), ...(page.footer ?? [])];
    ctx.textBaseline = "alphabetic";
    if (bandEditMode) for (const b of bands) if (isFloating(b)) paintBlock(ctx, b, page.index);
    for (const b of bands) paintCellFills(ctx, b, page.index);
    for (const b of bands) paintParaFills(ctx, b, page.index);
    if (!bandEditMode) for (const b of bands) paintBlock(ctx, b, page.index);

    // 1b. table cell background fills — the bottom layer, hoisted out of the
    // block painter so the highlight layers below sit ON TOP of them. Otherwise
    // an opaque cell fill (e.g. a blue header) paints over and buries the
    // selection/search highlights drawn before the blocks.
    for (const block of page.blocks) paintCellFills(ctx, block, page.index);
    for (const block of page.struck ?? []) paintCellFills(ctx, block, page.index);
    // Paragraph shading (w:shd) — same bottom layer as cell fills.
    for (const block of page.blocks) paintParaFills(ctx, block, page.index);
    for (const block of page.struck ?? []) paintParaFills(ctx, block, page.index);

    paintHighlights(ctx, (r) => r.pageIndex === page.index);

    // 2c. comment highlight bands (under text, author-tinted)
    ctx.globalAlpha = 0.16;
    for (const r of reviewDecos.comments) {
      if (r.pageIndex !== page.index) continue;
      ctx.fillStyle = r.color;
      ctx.fillRect(r.x, r.y, r.width, r.height);
    }
    ctx.globalAlpha = 1;

    // 2c'. embedder custom highlights (under text) — see the decorations API.
    for (const r of decorations.highlights) {
      if (r.pageIndex !== page.index) continue;
      ctx.globalAlpha = r.opacity ?? 0.4;
      ctx.fillStyle = r.color;
      ctx.fillRect(r.x, r.y, r.width, r.height);
    }
    ctx.globalAlpha = 1;

    // 2c. content-control adornment: gray frame + title tab (Word's active
    // control chrome). The tab text is UI chrome, not document text — measuring
    // it here doesn't violate the paint-never-measures-layout invariant.
    if (sdtAdorn) {
      // Concentric frames, OUTER→INNER. Deeper controls draw darker and are inset
      // a touch so nesting reads even when an inner control covers its outer whole.
      sdtAdorn.forEach((layer, depth) => {
        const onPage = layer.rects.filter((r) => r.pageIndex === page.index);
        if (onPage.length === 0) return;
        const pad = Math.max(0, 2.5 - depth * 1.5); // 2.5, 1.0, 0, …
        const shade = Math.max(96, 168 - depth * 32); // 168, 136, 104, …
        ctx.strokeStyle = `rgb(${shade},${shade},${shade})`;
        ctx.lineWidth = 1;
        for (const r of onPage) {
          ctx.strokeRect(r.x - pad, r.y - pad + 1, Math.max(2, r.width + pad * 2), Math.max(2, r.height + pad * 2 - 2));
        }
      });
      // One breadcrumb tab ("Outer › Inner"), anchored to the OUTERMOST layer's
      // first rect, drawn only on the page where that control starts.
      const outer = sdtAdorn[0]!;
      const globalFirst = outer.rects[0];
      if (globalFirst && globalFirst.pageIndex === page.index) {
        const label = sdtAdorn.map((l) => l.label).join(" › ");
        ctx.font = ADORNMENT_LABEL_FONT;
        const w = ctx.measureText(label).width + ADORNMENT_LABEL_PAD_X;
        const tx = globalFirst.x - 2.5;
        const ty = globalFirst.y - 1.5 - ADORNMENT_TAB_H;
        ctx.fillStyle = "#d8d8d8";
        ctx.beginPath();
        ctx.roundRect(tx, ty, w, ADORNMENT_TAB_H, [3, 3, 0, 0]);
        ctx.fill();
        ctx.fillStyle = "#3c4043";
        ctx.fillText(label, tx + ADORNMENT_LABEL_OFFSET_X, ty + ADORNMENT_LABEL_OFFSET_Y);
      }
    }

    // 2d. field adornment: Word's gray field shading + a labelled tab. Distinct
    // from the SDT frame (a filled shade vs a stroked frame) so fields read apart.
    if (fieldAdorn) {
      const onPage = fieldAdorn.rects.filter((r) => r.pageIndex === page.index);
      for (const r of onPage) {
        ctx.fillStyle = "rgba(200,200,200,0.25)";
        ctx.fillRect(r.x - 1, r.y - 1, r.width + 2, r.height + 2);
        ctx.strokeStyle = "#9aa7b8";
        ctx.lineWidth = 1;
        ctx.strokeRect(r.x - 1, r.y - 1, r.width + 2, r.height + 2);
      }
      const first = onPage[0];
      if (first && fieldAdorn.label) {
        ctx.font = ADORNMENT_LABEL_FONT;
        const w = ctx.measureText(fieldAdorn.label).width + ADORNMENT_LABEL_PAD_X;
        const tx = first.x - 1;
        const ty = first.y - 1 - ADORNMENT_TAB_H;
        ctx.fillStyle = "#c7d2e0";
        ctx.beginPath();
        ctx.roundRect(tx, ty, w, ADORNMENT_TAB_H, [3, 3, 0, 0]);
        ctx.fill();
        ctx.fillStyle = "#2b3a4a";
        ctx.fillText(fieldAdorn.label, tx + ADORNMENT_LABEL_OFFSET_X, ty + ADORNMENT_LABEL_OFFSET_Y);
      }
    }

    // 2e. develop-mode inspector highlight: a devtools-blue translucent fill +
    // solid stroke + a labelled tab over the hovered tree node's painted region.
    // Drawn last of the overlays (above selection/sdt/field) so it reads as an
    // ephemeral inspection cue, never as a persistent document decoration.
    if (inspectorAdorn) {
      const onPage = inspectorAdorn.rects.filter((r) => r.pageIndex === page.index);
      for (const r of onPage) {
        ctx.fillStyle = "rgba(56,121,217,0.18)";
        ctx.fillRect(r.x - 1, r.y - 1, r.width + 2, r.height + 2);
        ctx.strokeStyle = "#3879d9";
        ctx.lineWidth = 1;
        ctx.strokeRect(r.x - 1, r.y - 1, r.width + 2, r.height + 2);
      }
      const first = onPage[0];
      if (first && inspectorAdorn.label) {
        ctx.font = ADORNMENT_LABEL_FONT;
        const w = ctx.measureText(inspectorAdorn.label).width + ADORNMENT_LABEL_PAD_X;
        const tx = first.x - 1;
        const ty = first.y - 1 - ADORNMENT_TAB_H;
        ctx.fillStyle = "#3879d9";
        ctx.beginPath();
        ctx.roundRect(tx, ty, w, ADORNMENT_TAB_H, [3, 3, 0, 0]);
        ctx.fill();
        ctx.fillStyle = "#ffffff";
        ctx.fillText(inspectorAdorn.label, tx + ADORNMENT_LABEL_OFFSET_X, ty + ADORNMENT_LABEL_OFFSET_Y);
      }
    }

    // 3. blocks: text fragments (one fillText each), images, table grids
    ctx.textBaseline = "alphabetic";
    for (const block of page.blocks) paintBlock(ctx, block, page.index);
    for (const block of page.struck ?? []) paintStruck(ctx, block, page.index);

    // 3a. column separator rules (w:cols/@w:sep) — thin vertical lines in gaps.
    for (const rule of page.columnRules ?? []) {
      ctx.strokeStyle = theme.columnSeparator;
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(Math.round(rule.x) + 0.5, rule.top);
      ctx.lineTo(Math.round(rule.x) + 0.5, rule.bottom);
      ctx.stroke();
    }

    // 3b. footnote / endnote separator rule (1/3 content width, Word style)
    for (const ruleY of [page.footnoteRuleY, page.endnoteRuleY]) {
      if (ruleY === undefined) continue;
      const cw = page.widthPx - page.marginPx.left - page.marginPx.right;
      ctx.strokeStyle = theme.footnoteRule;
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(page.marginPx.left, ruleY + 0.5);
      ctx.lineTo(page.marginPx.left + cw * FOOTNOTE_RULE_WIDTH_FRACTION, ruleY + 0.5);
      ctx.stroke();
    }

    // 3c. margin line numbers (w:lnNumType) — pre-measured, right-aligned labels.
    if (page.lineNumbers) {
      ctx.textBaseline = "alphabetic";
      for (const ln of page.lineNumbers) {
        ctx.font = charStyleToFont(ln.style);
        ctx.fillStyle = ln.style.color;
        ctx.fillText(ln.text, ln.x, ln.baseline);
      }
    }

    // 4. the text of the header and the footer while one is edited.
    if (bandEditMode) for (const b of bands) if (!isFloating(b)) paintBlock(ctx, b, page.index);

    // 4b. review track-changes overlays (over text): insertion underlines,
    //     deletion strikes, margin change-bars + comment pins.
    for (const r of reviewDecos.inserts) {
      if (r.pageIndex !== page.index) continue;
      ctx.fillStyle = r.color;
      const width = r.end ? r.height * 0.45 : r.width;
      if (r.end) {
        ctx.font = `${Math.round(r.height * 0.7)}px sans-serif`;
        ctx.fillText("¶", r.x + 1, r.y + r.height * 0.78);
      }
      ctx.fillRect(r.x, r.y + r.height - (r.leading ?? 0) - 2, width, 1.6); // right under the text
    }
    for (const r of reviewDecos.deletes) {
      if (r.pageIndex !== page.index) continue;
      ctx.fillStyle = r.color;
      ctx.fillRect(r.x, r.y, r.width, r.height); // see strikeRects
    }
    for (const r of reviewDecos.changeBars) {
      if (r.pageIndex !== page.index) continue;
      ctx.fillStyle = r.color;
      ctx.fillRect(r.x, r.y, r.width, r.height);
    }
    for (const pin of reviewDecos.pins) {
      if (pin.pageIndex !== page.index) continue;
      ctx.beginPath();
      ctx.arc(pin.x, pin.y + PIN_OFFSET_PX, PIN_RADIUS_PX, 0, Math.PI * 2);
      ctx.fillStyle = pin.resolved ? theme.reviewPinResolved : pin.color;
      ctx.fill();
      ctx.lineWidth = 1;
      ctx.strokeStyle = theme.reviewPinStroke;
      ctx.stroke();
    }

    // 4b'. misspelled words
    const misspelled = spellingMarks?.(page, inView.has(placeholders[page.index]!)) ?? [];
    if (misspelled.length > 0) {
      ctx.strokeStyle = theme.spelling;
      ctx.lineWidth = 1.1;
      ctx.beginPath();
      for (const r of misspelled) {
        const y = r.y + r.height - (r.leading ?? 0) - 1;
        ctx.moveTo(r.x, y);
        for (let x = 2, up = true; x <= r.width; x += 2, up = !up) ctx.lineTo(r.x + x, up ? y - 2 : y);
      }
      ctx.stroke();
    }

    // 4c. embedder custom decorations (over text): underlines, stroked boxes,
    //     and anchored badges. See the decorations API.
    for (const r of decorations.underlines) {
      if (r.pageIndex !== page.index) continue;
      const t = r.thickness ?? 1.6;
      ctx.fillStyle = r.color;
      ctx.fillRect(r.x, r.y + r.height - (r.leading ?? 0) - t, r.width, t);
    }
    for (const r of decorations.boxes) {
      if (r.pageIndex !== page.index) continue;
      ctx.strokeStyle = r.color;
      ctx.lineWidth = r.thickness ?? 1;
      ctx.strokeRect(r.x, r.y, r.width, r.height);
    }
    for (const badge of decorations.badges) {
      if (badge.pageIndex !== page.index) continue;
      if (badge.label !== undefined && badge.label !== "") {
        // A rounded pill sized to the label, anchored just above the position.
        ctx.font = ADORNMENT_LABEL_FONT;
        const w = ctx.measureText(badge.label).width + 8;
        const h = BADGE_HEIGHT;
        const bx = badge.x;
        const by = badge.y - h - 1;
        ctx.fillStyle = badge.color;
        ctx.beginPath();
        ctx.roundRect(bx, by, w, h, 3);
        ctx.fill();
        ctx.fillStyle = "#ffffff";
        ctx.fillText(badge.label, bx + 4, by + h - 4);
      } else {
        // A plain dot at the position.
        ctx.beginPath();
        ctx.arc(badge.x, badge.y, BADGE_DOT_RADIUS, 0, Math.PI * 2);
        ctx.fillStyle = badge.color;
        ctx.fill();
      }
    }

    // 5. story-edit affordance: dim the body, dash the band boundary.
    if (bandEditMode) {
      // The body's REAL content box — tall bands push it past the margins, and
      // the boundary dash must sit at the body/band edge, never across band text.
      const contentTop = page.contentTopPx;
      const contentBottom = page.contentBottomPx;
      ctx.fillStyle = "rgba(255,255,255,0.55)";
      ctx.fillRect(0, contentTop, page.widthPx, contentBottom - contentTop);
      const boundaryY = bandEditMode === "header" ? contentTop : contentBottom;
      ctx.strokeStyle = theme.accent;
      ctx.setLineDash([4, 3]);
      ctx.beginPath();
      ctx.moveTo(0, boundaryY + 0.5);
      ctx.lineTo(page.widthPx, boundaryY + 0.5);
      ctx.stroke();
      ctx.setLineDash([]);
    }

    // 6. column-resize hover guide: the vertical boundary the pointer will drag,
    //    drawn as a crisp accent line with a soft grab-zone band behind it.
    if (colGuide && colGuide.pageIndex === page.index) {
      const gx = colGuide.x;
      ctx.save();
      ctx.fillStyle = theme.accent;
      ctx.globalAlpha = 0.16;
      ctx.fillRect(gx - 3, colGuide.y, 6, colGuide.height); // grab zone (matches the 6px grip)
      ctx.globalAlpha = 1;
      ctx.fillRect(gx - 0.75, colGuide.y, 1.5, colGuide.height); // the line itself
      ctx.restore();
    }

    // 6b. row-resize hover guide: the horizontal boundary the pointer will drag,
    //     drawn as a crisp accent line with a soft grab-zone band behind it.
    if (rowGuide && rowGuide.pageIndex === page.index) {
      const gy = rowGuide.y;
      ctx.save();
      ctx.fillStyle = theme.accent;
      ctx.globalAlpha = 0.16;
      ctx.fillRect(rowGuide.x, gy - 3, rowGuide.width, 6); // grab zone (matches the 6px grip)
      ctx.globalAlpha = 1;
      ctx.fillRect(rowGuide.x, gy - 0.75, rowGuide.width, 1.5); // the line itself
      ctx.restore();
    }

    // 7. develop-mode layout overlays — drawn on top of everything so the structure
    //    is visible over the text. Each kind strokes from the live layout tree.
    if (debugOverlays.size > 0) drawDebugOverlays(ctx, page);
    return true;
  }

  /** Stroke the enabled layout-debug overlays for one page. */
  function drawDebugOverlays(ctx: CanvasRenderingContext2D, page: Page): void {
    const on = (k: string): boolean => debugOverlays.has(k);
    const contentRight = page.widthPx - page.marginPx.right;
    ctx.save();
    ctx.lineWidth = 1;

    // margins / content box
    if (on("margins")) {
      ctx.strokeStyle = "rgba(150,150,165,0.7)";
      ctx.setLineDash([4, 3]);
      ctx.strokeRect(page.marginPx.left + 0.5, page.marginPx.top + 0.5, contentRight - page.marginPx.left - 1, page.heightPx - page.marginPx.top - page.marginPx.bottom - 1);
      ctx.setLineDash([]);
    }

    const drawParaOverlays = (pb: PlacedBlock): void => {
      // line + fragment + baseline boxes
      for (const line of pb.lines) {
        const ly = pb.y + line.y;
        let lx = contentRight, lr = pb.x;
        for (const f of line.fragments) { lx = Math.min(lx, pb.x + f.x); lr = Math.max(lr, pb.x + f.x + f.width); }
        if (line.fragments.length === 0) { lx = pb.x; lr = pb.x + 6; }
        if (on("lineBoxes")) {
          ctx.strokeStyle = "rgba(126,198,153,0.55)";
          ctx.strokeRect(lx + 0.5, ly + 0.5, Math.max(1, lr - lx - 1), Math.max(1, line.height - 1));
        }
        if (on("fragments")) {
          ctx.strokeStyle = "rgba(215,186,125,0.6)";
          for (const f of line.fragments) ctx.strokeRect(pb.x + f.x + 0.5, ly + 0.5, Math.max(1, f.width - 1), Math.max(1, line.height - 1));
        }
        if (on("baselines")) {
          ctx.strokeStyle = "rgba(229,115,115,0.7)";
          ctx.beginPath();
          ctx.moveTo(lx, ly + line.ascent + 0.5);
          ctx.lineTo(lr, ly + line.ascent + 0.5);
          ctx.stroke();
        }
      }
    };

    for (const pb of page.blocks) {
      if (on("blockBoxes")) {
        ctx.strokeStyle = "rgba(91,155,213,0.7)";
        if (pb.table) ctx.strokeRect(pb.table.x + 0.5, pb.table.y + 0.5, pb.table.width - 1, pb.table.height - 1);
        else if (pb.image) ctx.strokeRect(pb.x + 0.5, pb.y + 0.5, pb.image.width - 1, pb.image.height - 1);
        else {
          const top = pb.y + (pb.lines[0]?.y ?? 0);
          const last = pb.lines[pb.lines.length - 1];
          const bot = last ? pb.y + last.y + last.height : top;
          ctx.strokeRect(pb.x + 0.5, top + 0.5, Math.max(1, contentRight - pb.x - 1), Math.max(1, bot - top - 1));
        }
      }
      if (pb.table) {
        if (on("cells")) {
          ctx.strokeStyle = "rgba(197,134,192,0.7)";
          for (const row of pb.table.rows) for (const cell of row.cells) ctx.strokeRect(cell.x + 0.5, cell.y + 0.5, cell.width - 1, cell.height - 1);
        }
        if (on("lineBoxes") || on("fragments") || on("baselines")) {
          for (const row of pb.table.rows) for (const cell of row.cells) for (const cb of cell.blocks) drawParaOverlays(cb);
        }
      } else {
        drawParaOverlays(pb);
      }
    }

    if (on("pageInfo")) {
      const label = `p${page.index} · #${page.number} · ${Math.round(page.widthPx)}×${Math.round(page.heightPx)}`;
      ctx.font = "10px 'Cascadia Code', Consolas, monospace";
      const w = ctx.measureText(label).width + 8;
      ctx.fillStyle = "rgba(40,42,46,0.85)";
      ctx.fillRect(2, 2, w, 14);
      ctx.fillStyle = "#cfe3f5";
      ctx.fillText(label, 6, 12);
    }
    ctx.restore();
  }

  const imageCache = new Map<string, HTMLImageElement>();

  /** Re-dirty and repaint every mounted page. Used when a bitmap arrives late —
   *  we don't track which pages use which image, and a single captured page index
   *  is wrong for shared images and stale after a remount. */
  function repaintAllLive(): void {
    for (const index of liveCanvases.keys()) dirty.add(index);
    schedule();
  }

  /** Pictures that the browser can't show, and what they are. */
  const unshown = new Map<string, string>();
  async function sayWhatItIs(src: string): Promise<void> {
    try {
      const old = oldPicture(new Uint8Array(await (await fetch(src)).arrayBuffer()));
      if (!old) return;
      unshown.set(src, old.label);
      repaintAllLive();
    } catch {
      // It isn't there at all: its place stays grey.
    }
  }

  function getImage(src: string): HTMLImageElement {
    let img = imageCache.get(src);
    if (!img) {
      img = new Image();
      // A late bitmap (slow network, or a background-tab load where rAF was
      // throttled) must clear its gray placeholder once it decodes.
      img.addEventListener("load", repaintAllLive);
      img.addEventListener("error", () => void sayWhatItIs(src));
      img.src = src;
      imageCache.set(src, img);
    }
    return img;
  }

  function paintWatermark(ctx: CanvasRenderingContext2D, w: PlacedWatermark): void {
    ctx.save();
    ctx.globalAlpha = w.opacity;
    ctx.translate(w.x, w.y);
    ctx.rotate((w.angle * Math.PI) / 180);
    if (w.text) {
      const { text, style, width, ascent, descent } = w.text;
      ctx.scale(w.width / width, w.height / (ascent + descent));
      ctx.font = charStyleToFont(style);
      ctx.fillStyle = style.color;
      ctx.textBaseline = "alphabetic";
      ctx.textAlign = "left";
      ctx.fillText(text, -width / 2, (ascent - descent) / 2);
    } else if (w.src) {
      const img = getImage(w.src);
      if (img.complete && img.naturalWidth > 0) ctx.drawImage(img, -w.width / 2, -w.height / 2, w.width, w.height);
    }
    ctx.restore();
  }

  // Paint only the table cell background fills for a block tree (recursing into
  // nested tables). Hoisted ahead of the highlight layers so opaque fills sit
  // beneath the selection/search highlights instead of burying them.
  function paintCellFills(ctx: CanvasRenderingContext2D, block: PlacedBlock, pageIndex: number): void {
    if (!block.table) return;
    for (const row of block.table.rows) {
      for (const cell of row.cells) {
        if (cell.shading) {
          // Cell fill uses the page-space cell box even for rotated cells.
          ctx.fillStyle = cell.shading;
          ctx.fillRect(cell.x, cell.y, cell.width, cell.height);
        }
        // Child fills (nested-table cells) live in the cell's local frame for a
        // rotated cell — recurse under the same transform as the content pass.
        const rot = cell.rotation;
        if (rot) {
          ctx.save();
          ctx.translate(rot.originX, rot.originY);
          ctx.rotate(rot.angle);
        }
        for (const cb of cell.blocks) paintCellFills(ctx, cb, pageIndex);
        if (rot) ctx.restore();
      }
    }
  }

  // Paint paragraph background fills (w:shd) for a block tree, recursing into
  // table cells. Like paintCellFills, hoisted ahead of the highlight layers so an
  // opaque paragraph fill sits beneath the selection/search bands, not over them.
  function paintParaFills(ctx: CanvasRenderingContext2D, block: PlacedBlock, pageIndex: number): void {
    const d = block.paraDecor;
    if (d?.shading) {
      const box = paraDecorBox(block.x, block.y, d);
      ctx.fillStyle = d.shading;
      ctx.fillRect(box.x, box.y, box.width, box.height);
    }
    if (block.table) {
      for (const row of block.table.rows) {
        for (const cell of row.cells) {
          // Rotated cell: its paragraphs' shading boxes are in the local frame —
          // recurse under the same transform so they land in the cell, not page space.
          const rot = cell.rotation;
          if (rot) {
            ctx.save();
            ctx.translate(rot.originX, rot.originY);
            ctx.rotate(rot.angle);
          }
          for (const cb of cell.blocks) paintParaFills(ctx, cb, pageIndex);
          if (rot) ctx.restore();
        }
      }
    }
  }

  /** Paint a placed drawing shape at absolute (x,y): a GROUP container (PlacedShape
   *  with `children`) recurses into its members (each already offset into the box);
   *  a leaf paints its preset geometry and, if it has one, its text box body (editable
   *  for a top-level shape, read-only when cell-nested — clipped to the box, translated
   *  into the local text frame). Recursive so nested groups compose. Mirrors the PDF
   *  painter (export/pdf/paintBlock.ts). */
  function paintPlacedShape(ctx: CanvasRenderingContext2D, shape: PlacedShape, x: number, y: number, pageIndex: number): void {
    if (shape.children) {
      // A rotated group turns the whole child cluster about the group-box center.
      const rot = shape.rotation;
      if (rot) {
        ctx.save();
        const cx = x + shape.width / 2, cy = y + shape.height / 2;
        ctx.translate(cx, cy);
        ctx.rotate((rot * Math.PI) / 180);
        ctx.translate(-cx, -cy);
      }
      for (const c of shape.children) paintPlacedShape(ctx, c.shape, x + c.x, y + c.y, pageIndex);
      if (rot) ctx.restore();
      return;
    }
    paintShapeCanvas(ctx, shape, x, y);
    // Text box body (editable for a top-level shape, read-only when cell-nested):
    // clip to the box, translate into the local text frame (bodyPr insets +
    // vertical-center offset), and paint each nested paragraph with the same
    // paintBlock used for cell content. When the shape is rotated, the text rotates
    // WITH the geometry about the box center (same transform paintShapeCanvas applies)
    // — the sub-flow layout stays in the local frame; rotation is paint-only. The PDF
    // painter mirrors this (but not the overflow indicator, which is an editor hint).
    const text = shape.text;
    if (text && text.blocks.length > 0) {
      ctx.save();
      if (shape.rotation) {
        const cx = x + shape.width / 2, cy = y + shape.height / 2;
        ctx.translate(cx, cy);
        ctx.rotate((shape.rotation * Math.PI) / 180);
        ctx.translate(-cx, -cy);
      }
      ctx.beginPath();
      ctx.rect(x, y, shape.width, shape.height);
      ctx.clip();
      ctx.beginPath(); // clear the clip rect from the current path
      // Those of the page are under the shape's fill.
      if (!(shape.fill && "none" in shape.fill)) paintHighlights(ctx, (r) => r.pageIndex === pageIndex && r.x >= x && r.y >= y && r.x + r.width <= x + shape.width && r.y + r.height <= y + shape.height);
      ctx.save();
      ctx.translate(x + text.offsetX, y + text.offsetY);
      for (const cb of text.blocks) paintBlock(ctx, cb, pageIndex);
      ctx.restore();
      // F3: text taller than the box is hard-clipped with no shrink-to-fit; mark it
      // so hidden text isn't invisible. Drawn inside the clip (never spills the box)
      // and under the rotation transform (rotates with the shape).
      if (text.overflow) paintShapeTextOverflow(ctx, x, y, shape.width, shape.height);
      ctx.restore();
    }
  }

  /** 2a and 2b: what search found, and the selection, over fills and under text. The selection
   *  is an adaptive "difference" blend, so that it stays visible on shaded cells too. */
  function paintHighlights(ctx: CanvasRenderingContext2D, isHere: (r: Rect) => boolean): void {
    ctx.fillStyle = theme.searchHighlight;
    for (const r of searchRects) if (isHere(r)) ctx.fillRect(r.x, r.y, r.width, r.height);
    ctx.save();
    ctx.globalCompositeOperation = "difference";
    ctx.globalAlpha = SELECTION_DIFF_ALPHA;
    ctx.fillStyle = SELECTION_DIFF_COLOR;
    for (const r of selectionRects) if (isHere(r)) ctx.fillRect(r.x, r.y, r.width, r.height);
    ctx.restore();
  }

  /** A small "more text below" indicator for a clipped shape text box (F3): a
   *  translucent disc — so it reads on any fill colour — with a downward chevron,
   *  tucked into the box's bottom-right corner. */
  function paintShapeTextOverflow(ctx: CanvasRenderingContext2D, x: number, y: number, w: number, h: number): void {
    const cx = x + w - 8;
    const cy = y + h - 7;
    ctx.save();
    ctx.fillStyle = "rgba(255,255,255,0.72)";
    ctx.beginPath();
    ctx.arc(cx, cy, 6, 0, Math.PI * 2);
    ctx.fill();
    ctx.strokeStyle = "rgba(60,64,67,0.85)";
    ctx.lineWidth = 1.25;
    ctx.lineCap = "round";
    ctx.lineJoin = "round";
    ctx.beginPath();
    ctx.moveTo(cx - 2.6, cy - 1.4);
    ctx.lineTo(cx, cy + 1.4);
    ctx.lineTo(cx + 2.6, cy - 1.4);
    ctx.stroke();
    ctx.restore();
  }

  function paintBlock(ctx: CanvasRenderingContext2D, block: PlacedBlock, pageIndex: number): void {
    if (block.image) {
      const img = getImage(block.image.src);
      const clip = block.image.clip;
      if (clip) {
        ctx.save();
        ctx.beginPath();
        ctx.rect(clip.x, clip.y, clip.width, clip.height);
        ctx.clip();
      }
      // Rotate the bitmap about its box center (ImageBlock.rotation) — paint-only,
      // like the shape rotation transform. Composes with the crop draw below (the
      // source window still maps onto the same destination box, now rotated) and
      // with the cover clip above. The PDF painter mirrors this.
      const rot = block.image.rotation;
      if (rot) {
        ctx.save();
        const cx = block.x + block.image.width / 2, cy = block.y + block.image.height / 2;
        ctx.translate(cx, cy);
        ctx.rotate((rot * Math.PI) / 180);
        ctx.translate(-cx, -cy);
      }
      if (img.complete && img.naturalWidth > 0) {
        const crop = block.image.crop;
        if (crop) {
          // a:srcRect crop: draw only the [left,1-right]×[top,1-bottom] source
          // window into the (already cropped-size) destination box.
          const sx = crop.left * img.naturalWidth;
          const sy = crop.top * img.naturalHeight;
          const sw = Math.max(1, (1 - crop.left - crop.right) * img.naturalWidth);
          const sh = Math.max(1, (1 - crop.top - crop.bottom) * img.naturalHeight);
          ctx.drawImage(img, sx, sy, sw, sh, block.x, block.y, block.image.width, block.image.height);
        } else {
          ctx.drawImage(img, block.x, block.y, block.image.width, block.image.height);
        }
      } else if (unshown.has(block.image.src)) {
        const { src, width, height } = block.image;
        const { image: _picture, ...place } = block;
        paintBlock(ctx, { ...place, custom: boxFor(objectName(unshown.get(src)!), width, height) }, pageIndex);
      } else {
        ctx.fillStyle = theme.imagePlaceholder;
        ctx.fillRect(block.x, block.y, block.image.width, block.image.height);
      }
      if (rot) ctx.restore();
      if (clip) ctx.restore();
      return;
    }
    if (block.shape) {
      paintPlacedShape(ctx, block.shape, block.x, block.y, pageIndex);
      return;
    }
    if (block.equation) {
      paintMathBoxCanvas(
        ctx,
        block.equation,
        block.x,
        block.y + block.equation.baseline,
        MATH_FONT_FAMILY,
        DEFAULT_CHAR_STYLE.color,
      );
      return;
    }
    if (block.custom) {
      const { customType, data, width, height } = block.custom;
      const type = getBlockType(customType);
      ctx.save();
      // Clip to the box and translate to its top-left so the type paints in local
      // [0,width]×[0,height] coordinates (page-local document px, zoom/DPR folded
      // into ctx by the caller — paint-never-measures still holds).
      ctx.beginPath();
      ctx.rect(block.x, block.y, width, height);
      ctx.clip();
      ctx.beginPath(); // clip() keeps the rect in the current path — reset it so a plugin's fill()/stroke() can't paint the clip box
      ctx.translate(block.x, block.y);
      if (type) {
        try {
          type.paint(ctx, { width, height }, customType === CARRIED_OBJECT ? { ...(data as CarriedObject), label: objectName((data as CarriedObject).label) } : data);
        } catch (err) {
          console.error(`[canvas-word] custom block "${customType}" paint() threw`, err);
        }
      } else {
        // Unregistered type: a visible dashed placeholder so a missing
        // registerBlockType is obvious rather than an invisible gap.
        ctx.strokeStyle = "#c0392b";
        ctx.setLineDash([4, 3]);
        ctx.lineWidth = 1;
        ctx.strokeRect(0.5, 0.5, Math.max(1, width - 1), Math.max(1, height - 1));
        ctx.setLineDash([]);
        ctx.fillStyle = "#c0392b";
        ctx.font = "12px sans-serif";
        ctx.fillText(say("canvas.unregisteredBlock", { type: customType }), 6, Math.min(height - 6, 18));
      }
      ctx.restore();
      return;
    }
    if (block.table) {
      const rows = block.table.rows;
      // Cell fills are painted earlier (paintCellFills) so the highlight layers
      // land on top of them; here we paint 1) cell contents, 2) borders on top —
      // so a neighbour's fill never clips an already-drawn shared edge.
      for (const row of rows) {
        for (const cell of row.cells) {
          const clip = cell.contentClip;
          if (clip) {
            ctx.save();
            ctx.beginPath();
            ctx.rect(clip.x, clip.y, clip.width, clip.height);
            ctx.clip();
          }
          // Vertical text: rotate the cell's local content frame into place. The
          // clip above is page-space (set before the transform), so it still bounds
          // the rotated content to the cell box.
          const rot = cell.rotation;
          if (rot) {
            ctx.save();
            ctx.translate(rot.originX, rot.originY);
            ctx.rotate(rot.angle);
          }
          for (const cb of cell.blocks) paintBlock(ctx, cb, pageIndex);
          if (rot) ctx.restore();
          if (clip) ctx.restore();
        }
      }
      for (const row of rows) {
        for (const cell of row.cells) paintCellBorders(ctx, cell, theme.grid);
      }
      ctx.setLineDash([]);
      return;
    }
    // Skip redundant ctx.font assignments — consecutive fragments in a paragraph
    // overwhelmingly share one style, and the setter re-parses the font string
    // even for a no-op value. Tracked per text block; anything that sets ctx.font
    // outside setFont (equation painting, formatting marks) resets the tracker.
    let curFont: string | null = null;
    const setFont = (font: string): void => {
      if (font !== curFont) {
        ctx.font = font;
        curFont = font;
      }
    };
    // List marker — paint-only, on the first line's baseline in the hanging indent.
    const firstLine = block.lines[0];
    if (block.marker && firstLine) {
      const markerBaseline = block.y + firstLine.y + firstLine.ascent;
      // The three default bullets render as vector shapes (◦/▪ are absent from the
      // bundled PDF font subset → tofu); everything else paints as text.
      const shape = bulletShapeFor(block.marker.text, block.marker.style.fontSizePx, block.marker.x, markerBaseline);
      if (shape) {
        paintBulletShape(ctx, shape, block.marker.style.color);
      } else {
        setFont(charStyleToFont(block.marker.style));
        (ctx as CanvasRenderingContext2D & { wordSpacing: string }).wordSpacing = "0px";
        fillInColors(ctx, block.marker.text, block.marker.x, markerBaseline + runVerticalShift(block.marker.style), block.marker.style.color); // the number of a note is raised
      }
      if (block.marker.struck) strikeMarker(ctx, block, block.marker.struck);
    }
    // TOC decoration — paint-only page number + dot leader on its line.
    if (block.toc) {
      const line = block.lines[block.toc.lineIndex];
      if (line) {
        const baseline = block.y + line.y + line.ascent;
        setFont(charStyleToFont(block.toc.style));
        // The number inherits the entry's first-run style; normalize the
        // imported Hyperlink blue so it reads as plain text like the leader.
        ctx.fillStyle = normalizeLinkBlue(block.toc.style.color);
        (ctx as CanvasRenderingContext2D & { wordSpacing: string }).wordSpacing = "0px";
        ctx.fillText(block.toc.numText, block.toc.numX, baseline);
        const lastFrag = line.fragments[line.fragments.length - 1];
        const fromX = block.x + (lastFrag ? lastFrag.x + lastFrag.width : 0) + TOC_LEADER_GAP_PX;
        const toX = block.toc.numX - TOC_LEADER_GAP_PX;
        if (toX > fromX) {
          ctx.save();
          ctx.strokeStyle = theme.tocLeader;
          ctx.lineWidth = 1;
          ctx.setLineDash(TOC_LEADER_DASH);
          ctx.beginPath();
          ctx.moveTo(fromX, baseline);
          ctx.lineTo(toX, baseline);
          ctx.stroke();
          ctx.restore();
        }
      }
    }
    for (const line of block.lines) {
      const baselineY = block.y + line.y + line.ascent;
      if (line.leaders) {
        for (const ld of line.leaders) {
          ctx.save();
          // Leaders inherit the entry's run color; a TOC entry is a hyperlink, so
          // normalize its blue to plain text (matching the de-linked entry text).
          ctx.strokeStyle = normalizeLinkBlue(ld.color);
          ctx.lineWidth = leaderWidth(ld.fontSizePx);
          ctx.setLineDash(leaderDash(ld.kind));
          ctx.beginPath();
          ctx.moveTo(block.x + ld.x1, baselineY);
          ctx.lineTo(block.x + ld.x2, baselineY);
          ctx.stroke();
          ctx.restore();
        }
      }
      let spacing = 0;
      const letterSpacing = (px: number): void => {
        if (px !== spacing) (ctx as CanvasRenderingContext2D & { letterSpacing: string }).letterSpacing = `${(spacing = px)}px`;
      };
      for (const frag of line.fragments) {
        const s = frag.style;
        const x = block.x + frag.x;
        // sub/superscript: scaled font (already measured that way) + baseline shift,
        // plus any explicit w:position raise/lower (runVerticalShift folds both in).
        const vShift = runVerticalShift(s);
        if (s.highlightColor) {
          ctx.fillStyle = s.highlightColor;
          ctx.fillRect(x, block.y + line.y, frag.width, line.height);
        } else if (s.fieldId && tree?.mergeFields?.has(s.fieldId)) {
          ctx.fillStyle = MERGE_FIELD_SHADE;
          ctx.fillRect(x, block.y + line.y, frag.width, line.height);
        }
        if (frag.equation) {
          ctx.direction = "ltr";
          ctx.textAlign = "left";
          letterSpacing(0);
          // Honor the run's color/decorations: a hyperlinked or underlined/struck
          // inline equation paints in the link color with the rule(s) drawn over
          // its box (highlight was already filled above, with the other frags).
          const rp = runPaintFor(s);
          paintMathBoxCanvasRaw(ctx, frag.equation, x, baselineY, MATH_FONT_FAMILY, rp.color);
          const th = decorationThickness(s.fontSizePx);
          if (rp.underline) paintUnderline(ctx, x, baselineY + UNDERLINE_OFFSET_PX, frag.width, s.fontSizePx, rp);
          ctx.fillStyle = rp.color;
          if (rp.strike) ctx.fillRect(x, baselineY + strikeOffset(s.fontSizePx), frag.width, th);
          curFont = null; // math painting set its own ctx.font
          continue;
        }
        setFont(charStyleToFont(s));
        // EXTERNAL hyperlinks paint blue+underlined as an affordance. In-document
        // anchors ("#bookmark" — TOC entries, cross-references) read as normal
        // paragraph text like Word (handled by runPaint's link normalization).
        const rp = runPaintFor(s);
        ctx.fillStyle = rp.color;
        const wordSpacing = (frag.wordSpacingPx ?? 0) / widthScale(s); // inside the scaling below
        (ctx as CanvasRenderingContext2D & { wordSpacing: string }).wordSpacing = `${wordSpacing}px`;
        // RTL fragment: anchor at its RIGHT edge with an RTL base so the canvas
        // shapes/orders the glyphs correctly (matters for Arabic joining and for
        // neutrals at the run edges). LTR uses the default left anchor.
        const rtl = ((frag.level ?? 0) & 1) === 1;
        ctx.direction = rtl ? "rtl" : "ltr";
        ctx.textAlign = rtl ? "right" : "left";
        // Character width scaling (w:w): the fragment box is already the scaled
        // advance, so stretch the glyphs horizontally about the fragment's left
        // edge to fill it. RTL anchors at the NATURAL right edge so the post-scale
        // right edge lands at x + frag.width.
        letterSpacing(innerSpacingPx(s));
        const wScale = spacing && JOINED_SCRIPT.test(frag.text) ? frag.width / (justifiedWidth(ctx, frag.hang ? frag.text.slice(0, -frag.hang) : frag.text, wordSpacing) || frag.width) : widthScale(s);
        const anchorX = rtl ? x + frag.width / wScale : x;
        if (wScale !== 1) {
          ctx.save();
          ctx.translate(x, 0);
          ctx.scale(wScale, 1);
          ctx.translate(-x, 0);
        }
        fillInColors(ctx, frag.text, anchorX, baselineY + vShift, rp.color, rtl, wordSpacing);
        if (wScale !== 1) ctx.restore();

        const th = decorationThickness(s.fontSizePx);
        if (rp.underline) {
          paintUnderline(ctx, x, baselineY + vShift + UNDERLINE_OFFSET_PX, frag.width, s.fontSizePx, rp);
        }
        if (rp.strike) {
          ctx.fillStyle = rp.color;
          ctx.fillRect(x, baselineY + vShift + strikeOffset(drawnSize(s)), frag.width, th);
        }
        // Double strikethrough (w:dstrike): two rules straddling the single-strike line.
        if (s.doubleStrikethrough) {
          ctx.fillStyle = rp.color;
          for (const off of doubleStrikeOffsets(drawnSize(s))) {
            ctx.fillRect(x, baselineY + vShift + off, frag.width, th);
          }
        }
      }
      letterSpacing(0);
      // Reset the text-direction state RTL fragments may have left, so markers,
      // the next block, and overlays draw with the default left anchor.
      ctx.direction = "ltr";
      ctx.textAlign = "left";
      if (showFormattingMarks) {
        paintFormattingMarks(ctx, block, line, baselineY);
        curFont = null; // formatting marks set their own ctx.font
      }
    }
    if (block.joined) paintStruckEnd(ctx, block, block.joined.color);
    // Paragraph border box (w:pBdr) — drawn over the (already-filled) shading and
    // text, like a cell's edges. `between` is not drawn for a standalone paragraph.
    if (block.paraDecor?.borders) {
      const d = block.paraDecor;
      const b = d.borders!;
      // The box includes the lines and the room up to the text (paraDecorBox), so the
      // rules sit outside the glyphs — identical to the PDF painter.
      const box = paraDecorBox(block.x, block.y, d);
      const x = box.x;
      const yT = box.y;
      const xR = box.x + box.width;
      const yB = box.y + box.height;
      strokeCellEdge(ctx, b.top, x, yT, xR, yT, 0, 1);
      strokeCellEdge(ctx, b.bottom, x, yB, xR, yB, 0, -1);
      strokeCellEdge(ctx, b.left, x, yT, x, yB, 1, 0);
      strokeCellEdge(ctx, b.right, xR, yT, xR, yB, -1, 0);
      ctx.setLineDash([]);
    }
  }

  /** The end of a section: a double dotted rule from the text to the edge of its column with
   *  the kind of break in the middle, cut off where the column ends. */
  function paintSectionBreak(ctx: CanvasRenderingContext2D, end: NonNullable<PlacedBlock["sectionBreak"]>, from: number, y: number): void {
    const label = say(SECTION_BREAK_LABEL[end.type]);
    ctx.save();
    ctx.beginPath();
    ctx.rect(from, y - 10, Math.max(0, end.right - from), 20);
    ctx.clip();
    ctx.font = "11px sans-serif";
    const w = ctx.measureText(label).width + 12;
    const x = Math.max(from, (from + end.right - w) / 2);
    ctx.lineWidth = 1;
    ctx.setLineDash([1, 2]);
    for (const [a, b] of [[from, x], [x + w, end.right]] as const) {
      if (b - a < 4) continue;
      for (const dy of [-1.5, 1.5]) {
        ctx.beginPath();
        ctx.moveTo(a, Math.round(y) + dy);
        ctx.lineTo(b, Math.round(y) + dy);
        ctx.stroke();
      }
    }
    ctx.fillText(label, x + 6, y + 4);
    ctx.restore();
  }

  /** The end of a paragraph that is deleted: a struck "¶". */
  function paintStruckEnd(ctx: CanvasRenderingContext2D, block: PlacedBlock, color: string): void {
    const line = block.lines[block.lines.length - 1];
    if (!line) return;
    const last = line.fragments[line.fragments.length - 1];
    const x = block.x + (last ? last.x + last.width : 0) + 1;
    ctx.fillStyle = color;
    ctx.font = `${Math.round(line.ascent * 0.95)}px sans-serif`;
    ctx.fillText("¶", x, block.y + line.y + line.ascent);
    ctx.fillRect(x, block.y + line.y + line.ascent + markOffset(line.ascent), line.ascent * 0.6, MARK_PX);
  }

  /** Something that a suggestion deleted. */
  function paintStruck(ctx: CanvasRenderingContext2D, block: PlacedBlock, pageIndex: number): void {
    paintBlock(ctx, block, pageIndex);
    if (block.struck) strikeOut(ctx, block, block.struck.color);
  }

  /** A line through the number or bullet of a list item. */
  function strikeMarker(ctx: CanvasRenderingContext2D, { marker, lines, y }: PlacedBlock, color: string): void {
    const line = lines[0];
    if (!marker || !line) return;
    ctx.save();
    ctx.font = charStyleToFont(marker.style);
    ctx.fillStyle = color;
    ctx.fillRect(marker.x, y + line.y + line.ascent + markOffset(marker.style.fontSizePx), ctx.measureText(marker.text).width, MARK_PX);
    ctx.restore();
  }

  function strikeOut(ctx: CanvasRenderingContext2D, block: PlacedBlock, color: string): void {
    for (const row of block.table?.rows ?? []) for (const { blocks, rotation: rot } of row.cells) {
      ctx.save();
      if (rot) {
        ctx.translate(rot.originX, rot.originY);
        ctx.rotate(rot.angle);
      }
      for (const b of blocks) strikeOut(ctx, b, color);
      ctx.restore();
    }
    const object = block.image ?? block.shape ?? block.equation ?? block.custom;
    if (object) {
      const { x, y } = block;
      const [right, bottom] = [x + object.width, y + object.height];
      ctx.strokeStyle = color;
      ctx.lineWidth = 1.6;
      ctx.strokeRect(x, y, object.width, object.height);
      ctx.beginPath();
      ctx.moveTo(x, y);
      ctx.lineTo(right, bottom);
      ctx.moveTo(right, y);
      ctx.lineTo(x, bottom);
      ctx.stroke();
    }
    strikeMarker(ctx, block, color);
    let any = false;
    for (const line of block.lines) {
      if (line.fragments.length === 0) continue;
      any = true;
      ctx.fillStyle = color;
      for (const s of strikesOf(line)) ctx.fillRect(block.x + s.x, block.y + line.y + s.y, s.right - s.x, MARK_PX);
    }
    if (!any) paintStruckEnd(ctx, block, color);
  }

  /** Non-printing marks for one line, drawn on top of its text: a center dot per
   *  space, a "→" in each tab gap, and a "¶"/"↵" at a paragraph end / soft break.
   *  Overlay only — positions come from layout (engine flags + geometry), so paint
   *  never measures anything that could affect line breaking. */
  function paintFormattingMarks(
    ctx: CanvasRenderingContext2D,
    block: PlacedBlock,
    line: LineBox,
    baselineY: number,
  ): void {
    ctx.fillStyle = theme.formattingMark;
    ctx.strokeStyle = theme.formattingMark;

    // Space dots — a small disc at the mid-height of each rendered U+0020.
    const midY = block.y + line.y + line.height / 2;
    for (const frag of line.fragments) {
      if (frag.text.indexOf(" ") < 0) continue;
      const r = Math.max(0.6, Math.min(1.4, frag.style.fontSizePx / 18));
      for (const cx of spaceMarkXs(frag)) {
        ctx.beginPath();
        ctx.arc(block.x + cx, midY, r, 0, Math.PI * 2);
        ctx.fill();
      }
    }
    // And of the spaces behind the text, for as long as they have room.
    line.trail?.slice(1).forEach(({ x }, i) => {
      const before = line.trail![i]!.x;
      if (Math.abs(x - before) < 1 || line.tabArrows?.some((a) => Math.min(x, before) < a.x2 && Math.max(x, before) > a.x1)) return;
      ctx.beginPath();
      ctx.arc(block.x + (before + x) / 2, midY, Math.max(0.6, Math.min(1.4, line.ascent / 16)), 0, Math.PI * 2);
      ctx.fill();
    });

    // Tab arrows — a "→" spanning the gap the tab opened, on the baseline.
    if (line.tabArrows) {
      const arrowSize = Math.round(line.ascent * 0.85);
      ctx.font = `${arrowSize}px sans-serif`;
      ctx.textAlign = "center";
      for (const a of line.tabArrows) {
        ctx.fillText("→", block.x + (a.x1 + a.x2) / 2, baselineY);
      }
      ctx.textAlign = "left";
    }

    // Paragraph end (¶) or manual line break (↵), just past the last glyph.
    if (line.paragraphEnd || line.lineBreak) {
      const lastFrag = line.fragments[line.fragments.length - 1];
      const endX = block.x + (line.trail?.at(-1)!.x ?? (lastFrag ? lastFrag.x + lastFrag.width : 0));
      const glyphSize = Math.round(line.ascent * 0.95);
      ctx.font = `${glyphSize}px sans-serif`;
      ctx.fillText(line.paragraphEnd ? "¶" : "↵", endX + 1, baselineY);
      if (block.sectionBreak && line.paragraphEnd) paintSectionBreak(ctx, block.sectionBreak, endX + 1 + glyphSize, midY);
    }
  }

  const pagesOf = (rects: Rect[]): number[] => [...new Set(rects.map((r) => r.pageIndex))];

  return {
    setTree(next: LayoutTree): void {
      // Placeholders must be rebuilt when the page COUNT or any page's
      // DIMENSIONS change (sections can resize pages without adding any).
      const dimsChanged =
        !tree ||
        tree.pages.length !== next.pages.length ||
        next.pages.some((p, i) => {
          const prev = tree!.pages[i]!;
          return prev.widthPx !== p.widthPx || prev.heightPx !== p.heightPx;
        });
      tree = next;
      if (dimsChanged) {
        prevPages.clear(); // page set / geometry changed wholesale
        rebuildPlaceholders();
      } else {
        // Same page set & dimensions: repaint only the live pages whose paint
        // inputs actually changed (typing usually touches one page; the rest of
        // the mounted canvases are identical and can be left alone).
        for (const i of liveCanvases.keys()) {
          const page = next.pages[i]!;
          if (!paintInputsEqual(prevPages.get(i), page)) {
            dirty.add(i);
            prevPages.set(i, page);
          }
        }
      }
      schedule();
    },

    setBandEditMode(band: "header" | "footer" | null): void {
      if (band === bandEditMode) return;
      bandEditMode = band;
      for (const i of liveCanvases.keys()) dirty.add(i);
      schedule();
    },

    setSelectionRects(rects: Rect[]): void {
      const affected = new Set([...pagesOf(selectionRects), ...pagesOf(rects)]);
      selectionRects = rects;
      for (const i of affected) if (liveCanvases.has(i)) dirty.add(i);
      schedule();
    },

    setSpelling(marks: (page: Page, seen: boolean) => Rect[]): void {
      spellingMarks = marks;
    },

    setSearchRects(rects: Rect[]): void {
      const affected = new Set([...pagesOf(searchRects), ...pagesOf(rects)]);
      searchRects = rects;
      for (const i of affected) if (liveCanvases.has(i)) dirty.add(i);
      schedule();
    },

    setReviewDecorations(decos: ReviewDecorations): void {
      const all = (d: ReviewDecorations): number[] => [
        ...d.comments.map((r) => r.pageIndex),
        ...d.inserts.map((r) => r.pageIndex),
        ...d.deletes.map((r) => r.pageIndex),
        ...d.changeBars.map((r) => r.pageIndex),
        ...d.pins.map((p) => p.pageIndex),
      ];
      const affected = new Set([...all(reviewDecos), ...all(decos)]);
      reviewDecos = decos;
      for (const i of affected) if (liveCanvases.has(i)) dirty.add(i);
      schedule();
    },

    setDecorations(decos: ResolvedDecorations): void {
      const all = (d: ResolvedDecorations): number[] => [
        ...d.highlights.map((r) => r.pageIndex),
        ...d.underlines.map((r) => r.pageIndex),
        ...d.boxes.map((r) => r.pageIndex),
        ...d.badges.map((b) => b.pageIndex),
      ];
      const affected = new Set([...all(decorations), ...all(decos)]);
      decorations = decos;
      for (const i of affected) if (liveCanvases.has(i)) dirty.add(i);
      schedule();
    },

    decorationAt(clientX: number, clientY: number): number | null {
      const pt = this.clientToPage(clientX, clientY);
      if (!pt) return null;
      const inBox = (r: { pageIndex: number; x: number; y: number; width: number; height: number }): boolean =>
        r.pageIndex === pt.pageIndex && pt.x >= r.x && pt.x <= r.x + r.width && pt.y >= r.y && pt.y <= r.y + r.height;
      // Each array paints in order, so the LAST item of each is on top — iterate
      // BACKWARD so an overlapping click resolves to the topmost decoration.
      // Between passes: badges + boxes sit over text; underlines/highlights under.
      for (let i = decorations.badges.length - 1; i >= 0; i--) {
        const b = decorations.badges[i]!;
        if (!b.interactive || b.pageIndex !== pt.pageIndex) continue;
        if (b.label !== undefined && b.label !== "") {
          // A labelled pill drawn just above the anchor (see the badge paint pass).
          // Approximate its width from the label so hit-testing needs no measure.
          const w = Math.max(BADGE_HEIGHT, b.label.length * 7 + 8);
          if (pt.x >= b.x && pt.x <= b.x + w && pt.y >= b.y - BADGE_HEIGHT - 1 && pt.y <= b.y - 1) return b.specIndex;
        } else {
          const dx = pt.x - b.x;
          const dy = pt.y - b.y;
          if (dx * dx + dy * dy <= (BADGE_DOT_RADIUS + 2) * (BADGE_DOT_RADIUS + 2)) return b.specIndex;
        }
      }
      for (let i = decorations.boxes.length - 1; i >= 0; i--) {
        const r = decorations.boxes[i]!;
        if (r.interactive && inBox(r)) return r.specIndex;
      }
      for (let i = decorations.underlines.length - 1; i >= 0; i--) {
        const r = decorations.underlines[i]!;
        if (r.interactive && inBox(r)) return r.specIndex;
      }
      for (let i = decorations.highlights.length - 1; i >= 0; i--) {
        const r = decorations.highlights[i]!;
        if (r.interactive && inBox(r)) return r.specIndex;
      }
      return null;
    },

    reviewPinAt(clientX: number, clientY: number): string | null {
      const pt = this.clientToPage(clientX, clientY);
      if (!pt) return null;
      let best: { id: string; d2: number } | null = null;
      for (const pin of reviewDecos.pins) {
        if (pin.pageIndex !== pt.pageIndex) continue;
        const dx = pt.x - pin.x;
        const dy = pt.y - (pin.y + PIN_OFFSET_PX);
        const d2 = dx * dx + dy * dy;
        if (d2 <= 100 && (!best || d2 < best.d2)) best = { id: pin.threadId, d2 }; // 10px hit radius (larger than the painted disc)
      }
      return best ? best.id : null;
    },

    setSdtAdornment(layers: { rects: Rect[]; label: string }[] | null): void {
      const flat = (ls: { rects: Rect[] }[] | null): Rect[] => (ls ?? []).flatMap((l) => l.rects);
      const affected = new Set([...pagesOf(flat(sdtAdorn)), ...pagesOf(flat(layers))]);
      sdtAdorn = layers && layers.length > 0 ? layers : null;
      for (const i of affected) if (liveCanvases.has(i)) dirty.add(i);
      schedule();
    },

    setFieldAdornment(adorn: { rects: Rect[]; label: string } | null): void {
      const affected = new Set([...pagesOf(fieldAdorn?.rects ?? []), ...pagesOf(adorn?.rects ?? [])]);
      fieldAdorn = adorn;
      for (const i of affected) if (liveCanvases.has(i)) dirty.add(i);
      schedule();
    },

    setInspectorRects(adorn: { rects: Rect[]; label: string } | null): void {
      const affected = new Set([...pagesOf(inspectorAdorn?.rects ?? []), ...pagesOf(adorn?.rects ?? [])]);
      inspectorAdorn = adorn;
      for (const i of affected) if (liveCanvases.has(i)) dirty.add(i);
      schedule();
    },

    setColumnGuide(guide: ColumnGuide | null): void {
      // Value-dedupe: hover fires every mousemove; only repaint when it moves.
      const same =
        colGuide === guide ||
        (!!colGuide && !!guide &&
          colGuide.pageIndex === guide.pageIndex && colGuide.x === guide.x &&
          colGuide.y === guide.y && colGuide.height === guide.height);
      if (same) return;
      const affected = new Set<number>();
      if (colGuide) affected.add(colGuide.pageIndex);
      if (guide) affected.add(guide.pageIndex);
      colGuide = guide;
      for (const i of affected) if (liveCanvases.has(i)) dirty.add(i);
      schedule();
    },

    setRowGuide(guide: RowGuide | null): void {
      // Value-dedupe: hover fires every mousemove; only repaint when it moves.
      const same =
        rowGuide === guide ||
        (!!rowGuide && !!guide &&
          rowGuide.pageIndex === guide.pageIndex && rowGuide.y === guide.y &&
          rowGuide.x === guide.x && rowGuide.width === guide.width);
      if (same) return;
      const affected = new Set<number>();
      if (rowGuide) affected.add(rowGuide.pageIndex);
      if (guide) affected.add(guide.pageIndex);
      rowGuide = guide;
      for (const i of affected) if (liveCanvases.has(i)) dirty.add(i);
      schedule();
    },

    setDebugOverlay(kind: string, on: boolean): void {
      if (on === debugOverlays.has(kind)) return;
      if (on) debugOverlays.add(kind);
      else debugOverlays.delete(kind);
      for (const i of liveCanvases.keys()) dirty.add(i);
      schedule();
    },

    setCaret(caret: CaretRect | null): void {
      lastCaret = caret;
      if (!caret) {
        caretEl.style.display = "none";
        return;
      }
      const ph = placeholders[caret.pageIndex];
      if (!ph) return;
      if (caretEl.parentElement !== ph) ph.appendChild(caretEl);
      caretEl.style.display = "block";
      caretEl.style.left = `${caret.x * zoom - 1}px`;
      caretEl.style.top = `${caret.y * zoom}px`;
      caretEl.style.height = `${caret.height * zoom}px`;
      // Vertical-text cells: rotate the bar about its center so it follows the text
      // angle (a horizontal caret across the column) instead of staying upright.
      caretEl.style.transformOrigin = "center center";
      caretEl.style.transform = caret.angle ? `rotate(${caret.angle}rad)` : "";
      // restart the blink so the caret is solid right after every move (Word behavior)
      caretEl.style.animation = "none";
      void caretEl.offsetWidth;
      caretEl.style.animation = "";
    },

    setRemoteCarets(carets: RemoteCaret[]): void {
      lastRemoteCarets = carets;
      applyRemoteCarets(carets);
    },

    invalidatePages(pageIndexes: number[]): void {
      for (const i of pageIndexes) if (liveCanvases.has(i)) dirty.add(i);
      schedule();
    },

    clientToPage(clientX: number, clientY: number): PagePoint | null {
      if (!tree || placeholders.length === 0) return null;
      const wrapRect = pagesWrap.getBoundingClientRect();
      const yIn = clientY - wrapRect.top - gap;
      // Walk cumulative offsets in DISPLAY px (heights × zoom); pages can have
      // per-section heights and the gap is unscaled (it's flex layout, not zoomed).
      let pageIndex = tree.pages.length - 1;
      let top = 0;
      for (let i = 0; i < tree.pages.length; i++) {
        const h = tree.pages[i]!.heightPx * zoom;
        if (yIn < top + h + gap / 2) {
          pageIndex = i;
          break;
        }
        top += h + gap;
      }
      const pg = tree.pages[pageIndex]!;
      const pageLeft = wrapRect.left + (wrapRect.width - pg.widthPx * zoom) / 2;
      // Return DOCUMENT coords (÷ zoom) so all hit-testing stays zoom-agnostic.
      const rawX = (clientX - pageLeft) / zoom;
      const rawY = (yIn - top) / zoom;
      return {
        pageIndex,
        x: Math.min(pg.widthPx, Math.max(0, rawX)),
        y: Math.min(pg.heightPx, Math.max(0, rawY)),
        inside: rawX >= 0 && rawX <= pg.widthPx && rawY >= 0 && rawY <= pg.heightPx,
      };
    },

    getPageElement(pageIndex: number): HTMLElement | null {
      return placeholders[pageIndex] ?? null;
    },

    caretToContainer(caret: CaretRect): { left: number; top: number } | null {
      const ph = placeholders[caret.pageIndex];
      if (!ph) return null;
      const phRect = ph.getBoundingClientRect();
      const cRect = container.getBoundingClientRect();
      return {
        left: phRect.left - cRect.left + container.scrollLeft + caret.x * zoom,
        top: phRect.top - cRect.top + container.scrollTop + caret.y * zoom,
      };
    },

    ensureVisible(caret: CaretRect, align: "nearest" | "center" = "nearest", room?: () => Room | null): void {
      if (placeholders[caret.pageIndex]) bringIntoView(container, () => this.caretInWindow(caret)!, align, room);
    },

    caretInWindow(caret: CaretRect): { left: number; right: number; top: number; bottom: number } | null {
      const page = placeholders[caret.pageIndex]?.getBoundingClientRect();
      if (!page) return null;
      const [left, top] = [page.left + caret.x * zoom, page.top + caret.y * zoom];
      return { left, right: left, top, bottom: top + caret.height * zoom };
    },

    setZoom(next: number, isMoving = false): void {
      const z = Math.min(zoomMax, Math.max(zoomMin, next));
      if (z === zoom) return;
      zoom = z;
      clearTimeout(zoomSettles);
      zoomSettles = isMoving ? setTimeout(() => ((zoomSettles = undefined), repaintAllLive()), 120) : undefined;
      // Resize placeholders, repaint live canvases at the new scale, reposition
      // the caret. The layout tree is untouched — zoom is pure presentation.
      for (const ph of placeholders) {
        const page = tree?.pages[Number(ph.dataset["page"])];
        if (page) {
          ph.style.width = `${page.widthPx * zoom}px`;
          ph.style.height = `${page.heightPx * zoom}px`;
        }
      }
      if (!isMoving) repaintAllLive();
      if (lastCaret) {
        const ph = placeholders[lastCaret.pageIndex];
        if (ph) {
          caretEl.style.left = `${lastCaret.x * zoom - 1}px`;
          caretEl.style.top = `${lastCaret.y * zoom}px`;
          caretEl.style.height = `${lastCaret.height * zoom}px`;
        }
      }
      applyRemoteCarets(lastRemoteCarets); // peers' carets follow the new zoom
    },
    getZoom(): number {
      return zoom;
    },

    setShowGrid(show: boolean): void {
      if (show === showGrid) return;
      showGrid = show;
      repaintAllLive();
    },
    getShowGrid(): boolean {
      return showGrid;
    },
    setSnapToGrid(snap: boolean): void {
      snapToGrid = snap; // drag-time only — no repaint needed
    },
    getSnapToGrid(): boolean {
      return snapToGrid;
    },
    setGridSpacing(px: number): void {
      const next = Math.max(1, Math.round(px));
      if (next === gridSpacingPx) return;
      gridSpacingPx = next;
      if (showGrid) repaintAllLive();
    },
    getGridSpacing(): number {
      return gridSpacingPx;
    },

    setShowFormattingMarks(show: boolean): void {
      if (show === showFormattingMarks) return;
      showFormattingMarks = show;
      repaintAllLive();
    },
    getShowFormattingMarks(): boolean {
      return showFormattingMarks;
    },

    repaint: repaintAllLive,

    destroy(): void {
      observer.disconnect();
      viewObserver.disconnect();
      document.removeEventListener("visibilitychange", onVisible);
      for (const e of scrolling) e.removeEventListener("scroll", onMove, { capture: true });
      for (const type of ["resize", "scroll"]) viewport?.removeEventListener(type, onMove);
      sizes?.disconnect();
      window.removeEventListener("resize", onMove);
      clearTimeout(zoomSettles);
      if (rafId !== null) cancelAnimationFrame(rafId);
      if (lookRaf !== null) cancelAnimationFrame(lookRaf);
      for (const index of [...liveCanvases.keys()]) unmountPage(index);
      pagesWrap.remove();
    },
  };
}

/** Paint a placed cell's borders: exactly the edges present, an omitted edge means no line
 *  on that side. A cell that says nothing has no lines; the screen alone shows where it is,
 *  dotted, so that nobody takes that for a line (as Word's "View gridlines"). */
function paintCellBorders(ctx: CanvasRenderingContext2D, cell: PlacedTableCell, gridColor: string): void {
  const { x, y, width: w, height: h } = cell;
  if (cell.borders === undefined) {
    ctx.setLineDash([2, 3]);
    ctx.strokeStyle = gridColor;
    ctx.lineWidth = 1;
    ctx.strokeRect(x + 0.5, y + 0.5, w, h);
    return;
  }
  const b = cell.borders;
  strokeCellEdge(ctx, b.top, x, y, x + w, y, 0, 1);
  strokeCellEdge(ctx, b.bottom, x, y + h, x + w, y + h, 0, -1);
  strokeCellEdge(ctx, b.left, x, y, x, y + h, 1, 0);
  strokeCellEdge(ctx, b.right, x + w, y, x + w, y + h, -1, 0);
}

/** One cell edge from (x1,y1) to (x2,y2). (ix,iy) points into the cell interior
 *  and positions the inner stroke of a "double" border. */
function strokeCellEdge(
  ctx: CanvasRenderingContext2D,
  spec: CellBorder | undefined,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  ix: number,
  iy: number,
): void {
  if (!spec) return;
  const w = cellBorderWidth(spec.widthPx);
  ctx.strokeStyle = spec.color;
  ctx.lineWidth = w;
  ctx.setLineDash(cellBorderDash(spec.style, w));
  // Half-pixel align odd-width lines on the perpendicular axis for crisp edges.
  const horizontal = y1 === y2;
  const off = Math.round(w) % 2 ? 0.5 : 0;
  const ox = horizontal ? 0 : off;
  const oy = horizontal ? off : 0;
  const line = (dx: number, dy: number): void => {
    ctx.beginPath();
    ctx.moveTo(x1 + ox + dx, y1 + oy + dy);
    ctx.lineTo(x2 + ox + dx, y2 + oy + dy);
    ctx.stroke();
  };
  line(0, 0);
  if (spec.style === "double") {
    const g = doubleBorderGap(w);
    line(ix * g, iy * g);
  }
  ctx.setLineDash([]);
}
