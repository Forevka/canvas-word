// Geometry queries over the LayoutTree — consumed by the input layer (selection,
// caret movement) and the wiring layer (selection highlight rects). Read-only.
//
// Internals: a flattened, document-ordered line list is built lazily per tree
// (WeakMap cache), and per-fragment grapheme-cluster advances are measured lazily
// with one cached prefix-measureText pass — most fragments are never hit-tested.

import type { CharStyle, DocPosition, DocSelection } from "@cw/shared";
import type { InlineFragment, LayoutTree, LineBox, PageRegion, PlacedBlock, PlacedTableCell } from "./layoutTree";
import { charStyleToFont } from "./metrics";
import { JOINED_SCRIPT } from "./bidi";
import { drawnSize, innerSpacingPx, justifiedWidth, MARK_PX, markOffset, runVerticalShift, widthScale } from "../paint/paintStyle";

export interface CaretRect {
  pageIndex: number;
  x: number;
  y: number;
  height: number;
  /** Rotation (radians) for a caret inside a vertical-text cell — the painter
   *  rotates the bar about its center so it follows the text angle instead of
   *  staying upright. Absent/0 for normal horizontal text. */
  angle?: number;
}

export interface Rect {
  pageIndex: number;
  x: number;
  y: number;
  width: number;
  height: number;
  /** How much of `height` is line spacing below the text (see LineBox). */
  leading?: number;
}

// ---------------------------------------------------------------------------
// Vertical-text cells (w:textDirection tbRl/btLr): the cell's blocks/lines carry
// LOCAL (pre-rotation) coordinates; the cell's `rotation` (translate origin +
// angle) maps them to the page. Hit-testing inverse-rotates the click; caret /
// selection forward-rotate their local results back to page coordinates.

type CellRotation = NonNullable<PlacedTableCell["rotation"]>;

/** Page point → a rotated cell's local frame. */
function rotPageToLocal(rot: CellRotation, px: number, py: number): { lx: number; ly: number } {
  const cos = Math.cos(rot.angle);
  const sin = Math.sin(rot.angle);
  const dx = px - rot.originX;
  const dy = py - rot.originY;
  return { lx: dx * cos + dy * sin, ly: -dx * sin + dy * cos };
}

/** A rotated cell's local point → the page. */
function rotLocalToPage(rot: CellRotation, lx: number, ly: number): { x: number; y: number } {
  const cos = Math.cos(rot.angle);
  const sin = Math.sin(rot.angle);
  return { x: rot.originX + lx * cos - ly * sin, y: rot.originY + lx * sin + ly * cos };
}

/** Axis-aligned page bounding box of a local rect under a cell rotation. */
function rotRectToPage(rot: CellRotation, lx: number, ly: number, w: number, h: number, pageIndex: number): Rect {
  const cs = [
    rotLocalToPage(rot, lx, ly),
    rotLocalToPage(rot, lx + w, ly),
    rotLocalToPage(rot, lx, ly + h),
    rotLocalToPage(rot, lx + w, ly + h),
  ];
  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;
  for (const c of cs) {
    if (c.x < minX) minX = c.x;
    if (c.y < minY) minY = c.y;
    if (c.x > maxX) maxX = c.x;
    if (c.y > maxY) maxY = c.y;
  }
  return { pageIndex, x: minX, y: minY, width: maxX - minX, height: maxY - minY };
}

// ---------------------------------------------------------------------------
// Flattened line list (document order), cached per tree

interface LineEntry {
  pageIndex: number;
  block: PlacedBlock;
  line: LineBox;
  /** Paragraph-text offsets covered by this line (empty line: 0..0). */
  startOffset: number;
  endOffset: number;
  /** The table cell this line lives in, if any — shared by reference across all
   *  of the cell's lines so hit-testing can pin a click to its cell. */
  cell?: PlacedTableCell;
  place?: CellPlace;
}

/** Where a cell is in its table: the first and the last row that it covers, on whatever pages. */
interface CellPlace {
  table: string;
  id: string;
  top: number;
  bottom: number;
  /** It belongs to header rows that are shown once more. */
  repeated: boolean;
}

interface TreeIndex {
  entries: LineEntry[];
  /** blockId -> indexes into entries, in order. */
  byBlock: Map<string, number[]>;
  /** blockId -> document-order ordinal, for cross-block position comparison. */
  blockOrder: Map<string, number>;
  /** Indexes into entries in reading order, and the place of each entry in it. Only where that
   *  isn't the order of the pages: the cells of a row that is divided go on next to each other. */
  reading?: { order: number[]; rank: number[] };
}

const rankOf = (idx: TreeIndex, i: number): number => idx.reading?.rank[i] ?? i;
const entryAt = (idx: TreeIndex, rank: number): LineEntry | undefined => idx.entries[idx.reading ? idx.reading.order[rank]! : rank];

/** Story-editing scope: limit every query to ONE page's margin band. The same
 *  band block ids repeat on every page, so an unscoped lookup would be
 *  ambiguous — the scope pins queries to the page being edited. */
export interface BandScope {
  band: "header" | "footer";
  pageIndex: number;
}

/** Shape text-box editing scope: limit every query to ONE drawing shape's nested
 *  text sub-flow (wps:txbx). Its paragraphs are laid out in the shape's LOCAL
 *  frame; the scoped index shifts them to absolute page coords so caret/hit-test/
 *  selection all work through the SAME geometry queries, with the shape's text
 *  invisible to normal body hit-testing (like a band story). #219. */
export interface ShapeScope {
  shape: string;
  pageIndex: number;
}

/** A restricted-query scope: a margin-band story OR a shape text box. Only
 *  getIndex reads the discriminant; every other query passes it straight through. */
export type GeoScope = BandScope | ShapeScope;

const indexCache = new WeakMap<LayoutTree, TreeIndex>();
const bandIndexCache = new WeakMap<LayoutTree, Map<string, TreeIndex>>();

/** INVARIANT: `entries` is sorted by pageIndex — pages are walked first-to-last
 *  and every entry of a page is appended before the next page starts, so each
 *  page's lines form one contiguous span. pageSpan()'s binary search (and the
 *  `earlier = entries[span.start - 1]` derivation in hitTest) depend on this;
 *  don't reorder the walk without updating them. */
function buildIndex(
  pageBlocks: Iterable<{ pageIndex: number; blocks: PlacedBlock[] }>,
  indexBandTables: boolean,
): TreeIndex {
  const entries: LineEntry[] = [];
  const byBlock = new Map<string, number[]>();
  const blockOrder = new Map<string, number>();
  // The entries of each block, and of each cell with what of it is on later pages.
  const parts: number[][] = [];
  const cells = new Map<string, number[]>();
  const places = new Map<string, CellPlace>();
  let divided = false;
  const indexBlock = (pageIndex: number, block: PlacedBlock, part: number[], depth = 0, cell?: PlacedTableCell, place?: CellPlace): void => {
    if (block.table) {
      // Cell paragraphs are regular PlacedBlocks — index them in cell order and
      // every caret/selection query works inside tables with no special cases.
      // (Band tables stay unindexed; NESTED tables render but their inner cells
      // are read-only — the paragraph locator only goes one level deep.)
      if (!indexBandTables || depth > 0) return;
      const { rows } = block.table;
      for (const [ri, row] of rows.entries()) {
        for (const c of row.cells) {
          const key = `${block.blockId}/${c.originRow}/${c.originCol}`;
          let last = ri;
          while (last + 1 < rows.length && rows[last + 1]!.y < c.y + c.height - 0.5) last++;
          const repeated = block.table.repeated === true;
          const bottom = block.firstLineIndex + last;
          const known = repeated ? undefined : places.get(key);
          const here = known ?? { table: block.blockId, id: key, top: c.originRow, bottom, repeated };
          here.bottom = Math.max(here.bottom, bottom); // it can go on on the next page
          if (!repeated) places.set(key, here);
          const text = c.blocks.find((cb) => cb.lines.length > 0);
          let own = cells.get(key);
          if (own && !(text?.firstLineIndex === 0 && byBlock.has(text.blockId))) divided = true;
          else {
            parts.push((own = [])); // also for a repeated heading
            if (!cells.has(key)) cells.set(key, own);
          }
          for (const cb of c.blocks) indexBlock(pageIndex, cb, own, depth + 1, c, here);
        }
      }
      return;
    }
    if (block.image || block.derived) return; // images carry no lines, and derived ones no caret
    if (!blockOrder.has(block.blockId)) blockOrder.set(block.blockId, blockOrder.size);
    let list = byBlock.get(block.blockId);
    if (!list) {
      list = [];
      byBlock.set(block.blockId, list);
    }
    for (const line of block.lines) {
      if (line.numberOnly) continue;
      // Fragments are stored in VISUAL order, so on a bidi-reordered (RTL/mixed)
      // line fragments[0]/[last] are the visually-, not logically-, first/last —
      // their offsets can run backwards. Scan for the logical min/max so line
      // ownership (entryOf), the caret's line pick, and selection rects stay
      // correct on multi-run RTL lines. (Single-fragment & LTR lines are
      // unaffected: min/max == first/last there.)
      let startOffset = line.emptyOffset ?? 0;
      let endOffset = line.emptyOffset ?? 0;
      if (line.fragments.length > 0) {
        startOffset = Infinity;
        endOffset = -Infinity;
        for (const f of line.fragments) {
          if (f.startOffset < startOffset) startOffset = f.startOffset;
          if (f.endOffset > endOffset) endOffset = f.endOffset;
        }
      }
      if (line.trail) endOffset = Math.max(endOffset, line.trail.at(-1)!.offset);
      if (!place?.repeated) list.push(entries.length); // the caret is in the header rows themselves, not where they are shown again
      part.push(entries.length);
      entries.push({
        pageIndex,
        block,
        line,
        startOffset,
        endOffset,
        ...(cell ? { cell } : {}),
        ...(place ? { place } : {}),
      });
    }
  };
  for (const pb of pageBlocks) {
    for (const block of pb.blocks) {
      const part: number[] = [];
      parts.push(part);
      indexBlock(pb.pageIndex, block, part);
    }
  }
  if (!divided) return { entries, byBlock, blockOrder };
  const order = parts.flat();
  const rank: number[] = [];
  order.forEach((i, at) => (rank[i] = at));
  blockOrder.clear();
  for (const i of order) if (!blockOrder.has(entries[i]!.block.blockId)) blockOrder.set(entries[i]!.block.blockId, blockOrder.size);
  return { entries, byBlock, blockOrder, reading: { order, rank } };
}

/** Index of the first entry whose pageIndex >= p. buildIndex walks pages
 *  first-to-last, so entries are sorted by pageIndex and one page's lines form
 *  a contiguous span. */
function lowerBoundPage(entries: LineEntry[], p: number): number {
  let lo = 0;
  let hi = entries.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (entries[mid]!.pageIndex < p) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/** The contiguous [start, end) entry range of one page. Pointer-driven queries
 *  (hit-testing, hover probes) iterate this span instead of every line in the
 *  document, so a click/hover costs O(lines on the page), not O(lines in doc). */
function pageSpan(idx: TreeIndex, pageIndex: number): { start: number; end: number } {
  return {
    start: lowerBoundPage(idx.entries, pageIndex),
    end: lowerBoundPage(idx.entries, pageIndex + 1),
  };
}

function treeIndex(tree: LayoutTree): TreeIndex {
  let idx = indexCache.get(tree);
  if (idx) return idx;
  idx = buildIndex(
    tree.pages.map((p) => ({ pageIndex: p.index, blocks: p.blocks })),
    true,
  );
  indexCache.set(tree, idx);
  return idx;
}

/** The shape's placed text box body shifted from its LOCAL frame to absolute page
 *  coords, so the shared line index (which reads block.x/y as page coords) works
 *  unchanged. Searches every page for the placed shape; returns null if it has no
 *  laid-out text. */
function shapeTextBlocksAbs(tree: LayoutTree, shapeId: string): { pageIndex: number; blocks: PlacedBlock[] } | null {
  for (const page of tree.pages) {
    for (const b of page.blocks) {
      if (b.blockId !== shapeId || !b.shape?.text) continue;
      const t = b.shape.text;
      const ox = b.x + t.offsetX;
      const oy = b.y + t.offsetY;
      // The paragraphs are pure text (no nested tables/images), so shifting each
      // block's own x/y is enough — lines/fragments stay block-relative.
      const blocks = t.blocks.map((cb) => ({ ...cb, x: cb.x + ox, y: cb.y + oy }));
      return { pageIndex: page.index, blocks };
    }
  }
  return null;
}

function getIndex(tree: LayoutTree, scope?: GeoScope): TreeIndex {
  if (!scope) return treeIndex(tree);
  let perTree = bandIndexCache.get(tree);
  if (!perTree) {
    perTree = new Map();
    bandIndexCache.set(tree, perTree);
  }
  if ("shape" in scope) {
    const key = `shape:${scope.shape}`;
    let idx = perTree.get(key);
    if (!idx) {
      const abs = shapeTextBlocksAbs(tree, scope.shape);
      idx = buildIndex(abs ? [abs] : [], true);
      perTree.set(key, idx);
    }
    return idx;
  }
  const key = `${scope.band}:${scope.pageIndex}`;
  let idx = perTree.get(key);
  if (!idx) {
    // Band tables ARE indexed (imported footers are routinely a table of text
    // beside a page-number paragraph) — their cell paragraphs edit like body cells.
    const blocks = tree.pages[scope.pageIndex]?.[scope.band] ?? [];
    idx = buildIndex([{ pageIndex: scope.pageIndex, blocks }], true);
    perTree.set(key, idx);
  }
  return idx;
}

const scopesCache = new WeakMap<LayoutTree, Map<string, GeoScope[]>>();

const storyTrees = new WeakMap<LayoutTree, Map<string, LayoutTree>>();

/** The pages to look for pictures, shapes and tables on: while a header or footer is open, with
 *  nothing on them but that one. */
export function storyTree(tree: LayoutTree, scope: BandScope | null): LayoutTree {
  if (!scope) return tree;
  let known = storyTrees.get(tree);
  if (!known) storyTrees.set(tree, (known = new Map()));
  const key = `${scope.band}:${scope.pageIndex}`;
  let story = known.get(key);
  if (!story) {
    story = { ...tree, pages: tree.pages.map((p) => ({ ...p, blocks: (p.index === scope.pageIndex && p[scope.band]) || [] })) };
    known.set(key, story);
  }
  return story;
}

/** The headers, footers and text boxes that show a paragraph: a header does on many pages.
 *  Nothing for the body's own. */
export function scopesOf(tree: LayoutTree, blockId: string): readonly GeoScope[] {
  let map = scopesCache.get(tree);
  if (!map) {
    const found = (map = new Map<string, GeoScope[]>());
    const add = (blocks: readonly PlacedBlock[], scope: GeoScope): void => {
      for (const b of blocks) {
        if (b.table) for (const cell of b.table.rows.flatMap((r) => r.cells)) add(cell.blocks, scope);
        else {
          const scopes = found.get(b.blockId);
          if (!scopes) found.set(b.blockId, [scope]);
          else if (scopes.at(-1) !== scope) scopes.push(scope);
        }
      }
    };
    for (const page of tree.pages) {
      if (page.header) add(page.header, { band: "header", pageIndex: page.index });
      if (page.footer) add(page.footer, { band: "footer", pageIndex: page.index });
      for (const b of page.blocks) if (b.shape?.text) add(b.shape.text.blocks, { shape: b.blockId, pageIndex: page.index });
    }
    scopesCache.set(tree, map);
  }
  return map.get(blockId) ?? [];
}

/** Where to look for a paragraph whatever is being edited: the body, or each header, footer or text box that
 *  shows it, beginning with the one given. */
const everyScope = (tree: LayoutTree, blockId: string, first?: GeoScope): readonly (GeoScope | undefined)[] => {
  const all = scopesOf(tree, blockId);
  if (all.length === 0) return [undefined];
  const isFirst = (s: GeoScope): boolean => first !== undefined && ("band" in s ? "band" in first && s.band === first.band && s.pageIndex === first.pageIndex : "shape" in first && s.shape === first.shape);
  const at = all.findIndex(isFirst);
  return at > 0 ? [all[at]!, ...all.slice(0, at), ...all.slice(at + 1)] : all;
};

/** What `rectsOf` finds in every place that shows this text, for marks that stay while something else is edited. */
export const rectsEverywhere = (rectsOf: (tree: LayoutTree, sel: DocSelection, scope?: GeoScope) => Rect[]) =>
  (tree: LayoutTree, sel: DocSelection, first?: GeoScope): Rect[] => everyScope(tree, sel.anchor.blockId, first).flatMap((s) => rectsOf(tree, sel, s));

/** The caret at a position, whatever is being edited. */
export function caretAnywhere(tree: LayoutTree, pos: DocPosition, first?: GeoScope): CaretRect | null {
  for (const s of everyScope(tree, pos.blockId, first)) {
    const rect = caretRect(tree, pos, s);
    if (rect) return rect;
  }
  return null;
}

export function comparePositions(
  tree: LayoutTree,
  a: DocPosition,
  b: DocPosition,
  scope?: GeoScope,
): number {
  const order = getIndex(tree, scope).blockOrder;
  const oa = order.get(a.blockId) ?? 0;
  const ob = order.get(b.blockId) ?? 0;
  return oa !== ob ? oa - ob : a.offset - b.offset;
}

/** Whether `pos` is in a stretch of text, or at its edge. Never in one that isn't on the pages. */
export function isWithin(tree: LayoutTree, pos: DocPosition, { start, end }: { start: DocPosition; end: DocPosition }, scope?: GeoScope): boolean {
  const order = getIndex(tree, scope).blockOrder;
  return [pos, start, end].every((p) => order.has(p.blockId)) && comparePositions(tree, start, pos, scope) <= 0 && comparePositions(tree, pos, end, scope) <= 0;
}

// ---------------------------------------------------------------------------
// Lazy per-fragment cluster advances

interface ClusterInfo {
  /** Local cluster boundary offsets: [0, ...,] text.length — length n+1. */
  boundaries: number[];
  /** Cumulative advance at each boundary — length n+1, advances[0] === 0. */
  advances: number[];
}

const clusterCache = new WeakMap<InlineFragment, ClusterInfo>();
const graphemeSegmenter = new Intl.Segmenter(undefined, { granularity: "grapheme" });
const advCtx = document.createElement("canvas").getContext("2d")!;

function clustersOf(frag: InlineFragment): ClusterInfo {
  let info = clusterCache.get(frag);
  if (info) return info;
  // Inline equation: one atomic cluster spanning the whole box width, so the
  // caret lands only before/after the equation (never "inside" the sentinel).
  if (frag.equation) {
    info = { boundaries: [0, frag.text.length], advances: [0, frag.width] };
    clusterCache.set(frag, info);
    return info;
  }
  advCtx.font = charStyleToFont(frag.style);
  // letter/wordSpacing are supported in all evergreen canvases; must match paint.
  const ctx2 = advCtx as CanvasRenderingContext2D & { letterSpacing: string };
  ctx2.letterSpacing = `${innerSpacingPx(frag.style)}px`;
  const measure = (text: string): number => justifiedWidth(advCtx, text, (frag.wordSpacingPx ?? 0) / widthScale(frag.style));
  const boundaries: number[] = [0];
  const advances: number[] = [0];
  // Character width scaling (w:w): the painted glyphs are stretched horizontally,
  // so scale the cluster advances too, keeping caret hit-testing aligned with paint.
  const scale = frag.style.letterSpacingPx && JOINED_SCRIPT.test(frag.text)
    ? frag.width / (measure(frag.hang ? frag.text.slice(0, -frag.hang) : frag.text) || frag.width)
    : widthScale(frag.style);
  for (const seg of graphemeSegmenter.segment(frag.text)) {
    const end = seg.index + seg.segment.length;
    boundaries.push(end);
    // Prefix measurement keeps kerning/ligature effects consistent with the
    // single fillText the paint layer issues for the whole fragment.
    advances.push(measure(frag.text.slice(0, end)) * scale);
  }
  info = { boundaries, advances };
  clusterCache.set(frag, info);
  return info;
}

/** Block-relative x centers of every rendered U+0020 in a fragment, for the
 *  formatting-marks overlay (the space dots). Reuses the cluster-advance cache
 *  (which folds in letter/word spacing), so each dot sits exactly mid-glyph —
 *  consistent with where the caret lands either side of the space. */
export function spaceMarkXs(frag: InlineFragment): number[] {
  const { boundaries, advances } = clustersOf(frag);
  const xs: number[] = [];
  for (let k = 0; k + 1 < boundaries.length; k++) {
    if (frag.text.slice(boundaries[k]!, boundaries[k + 1]!) === " ") {
      xs.push(frag.x + (advances[k]! + advances[k + 1]!) / 2);
    }
  }
  return xs;
}

/** Model-offset delta (relative to startOffset) of a fragment-text-local index.
 *  Identity unless pretext collapsed whitespace inside the fragment. */
const localToModel = (frag: InlineFragment, local: number): number =>
  frag.offsetMap ? (frag.offsetMap[local] ?? frag.offsetMap[frag.offsetMap.length - 1]!) : local;

/** A bidi-reordered line: at least one fragment carries an embedding level (set
 *  by the engine only when it reordered the line). LTR-only lines keep `level`
 *  undefined and take the original, monotonic-x fast path. */
const isBidiLine = (line: LineBox): boolean => line.fragments.some((f) => f.level !== undefined);
const isRtlFrag = (frag: InlineFragment): boolean => ((frag.level ?? 0) & 1) === 1;

/** Block-local x of `offset` WITHIN one fragment, honoring its direction: in an
 *  RTL fragment the logical prefix occupies the RIGHT side, so the boundary after
 *  k logical clusters sits at (frag.x + width − prefixAdvance). */
export function xWithinFrag(frag: InlineFragment, offset: number): number {
  const { boundaries, advances } = clustersOf(frag);
  const modelLocal = offset - frag.startOffset;
  let adv = advances[advances.length - 1]!;
  for (let k = 0; k < boundaries.length; k++) {
    if (localToModel(frag, boundaries[k]!) >= modelLocal) {
      adv = advances[k]!;
      break;
    }
  }
  return isRtlFrag(frag) ? frag.x + frag.width - adv : frag.x + adv;
}

/** X of `offset` within a bidi-reordered line. Fragments are in VISUAL order, so
 *  the offset can live anywhere in the array; find its owning fragment, else snap
 *  to the visually-nearest fragment edge. */
function xAtOffsetBidi(entry: LineEntry, offset: number): number {
  const { block, line } = entry;
  let bestX = block.x + line.fragments[0]!.x;
  let bestDist = Infinity;
  for (const frag of line.fragments) {
    if (offset >= frag.startOffset && offset <= frag.endOffset) {
      return block.x + xWithinFrag(frag, offset);
    }
    // Track the nearest boundary for the eaten-gap / out-of-range fallback.
    const d = offset < frag.startOffset ? frag.startOffset - offset : offset - frag.endOffset;
    if (d < bestDist) {
      bestDist = d;
      const edgeOff = offset < frag.startOffset ? frag.startOffset : frag.endOffset;
      bestX = block.x + xWithinFrag(frag, edgeOff);
    }
  }
  return bestX;
}

/** X of `offset` within a line, in page coordinates. Clamps into the line. */
function xAtOffset(entry: LineEntry, offset: number): number {
  const { block, line } = entry;
  if (line.trail && (line.fragments.length === 0 || offset > line.trail[0]!.offset)) {
    return block.x + (line.trail.filter((t) => t.offset <= offset).at(-1) ?? line.trail[0]!).x;
  }
  if (line.fragments.length === 0) return block.x;
  if (isBidiLine(line)) return xAtOffsetBidi(entry, offset);
  const first = line.fragments[0]!;
  if (offset <= first.startOffset) return block.x + first.x;
  for (const frag of line.fragments) {
    if (offset > frag.endOffset) continue;
    if (offset < frag.startOffset) return block.x + frag.x; // offset in an eaten gap
    const { boundaries, advances } = clustersOf(frag);
    const modelLocal = offset - frag.startOffset;
    for (let k = 0; k < boundaries.length; k++) {
      if (localToModel(frag, boundaries[k]!) >= modelLocal) return block.x + frag.x + advances[k]!;
    }
    return block.x + frag.x + advances[advances.length - 1]!;
  }
  const lastFrag = line.fragments[line.fragments.length - 1]!;
  const { advances } = clustersOf(lastFrag);
  return block.x + lastFrag.x + advances[advances.length - 1]!;
}

/** Cluster-boundary offset nearest page-x within ONE fragment, honoring its
 *  direction (RTL measures the cursor distance from the fragment's right edge). */
function offsetWithinFrag(frag: InlineFragment, fx: number): number {
  const { boundaries, advances } = clustersOf(frag);
  const rtl = isRtlFrag(frag);
  const target = rtl ? frag.width - fx : fx; // distance along the logical reading run
  for (let k = 0; k + 1 < advances.length; k++) {
    if (target <= advances[k + 1]!) {
      const mid = (advances[k]! + advances[k + 1]!) / 2;
      const boundary = target < mid ? boundaries[k]! : boundaries[k + 1]!;
      return frag.startOffset + localToModel(frag, boundary);
    }
  }
  return frag.endOffset;
}

/** Hit-test x within a bidi-reordered line. Fragments are in visual (L→R) order,
 *  so walk them by x; map within the owning fragment honoring its direction. */
function offsetAtXBidi(entry: LineEntry, x: number): number {
  const { block, line } = entry;
  const local = x - block.x;
  const frags = line.fragments;
  for (let fi = 0; fi < frags.length; fi++) {
    const frag = frags[fi]!;
    const next = frags[fi + 1];
    const fragEnd = frag.x + frag.width;
    if (local > fragEnd) {
      if (next && local >= next.x) continue;
      // In the visual gap after this fragment: snap to the nearer edge. The
      // logical offset at a fragment's visual-right edge depends on direction.
      const here = isRtlFrag(frag) ? frag.startOffset : frag.endOffset;
      if (next) {
        const mid = (fragEnd + next.x) / 2;
        const there = isRtlFrag(next) ? next.endOffset : next.startOffset;
        return local < mid ? here : there;
      }
      return here;
    }
    if (local <= frag.x) {
      // Before the first/this fragment visually: its visual-left edge offset.
      return isRtlFrag(frag) ? frag.endOffset : frag.startOffset;
    }
    return offsetWithinFrag(frag, local - frag.x);
  }
  return entry.endOffset;
}

/** Nearest cluster-boundary offset at page-x within a line (rounds to midpoint). */
function offsetAtX(entry: LineEntry, x: number): number {
  const { block, line } = entry;
  if (line.trail) {
    // Behind the text, on either side: the nearest place, and of those at the same the last.
    const [first, last] = [line.trail[0]!, line.trail.at(-1)!];
    const [at, way] = [x - block.x, last.x < first.x ? -1 : 1];
    if ((at - first.x) * way > 0) return line.trail.reduce((best, t) => (Math.abs(t.x - at) <= Math.abs(best.x - at) ? t : best)).offset;
  }
  if (line.fragments.length === 0) return entry.startOffset;
  if (isBidiLine(line)) return offsetAtXBidi(entry, x);
  const local = x - block.x;
  const first = line.fragments[0]!;
  if (local <= first.x) return first.startOffset;
  for (let fi = 0; fi < line.fragments.length; fi++) {
    const frag = line.fragments[fi]!;
    const next = line.fragments[fi + 1];
    const fragEnd = frag.x + frag.width;
    if (local > fragEnd) {
      if (next && local >= next.x) continue;
      // In the gap after this fragment (or past the last one): nearest edge.
      if (next) {
        const mid = (fragEnd + next.x) / 2;
        return local < mid ? frag.endOffset : next.startOffset;
      }
      return frag.endOffset;
    }
    const { boundaries, advances } = clustersOf(frag);
    const fx = local - frag.x;
    for (let k = 0; k + 1 < advances.length; k++) {
      if (fx <= advances[k + 1]!) {
        const mid = (advances[k]! + advances[k + 1]!) / 2;
        const boundary = fx < mid ? boundaries[k]! : boundaries[k + 1]!;
        return frag.startOffset + localToModel(frag, boundary);
      }
    }
    return frag.endOffset;
  }
  return entry.endOffset;
}

/** The line entry the caret at a position is on (offsets in eaten line-break whitespace
 *  get previous-line affinity, matching where the text visually ended). */
function entryOf(idx: TreeIndex, pos: DocPosition): LineEntry | null {
  return idx.entries[caretIndexOf(idx, pos)] ?? null;
}

/** Where paragraphs that a suggestion joined are shown apart, one place is the end of the first
 *  and the start of the next. What is typed there goes to the first, so the caret is there. */
function caretIndexOf(idx: TreeIndex, pos: DocPosition): number {
  let i = entryIndexOf(idx, pos);
  if (i < 0) return i;
  const lineIdxs = idx.byBlock.get(pos.blockId)!;
  for (let at = lineIdxs.indexOf(i); at > 0; at--) {
    const before = idx.entries[lineIdxs[at - 1]!]!;
    if (!before.block.joined || before.block === idx.entries[i]!.block || before.endOffset !== pos.offset) break;
    i = lineIdxs[at - 1]!;
  }
  return i;
}

function entryIndexOf(idx: TreeIndex, pos: DocPosition): number {
  const lineIdxs = idx.byBlock.get(pos.blockId);
  if (!lineIdxs || lineIdxs.length === 0) return -1;
  let chosen = lineIdxs[0]!;
  for (const li of lineIdxs) {
    if (idx.entries[li]!.startOffset <= pos.offset) chosen = li;
    else break;
  }
  return chosen;
}

// ---------------------------------------------------------------------------
// Columns

/** The part of a page at `y` and the column in it at `x`: the nearest one, from the middle of
 *  one gap to the next. Null on a page of one column, and in the page's footnotes. */
export function columnAt(tree: LayoutTree, pageIndex: number, x: number, y: number): { region: PageRegion; column: number } | null {
  const page = tree.pages[pageIndex];
  if (!page?.regions || (page.footnoteRuleY !== undefined && y >= page.footnoteRuleY)) return null;
  const region = page.regions.filter((r) => r.top <= y + 0.5).at(-1) ?? page.regions[0]!;
  const column = region.columns.findIndex((c, i) => {
    const next = region.columns[i + 1];
    return !next || x < (c.x + c.width + next.x) / 2;
  });
  return { region, column };
}

/** The column a line is laid out in. */
const columnOf = (tree: LayoutTree, e: LineEntry): { region: PageRegion; column: number } | null =>
  columnAt(tree, e.pageIndex, (e.cell?.x ?? e.block.x) + 1, (e.cell?.y ?? e.block.y + e.line.y) + 1);

// ---------------------------------------------------------------------------
// Public queries

export const placedHeight = (b: PlacedBlock): number =>
  (b.table ?? b.image ?? b.shape ?? b.equation ?? b.custom)?.height ?? b.lines.reduce((h, l) => Math.max(h, l.y + l.height), 0);

/** The suggestion that deleted what is shown at this place. */
export function struckAt(tree: LayoutTree, pageIndex: number, x: number, y: number): string | null {
  const page = tree.pages[pageIndex];
  if (!page?.struck) return null;
  const at = columnAt(tree, pageIndex, x, y);
  const { x: left, width } = at?.region.columns[at.column] ?? { x: page.marginPx.left, width: page.widthPx - page.marginPx.left - page.marginPx.right };
  return page.struck.find((b) => {
    const object = b.table ?? b.image ?? b.shape ?? b.equation ?? b.custom;
    const from = object ? b.x : left;
    return x >= from && x < from + (object?.width ?? width) && y >= b.y && y < b.y + placedHeight(b);
  })?.struck!.id ?? null;
}

/** Point on a page -> nearest document position. Vertically-containing lines
 *  are ranked by horizontal distance — table cells put several lines at the
 *  same y, so pure line-by-y would always land in the leftmost column. */
export function hitTest(
  tree: LayoutTree,
  pageIndex: number,
  x: number,
  y: number,
  scope?: GeoScope,
): DocPosition | null {
  const idx = getIndex(tree, scope);
  const span = pageSpan(idx, pageIndex);

  // If the point lands inside a table cell, the caret belongs in THAT cell —
  // never a neighbour. A short line in the clicked cell can sit farther from x
  // than a longer line in the next column, so the x-distance ranking below
  // would otherwise jump columns. Pin candidates to the containing cell.
  let targetCell: PlacedTableCell | undefined;
  for (let i = span.start; i < span.end; i++) {
    const e = idx.entries[i]!;
    if (!e.cell) continue;
    const c = e.cell;
    if (x >= c.x && x < c.x + c.width && y >= c.y && y < c.y + c.height) {
      targetCell = c;
      break;
    }
  }

  const xDistanceAt = (e: LineEntry, xp: number): number => {
    const first = e.line.fragments[0];
    const last = e.line.fragments[e.line.fragments.length - 1];
    const left = e.block.x + (first ? first.x : 0);
    const right = first && last ? e.block.x + last.x + last.width : left + 1;
    return xp < left ? left - xp : xp > right ? xp - right : 0;
  };
  const xDistance = (e: LineEntry): number => xDistanceAt(e, x);

  // Vertical-text cell: inverse-rotate the click into the cell's local frame, then
  // pick the line/offset there (its lines run in local, swapped coordinates).
  if (targetCell?.rotation) {
    const { lx, ly } = rotPageToLocal(targetCell.rotation, x, y);
    let contain: LineEntry | null = null;
    let nearest: LineEntry | null = null;
    let nearestD = Infinity;
    for (let i = span.start; i < span.end; i++) {
      const e = idx.entries[i]!;
      if (e.cell !== targetCell) continue;
      const top = e.block.y + e.line.y;
      const bottom = top + e.line.height;
      if (ly >= top && ly < bottom) {
        if (contain === null || xDistanceAt(e, lx) < xDistanceAt(contain, lx)) contain = e;
      }
      const dy = ly < top ? top - ly : ly > bottom ? ly - bottom : 0;
      const d = dy + xDistanceAt(e, lx) * 0.001;
      if (d < nearestD) {
        nearestD = d;
        nearest = e;
      }
    }
    const pick = contain ?? nearest;
    if (pick) return { blockId: pick.block.blockId, offset: offsetAtX(pick, lx) };
  }

  let containing: LineEntry | null = null; // best line whose vertical span holds y
  let before: LineEntry | null = null; // nearest line fully above y on this page
  let after: LineEntry | null = null; // first line below y on this page
  // Last line on an earlier page: entries are page-ordered, so it's the one
  // right before this page's span.
  const earlier: LineEntry | null = span.start > 0 ? idx.entries[span.start - 1]! : null;

  // On a page with columns or several sections, stay in the column that was clicked.
  const at = scope || targetCell ? null : columnAt(tree, pageIndex, x, y);
  const inColumn = new Set<LineEntry>();
  const inRegion = new Set<LineEntry>();
  if (at) {
    for (let i = span.start; i < span.end; i++) {
      const c = columnOf(tree, idx.entries[i]!);
      if (c?.region !== at.region) continue;
      inRegion.add(idx.entries[i]!);
      if (c.column === at.column) inColumn.add(idx.entries[i]!);
    }
  }
  const pinned = inColumn.size > 0 ? inColumn : inRegion.size > 0 ? inRegion : null;

  for (let i = span.start; i < span.end; i++) {
    const e = idx.entries[i]!;
    if (targetCell && e.cell !== targetCell) continue; // pinned to the clicked cell
    if (pinned && !pinned.has(e)) continue;
    let top = e.block.y + e.line.y;
    let bottom = top + e.line.height;
    // A row of exact height cuts off what doesn't fit: only what is seen of it takes a click.
    if (e.cell && !e.cell.rotation) {
      top = Math.max(top, e.cell.y);
      bottom = Math.min(bottom, e.cell.y + e.cell.height);
      if (top >= bottom) continue;
    }
    if (y >= top && y < bottom) {
      if (containing === null || xDistance(e) < xDistance(containing)) containing = e;
    } else if (bottom <= y) {
      if (before === null || top >= before.block.y + before.line.y) before = e;
    } else if (after === null) {
      after = e;
    }
  }

  const best = containing ?? before ?? after ?? earlier ?? idx.entries[0] ?? null;
  if (!best) return null;
  return { blockId: best.block.blockId, offset: offsetAtX(best, x) };
}

export function caretRect(tree: LayoutTree, pos: DocPosition, scope?: GeoScope): CaretRect | null {
  const e = entryOf(getIndex(tree, scope), pos);
  if (!e) return null;
  const off = Math.min(pos.offset, Math.max(e.endOffset, e.startOffset));
  const rot = e.cell?.rotation;
  if (rot) {
    // Vertical text: the caret's local x is the text-advance position; map the
    // line-center point to the page and carry the cell angle so the painter
    // rotates the bar about its center to follow the text direction.
    const p = rotLocalToPage(rot, xAtOffset(e, off), e.block.y + e.line.y + e.line.height / 2);
    return { pageIndex: e.pageIndex, x: p.x, y: p.y - e.line.height / 2, height: e.line.height, angle: rot.angle };
  }
  return {
    pageIndex: e.pageIndex,
    x: xAtOffset(e, off),
    y: e.block.y + e.line.y,
    height: e.line.height,
  };
}

/** Per-line highlight rectangles; handles multi-block and multi-page selections. */
export const selectionRects = (tree: LayoutTree, sel: DocSelection, scope?: GeoScope): Rect[] => rangeRects(tree, sel, scope, false);

/** The line that strikes a range through: in the middle of its letters, so each size has its own. */
export const strikeRects = (tree: LayoutTree, sel: DocSelection, scope?: GeoScope): Rect[] => rangeRects(tree, sel, scope, true);

/** Where a line is struck through, from left to right without gaps: x from its block, y from its own top. */
export function strikesOf(line: LineBox): { x: number; right: number; y: number }[] {
  const { fragments, ascent } = line;
  if (fragments.length === 0) return [{ x: 0, right: 0, y: ascent + markOffset(ascent) }];
  return fragments.map((f, i) => ({
    x: f.x,
    right: Math.max(f.x + f.width, fragments[i + 1]?.x ?? 0),
    y: ascent + runVerticalShift(f.style) + markOffset(drawnSize(f.style)),
  }));
}

function rangeRects(tree: LayoutTree, sel: DocSelection, scope: GeoScope | undefined, struck: boolean): Rect[] {
  const idx = getIndex(tree, scope);
  const [from, to] =
    comparePositions(tree, sel.anchor, sel.focus, scope) <= 0
      ? [sel.anchor, sel.focus]
      : [sel.focus, sel.anchor];
  const [first, last] = [entryIndexOf(idx, from), entryIndexOf(idx, to)];
  if (first < 0 || last < 0) return [];
  const [fromIdx, toIdx] = [rankOf(idx, first), rankOf(idx, last)];

  const rects: Rect[] = [];
  for (let i = fromIdx; i <= toIdx; i++) {
    const e = entryAt(idx, i)!;
    const y = e.block.y + e.line.y;
    const { height, leading } = e.line;
    const add = (x1: number, x2: number, strikes = struck ? strikesOf(e.line) : undefined): void => {
      const put = (x: number, right: number, top: number, h: number): void => {
        if (right <= x) return;
        if (e.cell?.rotation) rects.push(rotRectToPage(e.cell.rotation, x, top, right - x, h, e.pageIndex));
        else rects.push({ pageIndex: e.pageIndex, x, y: top, width: right - x, height: h, ...(leading && !struck ? { leading } : {}) });
      };
      if (!strikes) return put(x1, x2, y, height);
      // What is before the first piece, or behind the last, such as spaces, goes with it.
      strikes.forEach((s, k) => put(k === 0 ? x1 : Math.max(x1, e.block.x + s.x), k === strikes.length - 1 ? x2 : Math.min(x2, e.block.x + s.right), y + s.y, MARK_PX));
    };
    const lo = i === fromIdx ? from.offset : e.startOffset;
    const hi = i === toIdx ? to.offset : e.endOffset;
    const rot = e.cell?.rotation;
    if (rot) {
      // Vertical text: build the highlight in the cell's local frame, then map it to
      // an axis-aligned page box. (Full per-grapheme selection inside rotated cells
      // is a known limitation; this keeps the highlight contained to the cell.)
      const x1 = i === fromIdx ? xAtOffset(e, from.offset) : xAtOffset(e, e.startOffset);
      const x2 = i === toIdx ? xAtOffset(e, to.offset) : xAtOffset(e, e.endOffset);
      add(Math.min(x1, x2), Math.max(x1, x2));
      continue;
    }
    if (isBidiLine(e.line)) {
      // A logical range can be visually discontiguous: emit one rect per
      // fragment-portion it covers (each fragment is single-direction).
      for (const frag of e.line.fragments) {
        const a = Math.max(lo, frag.startOffset);
        const b = Math.min(hi, frag.endOffset);
        if (b <= a) continue;
        const xa = e.block.x + xWithinFrag(frag, a);
        const xb = e.block.x + xWithinFrag(frag, b);
        add(Math.min(xa, xb), Math.max(xa, xb), struck ? strikesOf({ ...e.line, fragments: [frag] }) : undefined);
      }
      const behind = e.line.trail?.filter((t) => t.offset >= lo && t.offset <= hi).map((t) => e.block.x + t.x) ?? [];
      const [x1, x2] = [Math.min(...behind), Math.max(...behind)];
      if (x2 > x1) add(x1, x2, struck ? strikesOf(e.line).slice(-1) : undefined);
      continue;
    }
    const x1 = i === fromIdx ? xAtOffset(e, from.offset) : xAtOffset(e, e.startOffset);
    // Interior lines extend a touch past the text end (Word marks the line break).
    const x2 = i === toIdx ? xAtOffset(e, to.offset) : xAtOffset(e, e.endOffset) + 4;
    add(x1, x2);
  }
  return rects;
}

/** Next caret stop VISUALLY left (-1) or right (+1) of `pos` within its own line,
 *  for bidi-aware arrow movement. Returns null on a non-bidi line (the caller uses
 *  the cheap logical step) or when `pos` is already at the line's visual edge (the
 *  caller crosses to the adjacent line). Walks every cluster boundary on the line
 *  and picks the nearest stop strictly beyond the caret's current x. */
export function visualCaretStep(
  tree: LayoutTree,
  pos: DocPosition,
  dir: -1 | 1,
  scope?: GeoScope,
): DocPosition | null {
  const e = entryOf(getIndex(tree, scope), pos);
  if (!e || !isBidiLine(e.line)) return null;
  const curX = xAtOffset(e, pos.offset);
  let bestOff = -1;
  let bestX = dir === 1 ? Infinity : -Infinity;
  const consider = (offset: number, x: number): void => {
    if (dir === 1 ? x > curX + 0.01 && x < bestX : x < curX - 0.01 && x > bestX) {
      bestX = x;
      bestOff = offset;
    }
  };
  for (const frag of e.line.fragments) {
    const { boundaries } = clustersOf(frag);
    for (const b of boundaries) {
      const offset = frag.startOffset + localToModel(frag, b);
      consider(offset, xAtOffset(e, offset));
    }
  }
  for (const t of e.line.trail ?? []) consider(t.offset, e.block.x + t.x);
  return bestOff < 0 ? null : { blockId: e.block.blockId, offset: bestOff };
}

/** Home/End need line geometry, not just the model. */
export function lineEdges(
  tree: LayoutTree,
  pos: DocPosition,
  scope?: GeoScope,
): { home: DocPosition; end: DocPosition } | null {
  const e = entryOf(getIndex(tree, scope), pos);
  if (!e) return null;
  return {
    home: { blockId: e.block.blockId, offset: e.startOffset },
    end: { blockId: e.block.blockId, offset: e.endOffset },
  };
}

/** The line that is next at `rank`, seen from `start`. In a table it goes by rows: to the cell above or below that is at
 *  the caret's place, and only past the last row out of the table. `off`: how far a cell is from there. */
function nextLine(idx: TreeIndex, start: LineEntry, rank: number, by: 1 | -1, isElsewhere: (e: LineEntry) => boolean, off: (e: LineEntry) => number): LineEntry | undefined {
  const own = start.place;
  let table = own?.table;
  let row = own ? (by === 1 ? own.bottom + 1 : own.top - 1) : 0;
  let best: { e: LineEntry; off: number } | undefined;
  for (; ; rank += by) {
    const e = entryAt(idx, rank);
    const at = e?.place;
    if (e && (at?.repeated || (e.startOffset === e.endOffset && isElsewhere(e)))) continue;
    if (e && at && at.id === own?.id) return e;
    if (!e || at?.table !== table || !at) {
      if (best) return best.e;
      if (!e || !at) return e;
      table = at.table;
      row = by === 1 ? at.top : at.bottom;
    }
    if (by === 1 ? at.top > row : at.bottom < row) {
      // Behind the row. One that is above it can still be in it, if it goes over several rows.
      if (best && by === 1) return best.e;
      if (!best) row = by === 1 ? at.top : at.bottom;
    }
    if (at.top > row || at.bottom < row) continue;
    const far = off(e);
    if (far === 0) return e;
    if (!best || far < best.off) best = { e, off: far };
  }
}

/** The line before or after: in reading order from the foot of a column to the top of the
 *  next, in a table by its rows. `goalX` comes back moved along when the line is in another column. In a cell with
 *  vertical text it is the place along the line. Without one it is where `pos` is. */
export function positionOnAdjacentLine(
  tree: LayoutTree,
  pos: DocPosition,
  direction: "up" | "down",
  goal: number | undefined,
  scope?: GeoScope,
): { position: DocPosition; goalX: number } | null {
  const idx = getIndex(tree, scope);
  const i = caretIndexOf(idx, pos);
  if (i < 0) return null;
  const by = direction === "up" ? -1 : 1;
  const isElsewhere = (x: LineEntry): boolean => entryOf(idx, { blockId: x.block.blockId, offset: x.startOffset }) !== x;
  const start = idx.entries[i]!;
  const from = scope ? null : columnOf(tree, start);
  const xIn = (e: LineEntry, x: number): number => {
    const to = from && columnOf(tree, e);
    if (!to) return x;
    const a = from.region.columns[from.column]!;
    const b = to.region.columns[to.column]!;
    return x < b.x || x > b.x + b.width ? x + b.x - a.x : x;
  };
  const along = goal ?? xAtOffset(start, pos.offset);
  const onPage = start.cell?.rotation ? caretRect(tree, pos, scope)!.x : along;
  const e = nextLine(idx, start, rankOf(idx, i) + by, by, isElsewhere, (x) => {
    const at = xIn(x, onPage);
    return Math.max(0, x.cell!.x - at, at - x.cell!.x - x.cell!.width);
  });
  if (!e) return null;
  const turned = [start, e].map((x) => x.cell?.rotation);
  let goalX = xIn(e, turned[0] !== undefined && turned[0] !== turned[1] ? onPage : along);
  if (turned[1] && turned[0] !== turned[1]) goalX = 0;
  const position = { blockId: e.block.blockId, offset: offsetAtX(e, goalX) };
  // Without a space between them the end of a line is where the next one begins, and the caret
  // would be there: from below it would never get past it.
  if (position.offset > e.startOffset && entryOf(idx, position) !== e) {
    const last = e.line.fragments.reduce((a, b) => (b.endOffset > a.endOffset ? b : a));
    const { boundaries } = clustersOf(last);
    position.offset = last.startOffset + localToModel(last, boundaries[boundaries.length - 2] ?? 0);
  } else if (position.offset === e.startOffset && isElsewhere(e)) {
    const first = e.line.fragments.reduce((a, b) => (b.startOffset < a.startOffset ? b : a));
    position.offset = first.startOffset + localToModel(first, clustersOf(first).boundaries[1] ?? 0);
  }
  return { position, goalX };
}

// ---------------------------------------------------------------------------
// Object (image) and table-structure hit-testing

export interface ObjectHit {
  blockId: string;
  rect: Rect;
}

function scanImages(
  blocks: PlacedBlock[],
  visit: (b: PlacedBlock) => boolean, // return true to stop
): boolean {
  for (const block of blocks) {
    if (block.image && visit(block)) return true;
    if (block.table) {
      for (const row of block.table.rows) {
        for (const cell of row.cells) if (scanImages(cell.blocks, visit)) return true;
      }
    }
  }
  return false;
}

/** Topmost image under a page point matching `want` — including images inside
 *  table cells. page.blocks is in paint order, so keeping the LAST match yields
 *  the visually-topmost image. (Band objects stay read-only.) */
function hitImage(
  tree: LayoutTree,
  pageIndex: number,
  x: number,
  y: number,
  want: (im: { behind?: boolean }) => boolean,
): ObjectHit | null {
  const page = tree.pages[pageIndex];
  if (!page) return null;
  let hit: ObjectHit | null = null;
  scanImages(page.blocks, (block) => {
    const im = block.image!;
    if (!want(im)) return false;
    const { width, height } = im;
    if (x >= block.x && x <= block.x + width && y >= block.y && y <= block.y + height) {
      hit = { blockId: block.blockId, rect: { pageIndex, x: block.x, y: block.y, width, height } };
    }
    return false;
  });
  return hit;
}

/** Foreground image (inline or in-front-of-text anchor) under a page point.
 *  Behind-text backgrounds are excluded — those select only via the gaps (see
 *  hitTestSelectableObject), so clicks on the text in front fall through. */
export function hitTestObject(tree: LayoutTree, pageIndex: number, x: number, y: number): ObjectHit | null {
  return hitImage(tree, pageIndex, x, y, (im) => im.behind !== true);
}

/** Behind-text image under a page point (full-page backgrounds). */
export function hitTestBehindObject(tree: LayoutTree, pageIndex: number, x: number, y: number): ObjectHit | null {
  return hitImage(tree, pageIndex, x, y, (im) => im.behind === true);
}

/** True when (x,y) lands on the painted glyphs of some text line on the page.
 *  Lets a behind-text image stay selectable in its empty regions without ever
 *  stealing a click meant for the text drawn on top of it. */
export function pointOnText(tree: LayoutTree, pageIndex: number, x: number, y: number, scope?: GeoScope): boolean {
  const idx = getIndex(tree, scope);
  const span = pageSpan(idx, pageIndex);
  for (let i = span.start; i < span.end; i++) {
    const e = idx.entries[i]!;
    const top = e.block.y + e.line.y;
    const bottom = top + e.line.height;
    if (y < top || y >= bottom) continue;
    const first = e.line.fragments[0];
    const last = e.line.fragments[e.line.fragments.length - 1];
    if (!first || !last) continue; // blank line — no glyphs, let the click pass through
    const left = e.block.x + first.x;
    const right = e.block.x + last.x + last.width;
    if (x >= left && x <= right) return true;
  }
  return false;
}

/** Display-equation block under a page point (incl. equations inside table cells).
 *  Equations aren't object-selectable like images (no resize frame); this is used
 *  by the context menu to offer "Edit Equation…". Returns the topmost match. */
export function hitTestEquation(tree: LayoutTree, pageIndex: number, x: number, y: number): ObjectHit | null {
  const page = tree.pages[pageIndex];
  if (!page) return null;
  let hit: ObjectHit | null = null;
  const scan = (blocks: PlacedBlock[]): void => {
    for (const block of blocks) {
      if (block.equation) {
        const { width, height } = block.equation;
        if (x >= block.x && x <= block.x + width && y >= block.y && y <= block.y + height) {
          hit = { blockId: block.blockId, rect: { pageIndex, x: block.x, y: block.y, width, height } };
        }
      }
      if (block.table) for (const row of block.table.rows) for (const cell of row.cells) scan(cell.blocks);
    }
  };
  scan(page.blocks);
  return hit;
}

/** Custom block under a page point (incl. custom blocks inside table cells).
 *  Object-selectable like an equation — a plain, non-resizable selection box. */
export function hitTestCustom(tree: LayoutTree, pageIndex: number, x: number, y: number): ObjectHit | null {
  const page = tree.pages[pageIndex];
  if (!page) return null;
  let hit: ObjectHit | null = null;
  const scan = (blocks: PlacedBlock[]): void => {
    for (const block of blocks) {
      const box = block.custom ?? block.derived;
      if (box) {
        const { width, height } = box;
        const left = block.derived?.x ?? block.x;
        if (x >= left && x <= left + width && y >= block.y && y <= block.y + height) {
          hit = { blockId: block.blockId, rect: { pageIndex, x: left, y: block.y, width, height } };
        }
      }
      if (block.table) for (const row of block.table.rows) for (const cell of row.cells) scan(cell.blocks);
    }
  };
  scan(page.blocks);
  return hit;
}

/** Drawing shape under a page point (incl. shapes inside table cells).
 *  Object-selectable + resizable like an image — the topmost match in paint order.
 *  `want` filters by layer (default: foreground — inline / in-front-of-text; a
 *  behind-text shape only matches when explicitly requested, so text on top stays
 *  clickable — mirrors hitImage, issue #217). */
export function hitTestShape(
  tree: LayoutTree,
  pageIndex: number,
  x: number,
  y: number,
  want: (s: { behind?: boolean }) => boolean = (s) => s.behind !== true,
): ObjectHit | null {
  const page = tree.pages[pageIndex];
  if (!page) return null;
  let hit: ObjectHit | null = null;
  const scan = (blocks: PlacedBlock[]): void => {
    for (const block of blocks) {
      if (block.shape && want(block.shape)) {
        const { width, height } = block.shape;
        if (x >= block.x && x <= block.x + width && y >= block.y && y <= block.y + height) {
          hit = { blockId: block.blockId, rect: { pageIndex, x: block.x, y: block.y, width, height } };
        }
      }
      if (block.table) for (const row of block.table.rows) for (const cell of row.cells) scan(cell.blocks);
    }
  };
  scan(page.blocks);
  return hit;
}

/** Object to select for a click/right-click at a page point: a foreground image
 *  wins anywhere it's hit; a behind-text image is selectable only where no text
 *  covers it (so text on top stays clickable). */
export function hitTestSelectableObject(
  tree: LayoutTree,
  pageIndex: number,
  x: number,
  y: number,
  scope?: GeoScope,
): ObjectHit | null {
  const fg = hitTestObject(tree, pageIndex, x, y);
  if (fg) return fg;
  const sh = hitTestShape(tree, pageIndex, x, y); // foreground shapes (behind excluded)
  if (sh) return sh;
  const eq = hitTestEquation(tree, pageIndex, x, y);
  if (eq) return eq;
  const cu = hitTestCustom(tree, pageIndex, x, y);
  if (cu) return cu;
  if (pointOnText(tree, pageIndex, x, y, scope)) return null;
  // Behind-text layer: an anchored image or shape, selectable only where no text
  // covers it (so text on top keeps the click).
  return hitTestBehindObject(tree, pageIndex, x, y) ?? hitTestShape(tree, pageIndex, x, y, (s) => s.behind === true);
}

/** Where the selection frame for an image OR equation block lives right now
 *  (post-relayout) — drives the object frame for both. */
export function objectRect(tree: LayoutTree, blockId: string): Rect | null {
  for (const page of tree.pages) {
    let rect: Rect | null = null;
    scanImages(page.blocks, (block) => {
      if (block.blockId !== blockId) return false;
      rect = {
        pageIndex: page.index,
        x: block.x,
        y: block.y,
        width: block.image!.width,
        height: block.image!.height,
      };
      return true;
    });
    if (rect) return rect;
  }
  // Equations aren't image blocks; scan them separately (incl. table cells).
  for (const page of tree.pages) {
    const found = scanEquationRect(page.blocks, blockId, page.index);
    if (found) return found;
  }
  // Custom blocks likewise carry their box on the `custom` payload.
  for (const page of tree.pages) {
    let rect: Rect | null = null;
    const scan = (blocks: PlacedBlock[]): void => {
      for (const block of blocks) {
        if (block.custom && block.blockId === blockId) {
          rect = { pageIndex: page.index, x: block.x, y: block.y, width: block.custom.width, height: block.custom.height };
          return;
        }
        if (block.derived && block.blockId === blockId) {
          const x = Math.min(rect?.x ?? Infinity, block.derived.x);
          const y = Math.min(rect?.y ?? Infinity, block.y);
          const right = Math.max(rect ? rect.x + rect.width : 0, block.derived.x + block.derived.width);
          const bottom = Math.max(rect ? rect.y + rect.height : 0, block.y + block.derived.height);
          rect = { pageIndex: page.index, x, y, width: right - x, height: bottom - y };
        }
        if (block.table) for (const row of block.table.rows) for (const cell of row.cells) scan(cell.blocks);
      }
    };
    scan(page.blocks);
    if (rect) return rect;
  }
  // Drawing shapes carry their box on the `shape` payload.
  for (const page of tree.pages) {
    let rect: Rect | null = null;
    const scan = (blocks: PlacedBlock[]): void => {
      for (const block of blocks) {
        if (block.shape && block.blockId === blockId) {
          rect = { pageIndex: page.index, x: block.x, y: block.y, width: block.shape.width, height: block.shape.height };
          return;
        }
        if (block.table) for (const row of block.table.rows) for (const cell of row.cells) scan(cell.blocks);
      }
    };
    scan(page.blocks);
    if (rect) return rect;
  }
  return null;
}

/** Every object-selectable block (image / drawing shape / display equation /
 *  custom) in page + reading order, including those nested in table cells and the
 *  behind-text layer — the order the keyboard object-focus cycle (Tab / F6, E3)
 *  steps through. De-duplicated (an object never splits across pages, but the scan
 *  is defensive) so each object appears once. */
export function listSelectableObjects(tree: LayoutTree): string[] {
  const ids: string[] = [];
  const seen = new Set<string>();
  const push = (id: string): void => {
    if (!seen.has(id)) {
      seen.add(id);
      ids.push(id);
    }
  };
  const scan = (blocks: PlacedBlock[]): void => {
    for (const block of blocks) {
      if (block.image || block.shape || block.equation || block.custom || block.derived) push(block.blockId);
      if (block.table) for (const row of block.table.rows) for (const cell of row.cells) scan(cell.blocks);
    }
  };
  for (const page of tree.pages) scan(page.blocks);
  return ids;
}

function scanEquationRect(blocks: PlacedBlock[], blockId: string, pageIndex: number): Rect | null {
  for (const block of blocks) {
    if (block.equation && block.blockId === blockId) {
      return { pageIndex, x: block.x, y: block.y, width: block.equation.width, height: block.equation.height };
    }
    if (block.table) {
      for (const row of block.table.rows) {
        for (const cell of row.cells) {
          const r = scanEquationRect(cell.blocks, blockId, pageIndex);
          if (r) return r;
        }
      }
    }
  }
  return null;
}

/** Inline equation under a page point: the character RANGE of the equation run
 *  (one U+FFFC), so a click can select it like a small inline object. */
export function inlineEquationAt(
  tree: LayoutTree,
  pageIndex: number,
  x: number,
  y: number,
  scope?: GeoScope,
): { blockId: string; start: number; end: number } | null {
  const idx = getIndex(tree, scope);
  const span = pageSpan(idx, pageIndex);
  for (let i = span.start; i < span.end; i++) {
    const e = idx.entries[i]!;
    const top = e.block.y + e.line.y;
    if (y < top || y >= top + e.line.height) continue;
    for (const frag of e.line.fragments) {
      if (!frag.equation) continue;
      const fx = e.block.x + frag.x;
      if (x >= fx && x <= fx + frag.width) {
        return { blockId: frag.blockId, start: frag.startOffset, end: frag.endOffset };
      }
    }
  }
  return null;
}

/** Hyperlink under a page point, if the fragment there carries one. */
export function linkAt(
  tree: LayoutTree,
  pageIndex: number,
  x: number,
  y: number,
  scope?: GeoScope,
  linkOf: (style: CharStyle) => string | undefined = (style) => style.link,
): string | null {
  const idx = getIndex(tree, scope);
  const span = pageSpan(idx, pageIndex);
  for (let i = span.start; i < span.end; i++) {
    const e = idx.entries[i]!;
    const top = e.block.y + e.line.y;
    if (y < top || y >= top + e.line.height) continue;
    for (const frag of e.line.fragments) {
      const fx = e.block.x + frag.x;
      if (x >= fx && x <= fx + frag.width) return linkOf(frag.style) ?? null;
    }
  }
  return null;
}

export interface ColumnBoundaryHit {
  tableId: string;
  /** Boundary between columns boundaryIndex and boundaryIndex+1. */
  boundaryIndex: number;
  x: number;
  tableX: number;
  tableWidth: number;
  /** This table chunk's vertical extent on the hit page — drives the hover guide. */
  pageIndex: number;
  tableY: number;
  tableHeight: number;
  /** The table's CURRENTLY RENDERED per-column widths — lets a resize that exits
   *  autofit pin the on-screen proportions instead of a stale fractions snapshot.
   *  MODEL order (col 0 first) even under bidiVisual. */
  colWidths: number[];
  /** w:bidiVisual — grid paints right-to-left. The drag must flip its delta sign
   *  (a rightward drag shrinks the model column LEFT of boundaryIndex). */
  bidiVisual: boolean;
}

const COLUMN_GRIP_PX = 6;

/** Interior column boundary of a body table within grip distance of a point.
 *  Boundaries come from colWidths, not row cells — merged cells make row-cell
 *  edges unreliable as column markers. */
export function hitTestColumnBoundary(
  tree: LayoutTree,
  pageIndex: number,
  x: number,
  y: number,
): ColumnBoundaryHit | null {
  const page = tree.pages[pageIndex];
  if (!page) return null;
  for (const block of page.blocks) {
    const t = block.table;
    if (!t) continue;
    if (y < t.y || y > t.y + t.height) continue;
    // Under w:bidiVisual the grid is mirrored about its width (model col 0 paints
    // at the right), so the boundary between model columns ci and ci+1 sits at
    // gridWidth − cumLeft from the table's left edge instead of cumLeft. colWidths
    // stays in MODEL order, so boundaryIndex still maps to the right columns.
    const gridWidth = t.colWidths.reduce((s, w) => s + w, 0);
    let cumLeft = 0;
    for (let ci = 0; ci + 1 < t.colWidths.length; ci++) {
      cumLeft += t.colWidths[ci]!;
      const edge = t.x + (t.bidiVisual ? gridWidth - cumLeft : cumLeft);
      if (Math.abs(x - edge) <= COLUMN_GRIP_PX) {
        return {
          tableId: block.blockId, boundaryIndex: ci, x: edge, tableX: t.x, tableWidth: t.width,
          pageIndex, tableY: t.y, tableHeight: t.height, colWidths: t.colWidths,
          bidiVisual: !!t.bidiVisual,
        };
      }
    }
  }
  return null;
}

export interface RowBoundaryHit {
  tableId: string;
  /** MODEL index of the row whose bottom edge is being dragged. */
  rowIndex: number;
  /** Boundary y (page-local doc coords) and the row's top edge — drag delta is
   *  measured against the rendered height (y − rowTop). Of a row that began on the page
   *  before, it is as far above the edge as if it stood here whole. */
  y: number;
  rowTop: number;
  /** This table chunk's horizontal extent on the hit page — drives the hover guide. */
  pageIndex: number;
  tableX: number;
  tableWidth: number;
}

const ROW_GRIP_PX = 6;

/** A thin row must keep a clickable caret band in its middle — otherwise the grips
 *  of its top and bottom boundaries meet and there's nowhere left to place the caret
 *  on the text. Reserve this many pixels at a row's centre; the grip reaches into a
 *  row by at most (rowHeight − ROW_CARET_BAND_PX) / 2 from each of its two edges. */
const ROW_CARET_BAND_PX = 6;

/** How far a boundary grip may reach INTO an adjacent row of the given height,
 *  shrinking from {@link ROW_GRIP_PX} on thin rows so the centre stays caret-clickable. */
const rowGripInto = (rowHeight: number): number =>
  Math.min(ROW_GRIP_PX, Math.max(0, (rowHeight - ROW_CARET_BAND_PX) / 2));

/** What there is of a row on other pages: how high its parts before this one are, and whether more comes. */
function otherParts(tree: LayoutTree, block: PlacedBlock, ri: number): { before: number; goesOn: boolean } {
  const rows = block.table!.rows;
  const n = block.firstLineIndex + ri;
  if (block.table!.repeated || (ri > 0 && ri < rows.length - 1)) return { before: 0, goesOn: false };
  let before = 0;
  let passed = false;
  for (const page of tree.pages) {
    for (const b of page.blocks) {
      if (b === block) passed = true;
      else if (b.blockId === block.blockId && b.table && !b.table.repeated) {
        const part = b.table.rows[n - b.firstLineIndex];
        if (part && passed) return { before, goesOn: true };
        if (part) before += part.height;
      }
    }
  }
  return { before, goesOn: false };
}

/** Horizontal boundary (a row's bottom edge) of a body table within grip distance
 *  of a point. Mirrors {@link hitTestColumnBoundary}; the caller checks columns
 *  FIRST so a cell-corner pixel prefers the column grip. Every row's bottom edge is
 *  grabbable (including the last — unlike columns, a row drag sets that one row's
 *  height rather than redistributing). The returned rowIndex is the MODEL index
 *  (chunk offset + placed row), so a continuation page / repeated header maps back
 *  to the right model row. */
export function hitTestRowBoundary(
  tree: LayoutTree,
  pageIndex: number,
  x: number,
  y: number,
): RowBoundaryHit | null {
  const page = tree.pages[pageIndex];
  if (!page) return null;
  for (const block of page.blocks) {
    const t = block.table;
    if (!t) continue;
    if (x < t.x || x > t.x + t.width) continue;
    for (let ri = 0; ri < t.rows.length; ri++) {
      const row = t.rows[ri]!;
      const edge = row.y + row.height;
      // The grip reaches UP into this row and DOWN into the next, each clamped so a
      // thin row keeps a caret band in its centre. Below the last placed row there is
      // no competing text, so the downward reach keeps the full grip.
      const nextRow = t.rows[ri + 1];
      const upExtent = rowGripInto(row.height);
      const downExtent = nextRow ? rowGripInto(nextRow.height) : ROW_GRIP_PX;
      const within = y <= edge ? edge - y <= upExtent : y - edge <= downExtent;
      if (within) {
        const { before, goesOn } = otherParts(tree, block, ri);
        if (goesOn) continue; // it doesn't end here
        return {
          tableId: block.blockId,
          rowIndex: block.firstLineIndex + ri,
          y: edge,
          rowTop: row.y - before,
          pageIndex,
          tableX: t.x,
          tableWidth: t.width,
        };
      }
    }
  }
  return null;
}

/** A point's table cell, in GRID coordinates (body tables only). Returns the
 *  ORIGIN (top-left grid slot) of the merged cell the point lands in, so a point
 *  anywhere inside a colSpan/rowSpan cell maps to one stable coordinate — a drag
 *  across a spanning cell (e.g. a full-width header) stays in that single cell
 *  instead of flipping columns and tripping a false cross-cell selection. */
export interface CellHit {
  tableId: string;
  row: number;
  col: number;
}

export function hitTestCell(tree: LayoutTree, pageIndex: number, x: number, y: number): CellHit | null {
  const page = tree.pages[pageIndex];
  if (!page) return null;
  for (const block of page.blocks) {
    const t = block.table;
    if (!t) continue;
    if (x < t.x || x > t.x + t.width || y < t.y || y > t.y + t.height) continue;
    // Placed cell boxes tile the table (a merged cell covers its whole
    // rectangle, including rowSpan holes), so the box containing the point is
    // the merged cell itself — its origin is the stable grid coordinate.
    for (const row of t.rows) {
      for (const cell of row.cells) {
        if (x >= cell.x && x < cell.x + cell.width && y >= cell.y && y < cell.y + cell.height) {
          return { tableId: block.blockId, row: cell.originRow, col: cell.originCol };
        }
      }
    }
  }
  return null;
}

/** Pixel rectangles covering a NORMALIZED grid rectangle [r0..r1]×[c0..c1] of a
 *  table (one per page chunk it spans). The caller normalizes against the model
 *  grid first so the rectangle aligns to whole merged cells. */
export function cellRangeRects(
  tree: LayoutTree,
  tableId: string,
  r0: number,
  c0: number,
  r1: number,
  c1: number,
): Rect[] {
  const rects: Rect[] = [];
  for (let pageIndex = 0; pageIndex < tree.pages.length; pageIndex++) {
    for (const block of tree.pages[pageIndex]!.blocks) {
      const t = block.table;
      if (!t || block.blockId !== tableId) continue;
      const chunkFirst = block.firstLineIndex;
      const chunkLast = chunkFirst + t.rows.length - 1;
      const lo = Math.max(r0, chunkFirst);
      const hi = Math.min(r1, chunkLast);
      if (lo > hi) continue;
      const topRow = t.rows[lo - chunkFirst]!;
      const botRow = t.rows[hi - chunkFirst]!;
      let xLeft = t.x;
      for (let i = 0; i < c0 && i < t.colWidths.length; i++) xLeft += t.colWidths[i]!;
      let width = 0;
      for (let i = c0; i <= c1 && i < t.colWidths.length; i++) width += t.colWidths[i]!;
      rects.push({ pageIndex, x: xLeft, y: topRow.y, width, height: botRow.y + botRow.height - topRow.y });
    }
  }
  return rects;
}

/** First/last positions in the document — or in the scoped band story. */
export function documentEdges(tree: LayoutTree, scope?: GeoScope): { start: DocPosition; end: DocPosition } | null {
  const idx = getIndex(tree, scope);
  const first = entryAt(idx, 0);
  const last = entryAt(idx, idx.entries.length - 1);
  if (!first || !last) return null;
  return {
    start: { blockId: first.block.blockId, offset: first.startOffset },
    end: { blockId: last.block.blockId, offset: last.endOffset },
  };
}
