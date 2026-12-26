// Review layer → paint decorations. Walks the review overlay against the layout
// tree once and emits page-local colored boxes (insertion underline, deletion
// strike, comment highlight) + margin change-bars and comment pins. Reuses
// geometry.selectionRects (the same range→rects helper selection/search use), so
// it never measures text and never triggers relayout — a pure repaint feed.

import { colorForId, rangesOf, type ReviewLayer, type Suggestion } from "@cw/shared";
import type { LayoutTree } from "../layout/layoutTree";
import { caretRect, placedHeight, selectionRects, type GeoScope, type Rect } from "../layout/geometry";
import type { ReviewDecoBox, ReviewDecorations, ReviewPin } from "../paint/renderer";

const collapsed = (a: { blockId: string; offset: number }, b: { blockId: string; offset: number }): boolean =>
  a.blockId === b.blockId && a.offset === b.offset;

export function decorate(review: ReviewLayer, tree: LayoutTree, scope?: GeoScope): ReviewDecorations {
  const comments: ReviewDecoBox[] = [];
  const inserts: ReviewDecoBox[] = [];
  const deletes: ReviewDecoBox[] = [];
  const changeBars: ReviewDecoBox[] = [];
  const pins: ReviewPin[] = [];

  // A change-bar in the left margin spanning the lines a suggestion touches.
  const addChangeBar = (rects: Rect[], color: string): void => {
    const byPage = new Map<number, { top: number; bot: number }>();
    for (const r of rects) {
      const cur = byPage.get(r.pageIndex);
      if (cur) {
        cur.top = Math.min(cur.top, r.y);
        cur.bot = Math.max(cur.bot, r.y + r.height);
      } else byPage.set(r.pageIndex, { top: r.y, bot: r.y + r.height });
    }
    for (const [pageIndex, { top, bot }] of byPage) {
      const page = tree.pages[pageIndex];
      if (!page) continue;
      changeBars.push({ pageIndex, x: page.marginPx.left - 9, y: top, width: 2.5, height: bot - top, color });
    }
  };

  // A structural record has no text range — mark its whole block with a coarse
  // change-bar spanning the placed block's vertical extent on its page.
  const addStructuralBar = (blockId: string, color: string): void => {
    for (const page of tree.pages) {
      const b = page.blocks.find((pb) => pb.blockId === blockId);
      if (!b) continue;
      const height = b.table ? b.table.height : b.lines.reduce((h, l) => Math.max(h, l.y + l.height), 0);
      changeBars.push({ pageIndex: page.index, x: page.marginPx.left - 9, y: b.y, width: 2.5, height: Math.max(height, 6), color });
      return;
    }
  };

  // Where a block was deleted: a short line in the margin, between what is around it now.
  const addGapMark = ({ anchor, structural }: Suggestion, color: string): void => {
    const after = structural!.was === "after";
    const at = anchor.start;
    const line = caretRect(tree, after ? { ...at, offset: Infinity } : at, scope);
    const placed = tree.pages.flatMap((p) => p.blocks.filter((b) => b.blockId === at.blockId).map((b) => ({ pageIndex: p.index, y: b.y, height: b.table?.height ?? b.image?.height ?? 0 })));
    const rect = line ?? (after ? placed.at(-1) : placed[0]);
    const page = rect && tree.pages[rect.pageIndex];
    if (page) changeBars.push({ pageIndex: rect.pageIndex, x: Math.max(0, page.marginPx.left - 24), y: rect.y + (after ? rect.height : 0) - 1.25, width: 16, height: 2.5, color });
  };

  // What is deleted and shown where it was.
  const shown = new Set<string>();
  for (const page of tree.pages) for (const b of page.struck ?? []) {
    shown.add(b.struck!.id);
    addChangeBar([{ pageIndex: page.index, x: b.x, y: b.y, width: 0, height: placedHeight(b) }], b.struck!.color);
  }

  for (const s of review.suggestions) {
    const color = colorForId(s.author.id);
    if (s.kind === "structural") {
      if (shown.has(s.id)) continue;
      if (s.structural?.op.type === "removeBlock") addGapMark(s, color);
      else if (s.structural) addStructuralBar(s.structural.blockId, color);
      continue;
    }
    if (collapsed(s.anchor.start, s.anchor.end)) continue;
    const rects = rangesOf(s).flatMap((r) => selectionRects(tree, { anchor: r.start, focus: r.end }, scope));
    if (rects.length === 0) continue;
    const boxes = rects.map((r) => ({ ...r, color }));
    if (s.kind === "insert") inserts.push(...boxes);
    else if (s.kind === "delete") deletes.push(...boxes);
    addChangeBar(rects, color); // every tracked change gets a change bar
  }

  for (const t of review.threads) {
    const color = colorForId(t.comments[0]?.author.id ?? "thread");
    const point = collapsed(t.anchor.start, t.anchor.end);
    let rects: Rect[];
    if (point) {
      const c = caretRect(tree, t.anchor.start, scope);
      rects = c ? [{ pageIndex: c.pageIndex, x: c.x, y: c.y, width: 2, height: c.height }] : [];
    } else {
      rects = selectionRects(tree, { anchor: t.anchor.start, focus: t.anchor.end }, scope);
      for (const r of rects) comments.push({ ...r, color });
    }
    if (rects.length === 0) continue;
    const first = rects[0]!;
    const page = tree.pages[first.pageIndex];
    if (page) {
      pins.push({
        pageIndex: first.pageIndex,
        x: page.widthPx - page.marginPx.right + 12,
        y: first.y,
        color,
        threadId: t.id,
        resolved: t.status === "resolved",
      });
    }
  }

  return { comments, inserts, deletes, changeBars, pins };
}
