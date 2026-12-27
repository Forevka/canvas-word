// Review layer → paint decorations. Walks the review overlay against the layout
// tree once and emits page-local colored boxes (insertion underline, deletion
// strike, comment highlight) + margin change-bars and comment pins. Reuses
// geometry.selectionRects (the same range→rects helper selection/search use), so
// it never measures text and never triggers relayout — a pure repaint feed.

import { colorForId, rangesOf, type Op, type ReviewLayer, type Suggestion, type TableRow } from "@cw/shared";
import type { LayoutTree, PlacedTableCell } from "../layout/layoutTree";
import { caretAnywhere, placedHeight, rectsEverywhere, selectionRects, strikeRects, type GeoScope, type Rect } from "../layout/geometry";
import type { ReviewDecoBox, ReviewDecorations, ReviewPin } from "../paint/renderer";

const collapsed = (a: { blockId: string; offset: number }, b: { blockId: string; offset: number }): boolean =>
  a.blockId === b.blockId && a.offset === b.offset;

/** The table that a suggestion has put into the text, or what is in the row that it has put into a table. */
function newCells({ structural }: Suggestion): string[] {
  const op = structural?.op;
  if (op?.type === "insertBlock") return op.block.kind === "table" ? [op.block.id] : [];
  return (op && rowPutBy(op))?.cells.flatMap((c) => c.blocks.map((b) => b.id)) ?? [];
}

export const rowPutBy = (op: Op): TableRow | undefined =>
  op.type === "insertTableRow" ? op.row : op.type === "setTableStructure" && op.change?.row?.back ? op.rows[op.change.row.index] : undefined;

const [textRects, struckRects] = [rectsEverywhere(selectionRects), rectsEverywhere(strikeRects)];

/** `scope` is what is being edited. The marks are everywhere, and the pin of a comment is there if it can be. */
export function decorate(review: ReviewLayer, tree: LayoutTree, scope?: GeoScope): ReviewDecorations {
  const comments: ReviewDecoBox[] = [];
  const inserts: ReviewDecoBox[] = [];
  const newRows: ReviewDecoBox[] = [];
  const newEnds: ReviewDecoBox[] = [];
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

  /** The cells of each table by its id, and those of its rows by any paragraph in the row. */
  let rowsOf: Map<string, { pageIndex: number; cell: PlacedTableCell }[]> | undefined;
  const findRows = (): NonNullable<typeof rowsOf> => {
    const byBlock: NonNullable<typeof rowsOf> = new Map();
    const byRow = new Map<string, { pageIndex: number; cell: PlacedTableCell }[]>();
    for (const page of tree.pages) for (const b of page.blocks) for (const row of b.table?.rows ?? []) for (const cell of row.cells) {
      const name = `${cell.originRow} ${b.blockId}`;
      let cells = byRow.get(name);
      if (!cells) byRow.set(name, (cells = []));
      cells.push({ pageIndex: page.index, cell });
      const all = byBlock.get(b.blockId);
      if (all) all.push({ pageIndex: page.index, cell });
      else byBlock.set(b.blockId, [{ pageIndex: page.index, cell }]);
      for (const x of cell.blocks) byBlock.set(x.blockId, cells);
    }
    return byBlock;
  };

  // New rows and tables have a bar of their own, and what is in them is underlined, or the end of an empty cell.
  const addNewCells = (ids: string[], color: string): boolean => {
    if (ids.length === 0) return false;
    rowsOf ??= findRows();
    const cells = ids.map((id) => rowsOf!.get(id)).find((x) => x);
    if (!cells) return false;
    addChangeBar(cells.map(({ pageIndex, cell }) => ({ pageIndex, x: cell.x, y: cell.y, width: 0, height: cell.height })), color);
    for (const blockId of new Set(cells.flatMap(({ cell }) => cell.blocks.map((b) => b.blockId)))) {
      const start = { blockId, offset: 0 };
      const rects = textRects(tree, { anchor: start, focus: { blockId, offset: Infinity } }, scope).filter((r) => r.width > 0);
      const end = rects.length === 0 && caretAnywhere(tree, start, scope);
      if (end) newEnds.push({ pageIndex: end.pageIndex, x: end.x, y: end.y, width: 0, height: end.height, color, end: true });
      else newRows.push(...rects.map((r) => ({ ...r, color })));
    }
    return true;
  };

  // Where a block was deleted: a short line in the margin, between what is around it now.
  const addGapMark = ({ anchor, structural }: Suggestion, color: string): void => {
    const after = structural!.was === "after";
    const at = anchor.start;
    const line = caretAnywhere(tree, after ? { ...at, offset: Infinity } : at, scope);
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
      if (addNewCells(newCells(s), color)) continue;
      if (s.structural?.op.type === "removeBlock") addGapMark(s, color);
      else if (s.structural) addStructuralBar(s.structural.blockId, color);
      continue;
    }
    if (collapsed(s.anchor.start, s.anchor.end)) continue;
    const rects = rangesOf(s).flatMap((r) => textRects(tree, { anchor: r.start, focus: r.end }, scope));
    if (rects.length === 0) continue;
    if (s.kind === "insert") inserts.push(...rects.map((r) => ({ ...r, color })));
    else if (s.kind === "delete") deletes.push(...rangesOf(s).flatMap((r) => struckRects(tree, { anchor: r.start, focus: r.end }, scope)).map((r) => ({ ...r, color })));
    addChangeBar(rects, color); // every tracked change gets a change bar
  }

  for (const t of review.threads) {
    const color = colorForId(t.comments[0]?.author.id ?? "thread");
    const point = collapsed(t.anchor.start, t.anchor.end);
    let rects: Rect[];
    if (point) {
      const c = caretAnywhere(tree, t.anchor.start, scope);
      rects = c ? [{ pageIndex: c.pageIndex, x: c.x, y: c.y, width: 2, height: c.height }] : [];
    } else {
      rects = textRects(tree, { anchor: t.anchor.start, focus: t.anchor.end }, scope);
      // A resolved one keeps only its pin, so that one sees what is open.
      if (t.status === "open") for (const r of rects) comments.push({ ...r, color });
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

  // Text that somebody else suggests in a new row has their colour.
  return { comments, inserts: [...newRows, ...newEnds, ...inserts], deletes, changeBars, pins };
}
