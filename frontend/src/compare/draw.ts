// What a comparison marks in the document → the boxes the paint layer draws over the pages.
// Goes through what was laid out, so it also covers headers and footers (on every page they
// are on), table cells and notes.

import type { CompareMark, CompareSide, Comparison } from "@cw/shared";
import type { LayoutTree, Page, PlacedBlock, PlacedTableCell } from "../layout/layoutTree";
import { strikesOf, xWithinFrag, type Rect } from "../layout/geometry";
import { MARK_PX } from "../paint/paintStyle";
import type { ReviewDecorations } from "../paint/renderer";

export const COMPARE_COLORS = { ins: "#1e7e34", del: "#c5221f", move: "#7b3fb5", format: "#1a66c2", current: "#f29900" } as const;

export interface ComparisonDrawing {
  decorations: ReviewDecorations;
  /** Where each change can be seen first. Undefined for one that has no place on a page. */
  places: (Rect | undefined)[];
}

interface Whole {
  side: CompareSide;
  change: number;
}
interface BlockMarks {
  text: Extract<CompareMark, { start: number }>[];
  end?: Whole;
  whole?: Whole;
  look?: number;
}

type MarkFn = (rect: Rect, change: number, side?: CompareSide, frame?: boolean, tint?: boolean, strike?: Rect) => void;

const PARAGRAPH_END_PX = 7;
const FRAME_PX = 2;

export function drawComparison(c: Comparison, tree: LayoutTree, current = -1): ComparisonDrawing {
  const byBlock = new Map<string, BlockMarks>();
  const rows = new Map<string, Map<number, Whole>>();
  const of = (id: string): BlockMarks => byBlock.get(id) ?? byBlock.set(id, { text: [] }).get(id)!;
  for (const m of c.marks) {
    if (m.type === "text" || m.type === "textFormat") of(m.blockId).text.push(m);
    else if (m.type === "paragraph") of(m.blockId).end = m;
    else if (m.type === "paragraphFormat") of(m.blockId).look = m.change;
    else if (m.type === "block") of(m.blockId).whole = m;
    else (rows.get(m.tableId) ?? rows.set(m.tableId, new Map()).get(m.tableId)!).set(m.row, m);
  }
  const shown = new Map<string, number[]>();
  c.changes.forEach((change, i) => shown.set(change.at.blockId, [...(shown.get(change.at.blockId) ?? []), i]));

  const d: ReviewDecorations = { comments: [], inserts: [], deletes: [], changeBars: [], pins: [] };
  const places: (Rect | undefined)[] = [];
  /** For a change without a mark of its own: where the block is that it is about. */
  const nearby: (Rect | undefined)[] = [];
  const arrived = new Set<number>();
  const colorOf = (change: number, side?: CompareSide): string =>
    c.changes[change]?.kind === "move" ? COMPARE_COLORS.move : side ? COMPARE_COLORS[side] : COMPARE_COLORS.format;

  for (const page of tree.pages) {
    const mark: MarkFn = (rect, change, side, frame = false, tint = true, strike = { ...rect, y: rect.y + (rect.height - MARK_PX) / 2, height: MARK_PX }) => {
      const color = colorOf(change, side);
      if (!places[change] || (side === "ins" && !arrived.has(change))) places[change] = rect;
      if (side === "ins") arrived.add(change);
      if (tint) d.comments.push({ ...rect, color });
      if (tint && change === current) for (let i = 0; i < 3; i++) d.comments.push({ ...rect, color: COMPARE_COLORS.current });
      if (frame) {
        const { x, y, width, height } = rect;
        d.changeBars.push(
          { ...rect, height: FRAME_PX, color }, { ...rect, y: y + height - FRAME_PX, height: FRAME_PX, color },
          { ...rect, width: FRAME_PX, color }, { ...rect, x: x + width - FRAME_PX, width: FRAME_PX, color },
        );
      } else if (side === "ins") d.inserts.push({ ...rect, color });
      if (side === "del") d.deletes.push({ ...strike, color });
      d.changeBars.push({ pageIndex: page.index, x: page.marginPx.left - 9, y: rect.y, width: 2.5, height: rect.height, color });
    };
    for (const blocks of [page.header, page.blocks, page.footer]) for (const b of blocks ?? []) draw(b, page, undefined, undefined, mark);
  }

  function draw(b: PlacedBlock, page: Page, inside: Whole | undefined, cell: PlacedTableCell | undefined, mark: MarkFn): void {
    const marks = byBlock.get(b.blockId);
    const box = (x: number, y: number, width: number, height: number): Rect => ({ pageIndex: page.index, ...turned(cell, { x, y, width, height }) });
    const object = b.table ?? b.image ?? b.shape ?? b.equation ?? b.custom;
    const whole = marks?.whole ?? inside;
    for (const i of shown.get(b.blockId) ?? []) {
      const line = b.lines[0];
      nearby[i] ??= object ? box(b.x, b.y, object.width, object.height) : line && box(b.x, b.y + line.y, Math.max(PARAGRAPH_END_PX, ...line.fragments.map((f) => f.x + f.width)), line.height);
    }
    if (object && !b.table) {
      if (whole) mark(box(b.x, b.y, object.width, object.height), whole.change, whole.side, true);
      else if (marks?.look !== undefined) mark(box(b.x, b.y, object.width, object.height), marks.look, undefined, true);
      return;
    }
    if (b.table) {
      const came = rows.get(b.blockId);
      for (const row of b.table.rows) {
        for (const cell of row.cells) {
          const side = whole ?? came?.get(cell.originRow);
          if (side) mark({ pageIndex: page.index, x: cell.x, y: cell.y, width: cell.width, height: cell.height }, side.change, side.side, true);
          for (const inner of cell.blocks) draw(inner, page, side, cell, mark);
        }
      }
      return;
    }
    b.lines.forEach((line) => {
      const y = b.y + line.y;
      const strikes = strikesOf(line);
      const letters = (x: number, width: number): Rect => ({ ...box(x, y, width, line.height), ...(line.leading && !cell?.rotation ? { leading: line.leading } : {}) });
      const strike = (x: number, width: number, piece: number): Rect => box(x, y + strikes[piece]!.y, width, MARK_PX);
      let right = line.fragments.length > 0 ? 0 : b.x;
      for (const [i, f] of line.fragments.entries()) {
        right = Math.max(right, b.x + f.x + f.width);
        if (whole) {
          mark(letters(b.x + f.x, f.width), whole.change, whole.side, false, !inside, strike(b.x + f.x, f.width, i)); // its cell has the tint
          continue;
        }
        for (const m of marks?.text ?? []) {
          const [from, to] = [Math.max(m.start, f.startOffset), Math.min(m.end, f.endOffset)];
          if (from >= to) continue;
          const [x1, x2] = [xWithinFrag(f, from), xWithinFrag(f, to)];
          const [x, width] = [b.x + Math.min(x1, x2), Math.abs(x2 - x1)];
          mark(letters(x, width), m.change, m.type === "text" ? m.side : undefined, false, true, strike(x, width, i));
        }
        if (marks?.look !== undefined) mark(box(b.x + f.x, y, f.width, line.height), marks.look);
      }
      const end = marks?.end;
      if (end && !whole && line.paragraphEnd) mark(letters(right, PARAGRAPH_END_PX), end.change, end.side, false, true, strike(right, PARAGRAPH_END_PX, strikes.length - 1));
    });
  }

  return { decorations: withCurrent(d, places, nearby, current), places: c.changes.map((_, i) => places[i] ?? nearby[i]) };
}

/** A change that nothing marks is at least shown while it is the current one. */
function withCurrent(d: ReviewDecorations, places: (Rect | undefined)[], nearby: (Rect | undefined)[], current: number): ReviewDecorations {
  const rect = places[current] ? undefined : nearby[current];
  if (rect) for (let i = 0; i < 3; i++) d.comments.push({ ...rect, color: COMPARE_COLORS.current });
  return d;
}

/** Cells with vertical text are laid out as if they weren't, and turned. */
function turned(cell: PlacedTableCell | undefined, r: Omit<Rect, "pageIndex">): Omit<Rect, "pageIndex"> {
  if (!cell?.rotation) return r;
  const { angle, originX, originY } = cell.rotation;
  const [cos, sin] = [Math.round(Math.cos(angle)), Math.round(Math.sin(angle))];
  const at = (x: number, y: number): [number, number] => [originX + x * cos - y * sin, originY + x * sin + y * cos];
  const [[x1, y1], [x2, y2]] = [at(r.x, r.y), at(r.x + r.width, r.y + r.height)];
  return { x: Math.min(x1, x2), y: Math.min(y1, y2), width: Math.abs(x2 - x1), height: Math.abs(y2 - y1) };
}
