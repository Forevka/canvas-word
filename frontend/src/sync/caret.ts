// Where the caret goes when somebody else writes right at it, or restores an earlier version, and
// which cells stay selected when others change the table.
import {
  blockById, buildTableGrid, cellsInRect, containerBlocks, insertedBy, locateParagraph, mappersOf, normalizeRect, offsetIn, paragraphsOf, stretchesIn, textOfRuns,
  type Block, type DocPosition, type DocSelection, type Document, type MapPosition, type Op, type ShapeBlock, type TableBlock, type TableGrid,
} from "@cw/shared";
import { findTableById } from "../editor/commands";
import type { CellSelection } from "../editor/state";
import { takesParagraphs } from "./lostText";

const same = (a: DocPosition, b: DocPosition): boolean => a.blockId === b.blockId && a.offset === b.offset;

/** Somebody else's selection. `ahead`: it counts edits of theirs that the server hadn't confirmed when they sent it. */
export type PeerSelection = DocSelection & { ahead?: true };

/** Other people's carets through an edit, of the peer `by` or, without that, of somebody unknown or our own. One that
 *  is ahead of its owner's edits has moved with them already. */
export function peersPast(peers: ReadonlyMap<string, { selection: PeerSelection | null }>, mapPosition: MapPosition, by?: string): void {
  for (const [siteId, peer] of peers) {
    if (!peer.selection || (siteId === by && peer.selection.ahead)) continue;
    const { anchor, focus, ahead } = peer.selection;
    peer.selection = { anchor: mapPosition(anchor), focus: mapPosition(focus), ...(ahead ? { ahead } : {}) };
  }
}

/** The end of a text through somebody else's `op`: what they put right behind it, also an Enter, isn't part of it. */
export function endPast(end: DocPosition, op: Op, mapPosition: MapPosition): DocPosition {
  const at = op.type === "splitParagraph" ? op.at : insertedBy(op)?.at;
  return at && same(at, end) ? end : mapPosition(end);
}

/** A selection through somebody else's `op`. `ownEnd`: where what its owner typed last ends. A caret there
 *  stays there: behind the others' text, two who write at one spot would get their letters mixed. Any
 *  other goes along, or it would be left in the middle of what somebody is writing. A range doesn't grow by
 *  what others put at its end; `backwards`: that is its anchor. It isn't everything any more: what they
 *  made since isn't selected. */
export function selectionPast({ all: _, ...sel }: DocSelection, op: Op, mapPosition: MapPosition, ownEnd: DocPosition | null, backwards: boolean): DocSelection {
  const { anchor, focus } = sel;
  if (same(anchor, focus)) {
    const caret = ownEnd && same(ownEnd, focus) ? endPast(focus, op, mapPosition) : mapPosition(focus);
    return { ...sel, anchor: caret, focus: caret };
  }
  const [first, last] = [mapPosition(backwards ? focus : anchor), endPast(backwards ? anchor : focus, op, mapPosition)];
  return { ...sel, anchor: backwards ? last : first, focus: backwards ? first : last };
}

/** Whether somebody else's `op` takes away the paragraph of a caret, and doesn't join it to another. With an
 *  earlier version, which replaces everything, the caret has a place: see `positionIn`. */
export const takesPlace = (before: Document, op: Op, after: Document, { blockId }: DocPosition): boolean =>
  op.type !== "setDocument" && takesParagraphs([op]) && blockById(before, blockId) !== undefined && blockById(after, blockId) === undefined;

/** A position of `before` in `after`, which has replaced it as a whole: between the same words. If its
 *  paragraph isn't there, at the end of the nearest one above it that is, or before the one below. */
export function positionIn(after: Document, before: Document, { blockId, offset }: DocPosition): DocPosition | null {
  const [was, is] = [blockById(before, blockId), blockById(after, blockId)];
  if (was && is) {
    const [a, b] = [textOfRuns(was.runs), textOfRuns(is.runs)];
    return { blockId, offset: offsetIn(stretchesIn(a, b), offset, b.length) };
  }
  const around = (blocks: readonly Block[], i: number): DocPosition[] => {
    const there = (all: readonly Block[], atEnd: boolean): DocPosition[] => all.flatMap((b) => {
      const p = b.kind === "paragraph" ? blockById(after, b.id) : undefined;
      return p ? [{ blockId: p.id, offset: atEnd ? textOfRuns(p.runs).length : 0 }] : [];
    });
    return [...there(blocks.slice(0, i).reverse(), true), ...there(blocks.slice(i + 1), false)];
  };
  const loc = locateParagraph(before, blockId);
  if (!loc) return null;
  if ("noteId" in loc) {
    const reference = paragraphsOf(before).find((p) => p.runs.some(({ style }) => style.footnoteRef === loc.noteId || style.endnoteRef === loc.noteId));
    return reference ? positionIn(after, before, { blockId: reference.id, offset: textOfRuns(reference.runs).length }) : null;
  }
  if (loc.kind === "top") return around(before.blocks, loc.bi)[0] ?? around([...after.blocks], after.blocks.length)[0] ?? null;
  if (loc.kind === "band") return around(containerBlocks(before, loc.band), loc.bi)[0] ?? null;
  if (loc.kind !== "cell" && loc.kind !== "shape") return null;
  const blocks = containerBlocks(before, loc.where);
  if (loc.kind === "shape") return [...around((blocks[loc.bi] as ShapeBlock).text!.blocks, loc.pi), ...around(blocks, loc.bi)][0] ?? null;
  const cell = (blocks[loc.bi] as TableBlock).rows[loc.ri]!.cells[loc.ci]!;
  return [...around(cell.blocks, cell.blocks.findIndex((b) => b.id === blockId)), ...around(blocks, loc.bi)][0] ?? null;
}

/** A selection of `before` in `after`, which has replaced it as a whole. Only the caret is left of one
 *  whose text isn't the same: what came back there would go with the next letter. */
export function selectionIn(after: Document, before: Document, { all: _, ...sel }: DocSelection): DocSelection | null {
  const [anchor, focus] = [positionIn(after, before, sel.anchor), positionIn(after, before, sel.focus)];
  if (!focus) return null;
  const said = (doc: Document, a: DocPosition, f: DocPosition): string | null => {
    const p = a.blockId === f.blockId ? blockById(doc, a.blockId) : undefined;
    return p ? textOfRuns(p.runs).slice(Math.min(a.offset, f.offset), Math.max(a.offset, f.offset)) : null;
  };
  const text = said(before, sel.anchor, sel.focus);
  return { ...sel, anchor: anchor && text !== null && said(after, anchor, focus) === text ? anchor : focus, focus };
}

/** Where the text ends that these put in last, once all of them are done. */
export function endOfTyped(ops: readonly Op[]): DocPosition | null {
  return ops.reduce<DocPosition | null>((end, op) => {
    const put = insertedBy(op);
    return put && put.length > 0 ? { ...put.at, offset: put.at.offset + put.length } : end && endPast(end, op, mappersOf([op])[0]!);
  }, null);
}

/** The selected cells of `before` in `after`, wherever they are in the table now. Null if one at a corner is
 *  gone, or if somebody else's would be among them. */
export function cellsIn(after: Document, before: Document, { tableId, anchor, focus }: CellSelection): CellSelection | null {
  const [was, is] = [before, after].map((doc) => findTableById(doc, tableId)?.table);
  if (!was || !is) return null;
  if (was === is) return { tableId, anchor, focus };
  const [from, to] = [buildTableGrid(was), buildTableGrid(is)];
  const now = ({ row, col }: CellSelection["anchor"]): CellSelection["anchor"] | undefined => {
    const id = from.slots[row]?.[col]?.cell.id;
    const slot = to.slots.flat().find((s) => s && s.cell.id === id);
    return slot && { row: slot.originRow, col: slot.originCol };
  };
  const [a, f] = [now(anchor), now(focus)];
  if (!a || !f) return null;
  const among = (grid: TableGrid, p: CellSelection["anchor"], q: CellSelection["anchor"]): string[] =>
    cellsInRect(grid, normalizeRect(grid, { r0: p.row, c0: p.col, r1: q.row, c1: q.col })).map((s) => s.cell.id);
  const known = new Set(among(from, anchor, focus));
  return among(to, a, f).every((id) => known.has(id)) ? { tableId, anchor: a, focus: f } : null;
}
