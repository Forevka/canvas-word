// Text in a table within a table. Nobody can write there, but a file from Word can have changes in
// it. No op names such a paragraph: older editors would not find it, and have another text from
// then on. So the row of the outermost table is put in with that text changed, which all know.

import { BAND_CONTAINERS, type Block, type Document, type Paragraph, type TableBlock, type TableRow } from "../model/document";
import { withInner } from "../model/innerText";
import { applyOp, containerBlocks, type Op, type TextEdit } from "../model/ops";
import { locateParagraph } from "../model/text";
import { completeOp } from "../shareOps";

export interface InnerPlace {
  tableId: string;
  rowIndex: number;
  row: TableRow;
  /** What it is among, in its own cell. */
  around: readonly Block[];
}

const known = new WeakMap<TableBlock, Map<string, InnerPlace>>(); // most tables are the same after an edit

function placesIn(table: TableBlock): Map<string, InnerPlace> {
  let places = known.get(table);
  if (places) return places;
  known.set(table, (places = new Map()));
  for (const [rowIndex, row] of table.rows.entries()) {
    const walk = (around: readonly Block[], within: boolean): void => {
      for (const b of around) {
        if (b.kind === "table") for (const r of b.rows) for (const c of r.cells) walk(c.blocks, true);
        else if (within && b.kind === "paragraph" && !places!.has(b.id)) places!.set(b.id, { tableId: table.id, rowIndex, row, around });
      }
    };
    for (const c of row.cells) walk(c.blocks, false);
  }
  return places;
}

/** Where a paragraph is, if that is in a table within a table. */
export function innerPlace(doc: Document, blockId: string): InnerPlace | undefined {
  for (const where of ["body", ...BAND_CONTAINERS] as const) {
    for (const table of containerBlocks(doc, where)) {
      const place = table.kind === "table" ? placesIn(table).get(blockId) : undefined;
      if (place) return place;
    }
  }
  return undefined;
}

/** What does `op` to a paragraph in a table within a table. Undefined for one that ops reach by
 *  themselves. */
export function innerOps(doc: Document, op: Op): Op[] | undefined {
  if ((op.type !== "deleteRange" && op.type !== "setRuns") || locateParagraph(doc, op.blockId)) return undefined;
  const place = innerPlace(doc, op.blockId);
  const p = place?.around.find((b) => b.id === op.blockId);
  if (!place || !p) return undefined;
  const { doc: alone, mapPosition } = applyOp({ ...doc, blocks: [p] }, op);
  const now = new Map([[p.id, alone.blocks[0] as Paragraph]]);
  const cells = place.row.cells.map((c) => {
    const blocks = withInner(c.blocks, now);
    return blocks === c.blocks ? c : { ...c, blocks };
  });
  const row = completeOp(doc, { type: "setTableRow", tableId: place.tableId, rowIndex: place.rowIndex, row: { ...place.row, cells }, change: { texts: [op] } });
  // To older editors that op says nothing about the places in the text.
  const marks = Object.entries(doc.bookmarks ?? {}).flatMap(([name, range]): Op[] => {
    const [start, end] = [mapPosition(range.start), mapPosition(range.end)];
    return start.offset === range.start.offset && end.offset === range.end.offset ? [] : [{ type: "setBookmark", name, range: { ...range, start, end } }];
  });
  return [row, ...marks];
}

/** Adds ops of `innerOps` to those before them. One that puts in the same row as the last takes its
 *  place: a row can be long, and have many changes. */
export function addInnerOps(ops: Op[], more: readonly Op[]): void {
  for (const op of more) {
    let at = ops.length - 1;
    while (ops[at]?.type === "setBookmark") at--;
    const last = ops[at];
    if (op.type === "setTableRow" && last?.type === "setTableRow" && last.tableId === op.tableId && last.rowIndex === op.rowIndex && last.change && op.change) {
      const both = <K extends "blocks" | "texts">(key: K) => [...(last.change![key] ?? []), ...(op.change![key] ?? [])];
      ops[at] = { ...op, change: { ...last.change, ...op.change, blocks: [...new Set(both("blocks") as string[])], texts: both("texts") as TextEdit[] } };
      continue;
    }
    const same = op.type === "setBookmark" ? ops.findIndex((o, i) => i > at && o.type === "setBookmark" && o.name === op.name) : -1;
    if (same >= 0) ops[same] = op;
    else ops.push(op);
  }
}
