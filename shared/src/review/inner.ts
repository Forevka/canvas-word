// Text in a table within a table. Nobody can write there, but a file from Word can have changes in
// it. No op names such a paragraph: older editors would not find it, and have another text from
// then on. So the row of the outermost table is put in with that text changed, which all know.

import { BAND_CONTAINERS, type Block, type Document, type Paragraph, type TableRow } from "../model/document";
import { applyOp, containerBlocks, type MapPosition, type Op } from "../model/ops";
import { locateParagraph } from "../model/text";
import { completeOp } from "../shareOps";

export interface InnerPlace {
  tableId: string;
  rowIndex: number;
  row: TableRow;
  /** What it is among, in its own cell. */
  around: readonly Block[];
}

const known = new WeakMap<Document, Map<string, InnerPlace>>();

/** The paragraphs that are in a table within a table, by their ids. */
export function innerPlaces(doc: Document): ReadonlyMap<string, InnerPlace> {
  let places = known.get(doc);
  if (places) return places;
  known.set(doc, (places = new Map()));
  for (const where of ["body", ...BAND_CONTAINERS] as const) {
    for (const table of containerBlocks(doc, where)) {
      if (table.kind !== "table") continue;
      for (const [rowIndex, row] of table.rows.entries()) {
        const walk = (around: readonly Block[], within: boolean): void => {
          for (const b of around) {
            if (b.kind === "table") for (const r of b.rows) for (const c of r.cells) walk(c.blocks, true);
            else if (within && b.kind === "paragraph" && !places!.has(b.id)) places!.set(b.id, { tableId: table.id, rowIndex, row, around });
          }
        };
        for (const c of row.cells) walk(c.blocks, false);
      }
    }
  }
  return places;
}

function withParagraph(row: TableRow, p: Paragraph): TableRow {
  const inBlocks = (blocks: Block[]): Block[] => {
    const now = blocks.map((b): Block => {
      if (b.id === p.id) return p;
      if (b.kind !== "table") return b;
      const rows = b.rows.map((r) => inRow(r));
      return rows.some((r, i) => r !== b.rows[i]) ? { ...b, rows, revision: b.revision + 1 } : b;
    });
    return now.some((b, i) => b !== blocks[i]) ? now : blocks;
  };
  const inRow = (r: TableRow): TableRow => {
    const cells = r.cells.map((c) => {
      const blocks = inBlocks(c.blocks);
      return blocks === c.blocks ? c : { ...c, blocks };
    });
    return cells.some((c, i) => c !== r.cells[i]) ? { ...r, cells } : r;
  };
  return inRow(row);
}

/** What does `op` to a paragraph in a table within a table, and where that leads places in it.
 *  Undefined for one that ops reach by themselves. */
export function innerOps(doc: Document, op: Op): { ops: Op[]; mapPosition: MapPosition } | undefined {
  if ((op.type !== "deleteRange" && op.type !== "setRuns") || locateParagraph(doc, op.blockId)) return undefined;
  const place = innerPlaces(doc).get(op.blockId);
  const p = place?.around.find((b) => b.id === op.blockId);
  if (!place || !p) return undefined;
  const { doc: alone, mapPosition } = applyOp({ ...doc, blocks: [p] }, op);
  const row = completeOp(doc, { type: "setTableRow", tableId: place.tableId, rowIndex: place.rowIndex, row: withParagraph(place.row, alone.blocks[0] as Paragraph) });
  // That op says nothing about the places in the text.
  const marks = Object.entries(doc.bookmarks ?? {}).flatMap(([name, range]): Op[] => {
    const [start, end] = [mapPosition(range.start), mapPosition(range.end)];
    return start.offset === range.start.offset && end.offset === range.end.offset ? [] : [{ type: "setBookmark", name, range: { ...range, start, end } }];
  });
  return { ops: [row, ...marks], mapPosition };
}

/** Adds ops of `innerOps` to those before them. One that puts in the same row as the last takes its
 *  place: a row can be long, and have many changes. */
export function addInnerOps(ops: Op[], more: readonly Op[]): void {
  for (const op of more) {
    let at = ops.length - 1;
    while (ops[at]?.type === "setBookmark") at--;
    const last = ops[at];
    if (op.type === "setTableRow" && last?.type === "setTableRow" && last.tableId === op.tableId && last.rowIndex === op.rowIndex && last.change && op.change) {
      ops[at] = { ...op, change: { ...last.change, ...op.change, blocks: [...new Set([...(last.change.blocks ?? []), ...(op.change.blocks ?? [])])] } };
      continue;
    }
    const same = op.type === "setBookmark" ? ops.findIndex((o, i) => i > at && o.type === "setBookmark" && o.name === op.name) : -1;
    if (same >= 0) ops[same] = op;
    else ops.push(op);
  }
}
