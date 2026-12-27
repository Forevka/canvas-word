// The lines of a table that is made here: Word's "Table Grid", half a point wide, on every side
// of every cell. Before, a table was made without any; the screen showed a light grid where a
// cell said nothing about lines, and the saved file had none.

import type { CellBorder, CellBorders, TableBlock, TableBorders, TableCell } from "./document";

const LINE: CellBorder = { color: "#000000", widthPx: 2 / 3 };

export const gridBorders = (): CellBorders => ({ top: LINE, right: LINE, bottom: LINE, left: LINE });
export const gridTableBorders = (): TableBorders => ({ ...gridBorders(), insideH: LINE, insideV: LINE });

/** A table from before, which gets the grid. One from a Word file, also one without lines, says
 *  for every cell how far its text is from the edge; one that has a style or lines of its own
 *  says what it wants. */
export const madeWithoutLines = (table: TableBlock): boolean =>
  table.styleId === undefined &&
  table.defaultBorders === undefined &&
  table.carried === undefined &&
  table.rows.every((r) => r.cells.every((c) => c.margin === undefined)) &&
  table.rows.some((r) => r.cells.some((c) => c.borders === undefined));

// Layout knows a table and a cell again by the object, so each gets one answer.
const tables = new WeakMap<TableBlock, TableBlock>();
const cells = new WeakMap<TableCell, TableCell>();

function lined(cell: TableCell): TableCell {
  if (cell.borders !== undefined) return cell;
  let out = cells.get(cell);
  if (!out) cells.set(cell, (out = { ...cell, borders: gridBorders() }));
  return out;
}

/** The table with the lines that it is shown, printed and saved with. */
export function withTableLines(table: TableBlock): TableBlock {
  let out = tables.get(table);
  if (!out) {
    out = madeWithoutLines(table) ? { ...table, defaultBorders: gridTableBorders(), rows: table.rows.map((r) => ({ ...r, cells: r.cells.map(lined) })) } : table;
    tables.set(table, out);
  }
  return out;
}
