// A row or a column that goes out of a table or into it. A cell that is merged over several
// rows is only in the first of them, so the table is taken as a grid here, in which it is in
// every place that it covers: there, a row or column is a line that goes out or in.

import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "./defaults";
import type { Paragraph, TableBlock, TableCell, TableRow } from "./document";
import { besideMark } from "./marks";
import { buildTableGrid } from "./tableGrid";

export type Axis = "row" | "column";
/** The cell in each place of a row or column. */
export type Line = (TableCell | undefined)[];

const slotsOf = (rows: readonly TableRow[]): Line[] => buildTableGrid({ rows } as TableBlock).slots.map((r) => r.map((s) => s?.cell));
const turned = (lines: readonly Line[]): Line[] => (lines[0] ?? []).map((_, i) => lines.map((l) => l[i]));

/** The rows or columns of a table, each with the cell in every place. */
export const linesOf = (rows: readonly TableRow[], axis: Axis): Line[] => (axis === "row" ? slotsOf(rows) : turned(slotsOf(rows)));

function spanning(cell: TableCell, colSpan: number, rowSpan: number): TableCell {
  if ((cell.colSpan ?? 1) === colSpan && (cell.rowSpan ?? 1) === rowSpan) return cell;
  const { colSpan: _c, rowSpan: _r, ...rest } = cell;
  return { ...rest, ...(colSpan > 1 ? { colSpan } : {}), ...(rowSpan > 1 ? { rowSpan } : {}) };
}

/** `source` has what rows have besides cells. */
function rowsOf(slots: readonly Line[], source: readonly TableRow[]): TableRow[] {
  const seen = new Set<TableCell>();
  return slots.map((line, r) => {
    const cells = line.flatMap((cell, c) => {
      if (!cell || seen.has(cell)) return [];
      seen.add(cell);
      let [width, height] = [1, 1];
      while (line[c + width] === cell) width++;
      while (slots[r + height]?.[c] === cell) height++;
      return [spanning(cell, width, height)];
    });
    const row = source[r]!;
    return cells.length === row.cells.length && cells.every((c, i) => c === row.cells[i]) ? row : { ...row, cells };
  });
}

/** The rows without this one or without this column. A merged cell that goes through it gets
 *  smaller; one that begins in it begins in the next, with its text. */
export function withoutLine(rows: readonly TableRow[], axis: Axis, index: number): TableRow[] {
  const but = <T>(list: readonly T[]): T[] => list.filter((_, i) => i !== index);
  return axis === "row" ? rowsOf(but(slotsOf(rows)), but(rows)) : rowsOf(slotsOf(rows).map(but), rows);
}

/** An empty cell that everybody makes the same: `id` names it. */
export function emptyLike(near: TableCell | undefined, id: string): TableCell {
  const { colSpan: _c, rowSpan: _r, preferredWidth: _w, blocks = [], ...look } = near ?? ({} as Partial<TableCell>);
  const like = blocks.find((b): b is Paragraph => b.kind === "paragraph");
  const first = like?.runs[0]?.style;
  // As text looks there: not the number of a note, nor part of a citation.
  const { fieldId: _f, sdtPath: _s, ...style } = first ? besideMark(first, like.runs, 0) : DEFAULT_CHAR_STYLE;
  const empty: Paragraph = { kind: "paragraph", id: `${id}+p`, revision: 0, runs: [{ text: "", style }], style: like?.style ?? DEFAULT_PARA_STYLE };
  return { ...look, id, blocks: [empty] };
}

/** The rows with a line before the one at `index`. A merged cell that is on both sides of it
 *  goes through it and gets larger, as does one that `line` has too, if it is right beside. In
 *  the other places are the cells of `line`, or empty ones, named after `name`. */
export function withLine(rows: readonly TableRow[], axis: Axis, index: number, line: Readonly<Line>, name: string, props?: TableRow["props"]): TableRow[] {
  const lines = linesOf(rows, axis);
  const [before, after] = [lines[index - 1] ?? [], lines[index] ?? []];
  const length = lines[0]?.length ?? line.length;
  const there = new Map(rows.flatMap((r) => r.cells.map((c) => [c.id, c] as const)));
  const next: Line = Array.from({ length }, (_, i) => (before[i] && before[i] === after[i] ? before[i] : undefined));
  for (const id of new Set(line.map((c) => c?.id))) {
    const cell = id === undefined ? undefined : there.get(id);
    if (!cell || next.includes(cell)) continue;
    for (const beside of [before, after]) {
      const places = beside.flatMap((c, i) => (c === cell ? [i] : []));
      if (places.length === 0 || !places.every((i) => !next[i] && line[i]?.id === id)) continue;
      for (const i of places) next[i] = cell;
      break;
    }
  }
  const used = new Set(there.keys());
  for (let i = 0; i < length; i++) {
    if (next[i]) continue;
    const own = line[i];
    const near = before[i] ?? after[i];
    // On from the place before: the same new cell, or an empty one beside the same cell.
    const goesOn = i > 0 && next[i - 1] && !there.has(next[i - 1]!.id);
    if (own && !used.has(own.id)) used.add((next[i] = own).id);
    else if (goesOn && own && next[i - 1] === own) next[i] = own;
    else if (goesOn && !(own && !there.has(own.id)) && near && near === (before[i - 1] ?? after[i - 1]) && next[i - 1] !== line[i - 1]) next[i] = next[i - 1];
    else {
      let id = `${name}+${near?.id ?? i}`;
      while (used.has(id)) id += "+";
      used.add((next[i] = emptyLike(near, id)).id);
    }
  }
  const put = <T>(list: readonly T[], item: T): T[] => [...list.slice(0, index), item, ...list.slice(index)];
  const all = put(lines, next);
  return axis === "row" ? rowsOf(all, put(rows, { cells: [], ...(props ? { props } : {}) })) : rowsOf(turned(all), rows);
}
