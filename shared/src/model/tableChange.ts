// What of the rows that an op carries is new (`TableChange`), and freshly made cells.

import type { Block, Paragraph, RowProps, TableBlock, TableCell, TableRow } from "./document";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "./defaults";
import type { CellPatch, Op, TableChange } from "./ops";
import { buildTableGrid } from "./tableGrid";
import { textOfRuns } from "./text";

const same = (a: unknown, b: unknown): boolean => a === b || JSON.stringify(a) === JSON.stringify(b);
const spans = (c: TableCell): string => `${c.colSpan ?? 1}x${c.rowSpan ?? 1}`;

/** The properties in which `to` differs from `from`, with null for one that it lacks. */
function patchOf<T extends object>(from: T, to: T, except?: keyof T): { [K in keyof T]?: T[K] | null } | null {
  const patch: { [K in keyof T]?: T[K] | null } = {};
  for (const key of new Set([...Object.keys(from), ...Object.keys(to)] as (keyof T)[])) {
    if (key !== except && !same(from[key], to[key])) patch[key] = to[key] ?? null;
  }
  return Object.keys(patch).length > 0 ? patch : null;
}

/** What makes `to` of `from`; undefined if it is more than can be said in a few words. */
export function tableChange(from: readonly TableRow[], to: readonly TableRow[]): TableChange | undefined {
  const sameCells = to.length >= from.length && from.every((row, i) =>
    row.cells.length === to[i]!.cells.length && same(row.props, to[i]!.props) && row.cells.every((c, j) => c.id === to[i]!.cells[j]!.id && spans(c) === spans(to[i]!.cells[j]!)));
  if (!sameCells) return mergedCells(from, to);
  const cells: Record<string, CellPatch> = {};
  const blocks: string[] = [];
  from.forEach((row, i) => row.cells.forEach((was, j) => {
    const now = to[i]!.cells[j]!;
    if (was === now) return;
    const patch = patchOf<TableCell>(was, now, "blocks");
    if (patch) cells[was.id] = patch as CellPatch;
    if (was.blocks === now.blocks) return;
    const [before, after] = [was.blocks, now.blocks].map((list) => new Map(list.map((b) => [b.id, b]))) as [Map<string, Block>, Map<string, Block>];
    for (const id of new Set([...before.keys(), ...after.keys()])) if (!same(before.get(id), after.get(id))) blocks.push(id);
  }));
  return { ...(Object.keys(cells).length > 0 ? { cells } : {}), ...(blocks.length > 0 ? { blocks } : {}), ...(to.length > from.length ? { added: from.length } : {}) };
}

/** The same for one row, for setTableRow. */
export function rowChange(from: TableRow, to: TableRow): TableChange | undefined {
  const change = tableChange([{ cells: from.cells }], [{ cells: to.cells }]);
  if (!change || change.into) return undefined;
  const props = patchOf<RowProps>(from.props ?? {}, to.props ?? {});
  return { ...change, ...(props ? { props } : {}) };
}

/** The text of `p` is in `last` now, from `offset` on. */
export function joinOf(last: Paragraph, p: Paragraph, offset: number): Extract<Op, { type: "mergeParagraphs" }> {
  return { type: "mergeParagraphs", firstBlockId: last.id, second: { blockId: p.id, offset, length: textOfRuns(p.runs).length, style: p.style, ...(p.sdtPath ? { sdtPath: p.sdtPath } : {}) } };
}

/** Cells were merged, or are again: `into` says which cell took the place of one that is gone.
 *  Empty paragraphs don't come along, so `joins` says where text goes that is typed there. */
function mergedCells(from: readonly TableRow[], to: readonly TableRow[]): TableChange | undefined {
  const [a, b] = [from, to].map((rows) => buildTableGrid({ rows } as TableBlock)) as [ReturnType<typeof buildTableGrid>, ReturnType<typeof buildTableGrid>];
  if (a.rows !== b.rows || a.cols !== b.cols) return undefined;
  const idsIn = (rows: readonly TableRow[]): Set<string> => new Set(rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.map((x) => x.id))));
  const left = idsIn(to);
  const into: Record<string, string> = {};
  const joins: Extract<Op, { type: "mergeParagraphs" }>[] = [];
  a.slots.forEach((slots, r) => slots.forEach((slot, c) => {
    if (!slot || slot.originRow !== r || slot.originCol !== c) return;
    const now = b.slots[r]![c]?.cell;
    if (!now) return;
    if (now.id !== slot.cell.id) into[slot.cell.id] = now.id;
    const last = now.blocks.filter((x): x is Paragraph => x.kind === "paragraph").at(-1);
    if (!last) return;
    const text = textOfRuns(last.runs);
    for (const p of slot.cell.blocks) {
      if (p.kind !== "paragraph" || left.has(p.id)) continue;
      const own = textOfRuns(p.runs); // not empty if this is done again after somebody typed there
      const at = own === "" ? text.length : text.lastIndexOf(own);
      if (at < 0) continue;
      joins.push(joinOf(last, p, at));
    }
  }));
  return Object.keys(into).length > 0 || joins.length > 0 ? { into, joins } : undefined;
}

/** The cell of a row where a column begins that has none there: the row and the column were
 *  added at the same time. Everybody makes the same one. It looks like the one next to it. */
export function missingCell(row: TableRow, colIndex: number, column: readonly TableCell[]): TableCell {
  const id = `${column[0]?.id ?? colIndex}+${row.cells[0]?.id ?? ""}`;
  const { colSpan: _c, rowSpan: _r, preferredWidth: _w, blocks = [], ...look } = row.cells[Math.max(0, colIndex - 1)] ?? row.cells.at(-1) ?? ({} as Partial<TableCell>);
  const like = blocks.find((b): b is Paragraph => b.kind === "paragraph");
  const empty: Paragraph = { kind: "paragraph", id: `${id}+p`, revision: 0, runs: [{ text: "", style: like?.runs[0]?.style ?? DEFAULT_CHAR_STYLE }], style: like?.style ?? DEFAULT_PARA_STYLE };
  return { ...look, id, blocks: [empty] };
}
