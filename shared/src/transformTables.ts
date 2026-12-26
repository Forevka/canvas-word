// Ops that carry rows of a table, with all the text in them: whatever others did to the table
// meanwhile is worked into those rows, or carrying the op out would undo it. The same goes for
// a table, row or column that undoing puts back.
//
// Of two that carry the same rows, the later one has both changes, as far as each says what
// is new in it (`TableChange`). Of two that rearrange the cells, the later one's cells stay, and
// get the text of both.

import type { Block, Document, Paragraph, TableBlock, TableCell, TableRow } from "./model/document";
import { applyOp, effectiveFractions, gridColumnCount, type CellPatch, type Op, type TableChange } from "./model/ops";
import { joinOf, missingCell, rowChange, tableChange } from "./model/tableChange";
import { buildTableGrid, type TableGrid } from "./model/tableGrid";
import { textOfRuns } from "./model/text";
import { transformOp, transformOps, type Side } from "./transform";

type OpOf<T extends Op["type"]> = Extract<Op, { type: T }>;
type Structure = OpOf<"setTableStructure">;
type Row = OpOf<"setTableRow">;

const otherSide = (side: Side): Side => (side === "left" ? "right" : "left");
const isCarrier = (op: Op): op is Structure | Row => op.type === "setTableStructure" || op.type === "setTableRow";

const spliced = <T>(list: readonly T[], at: number, gone: number, ...items: T[]): T[] => [...list.slice(0, at), ...items, ...list.slice(at + gone)];

/** The paragraph, picture or the like that an edit is about, or null. */
function blockOf(op: Op): string | null {
  if ("at" in op) return op.at.blockId;
  if ("firstBlockId" in op) return op.firstBlockId;
  return "blockId" in op ? op.blockId : null;
}
const tableOf = (op: Op): string | null => ("tableId" in op ? op.tableId : null);
const holds = (blocks: readonly Block[], id: string): boolean => blocks.some((b) => b.id === id || (b.kind === "table" && b.rows.some((r) => r.cells.some((c) => holds(c.blocks, id)))));

/** A block as it is once somebody else's edit is made in it. */
function edited<B extends Block>(block: B, op: Op): B {
  const id = tableOf(op) ?? blockOf(op);
  if (id === null || op.type === "removeBlock" || !holds([block], id)) return block;
  try {
    return applyOp({ blocks: [block], section: {} } as unknown as Document, op).doc.blocks[0] as B;
  } catch {
    return block;
  }
}
type Rows = Pick<TableBlock, "rows" | "colFractions">;
function editedRows(tableId: string, { rows, colFractions }: Rows, ops: readonly Op[]): Rows {
  const table: TableBlock = { kind: "table", id: tableId, revision: 0, rows, ...(colFractions ? { colFractions } : {}) };
  return ops.reduce((t, op) => edited<TableBlock>(t, besides(op, t.rows)), table);
}

/** `op` without what it would put back into a table that has it: it had been deleted, but
 *  somebody else had merged its cell into another one, which has its text. */
function besides(op: Op, rows: readonly TableRow[]): Op {
  if (op.type !== "insertTableRow" && op.type !== "insertTableColumn") return op;
  const there = new Set(rows.flatMap((r) => r.cells.flatMap((c) => [c.id, ...c.blocks.map((b) => b.id)])));
  const own = op.type === "insertTableRow" ? op.row.cells : op.cells;
  const cells = own.map((c) => {
    const blocks = c.blocks.filter((b) => !there.has(b.id));
    if (blocks.length === c.blocks.length && !there.has(c.id)) return c;
    const empty = missingCell({ cells: [c] }, 0, []);
    return { ...c, id: there.has(c.id) ? empty.id : c.id, blocks: blocks.length > 0 ? blocks : empty.blocks };
  });
  if (cells.every((c, i) => c === own[i])) return op;
  return op.type === "insertTableRow" ? { ...op, row: { ...op.row, cells } } : { ...op, cells };
}

/** Say `ops` for a table that has only this row. */
const forRow = (ops: readonly Op[], index: number): Op[] =>
  ops.flatMap((op): Op[] => {
    if (op.type === "insertTableRow" || op.type === "removeTableRow") return [];
    if (op.type === "insertTableColumn") return [{ ...op, cells: op.cells.slice(index, index + 1) }];
    return "rowIndex" in op ? (op.rowIndex === index ? [{ ...op, rowIndex: 0 }] : []) : [op];
  });

/** The rows of `table` when somebody else has deleted the one at `index`, which doesn't take
 *  the text of other rows along that was merged into a cell of it. Undefined if none was. */
function withoutRow({ rows, change }: Structure, index: number): TableRow[] | undefined {
  const merged = new Set(Object.values(change?.into ?? {}));
  if (!rows[index + 1] && !rows[index - 1]) return undefined;
  const { slots } = buildTableGrid({ rows } as TableBlock);
  const tall = [...new Set(slots[index] ?? [])].filter((s) => s && s.rowSpan > 1 && merged.has(s.cell.id));
  if (tall.length === 0) return undefined;
  const next = rows.map((r) => [...r.cells]);
  for (const s of tall) {
    const { rowSpan: _, ...cell } = s!.cell;
    const shorter = s!.rowSpan > 2 ? { ...cell, rowSpan: s!.rowSpan - 1 } : cell;
    if (s!.originRow < index) next[s!.originRow] = next[s!.originRow]!.map((c) => (c === s!.cell ? shorter : c));
    else {
      const right = slots[index + 1]!.find((x, col) => x && col > s!.originCol && x.originRow === index + 1);
      next[index + 1]!.splice(right ? next[index + 1]!.indexOf(right.cell) : next[index + 1]!.length, 0, shorter);
    }
  }
  return rows.map((row, i) => ({ ...row, cells: next[i]! })).filter((_, i) => i !== index);
}

/** The cell of `row` that a column goes through. */
function cellAt(row: TableRow, index: number): TableCell | undefined {
  let col = 0;
  return row.cells.find((c) => (col += c.colSpan ?? 1) > index);
}

/** The column that undoing an insertion or a deletion takes away or puts back, as an op. */
function columnOp({ tableId, rows, change }: Structure): Op | null {
  if (!change?.column) return null;
  const { index, id, back } = change.column;
  if (!back) return { type: "removeTableColumn", tableId, colIndex: index };
  const cells = rows.map((row) => cellAt(row, index) ?? missingCell(row, index, [{ id, blocks: [] }]));
  return { type: "insertTableColumn", tableId, colIndex: index, cells };
}

/** Take the column of `by` away from other rows, or put it back. `past`: what else was done
 *  to these rows, which may have moved it. */
function withColumn(target: Rows, by: Structure, past: Op[]): Rows {
  const now = editedRows(by.tableId, target, past);
  if (!by.change!.column!.back) return now;
  // Where it goes through a merged cell, that is still there and only gets as wide again.
  const there = target.rows.map((row, i) => {
    const id = by.rows[i] && cellAt(by.rows[i]!, by.change!.column!.index)?.id;
    return row.cells.find((c) => c.id === id);
  });
  if (!there.some((c) => c)) return now;
  const rows = now.rows.map((row, i) => (there[i] ? target.rows[i]! : row));
  const grid = buildTableGrid({ rows } as TableBlock);
  const width = now.colFractions?.length ?? grid.cols;
  return {
    ...now,
    rows: rows.map((row, i) => (there[i] && grid.slots[i]!.filter((s) => s).length < width ? { ...row, cells: row.cells.map((c) => (c === there[i] ? { ...c, colSpan: (c.colSpan ?? 1) + 1 } : c)) } : row)),
  };
}

/** `op` after rows were rearranged. */
function pastStructure(op: Op, by: Structure, side: Side): Op[] {
  if (by.change?.joins?.length) return transformOps([op], by.change.joins, side);
  const column = tableOf(op) === by.tableId ? columnOp(by) : null;
  return column ? transformOp(op, column, side) : [op];
}

/** What is still new in rows once somebody else's edit is made in them. */
function changeAfter(change: TableChange, tableId: string, by: Op, side: Side): TableChange {
  const now = { ...change };
  if (change.joins) now.joins = transformOps(change.joins, [by], side).filter((o) => o.type === "mergeParagraphs");
  if (tableOf(by) !== tableId) return now;
  if (change.added !== undefined) {
    if (by.type === "insertTableRow" && by.rowIndex <= change.added) now.added = change.added + 1;
    else if (by.type === "removeTableRow" && by.rowIndex < change.added) now.added = change.added - 1;
  }
  if (change.column) {
    const [moved] = transformOp({ type: change.column.back ? "insertTableColumn" : "removeTableColumn", tableId, colIndex: change.column.index, cells: [] } as Op, by, side);
    if (moved && "colIndex" in moved) now.column = { ...change.column, index: moved.colIndex };
    else delete now.column;
  }
  return now;
}

/** Can what is new be put into other rows? */
const isPart = (change: TableChange | undefined): boolean => !!change && !change.into && !change.column;

/** What `change` has besides what `other` changes too. */
function without(change: TableChange, other: TableChange | undefined): TableChange {
  const cells = Object.entries(change.cells ?? {}).flatMap(([id, patch]): [string, CellPatch][] => {
    const left = Object.entries(patch).filter(([k]) => !(k in (other?.cells?.[id] ?? {})));
    return left.length > 0 ? [[id, Object.fromEntries(left)]] : [];
  });
  const props = Object.entries(change.props ?? {}).filter(([k]) => !(k in (other?.props ?? {})));
  const { cells: _c, blocks, props: _p, ...rest } = change;
  const own = blocks?.filter((id) => !other?.blocks?.includes(id)) ?? [];
  return { ...rest, ...(cells.length > 0 ? { cells: Object.fromEntries(cells) } : {}), ...(own.length > 0 ? { blocks: own } : {}), ...(props.length > 0 ? { props: Object.fromEntries(props) } : {}) };
}

const patched = <T extends object>(it: T, patch: object): T =>
  Object.entries(patch).every(([k, v]) => (it[k as keyof T] ?? null) === v) ? it : Object.fromEntries(Object.entries({ ...it, ...patch }).filter(([, v]) => v !== null && v !== undefined)) as T;

/** Put what is new in `from` into the rows that somebody else has changed (`theirs` says how).
 *  `after`: at the same place it comes after what is new there. */
function put(change: TableChange, from: readonly TableRow[], target: readonly TableRow[], theirs: TableChange | undefined, after: boolean): TableRow[] {
  const cellsOf = (rows: readonly TableRow[]): TableCell[] => rows.flatMap((r) => r.cells);
  const lists = new Map(cellsOf(target).map((c) => [c.id, c.blocks]));
  const where = (id: string): [string, number] | null => {
    for (const [cell, blocks] of lists) {
      const i = blocks.findIndex((b) => b.id === id);
      if (i >= 0) return [cell, i];
    }
    return null;
  };
  const replace = ([cell, i]: [string, number], gone: number, ...blocks: Block[]): void => void lists.set(cell, spliced(lists.get(cell)!, i, gone, ...blocks));
  const mine = new Set(change.blocks);
  const sources = mine.size > 0 ? cellsOf(from).filter((c) => c.blocks.some((b) => mine.has(b.id))) : [];
  const kept = new Set(sources.flatMap((c) => c.blocks.map((b) => b.id)));
  for (const id of mine) {
    const at = kept.has(id) ? null : where(id);
    if (at) replace(at, 1);
  }
  for (const { id: cellId, blocks } of sources) {
    blocks.forEach((block, i) => {
      if (!mine.has(block.id)) return;
      const there = where(block.id);
      if (there) return lists.get(there[0])![there[1]] === block ? undefined : replace(there, 1, block);
      const before = blocks.slice(0, i).reverse().map((b) => where(b.id)).find((at) => at);
      const place = before ?? (lists.has(cellId) ? [cellId, -1] : lists.has(theirs?.into?.[cellId] ?? "") ? [theirs!.into![cellId]!, lists.get(theirs!.into![cellId]!)!.length - 1] : null);
      if (!place) return; // its cell is gone
      const [cell, last] = place as [string, number];
      let to = last + 1;
      const list = lists.get(cell)!;
      while (after && to < list.length && !mine.has(list[to]!.id) && theirs?.blocks?.includes(list[to]!.id)) to++;
      replace([cell, to], 0, block);
    });
  }
  const rows = target.map((row) => {
    const cells = row.cells.map((c) => {
      const [blocks, patch] = [lists.get(c.id)!, change.cells?.[c.id]];
      const cell = patch ? patched(c, patch) : c;
      return blocks === c.blocks ? cell : { ...cell, blocks };
    });
    return cells.every((c, i) => c === row.cells[i]) ? row : { ...row, cells };
  });
  return change.added === undefined ? rows : [...rows, ...from.slice(change.added)];
}

/** Both put back the same column, which both had deleted. It is there already, so all that
 *  is left to do is what it has in it. Undefined if they aren't about the same one. */
function sameColumn(a: Structure, b: Structure, side: Side): Op[] | undefined {
  if (!a.change?.column?.back || !b.change?.column?.back) return undefined;
  const [mine, theirs] = [a, b].map((op) => (columnOp(op) as OpOf<"insertTableColumn">).cells) as [TableCell[], TableCell[]];
  const isNarrow = (c: TableCell): boolean => (c.colSpan ?? 1) === 1;
  const own = new Map(mine.filter(isNarrow).map((c) => [c.id, c]));
  if (!theirs.some((c) => isNarrow(c) && own.has(c.id))) return undefined;
  if (side === "left") return [];
  const rows = b.rows.map((row) => ({ ...row, cells: row.cells.map((c) => own.get(c.id) ?? c) }));
  const change = tableChange(b.rows, rows);
  return change && Object.keys(change).length > 0 ? [{ type: "setTableStructure", tableId: a.tableId, rows, change, ...(b.colFractions ? { colFractions: b.colFractions } : {}) }] : [];
}

/** `last` with the text that it doesn't know of: both rearranged the cells, and what is in
 *  `first` alone would be gone with that. */
function withTextOf(first: Structure, last: Structure): Structure {
  const known = new Set(last.change?.joins?.map((j) => j.second?.blockId));
  const cells = new Map(last.rows.flatMap((r) => r.cells.map((c): [string, Block[]] => [c.id, [...c.blocks]])));
  for (const blocks of cells.values()) blocks.forEach((b) => known.add(b.id));
  const texts = new Map(first.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.flatMap((b): [string, string][] => (b.kind === "paragraph" ? [[b.id, textOfRuns(b.runs)]] : [])))));
  const joins: NonNullable<TableChange["joins"]> = [];
  let found = false;
  const [was, now] = [first, last].map((op) => buildTableGrid(op as unknown as TableBlock)) as [TableGrid, TableGrid];
  const same = was.rows === now.rows && was.cols === now.cols;
  for (const { cell: { id, blocks }, originRow, originCol } of new Set(was.slots.flat().filter((s) => s !== undefined))) {
    // Its cell, or the one that is in its place.
    const into = cells.get(id) ?? cells.get(last.change?.into?.[id] ?? "") ?? (same ? cells.get(now.slots[originRow]![originCol]?.cell.id ?? "") : undefined);
    for (const block of blocks) {
      if (!into || known.has(block.id)) continue;
      const paragraphs = into.filter((b): b is Paragraph => b.kind === "paragraph");
      const text = block.kind === "paragraph" ? textOfRuns(block.runs) : null;
      // It may have gone into another one before, which only `last` still has like that.
      const holder = text === "" ? paragraphs.at(-1) : text && paragraphs.find((p) => textOfRuns(p.runs).includes(text) && texts.has(p.id) && !texts.get(p.id)!.includes(text));
      if (holder && block.kind === "paragraph") joins.push(joinOf(holder, block, text ? textOfRuns(holder.runs).lastIndexOf(text) : textOfRuns(holder.runs).length));
      else {
        // Not with the text of a paragraph that is in `last` by itself.
        const twice = (first.change?.joins ?? []).flatMap(({ firstBlockId, second: s }) => (s && firstBlockId === block.id && s.length > 0 && known.has(s.blockId) ? [s] : []));
        into.push(twice.sort((x, y) => y.offset - x.offset).reduce((rest, s) => edited(rest, { type: "deleteRange", blockId: block.id, start: s.offset, end: s.offset + s.length }), block));
        found = true;
      }
    }
  }
  const { change, ...op } = last;
  return {
    ...op,
    rows: found ? last.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: cells.get(c.id)! })) })) : last.rows,
    ...(joins.length > 0 ? { change: { into: {}, ...change, joins: [...(change?.joins ?? []), ...joins] } } : change ? { change } : {}),
  };
}

/** Two that carry the whole table: the rows with both, and what is new in `a`. */
function bothStructures(a: Structure, b: Structure, side: Side): Op[] {
  const same = sameColumn(a, b, side);
  if (same) return same;
  const [first, last] = side === "right" ? [b, a] : [a, b];
  let now: Rows;
  if (isPart(last.change)) now = { ...first, rows: put(last.change!, last.rows, first.rows, first.change, true) };
  else if (last.change?.column) now = withColumn(first, last, pastStructure(columnOp(last)!, first, "right"));
  else if (isPart(first.change)) now = { ...last, rows: put(first.change!, first.rows, last.rows, last.change, false) };
  else if (first.change?.column) now = withColumn(last, first, pastStructure(columnOp(first)!, last, "left"));
  else {
    const both = withTextOf(first, last);
    return side === "right" ? [both] : both.rows === last.rows ? [] : [both];
  }
  let change = a.change;
  const by = columnOp(b);
  if (change && by) change = changeAfter(change, a.tableId, by, side);
  if (change && side === "left") change = without(change, b.change);
  if (change?.added !== undefined && b.change?.added !== undefined && side === "right") change = { ...change, added: change.added + b.rows.length - b.change.added };
  const { colFractions: _f, change: _c, ...op } = a;
  return [{ ...op, rows: now.rows, ...(now.colFractions ? { colFractions: now.colFractions } : {}), ...(change ? { change } : {}) }];
}

/** The rows of `table` with what `row` changes in one of them. */
function withRow(row: Row, table: Structure, rowIsLast: boolean): TableRow[] {
  const i = row.rowIndex;
  const theirs = table.rows[i];
  if (!theirs) return table.rows;
  const column = columnOp(table);
  const own = column ? withColumn({ rows: [row.row] }, { ...table, rows: [theirs] }, forRow([column], i)).rows[0]! : row.row;
  if (isPart(row.change)) {
    const change = rowIsLast ? row.change! : without(row.change!, table.change);
    const rows = put(change, [own], table.rows, table.change, rowIsLast);
    if (change.props) {
      const props = patched(rows[i]!.props ?? {}, change.props);
      const { props: _, ...rest } = rows[i]!;
      rows[i] = Object.keys(props).length > 0 ? { ...rest, props } : rest;
    }
    return rows;
  }
  if (isPart(table.change)) {
    const { added: _, ...change } = table.change!;
    return put(change, table.rows, spliced(table.rows, i, 1, own), undefined, false);
  }
  // All that is known is which cells there are in both.
  const cells = theirs.cells.map((c) => own.cells.find((o) => o.id === c.id && (o.colSpan ?? 1) === (c.colSpan ?? 1) && (o.rowSpan ?? 1) === (c.rowSpan ?? 1)) ?? c);
  return spliced(table.rows, i, 1, { ...own, cells });
}

function bothRows(a: Row, b: Row, side: Side): Op[] {
  if (a.rowIndex !== b.rowIndex) return [a];
  const table = ({ tableId, row, change }: Row): Structure => ({ type: "setTableStructure", tableId, rows: [row], ...(change ? { change } : {}) });
  const [first, last] = side === "right" ? [b, a] : [a, b];
  let row: TableRow;
  if (isPart(last.change)) row = withRow({ ...last, rowIndex: 0 }, table(first), true)[0]!;
  else if (isPart(first.change)) row = withRow({ ...first, rowIndex: 0 }, table(last), false)[0]!;
  else return side === "right" ? [a] : [];
  return [{ ...a, row, ...(a.change && side === "left" ? { change: without(a.change, b.change) } : {}) }];
}

const isRecord = (v: unknown): v is Record<string, unknown> => typeof v === "object" && v !== null && !Array.isArray(v);
const orNone = (v: unknown, test: (v: unknown) => boolean): boolean => v === undefined || test(v);

/** `op` without a `change` that isn't one. It comes from a client, and what others send is
 *  worked out with it for good. */
function sound(op: Op): Op {
  if (!isCarrier(op) || op.change === undefined) return op;
  const c: unknown = op.change;
  const ok = isRecord(c) && orNone(c.cells, (v) => isRecord(v) && Object.values(v).every(isRecord)) && orNone(c.props, isRecord) && orNone(c.into, isRecord)
    && orNone(c.blocks, (v) => Array.isArray(v) && v.every((id) => typeof id === "string")) && orNone(c.added, (v) => Number.isInteger(v) && (v as number) >= 0)
    && orNone(c.joins, (v) => Array.isArray(v) && v.every((j) => isRecord(j) && j.type === "mergeParagraphs" && typeof j.firstBlockId === "string" && isRecord(j.second) && typeof j.second.blockId === "string" && Number.isInteger(j.second.offset) && Number.isInteger(j.second.length)))
    && orNone(c.column, (v) => isRecord(v) && Number.isInteger(v.index) && typeof v.id === "string");
  if (ok) return op;
  const { change: _, ...rest } = op;
  return rest;
}

/** `a` after `b` if either carries rows or makes them, or null to go on as with any other. */
export function transformTables(a: Op, b: Op, side: Side): Op[] | null {
  try {
    return workedIn(sound(a), sound(b), side);
  } catch {
    return null; // rows that aren't any, which nothing can be worked into
  }
}

function workedIn(a: Op, b: Op, side: Side): Op[] | null {
  if (isCarrier(a) && isCarrier(b) && a.tableId === b.tableId) {
    if (a.type === "setTableStructure") {
      if (b.type === "setTableStructure") return bothStructures(a, b, side);
      return [{ ...a, rows: withRow(b, a, side === "left") }];
    }
    if (b.type === "setTableRow") return bothRows(a, b, side);
    const rows = withRow(a, b, side === "right");
    const now = isPart(a.change) && side === "left" ? without(a.change!, b.change) : a.change;
    return rows.flatMap((row, rowIndex): Op[] => {
      if (row === b.rows[rowIndex]) return [];
      // A block may have gone into another row with its cell.
      const elsewhere = new Set(rows.flatMap((r, i) => (i === rowIndex ? [] : r.cells.flatMap((c) => c.blocks.map((x) => x.id)))));
      return [{ ...a, rowIndex, row, ...(now ? { change: { ...now, ...(now.blocks ? { blocks: now.blocks.filter((id) => !elsewhere.has(id)) } : {}) } } : {}) }];
    });
  }
  if (a.type === "insertBlock") {
    // Both put back what both had deleted.
    if (b.type === "insertBlock" && a.block?.id === b.block?.id && a.block) {
      return side === "left" || JSON.stringify(a.block) === JSON.stringify(b.block) ? [] : [{ type: "removeBlock", blockId: b.block.id }, { ...a, index: b.index, ...(b.where ? { where: b.where } : {}) }];
    }
    const block = a.block?.kind === "table" ? edited(a.block, b) : a.block;
    return block === a.block ? null : [{ ...a, block }];
  }
  if (b.type === "setTableStructure" && a.type === "removeTableRow" && a.tableId === b.tableId) {
    const rows = withoutRow(b, a.rowIndex);
    const plain = spliced(b.rows, a.rowIndex, 1);
    const moved = (rows ?? []).flatMap((row, rowIndex): Op[] => (row.cells.some((c, i) => c !== plain[rowIndex]!.cells[i]) ? [{ type: "setTableRow", tableId: a.tableId, rowIndex, row }] : []));
    return [a, ...moved];
  }
  if (b.type === "setTableStructure" && !isCarrier(a)) {
    const past = pastStructure(a, b, side).map((op) => (tableOf(op) === b.tableId ? besides(op, b.rows) : op));
    return past.length === 1 && past[0] === a ? null : past;
  }
  if (a.type === "setTableStructure") {
    if (b.type === "removeBlock" && b.blockId === a.tableId) return [];
    const by = pastStructure(b, a, otherSide(side));
    const left = b.type === "removeTableRow" && b.tableId === a.tableId ? withoutRow(a, b.rowIndex) : undefined;
    const now = left ? { ...a, rows: left } : editedRows(a.tableId, a, by);
    if (now.rows === a.rows && now.colFractions === a.colFractions && !a.change?.joins && tableOf(b) !== a.tableId) return [a];
    const { colFractions: _, ...op } = a;
    return [{ ...op, rows: now.rows, ...(now.colFractions ? { colFractions: now.colFractions } : {}), ...(a.change ? { change: changeAfter(a.change, a.tableId, b, side) } : {}) }];
  }
  if (tableOf(b) === null && blockOf(b) === null) return null;
  if (a.type === "insertTableRow" && b.type === "insertTableRow" && a.tableId === b.tableId && a.row.cells[0] && a.row.cells[0].id === b.row.cells[0]?.id) {
    // Both put back the row that both had deleted.
    const change = side === "right" ? rowChange(b.row, a.row) : {};
    return change && Object.keys(change).length === 0 ? [] : [{ type: "setTableRow", tableId: a.tableId, rowIndex: b.rowIndex, row: a.row, ...(change ? { change } : {}) }];
  }
  if (a.type === "setTableRow" || a.type === "insertTableRow") {
    if (tableOf(b) !== null && tableOf(b) !== a.tableId) return null;
    let by: Op[] = [b];
    if (a.type === "insertTableRow" && "rowIndex" in b) return null;
    if (b.type === "insertTableColumn") by = [{ ...b, cells: a.type === "setTableRow" ? b.cells.slice(a.rowIndex, a.rowIndex + 1) : [missingCell(a.row, b.colIndex, b.cells)] }];
    else if (a.type === "setTableRow") by = forRow(by, a.rowIndex);
    const row = editedRows(a.tableId, { rows: [a.row] }, by).rows[0]!;
    return row === a.row ? null : [{ ...a, row }];
  }
  if (a.type === "insertTableColumn") {
    if (b.type === "insertTableRow" && b.tableId === a.tableId) return [{ ...a, cells: spliced(a.cells, b.rowIndex, 0, missingCell(b.row, a.colIndex, a.cells)) }];
    // A table's last row stays, so it needs its cell.
    if (b.type === "removeTableRow" && b.tableId === a.tableId) return [a.cells.length > 1 ? { ...a, cells: spliced(a.cells, b.rowIndex, 1) } : a];
    if (tableOf(b) !== null) return null;
    const now = editedRows(a.tableId, { rows: [{ cells: a.cells }] }, [b]).rows[0]!.cells;
    return now === a.cells ? null : [{ ...a, cells: now }];
  }
  return null;
}

const isEven = (fractions: readonly number[]): boolean => fractions.every((f) => Math.abs(f - fractions[0]!) < 1e-9);

/** What takes back an old change of the columns (`inverse` is from when it was made): the
 *  column goes from the table as it is now, or comes back to it, and all else stays. Null if
 *  that is so already. */
export function columnTakenBack(table: TableBlock, op: OpOf<"insertTableColumn" | "removeTableColumn">, inverse: Structure): Op | null {
  const startOf = (row: TableRow, cell: TableCell): number => row.cells.slice(0, row.cells.indexOf(cell)).reduce((n, c) => n + (c.colSpan ?? 1), 0);
  const make = (index: number, id: string, back: boolean, { rows, colFractions }: Rows): Op =>
    ({ type: "setTableStructure", tableId: table.id, rows, ...(colFractions ? { colFractions } : {}), change: { column: { index, id, back } } });
  if (op.type === "insertTableColumn") {
    const own = new Set(op.cells.map((c) => c.id));
    for (const row of table.rows) {
      const cell = row.cells.find((c) => own.has(c.id) || c.id.startsWith(`${op.cells[0]?.id}+`));
      if (!cell || gridColumnCount(table) === 1) continue;
      const index = startOf(row, cell);
      const { rows, colFractions } = editedRows(table.id, table, [{ type: "removeTableColumn", tableId: table.id, colIndex: index }]);
      return make(index, cell.id, false, { rows, ...(colFractions && (inverse.colFractions || !isEven(colFractions)) ? { colFractions } : {}) });
    }
    return null;
  }
  const now = new Map(table.rows.flatMap((r) => r.cells.map((c) => [c.id, { row: r, cell: c }] as const)));
  const old = table.rows.map((row) => inverse.rows.find((r) => r.cells.some((c) => row.cells.some((x) => x.id === c.id))) ?? { cells: [] });
  const gone = old.map((row) => cellAt(row, op.colIndex));
  const dropped = gone.filter((c) => c && (c.colSpan ?? 1) === 1);
  if (dropped.length === 0 || dropped.some((c) => now.has(c!.id))) return null;
  // Next to what it was next to.
  let index: number | undefined;
  for (const [i, row] of old.entries()) {
    const at = dropped.includes(gone[i]) ? row.cells.indexOf(gone[i]!) : -1;
    const before = row.cells.slice(0, Math.max(at, 0)).reverse().map((c) => now.get(c.id)).find((x) => x?.row === table.rows[i]);
    const after = at < 0 ? undefined : row.cells.slice(at + 1).map((c) => now.get(c.id)).find((x) => x?.row === table.rows[i]);
    if (before) index = startOf(before.row, before.cell) + (before.cell.colSpan ?? 1);
    else if (after) index = startOf(after.row, after.cell);
    if (index !== undefined) break;
  }
  index ??= Math.min(op.colIndex, gridColumnCount(table));
  const id = dropped[0]!.id;
  const by: Structure = { type: "setTableStructure", tableId: table.id, rows: old, change: { column: { index: op.colIndex, id, back: true } } };
  const back = withColumn(table, by, [{ ...(columnOp(by) as OpOf<"insertTableColumn">), colIndex: index }]);
  const width = effectiveFractions({ ...table, rows: inverse.rows, colFractions: inverse.colFractions ?? [] })[op.colIndex] ?? 0;
  const colFractions = spliced(effectiveFractions(table).map((f) => f * (1 - width)), index, 0, width);
  return make(index, id, true, { rows: back.rows, ...(inverse.colFractions || !isEven(colFractions) ? { colFractions } : {}) });
}
