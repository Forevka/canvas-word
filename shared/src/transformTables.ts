// Ops that carry rows of a table, with all the text in them: whatever others did to the table
// meanwhile is worked into those rows, or carrying the op out would undo it. The same goes for
// a table, row or column that undoing puts back.
//
// Of two that carry the same rows, the later one has both changes, as far as each says what
// is new in it (`TableChange`). Of two that rearrange the cells, the later one's cells stay, and
// get the text of both.

import type { Block, Document, Paragraph, TableBlock, TableCell, TableRow } from "./model/document";
import { editTexts, innerParagraphs, withInner } from "./model/innerText";
import { applyOp, effectiveFractions, gridColumnCount, type CellPatch, type Op, type TableChange, type TextEdit } from "./model/ops";
import { joinOf, missingCell, rowChange, tableChange } from "./model/tableChange";
import { buildTableGrid, type TableGrid } from "./model/tableGrid";
import { emptyLike, linesOf, withLine, withoutLine, type Axis, type Line } from "./model/tableLines";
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
export function edited<B extends Block>(block: B, op: Op): B {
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
export function besides(op: Op, rows: readonly TableRow[]): Op {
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

type LineOp = OpOf<"insertTableRow" | "removeTableRow" | "insertTableColumn" | "removeTableColumn">;
const isLineOp = (op: Op): op is LineOp => op.type === "insertTableRow" || op.type === "removeTableRow" || op.type === "insertTableColumn" || op.type === "removeTableColumn";
const axisOf = (op: LineOp): Axis => ("rowIndex" in op ? "row" : "column");
const indexOf = (op: LineOp): number => ("rowIndex" in op ? op.rowIndex : op.colIndex);

/** The row or column that rows were changed for, as an op. */
function lineOp({ tableId, rows, change }: Structure): LineOp | null {
  if (change?.row) {
    const { index: rowIndex, back } = change.row;
    return back ? { type: "insertTableRow", tableId, rowIndex, row: rows[rowIndex] ?? { cells: [] } } : { type: "removeTableRow", tableId, rowIndex };
  }
  if (!change?.column) return null;
  const { index, id, back } = change.column;
  if (!back) return { type: "removeTableColumn", tableId, colIndex: index };
  const line = linesOf(rows, "column")[index];
  return { type: "insertTableColumn", tableId, colIndex: index, cells: rows.map((row, r) => line?.[r] ?? missingCell(row, index, [{ id, blocks: [] }])) };
}

/** `line` without what is in the table already: a cell that had been deleted, but that somebody
 *  else had merged into another one, which has its text. */
function besidesLine(line: Readonly<Line>, rows: readonly TableRow[]): Line {
  const cells = rows.flatMap((r) => r.cells);
  const [ids, blocks] = [new Set(cells.map((c) => c.id)), new Set(cells.flatMap((c) => c.blocks.map((b) => b.id)))];
  const made = new Map<TableCell, TableCell>();
  return line.map((cell) => {
    if (!cell || ids.has(cell.id) || !cell.blocks.some((b) => blocks.has(b.id))) return cell;
    const left = cell.blocks.filter((b) => !blocks.has(b.id));
    if (!made.has(cell)) made.set(cell, { ...cell, blocks: left.length > 0 ? left : emptyLike(cell, cell.id).blocks });
    return made.get(cell);
  });
}

/** The cell that a new row or column has in each place, as far as merged cells leave room. */
function lineIn(op: OpOf<"insertTableRow" | "insertTableColumn">, rows: readonly TableRow[]): Line {
  if (op.type === "insertTableColumn") return op.cells;
  const cells = op.row.cells.flatMap((c) => Array.from({ length: c.colSpan ?? 1 }, () => c));
  const lines = linesOf(rows, "row");
  const [above, below] = [lines[op.rowIndex - 1], lines[op.rowIndex]];
  if (!above || !below || cells.length >= above.length) return cells;
  return above.map((c, i) => (c && c === below[i] ? undefined : cells.shift()));
}

const shapeOf = (rows: readonly TableRow[]): string => JSON.stringify(rows.map((r) => r.cells.map((c) => [c.id, c.colSpan ?? 1, c.rowSpan ?? 1])));

const isMerged = (c: TableCell): boolean => (c.colSpan ?? 1) > 1 || (c.rowSpan ?? 1) > 1;

/** What takes a row or column out of a table, or puts one in, also where a merged cell is in the
 *  way: `op` itself if that gives the right table, or else all rows as they are then. An op for a
 *  column counts the cells in each row, so where some are merged, two at once don't fit together. */
export function lineOpFor(table: Rows & { id: string }, op: LineOp): LineOp | Structure {
  const [axis, index] = [axisOf(op), indexOf(op)];
  const plain = edited<TableBlock>({ kind: "table", revision: 0, ...table }, op);
  if (plain.rows === table.rows) return op; // there is no such row, or it is the only one
  const adds = op.type === "insertTableRow" || op.type === "insertTableColumn";
  const id = op.type === "insertTableColumn" ? (op.cells[0]?.id ?? `${index}`) : op.type === "insertTableRow" ? (op.row.cells[0]?.id ?? `${index}`) : (linesOf(table.rows, axis)[index]?.find((c) => c)?.id ?? "");
  const rows = adds ? withLine(table.rows, axis, index, besidesLine(lineIn(op, table.rows), table.rows), id, op.type === "insertTableRow" ? op.row.props : undefined) : withoutLine(table.rows, axis, index);
  if (shapeOf(rows) === shapeOf(plain.rows) && (axis === "row" || !table.rows.some((r) => r.cells.some(isMerged)))) return op;
  return {
    type: "setTableStructure", tableId: table.id, rows, ...(plain.colFractions ? { colFractions: plain.colFractions } : {}),
    change: axis === "row" ? { row: { index, back: adds } } : { column: { index, id, back: adds } },
  };
}

/** The rows of `target` with the row or column that `by` took out or put in. */
function withLineOf(target: Structure, by: Structure, side: Side): Rows {
  const op = lineOp(by)!;
  const [now] = pastStructure(op, target, side);
  if (!now || !isLineOp(now)) return target; // it is gone already
  const [axis, was, index] = [axisOf(op), indexOf(op), indexOf(now)];
  const { colFractions } = axis === "column" ? editedRows(by.tableId, target, [now]) : target;
  const rest = colFractions ? { colFractions } : {};
  if (op.type === "removeTableRow" || op.type === "removeTableColumn") return { rows: linesOf(target.rows, axis).length > 1 ? withoutLine(target.rows, axis, index) : target.rows, ...rest };
  // As long as the lines of `target`, which has a row less if this is a column, or one more.
  let line = linesOf(by.rows, axis)[was] ?? [];
  const other = lineOp(target);
  if (other && axisOf(other) !== axis) {
    const i = indexOf(other);
    line = other.type === "insertTableRow" || other.type === "insertTableColumn" ? spliced<Line[number]>(line, i, 0, undefined) : spliced(line, i, 1);
  }
  const name = by.change!.column?.id || line.find((c) => c)?.id || `${was}`;
  return { rows: withLine(target.rows, axis, index, besidesLine(line, target.rows), name, axis === "row" ? by.rows[was]?.props : undefined), ...rest };
}

/** `op` after rows were rearranged. */
function pastStructure(op: Op, by: Structure, side: Side): Op[] {
  if (by.change?.joins?.length) return transformOps([op], by.change.joins, side);
  const line = tableOf(op) === by.tableId ? lineOp(by) : null;
  return line ? transformOp(op, line, side) : [op];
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
  if (change.row) {
    const [moved] = transformOp({ type: change.row.back ? "insertTableRow" : "removeTableRow", tableId, rowIndex: change.row.index, row: { cells: [] } } as Op, by, side);
    if (moved && "rowIndex" in moved) now.row = { ...change.row, index: moved.rowIndex };
    else delete now.row;
  }
  return now;
}

/** Can what is new be put into other rows? */
const isPart = (change: TableChange | undefined): boolean => !!change && !change.into && !change.column && !change.row;

/** What was done to the text in tables of a cell, after what somebody else did there. */
const textsAfter = (texts: readonly TextEdit[], theirs: readonly TextEdit[], side: Side): TextEdit[] =>
  transformOps(texts, theirs, side).filter((o): o is TextEdit => o.type === "insertRuns" || o.type === "deleteRange" || o.type === "setRuns");

/** `change` once what `other` did to the text in the same tables is done. */
const pastTexts = (change: TableChange, other: TableChange | undefined, side: Side): TableChange =>
  change.texts && other?.texts ? { ...change, texts: textsAfter(change.texts, other.texts, side) } : change;

/** What `change` has besides what `other` changes too. Of a table in a cell there can be more: `texts`
 *  of both. */
function without(change: TableChange, other: TableChange | undefined): TableChange {
  const cells = Object.entries(change.cells ?? {}).flatMap(([id, patch]): [string, CellPatch][] => {
    const left = Object.entries(patch).filter(([k]) => !(k in (other?.cells?.[id] ?? {})));
    return left.length > 0 ? [[id, Object.fromEntries(left)]] : [];
  });
  const props = Object.entries(change.props ?? {}).filter(([k]) => !(k in (other?.props ?? {})));
  const { cells: _c, blocks, props: _p, texts, ...rest } = change;
  const own = blocks?.filter((id) => (texts && other?.texts) || !other?.blocks?.includes(id)) ?? [];
  return { ...rest, ...(cells.length > 0 ? { cells: Object.fromEntries(cells) } : {}), ...(own.length > 0 ? { blocks: own, ...(texts ? { texts } : {}) } : {}), ...(props.length > 0 ? { props: Object.fromEntries(props) } : {}) };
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
  const texts = change.texts && theirs?.texts && textsAfter(change.texts, theirs.texts, after ? "right" : "left");
  /** `block`, where `there` has what they did to the text in it. */
  const withTheirs = (block: Block, there: Block): Block => {
    if (!texts || block.kind !== "table" || !theirs?.blocks?.includes(block.id)) return block;
    const now = innerParagraphs([there]);
    editTexts(now, texts);
    return withInner([there], now)[0]!;
  };
  for (const id of mine) {
    const at = kept.has(id) ? null : where(id);
    if (at) replace(at, 1);
  }
  for (const { id: cellId, blocks } of sources) {
    blocks.forEach((block, i) => {
      if (!mine.has(block.id)) return;
      const there = where(block.id);
      if (there) {
        const was = lists.get(there[0])![there[1]]!;
        return was === block ? undefined : replace(there, 1, withTheirs(block, was));
      }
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
  // Behind them can be rows that somebody else added, which are there already.
  return change.added === undefined ? rows : [...rows, ...from.slice(change.added).filter((r) => !r.cells.some((c) => lists.has(c.id)))];
}

/** An empty cell for a place where there was none (missingCell, withLine). */
const isFiller = (c: TableCell): boolean => c.id.includes("+");

/** `last`, the cells of a row or table by their places, but with those of `first` where it only
 *  has an empty one instead: that person had no more than that when putting them back. */
function withCellsOf(first: readonly Line[], last: readonly Line[]): Map<TableCell, TableCell> {
  const there = new Set(last.flat().map((c) => c?.id));
  const now = new Map<TableCell, TableCell>();
  last.forEach((line, r) => line.forEach((c, i) => {
    const other = first.length === last.length && first[r]!.length === line.length ? first[r]![i] : undefined;
    if (c && other && isFiller(c) && !isFiller(other) && !isMerged(c) && !isMerged(other) && !there.has(other.id)) now.set(c, other);
  }));
  return now;
}

/** Both put back the same row or column, which both had deleted: it is as the later has it.
 *  Undefined if they aren't about the same one. */
function sameLine(a: Structure, b: Structure, side: Side): Op[] | undefined {
  const [mine, theirs] = [a, b].map((op) => {
    const line = lineOp(op);
    if (line?.type !== "insertTableRow" && line?.type !== "insertTableColumn") return undefined;
    const alone = (c: TableCell): boolean => ((line.type === "insertTableRow" ? c.rowSpan : c.colSpan) ?? 1) === 1;
    return { axis: axisOf(line), ids: new Set((linesOf(op.rows, axisOf(line))[indexOf(line)] ?? []).flatMap((c) => (c && alone(c) ? [c.id] : []))) };
  });
  if (!mine || !theirs || mine.axis !== theirs.axis || ![...theirs.ids].some((id) => mine.ids.has(id))) return undefined;
  const [first, last] = side === "right" ? [b, a] : [a, b];
  const back = withCellsOf(linesOf(first.rows, "row"), linesOf(last.rows, "row"));
  if (last === b && back.size === 0) return [];
  const rows = last.rows.map((row) => (row.cells.some((c) => back.has(c)) ? { ...row, cells: row.cells.map((c) => back.get(c) ?? c) } : row));
  const change = tableChange(b.rows, rows);
  return change && Object.keys(change).length === 0 ? [] : [{ type: "setTableStructure", tableId: a.tableId, rows, ...(change ? { change } : {}), ...(last.colFractions ? { colFractions: last.colFractions } : {}) }];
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
  const same = sameLine(a, b, side);
  if (same) return same;
  const [first, last] = side === "right" ? [b, a] : [a, b];
  let now: Rows;
  /** What is new in `part`, in the rows of `other`; rows that came with it get its new column, too. */
  const putInto = (part: Structure, other: Structure, partSide: Side): Rows => {
    const line = part.change!.added === undefined ? null : lineOp(other);
    const [change, from] = line ? [changeAfter(part.change!, a.tableId, line, partSide), withLineOf(part, other, otherSide(partSide)).rows] : [part.change!, part.rows];
    return { ...other, rows: put(change, from, other.rows, other.change, partSide === "right") };
  };
  if (isPart(last.change)) now = putInto(last, first, "right");
  else if (lineOp(last)) now = withLineOf(first, last, "right");
  else if (isPart(first.change)) now = putInto(first, last, "left");
  else if (lineOp(first)) now = withLineOf(last, first, "left");
  else {
    const both = withTextOf(first, last);
    return side === "right" ? [both] : both.rows === last.rows ? [] : [both];
  }
  let change = a.change;
  const by = lineOp(b);
  if (change && by) change = changeAfter(change, a.tableId, by, side);
  if (change && side === "left") change = without(change, b.change);
  if (change?.added !== undefined) {
    // They are at the end, before those of whoever is later.
    const behind = side === "left" && isPart(b.change) && b.change!.added !== undefined ? b.rows.length - b.change!.added : 0;
    change = { ...change, added: now.rows.length - behind - (a.rows.length - a.change!.added!) };
  }
  const { colFractions: _f, change: _c, ...op } = a;
  return [{ ...op, rows: now.rows, ...(now.colFractions ? { colFractions: now.colFractions } : {}), ...(change ? { change } : {}) }];
}

/** The rows of `table` with what `row` changes in one of them. */
function withRow(row: Row, table: Structure, rowIsLast: boolean): TableRow[] {
  const [now] = pastStructure({ type: "setRowHeight", tableId: row.tableId, rowIndex: row.rowIndex, height: null }, table, "right");
  const i = now && "rowIndex" in now ? now.rowIndex : -1;
  const theirs = table.rows[i];
  // A cell of a row that is gone can be in the next one.
  if (!theirs) return isPart(row.change) ? put(row.change!, [row.row], table.rows, table.change, rowIsLast) : table.rows;
  const line = lineOp(table);
  const own = line && axisOf(line) === "column" ? editedRows(table.tableId, { rows: [row.row] }, forRow([line], i)).rows[0]! : row.row;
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
  return [{ ...a, row, ...(a.change ? { change: pastTexts(side === "left" ? without(a.change, b.change) : a.change, b.change, side) } : {}) }];
}

const isRecord = (v: unknown): v is Record<string, unknown> => typeof v === "object" && v !== null && !Array.isArray(v);
const orNone = (v: unknown, test: (v: unknown) => boolean): boolean => v === undefined || test(v);

/** `op` without a `change` that isn't one. It comes from a client, and what others send is
 *  worked out with it for good. */
function sound(op: Op): Op {
  if (!isCarrier(op) || op.change === undefined) return op;
  const c: unknown = op.change;
  const isLine = (v: unknown, axis: Axis): v is Record<string, unknown> => op.type === "setTableStructure" && isRecord(v) && typeof v.back === "boolean"
    && Number.isInteger(v.index) && (v.index as number) >= 0 && (v.index as number) < linesOf(op.rows, axis).length + (v.back ? 0 : 1);
  const ok = isRecord(c) && orNone(c.cells, (v) => isRecord(v) && Object.values(v).every(isRecord)) && orNone(c.props, isRecord) && orNone(c.into, isRecord)
    && orNone(c.blocks, (v) => Array.isArray(v) && v.every((id) => typeof id === "string")) && orNone(c.added, (v) => Number.isInteger(v) && (v as number) >= 0)
    && orNone(c.joins, (v) => Array.isArray(v) && v.every((j) => isRecord(j) && j.type === "mergeParagraphs" && typeof j.firstBlockId === "string" && isRecord(j.second) && typeof j.second.blockId === "string" && Number.isInteger(j.second.offset) && Number.isInteger(j.second.length)))
    && orNone(c.column, (v) => isLine(v, "column") && typeof v.id === "string") && orNone(c.row, (v) => isLine(v, "row"));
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
    if (a.moved) return null; // transformMoved
    const block = a.block?.kind === "table" ? edited(a.block, b) : a.block;
    return block === a.block ? null : [{ ...a, block }];
  }
  if (b.type === "setTableStructure" && !isCarrier(a)) {
    const past = pastStructure(a, b, side).map((op) => (tableOf(op) !== b.tableId ? op : isLineOp(op) ? lineOpFor({ ...b, id: b.tableId }, besides(op, b.rows) as LineOp) : besides(op, b.rows)));
    return past.length === 1 && past[0] === a ? null : past;
  }
  if (a.type === "setTableStructure") {
    if (b.type === "removeBlock" && b.blockId === a.tableId) return [a]; // it can come back
    const by = pastStructure(b, a, otherSide(side));
    const now = by.reduce<Rows>((rows, op) => {
      const fits = isLineOp(op) && op.tableId === a.tableId ? lineOpFor({ ...rows, id: a.tableId }, besides(op, rows.rows) as LineOp) : op;
      return fits.type === "setTableStructure" ? fits : editedRows(a.tableId, rows, [fits]);
    }, a);
    if (now.rows === a.rows && now.colFractions === a.colFractions && !a.change?.joins && tableOf(b) !== a.tableId) return [a];
    const { colFractions: _, ...op } = a;
    return [{ ...op, rows: now.rows, ...(now.colFractions ? { colFractions: now.colFractions } : {}), ...(a.change ? { change: changeAfter(a.change, a.tableId, b, side) } : {}) }];
  }
  if (tableOf(b) === null && blockOf(b) === null) return null;
  if (a.type === "insertTableRow" && b.type === "insertTableRow" && a.tableId === b.tableId && a.row.cells.some((c) => (c.rowSpan ?? 1) === 1 && b.row.cells.some((x) => x.id === c.id && (x.rowSpan ?? 1) === 1))) {
    // Both put back the row that both had deleted: as the later has it, but where that has only
    // an empty cell in the place of one that had gone, with that one.
    const [first, last] = side === "right" ? [b.row, a.row] : [a.row, b.row];
    const back = withCellsOf([first.cells], [last.cells]);
    const row = back.size > 0 ? { ...last, cells: last.cells.map((c) => back.get(c) ?? c) } : last;
    const change = row === b.row ? {} : rowChange(b.row, row);
    return change && Object.keys(change).length === 0 ? [] : [{ type: "setTableRow", tableId: a.tableId, rowIndex: b.rowIndex, row, ...(change ? { change } : {}) }];
  }
  if (a.type === "setTableRow" || a.type === "insertTableRow") {
    if (tableOf(b) !== null && tableOf(b) !== a.tableId) return null;
    let by: Op[] = [b];
    if (a.type === "insertTableRow" && "rowIndex" in b) return null;
    // Nothing is left of the row as it was here. It can be a row with other columns by now.
    if (a.type === "setTableRow" && b.type === "removeTableColumn" && gridColumnCount({ rows: [a.row] } as TableBlock) === 1) return [];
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

/** What takes back an old change of the rows or columns (`inverse` is from when it was made): the
 *  row or column goes from the table as it is now, or comes back to it, and all else stays. Null
 *  if that is so already. `place` is for a line whose neighbours are gone, too. */
export function lineTakenBack(table: TableBlock, op: OpOf<"insertTableColumn" | "removeTableColumn"> | Structure, inverse: Structure, place?: number): Op | null {
  const made = op.type === "setTableStructure" ? lineOp(sound(op) as Structure) : op;
  if (!made) return null;
  const [axis, was] = [axisOf(made), indexOf(made)];
  const lines = linesOf(table.rows, axis);
  const has = (line: Readonly<Line> | undefined, ids: ReadonlySet<string>): boolean => !!line?.some((c) => c && ids.has(c.id));
  const whole = ({ rows, colFractions }: Rows, change: TableChange): Op => ({
    type: "setTableStructure", tableId: table.id, rows,
    ...(colFractions && (inverse.colFractions || !isEven(colFractions)) ? { colFractions } : {}), change,
  });
  const idsOf = (rows: readonly TableRow[]): Set<string> => new Set(rows.flatMap((r) => r.cells.map((c) => c.id)));
  if (made.type === "insertTableColumn" || made.type === "insertTableRow") {
    const before = idsOf(inverse.rows);
    const cells = made.type === "insertTableColumn" ? made.cells : (op as Structure).rows[was]?.cells ?? [];
    const ids = new Set(cells.map((c) => c.id).filter((id) => !before.has(id)));
    const name = cells[0]?.id;
    // A row that came back since can have one of its cells in another column.
    const own = lines.map((l) => new Set(l.filter((c) => c && (ids.has(c.id) || c.id.startsWith(`${name}+`)))).size);
    const index = own.indexOf(Math.max(...own));
    if (!own[index] || lines.length === 1) return null;
    const rows = withoutLine(table.rows, axis, index);
    if (axis === "row") return whole({ ...table, rows }, { row: { index, back: false } });
    const { colFractions } = editedRows(table.id, table, [{ type: "removeTableColumn", tableId: table.id, colIndex: index }]);
    return whole({ rows, ...(colFractions ? { colFractions } : {}) }, { column: { index, id: lines[index]!.find((c) => c && ids.has(c.id))?.id ?? "", back: false } });
  }
  const now = idsOf(table.rows);
  const old = linesOf(inverse.rows, axis);
  const alone = new Set((old[was] ?? []).filter((c): c is TableCell => !!c && !old[was - 1]?.includes(c) && !old[was + 1]?.includes(c)));
  if (!old[was]) return null;
  // One of its cells can be there without it: a merged one that came back with another line.
  const names = new Set([...alone].map((c) => c.id));
  const at = lines.flatMap((l, i) => (has(l, names) ? [i] : []));
  if (at.length > 0 && ([...names].every((id) => now.has(id)) || at.every((i) => lines[i]!.every((c) => !c || names.has(c.id))))) return null;
  if (alone.size === 0 && old.length === lines.length) return null; // only merged cells went through it
  // Next to what it was next to.
  const beside = (from: number, step: 1 | -1): number => {
    for (let k = from; old[k]; k += step) {
      const ids = new Set(old[k]!.flatMap((c) => (c && !old[was]!.includes(c) ? [c.id] : [])));
      const at = lines.flatMap((l, i) => (has(l, ids) ? [i] : []));
      if (at.length > 0) return step < 0 ? at.at(-1)! + 1 : at[0]!;
    }
    return -1;
  };
  const [after, before] = [beside(was - 1, -1), beside(was + 1, 1)];
  let index = at.length > 0 ? at.at(-1)! + 1 : after >= 0 ? after : before >= 0 ? before : Math.min(place ?? was, lines.length);
  // Its cells, for the rows or columns that there are the other way by now.
  const across: Axis = axis === "row" ? "column" : "row";
  const [then, today] = [linesOf(inverse.rows, across), linesOf(table.rows, across)];
  const taken = new Set<number>();
  const from = today.map((l): number => {
    const ids = new Set(l.map((c) => c?.id));
    const shared = then.map((t, i) => (taken.has(i) ? 0 : t.filter((c) => c && ids.has(c.id)).length));
    const best = shared.indexOf(Math.max(0, ...shared));
    if (!shared[best]) return -1;
    taken.add(best);
    return best;
  });
  // Others may only be unknown because the lines beside this one are gone, but for a merged
  // cell: then they are in the same order. Better in another place than lost.
  const left = then.flatMap((_, i) => (taken.has(i) ? [] : [i]));
  const known = idsOf(inverse.rows);
  const unsure = left.length >= taken.size || !table.rows.some((r) => r.cells.some((c) => known.has(c.id) && !isMerged(c)));
  if (unsure && left.length === from.filter((i) => i < 0).length) from.forEach((i, n) => i < 0 && (from[n] = left.shift()!));
  const line = from.map((i): Line[number] => then[i]?.[was]);
  // Not within a merged cell that has the place of one of its own.
  while (line.some((c, i) => c && !now.has(c.id) && lines[index]?.[i] && lines[index]![i] === lines[index - 1]?.[i])) index++;
  const id = [...alone][0]?.id ?? line.find((c) => c)?.id ?? "";
  const rows = withLine(table.rows, axis, index, besidesLine(line, table.rows), id || `${was}`, axis === "row" ? inverse.rows[was]?.props : undefined);
  if (axis === "row") return whole({ ...table, rows }, { row: { index, back: true } });
  const width = effectiveFractions({ ...table, rows: inverse.rows, colFractions: inverse.colFractions ?? [] })[was] ?? 0;
  const colFractions = spliced(effectiveFractions(table).map((f) => f * (1 - width)), index, 0, width);
  return whole({ rows, colFractions }, { column: { index, id, back: true } });
}
