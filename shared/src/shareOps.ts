// Getting local ops ready to share, and fitting a shared document back into an
// editor that has caches keyed by the one it is showing.

import type { CharStyle, Document, TableBlock, TableCell, TableRow } from "./model/document";
import { applyOp, containerBlocks, gridColumnCount, neighbours, normalizeRuns, sliceRuns, tableById, type Op, type TableChange } from "./model/ops";
import { missingCell, rowChange, tableChange } from "./model/tableChange";
import { blockById, blockExists, textOfRuns } from "./model/text";
import { applyOps } from "./replay";
import { soundDocument } from "./sound";
import { besides, lineOpFor } from "./transformTables";

/** Fill in what an op leaves to its context, so it can be transformed later without
 *  the document. `doc` is the document the op is about to be applied to. */
export function completeOp(doc: Document, op: Op): Op {
  if (op.type === "setRuns" && !op.range) return onlyRestyled(doc, op);
  if (op.type === "setTableRow" || op.type === "setTableStructure") return withChange(doc, op);
  const isBreak = op.type === "setParaStyle" && op.patch.sectionBreak && !op.breakChanges;
  if (op.type === "insertBlock") return placeBlock(doc, op);
  const leavesOut = isBreak || (op.type === "mergeParagraphs" && !op.second) || (op.type === "setSectionProps" && !op.changes);
  if (!leavesOut) return op;
  try {
    if (op.type === "setSectionProps") {
      const { inverse } = applyOp(doc, op);
      return inverse.type === "setSectionProps" && inverse.changes ? { ...op, changes: inverse.changes } : op;
    }
    if (isBreak) {
      const { inverse } = applyOp(doc, op);
      return inverse.type === "setParaStyle" && inverse.breakChanges ? { ...op, breakChanges: inverse.breakChanges } : op;
    }
    const merge = applyOp(doc, op);
    // Its inverse, a split, knows the paragraph; and undoing that names it in full.
    return merge.inverse.type === "splitParagraph" ? applyOp(merge.doc, merge.inverse).inverse : op;
  } catch {
    return op;
  }
}

function withChange<T extends Extract<Op, { type: "setTableRow" | "setTableStructure" }>>(doc: Document, op: T): T {
  if (op.change?.column || op.change?.row) return op; // whoever makes it says that; it doesn't show
  const rows = tableById(doc, op.tableId)?.rows ?? [];
  const row = op.type === "setTableRow" ? rows[op.rowIndex] : undefined;
  const change: TableChange | undefined = op.type === "setTableStructure" ? tableChange(rows, op.rows) : row && rowChange(row, op.row);
  const { change: _, ...rest } = op;
  // What was done to the text in them only whoever did it can tell.
  const texts = change?.blocks && op.change?.texts;
  return { ...rest, ...(change ? { change: { ...change, ...(texts ? { texts } : {}) } } : {}) } as T;
}

type InsertBlock = Extract<Op, { type: "insertBlock" }>;

/** The op with its index where its neighbours are now, or if it names none that is there,
 *  naming those at its index. */
function placeBlock(doc: Document, op: InsertBlock): InsertBlock {
  const blocks = containerBlocks(doc, op.where ?? "body");
  if (!Array.isArray(blocks)) return op;
  const at = (id: string | null | undefined): number => (typeof id === "string" ? blocks.findIndex((b) => b?.id === id) : -1);
  const [after, before] = [at(op.after), at(op.before)];
  const index = after >= 0 ? after + 1 : before >= 0 ? before : op.before === null ? blocks.length : op.after === null ? 0 : op.index;
  const { after: _, before: __, ...rest } = op;
  return { ...rest, index, ...neighbours(blocks, index) };
}

/** What an editor up to 0.13 can get wrong also when it has everybody else's edits: it moves its own
 *  past them by rules of its own. The document tells which row such an op is about. */
export const needsTable = (op: Op): boolean => op.type === "insertTableColumn" || op.type === "removeTableColumn" || (op.type === "setTableRow" && !op.change);

/** Whether `op` can put in what others put in too, or take away the last of what they did. */
export const putsBack = (op: Op): boolean => needsTable(op) || op.type === "insertBlock" || op.type === "insertTableRow" || (op.type === "splitParagraph" && op.newStyle !== undefined);

/** `ops`, moved past others and about to be applied to `doc`, with new blocks between the
 *  same neighbours as before. Transforming can't see to that: a split or merge doesn't say
 *  how far up it is. */
export function placeBlocks(doc: Document, ops: Op[]): Op[] {
  const named = (op: Op): op is InsertBlock => op.type === "insertBlock" && (op.after !== undefined || op.before !== undefined);
  if (!ops.some((op) => named(op) || putsBack(op))) return ops;
  const gone = new Set<string>();
  return ops.flatMap((op) => {
    // Somebody deleted what is being moved, or joined it with another.
    if (op.type === "removeBlock" && op.moved && !blockExists(doc, op.blockId)) gone.add(op.blockId);
    if (op.type === "insertBlock" && op.moved && gone.has(op.block.id)) return [];
    const placed = onlyOnce(doc, named(op) ? placeBlock(doc, op) : op);
    doc = applyOps(doc, placed);
    return placed;
  });
}

/** `op`, unless what it puts in is there already: two people can each undo that they deleted it,
 *  or one of them that it was joined with another. Nor the end of a table's only column, which two
 *  people bring about who each delete one: an older editor would leave rows without cells. */
export function onlyOnce(doc: Document, op: Op): Op[] {
  try {
    return unlessThere(doc, op);
  } catch {
    const sound = soundDocument(doc); // something malformed in it is in nobody's way
    return sound === doc ? [op] : onlyOnce(sound, op);
  }
}

function unlessThere(doc: Document, op: Op): Op[] {
  if (op.type === "splitParagraph") return op.newStyle && blockExists(doc, op.newBlockId) ? [] : [op];
  if (op.type === "insertBlock") {
    if (!blockExists(doc, op.block.id)) return [op];
    const there = blockById(doc, op.block.id);
    if (!there || textOfRuns(there.runs) !== "" || op.block.kind !== "paragraph" || textOfRuns(op.block.runs) === "") return [];
    return [{ type: "insertRuns", at: { blockId: there.id, offset: 0 }, runs: op.block.runs }]; // it was emptied
  }
  if (op.type !== "insertTableRow" && op.type !== "setTableRow" && op.type !== "insertTableColumn" && op.type !== "removeTableColumn") return [op];
  const table = tableById(doc, op.tableId);
  if (!table) return [op];
  if (op.type === "setTableRow") return [op.change ? op : ofItsRow(table, op)];
  if (op.type === "removeTableColumn") return gridColumnCount(table) === 1 ? [] : [op];
  const ids = new Set(table.rows.flatMap((r) => r.cells.map((c) => c.id)));
  const cells = op.type === "insertTableRow" ? op.row.cells : op.cells;
  if (cells.length > 0 && cells.every((c) => ids.has(c.id))) return [];
  const line = lineOpFor(table, besides(op, table.rows) as typeof op); // as wide as the table is by now
  // Applying it makes up for cells that it lacks, but not in an older editor.
  return [line.type === "insertTableColumn" ? { ...line, cells: table.rows.map((row, i) => line.cells[i] ?? missingCell(row, line.colIndex, line.cells)) } : line];
}

/** A row is written where its cells are by now, and takes none from another row. */
function ofItsRow(table: TableBlock, op: Extract<Op, { type: "setTableRow" }>): Op {
  const holds = (row: TableRow | undefined, id: string): boolean => !!row?.cells.some((c) => c.id === id);
  const shares = (row: TableRow | undefined): boolean => op.row.cells.some((c) => holds(row, c.id));
  const found = shares(table.rows[op.rowIndex]) ? op.rowIndex : table.rows.findIndex(shares);
  const rowIndex = found < 0 ? op.rowIndex : found;
  const now = table.rows[rowIndex];
  const cells = op.row.cells.flatMap((cell, i): TableCell[] => {
    if (holds(now, cell.id) || !table.rows.some((row) => holds(row, cell.id))) return [cell];
    const there = now?.cells[i];
    return there && !op.row.cells.some((c) => c.id === there.id) ? [there] : [];
  });
  return { ...op, rowIndex, row: { ...op.row, cells } };
}

/** A restyle with only the stretch that it changes: whoever styles another part of the
 *  paragraph at the same time, or since, keeps that. */
function onlyRestyled(doc: Document, op: Extract<Op, { type: "setRuns" }>): Op {
  const [was, now] = [blockById(doc, op.blockId)?.runs, op.runs];
  const text = was ? textOfRuns(was) : "";
  if (!was || text === "" || text !== textOfRuns(now)) return op;
  const same = (a: CharStyle, b: CharStyle): boolean => a === b || JSON.stringify(a) === JSON.stringify(b);
  // Writing a stretch joins neighbours that look the same, also if one is of a character style
  // and the other isn't. There all has to be written.
  for (const runs of [was, now]) {
    const seams = runs.filter((r, i) => r.text !== "" && !(i > 0 && same(runs[i - 1]!.style, r.style)));
    if (normalizeRuns(runs, runs[0]!.style).length < seams.length) return op;
  }
  let [start, end] = [text.length, 0];
  for (let [at, i, j, a, b] = [0, 0, 0, 0, 0]; at < text.length; ) {
    // Run i of what was there ends at a, and run j of what is written at b.
    if (a <= at) a += was[i++]!.text.length;
    else if (b <= at) b += now[j++]!.text.length;
    else {
      const to = Math.min(a, b);
      if (!same(was[i - 1]!.style, now[j - 1]!.style)) [start, end] = [Math.min(start, at), to];
      at = to;
    }
  }
  return start < end ? { ...op, runs: sliceRuns(now, start, end), range: { start, end } } : { ...op, runs: [], range: { start: 0, end: 0 } };
}

/** Ops whose meaning survives JSON: `undefined` in a style patch means "clear this
 *  field", which JSON.stringify would silently drop. */
export function wireOps(ops: readonly Op[]): Op[] {
  return ops.map((op) => {
    if (op.type !== "setParaStyle") return op;
    const cleared = (Object.keys(op.patch) as (keyof typeof op.patch)[]).filter((k) => op.patch[k] === undefined);
    if (cleared.length === 0) return op;
    const patch = { ...op.patch };
    for (const k of cleared) delete patch[k];
    return { ...op, patch, unset: [...(op.unset ?? []), ...cleared] };
  });
}

const isObject = (v: unknown): v is Record<string, unknown> => typeof v === "object" && v !== null;
const idOf = (v: unknown): unknown => (isObject(v) ? v.id : undefined);

/** `next`, reusing every part of `prev` that is the same, and with a revision higher
 *  than `prev`'s on every block that is not. Layout caches are keyed by block id +
 *  revision, and two histories can reach one revision number with different content. */
export function adoptDocument(prev: Document, next: Document): Document {
  return adopt(prev, next) as Document;
}

function adopt(prev: unknown, next: unknown): unknown {
  if (Object.is(prev, next) || !isObject(prev) || !isObject(next)) return Object.is(prev, next) ? prev : next;
  if (Array.isArray(prev) !== Array.isArray(next)) return next;
  if (Array.isArray(prev) && Array.isArray(next)) {
    const byId = new Map(prev.map((v) => [idOf(v), v] as const));
    const merged = next.map((v, i) => adopt(idOf(v) === undefined ? prev[i] : byId.get(idOf(v)), v));
    return merged.length === prev.length && merged.every((v, i) => v === prev[i]) ? prev : merged;
  }
  const merged: Record<string, unknown> = {};
  let same = true;
  for (const key of new Set([...Object.keys(prev), ...Object.keys(next)])) {
    if (key === "revision") continue;
    const value = adopt(prev[key], next[key]);
    if (key in next) merged[key] = value;
    same &&= value === prev[key];
  }
  if (same) return prev;
  if (typeof next.revision === "number") {
    merged.revision = Math.max(typeof prev.revision === "number" ? prev.revision : 0, next.revision) + 1;
  }
  return merged;
}
