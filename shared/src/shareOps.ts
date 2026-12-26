// Getting local ops ready to share, and fitting a shared document back into an
// editor that has caches keyed by the one it is showing.

import type { Document } from "./model/document";
import { applyOp, tableById, type Op, type TableChange } from "./model/ops";
import { rowChange, tableChange } from "./model/tableChange";

/** Fill in what an op leaves to its context, so it can be transformed later without
 *  the document. `doc` is the document the op is about to be applied to. */
export function completeOp(doc: Document, op: Op): Op {
  if (op.type === "setTableRow" || op.type === "setTableStructure") return withChange(doc, op);
  const isBreak = op.type === "setParaStyle" && op.patch.sectionBreak && !op.breakChanges;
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
  if (op.change?.column) return op; // undoing says that; it doesn't show
  const rows = tableById(doc, op.tableId)?.rows ?? [];
  const row = op.type === "setTableRow" ? rows[op.rowIndex] : undefined;
  const change: TableChange | undefined = op.type === "setTableStructure" ? tableChange(rows, op.rows) : row && rowChange(row, op.row);
  const { change: _, ...rest } = op;
  return { ...rest, ...(change ? { change } : {}) } as T;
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
