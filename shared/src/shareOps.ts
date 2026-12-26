// Getting local ops ready to share, and fitting a shared document back into an
// editor that has caches keyed by the one it is showing.

import type { CharStyle, Document } from "./model/document";
import { applyOp, normalizeRuns, sliceRuns, type Op } from "./model/ops";
import { blockById, textOfRuns } from "./model/text";

/** Fill in what an op leaves to its context, so it can be transformed later without
 *  the document. `doc` is the document the op is about to be applied to. */
export function completeOp(doc: Document, op: Op): Op {
  if (op.type === "setRuns" && !op.range) return onlyRestyled(doc, op);
  if (op.type !== "mergeParagraphs" || op.second) return op;
  try {
    const merge = applyOp(doc, op);
    // Its inverse, a split, knows the paragraph; and undoing that names it in full.
    return merge.inverse.type === "splitParagraph" ? applyOp(merge.doc, merge.inverse).inverse : op;
  } catch {
    return op;
  }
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
