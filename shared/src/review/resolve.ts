// Accept / reject — turn a reviewer action into a normal core edit + a review-op.
// Pure + isomorphic (reused by the editor runtime AND the backend export bake).
// See REVIEW.md §1 table and §5.5.
//
//   insert  accept→keep (drop record)         reject→deleteRange + drop
//   delete  accept→deleteRange + drop          reject→keep (drop record)
//   format  accept→keep (drop record)          reject→re-apply inverse + drop
//
// acceptAll/rejectAll fold back-to-front in document order so earlier anchors
// stay valid as later ranges collapse — one Transaction, one undo step.

import { applyOp, applyStylePatchToRuns, containerOf, tableById, type Op } from "../model/ops";
import { completeOp } from "../shareOps";
import type { Block, Document } from "../model/document";
import { blockById, blockIndexOf, containerListOf, locateParagraph } from "../model/text";
import { columnTakenBack } from "../transformTables";
import type { ReviewLayer, Suggestion } from "./model";
import { applyReviewOp, type ReviewOp } from "./ops";
import { rebaseReview } from "./rebase";

export interface Resolution {
  ops: Op[];
  reviewOps: ReviewOp[];
}

/** A real deletion of a suggestion's anchored text. Single-block anchors only
 *  (cross-block deletion suggestions are V2 — they resolve to no destructive op,
 *  just the record drop, leaving the text). */
function deleteAnchorOp(s: Suggestion): Op[] {
  const { start, end } = s.anchor;
  if (start.blockId !== end.blockId || start.offset >= end.offset) return [];
  return [{ type: "deleteRange", blockId: start.blockId, start: start.offset, end: end.offset }];
}

/** Re-apply a format suggestion's inverse patch over its anchor (reject). */
function formatRejectOp(doc: Document, s: Suggestion): Op[] {
  const { start, end } = s.anchor;
  if (!s.inverse || start.blockId !== end.blockId || start.offset >= end.offset) return [];
  const block = blockById(doc, start.blockId);
  if (!block) return [];
  const inverse = { ...s.inverse, ...Object.fromEntries((s.inverseUnset ?? []).map((k) => [k, undefined])) };
  return [{ type: "setRuns", blockId: block.id, runs: applyStylePatchToRuns(block.runs, start.offset, end.offset, inverse) }];
}

/** The paragraphs next to one another that a paragraph is among: a container's, a cell's, a
 *  note's or a text box's. */
function blocksAround(doc: Document, blockId: string): readonly Block[] {
  const loc = locateParagraph(doc, blockId);
  if (!loc) return [];
  switch (loc.kind) {
    case "top": return doc.blocks;
    case "band": return containerListOf(doc, loc.band);
    case "footnote": return doc.footnotes?.[loc.noteId] ?? [];
    case "endnote": return doc.endnotes?.[loc.noteId] ?? [];
    case "cell": {
      const table = containerListOf(doc, loc.where)[loc.bi];
      return table?.kind === "table" ? (table.rows[loc.ri]?.cells[loc.ci]?.blocks ?? []) : [];
    }
    case "shape": {
      const shape = containerListOf(doc, loc.where)[loc.bi];
      return shape?.kind === "shape" ? (shape.text?.blocks ?? []) : [];
    }
  }
}

const paragraphIds = (blocks: readonly Block[]): string[] =>
  blocks.flatMap((b) => (b.kind === "paragraph" ? [b.id] : b.kind === "table" ? b.rows.flatMap((r) => r.cells.flatMap((c) => paragraphIds(c.blocks))) : []));

/** What undoes a change of the structure in this document. The stored inverse says it for the
 *  document as it was right after the change; since then something else may stand at that
 *  place. So what came is looked up by what it is, and if it is gone there is nothing to do. */
export function structuralRejectOps(doc: Document, s: Suggestion): Op[] {
  if (!s.structural) return [];
  const { op, inverse, seam } = s.structural;
  let ops: Op[] = [inverse];
  if (op.type === "mergeParagraphs" && inverse.type === "splitParagraph") {
    // Divide it where it was joined, even if the text before that has changed.
    if (seam && s.anchor.start.blockId === inverse.at.blockId) ops = [{ ...inverse, at: s.anchor.start }];
  } else if (op.type === "splitParagraph") {
    // Join what the break has made with whatever is before it now.
    const around = blocksAround(doc, op.newBlockId);
    const before = around[around.findIndex((b) => b.id === op.newBlockId) - 1];
    ops = before?.kind === "paragraph" ? [completeOp(doc, { type: "mergeParagraphs", firstBlockId: before.id })] : [];
  } else if (op.type === "insertTableRow" && inverse.type === "removeTableRow") {
    const ids = new Set(op.row.cells.flatMap((c) => paragraphIds(c.blocks)));
    const table = tableById(doc, op.tableId);
    const rowIndex = table?.rows.findIndex((r) => r.cells.some((c) => paragraphIds(c.blocks).some((id) => ids.has(id)))) ?? -1;
    ops = rowIndex >= 0 ? [{ ...inverse, rowIndex }] : [];
  } else if (op.type === "removeTableRow" && inverse.type === "insertTableRow") {
    const rows = tableById(doc, op.tableId)?.rows.length ?? 0;
    ops = [{ ...inverse, rowIndex: Math.min(inverse.rowIndex, rows) }];
  } else if ((op.type === "insertTableColumn" || op.type === "removeTableColumn") && inverse.type === "setTableStructure") {
    // The inverse has the whole table with the text from back then.
    const table = tableById(doc, op.tableId);
    const back = table && columnTakenBack(table, op, inverse);
    ops = back ? [back] : [];
  }
  try {
    ops.reduce((d, o) => applyOp(d, o).doc, doc);
    return ops;
  } catch {
    return []; // what it was about is gone
  }
}

const drop = (id: string): ReviewOp => ({ type: "removeSuggestion", id });

export function acceptSuggestion(doc: Document, review: ReviewLayer, id: string): Resolution | null {
  const s = review.suggestions.find((x) => x.id === id);
  if (!s) return null;
  // structural + format + insert are already applied to the live doc → accept is
  // a pure record drop. Only a tracked DELETE still needs its destructive op.
  return s.kind === "delete" ? { ops: deleteAnchorOp(s), reviewOps: [drop(id)] } : { ops: [], reviewOps: [drop(id)] };
}

export function rejectSuggestion(doc: Document, review: ReviewLayer, id: string): Resolution | null {
  const s = review.suggestions.find((x) => x.id === id);
  if (!s) return null;
  if (s.kind === "insert") return { ops: deleteAnchorOp(s), reviewOps: [drop(id)] };
  if (s.kind === "format") return { ops: formatRejectOp(doc, s), reviewOps: [drop(id)] };
  if (s.kind === "structural") return { ops: structuralRejectOps(doc, s), reviewOps: [drop(id)] };
  return { ops: [], reviewOps: [drop(id)] }; // delete → keep text, drop record
}

/** Document-order key for back-to-front folding of TEXT records (later
 *  blocks/offsets first). Structural records are NOT ordered this way — their
 *  anchored block moved/changed shape, so a positional key is meaningless; they
 *  fold by creation order instead (see resolveAll). */
function orderKey(doc: Document, s: Suggestion): number {
  let bi = blockIndexOf(doc, s.anchor.start.blockId);
  if (bi < 0) {
    const top = containerOf(doc, s.anchor.start.blockId);
    bi = top ? top.index : 1e5;
  }
  return bi * 1e7 + s.anchor.start.offset;
}

/** When a structural change was made, to unwind them in reverse. */
export const madeAt = (s: Suggestion): number => s.structural?.order ?? s.createdAt;

function resolveAll(
  doc: Document,
  review: ReviewLayer,
  one: (doc: Document, review: ReviewLayer, id: string) => Resolution | null,
): Resolution {
  // STRUCTURAL records first, newest-first: each structural op was applied on the
  // post-state of the previous (a paste = split then insert), so its inverse must
  // unwind in reverse creation order — exactly like undo. Doing them before the
  // text records keeps block indices/identities the text anchors reference valid
  // (a structural reject can re-add or remove whole blocks).
  const structural = review.suggestions.filter((s) => s.kind === "structural").sort((a, b) => madeAt(b) - madeAt(a));
  // TEXT records back-to-front in document order so earlier ranges stay valid as
  // later ones collapse.
  const text = review.suggestions.filter((s) => s.kind !== "structural").sort((a, b) => orderKey(doc, b) - orderKey(doc, a));
  const order = [...structural, ...text].map((s) => s.id);

  // Resolve against a RUNNING doc + review: each resolution's core ops are applied
  // to the running doc and the remaining record anchors are rebased through them
  // (mirroring the commit pipeline). This is what makes a structural reject — which
  // re-merges/re-inserts whole blocks — compose with the text rejects whose anchors
  // live on those blocks (e.g. rejecting a multi-block paste). One Transaction is
  // still emitted: the ops accumulate in resolution order.
  let runDoc = doc;
  let runReview = review;
  const ops: Op[] = [];
  const reviewOps: ReviewOp[] = [];
  for (const id of order) {
    const r = one(runDoc, runReview, id);
    if (!r) continue;
    for (const op of r.ops) {
      const res = applyOp(runDoc, op);
      runDoc = res.doc;
      runReview = rebaseReview(runReview, res.mapPosition); // remaining anchors travel
      ops.push(op);
    }
    for (const rop of r.reviewOps) runReview = applyReviewOp(runReview, rop).layer;
    reviewOps.push(...r.reviewOps);
  }
  return { ops, reviewOps };
}

export const acceptAllSuggestions = (doc: Document, review: ReviewLayer): Resolution =>
  resolveAll(doc, review, acceptSuggestion);
export const rejectAllSuggestions = (doc: Document, review: ReviewLayer): Resolution =>
  resolveAll(doc, review, rejectSuggestion);
