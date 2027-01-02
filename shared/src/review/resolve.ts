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

import { applyOp, applyStylePatchToRuns, containerOf, neighbours, tableById, type Op } from "../model/ops";
import { isFileAuthor } from "../change";
import { completeOp, wireOps } from "../shareOps";
import type { Block, Document, Paragraph, TableBlock, TableRow } from "../model/document";
import { renumberedNotes } from "../model/notes";
import { linesOf } from "../model/tableLines";
import { blockById, blockExists, blockIndexOf, collectBlockIds, containerListOf, locateParagraph, textOfRuns } from "../model/text";
import { sameContent } from "../transform";
import { lineOpFor, lineTakenBack } from "../transformTables";
import { addInnerOps, innerOps, innerPlace } from "./inner";
import { rangesOf, type ReviewAnchor, type ReviewLayer, type StructuralChange, type Suggestion } from "./model";
import { applyReviewOp, type ReviewOp } from "./ops";
import { endOf, isPageLayout, isParagraphLook, pageLayoutRejectOps, pageLayoutStays, withoutRejected } from "./pageLayout";
import { rebaseReview, withRanges } from "./rebase";

export interface Resolution {
  ops: Op[];
  reviewOps: ReviewOp[];
}

/** A range by paragraphs: it can be in several, once somebody divided the one it was in. */
export function stretches(doc: Document, { start, end }: ReviewAnchor): { p: Paragraph; from: number; to: number }[] {
  const around = blocksAround(doc, start.blockId);
  const [i, j] = [start.blockId, end.blockId].map((id) => around.findIndex((b) => b.id === id)) as [number, number];
  if (i < 0 || j < 0) return [];
  return around.slice(i, j + 1).flatMap((p, k) => (p.kind === "paragraph" ? [{ p, from: k === 0 ? start.offset : 0, to: i + k === j ? end.offset : textOfRuns(p.runs).length }] : [])).filter((x) => x.to > x.from);
}

/** Suggestions stored by an earlier version have one range over all paragraphs that theirs was
 *  divided into. What is put or moved in between later is none of theirs. */
export function byParagraph(doc: Document, layer: ReviewLayer): ReviewLayer {
  const suggestions = layer.suggestions.map((s) => {
    if (s.kind === "structural" || rangesOf(s).every((r) => r.start.blockId === r.end.blockId)) return s;
    const ranges = rangesOf(s).flatMap((r) => stretches(doc, r)).map(({ p, from, to }) => ({ start: { blockId: p.id, offset: from }, end: { blockId: p.id, offset: to } }));
    return ranges.length > 0 ? withRanges(s, ranges) : s;
  });
  return suggestions.every((s, i) => s === layer.suggestions[i]) ? layer : { ...layer, suggestions };
}

/** A real deletion of a suggestion's text, from the last to the first. The paragraphs stay. */
const deleteAnchorOp = (doc: Document, s: Suggestion): Op[] =>
  rangesOf(s).flatMap((r) => stretches(doc, r)).reverse().map(({ p, from, to }) => ({ type: "deleteRange", blockId: p.id, start: from, end: to }));

const anchoredText = (doc: Document, s: Suggestion): string => rangesOf(s).flatMap((r) => stretches(doc, r)).map(({ p, from, to }) => textOfRuns(p.runs).slice(from, to)).join("");

/** Whether `now` is `before`, or what is left of it. */
function isLeftOf(now: string, before: string): boolean {
  let i = 0;
  for (let k = 0; i < now.length && k < before.length; k++) if (now[i] === before[k]) i++;
  return i === now.length;
}

/** Re-apply a format suggestion's inverse patch over its anchor (reject). */
function formatRejectOp(doc: Document, s: Suggestion): Op[] {
  if (!s.inverse) return [];
  const inverse = { ...s.inverse, ...Object.fromEntries((s.inverseUnset ?? []).map((k) => [k, undefined])) };
  // One after the other: two can be in the same paragraph.
  const now = new Map<string, Paragraph>();
  for (const { p, from, to } of rangesOf(s).flatMap((r) => stretches(doc, r))) {
    const at = now.get(p.id) ?? p;
    now.set(p.id, { ...at, runs: applyStylePatchToRuns(at.runs, from, to, inverse) });
  }
  return [...now.values()].map((p) => ({ type: "setRuns", blockId: p.id, runs: p.runs }));
}

/** Whether a paragraph is there, also in a table within a table. */
const isThere = (doc: Document, blockId: string): boolean => locateParagraph(doc, blockId) !== null || innerPlace(doc, blockId) !== undefined;

/** The paragraphs next to one another that a paragraph is among: a container's, a cell's, a
 *  note's or a text box's. */
function blocksAround(doc: Document, blockId: string): readonly Block[] {
  const loc = locateParagraph(doc, blockId);
  if (!loc) return innerPlace(doc, blockId)?.around ?? [];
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

/** The cells above and below a row that is to be deleted. */
export function besideRow(doc: Document, op: Op): Pick<StructuralChange, "beside"> {
  const table = op.type === "removeTableRow" ? tableById(doc, op.tableId) : undefined;
  if (op.type !== "removeTableRow" || !table) return {};
  const lines = linesOf(table.rows, "row");
  const [above, below] = [lines[op.rowIndex - 1], lines[op.rowIndex + 1]].map((l) => l?.map((c) => c?.id ?? ""));
  return { beside: { ...(above ? { above } : {}), ...(below ? { below } : {}) } };
}

function rowBack(table: TableBlock, inverse: Extract<Op, { type: "insertTableRow" }>, beside: StructuralChange["beside"]): Op[] {
  if (!beside) return [lineOpFor(table, { ...inverse, rowIndex: Math.min(inverse.rowIndex, table.rows.length) })];
  const { above, below } = beside;
  const like = (ids: string[] | undefined): TableRow[] => (ids ? [{ cells: ids.map((id) => ({ id, blocks: [] })) }] : []);
  const then = { type: "setTableStructure" as const, tableId: table.id, rows: [...like(above), inverse.row, ...like(below)] };
  const back = lineTakenBack(table, { ...then, change: { row: { index: above ? 1 : 0, back: false } } }, then, inverse.rowIndex);
  if (back?.type !== "setTableStructure" || !back.change?.row) return [];
  const rowIndex = back.change.row.index;
  const op = lineOpFor(table, { type: "insertTableRow", tableId: table.id, rowIndex, row: back.rows[rowIndex]! });
  return [op.type === "insertTableRow" ? op : back];
}

/** What rejecting a move needs to know. `blocks` has the moved ones as they are now, from taking
 *  them out to putting them back. Those of `elsewhere` were moved by others, and don't tell a place. */
interface OnTheWay { blocks: Map<string, Block>; elsewhere: ReadonlySet<string> }

/** Where a moved block was: between the same two as then, however many came or went before them. */
function placeBefore(blocks: readonly Block[], { index, after, before }: Extract<Op, { type: "insertBlock" }>, elsewhere: ReadonlySet<string>): number {
  const at = (id: string | null | undefined): number => (typeof id === "string" && !elsewhere.has(id) ? blocks.findIndex((b) => b.id === id) : -1);
  const [a, b] = [at(after), at(before)];
  if (b > a) return b; // when the one before was divided, both halves stay before it
  if (before === null) return blocks.length;
  return a >= 0 ? a + 1 : after === null ? 0 : Math.min(index, blocks.length);
}

/** What undoes a change of the structure in this document. The stored inverse says it for the
 *  document as it was right after the change; since then something else may stand at that
 *  place. So what came is looked up by what it is, and if it is gone there is nothing to do.
 *  `was` is the document before the last step, if that belonged together with this.
 *  `onTheWay` is there if it is part of a move. */
export function structuralRejectOps(doc: Document, s: Suggestion, was = doc, onTheWay?: OnTheWay): Op[] {
  if (!s.structural) return [];
  const { op, inverse, seam } = s.structural;
  let ops: Op[] = pageLayoutRejectOps(doc, s) ?? [inverse];
  if (op.type === "mergeParagraphs" && inverse.type === "splitParagraph") {
    // Divide it where it was joined, even if the text before that has changed.
    // It may have been joined with one before it, too, or divided before that place or right there.
    const moved = blockIndexOf(doc, s.anchor.start.blockId) > blockIndexOf(doc, inverse.at.blockId);
    const split = seam && (moved || s.anchor.start.blockId === inverse.at.blockId) ? { ...inverse, at: s.anchor.start } : inverse;
    // The section that ended with the second one looks as it does by now: joining them gave
    // its end to the first.
    const [old, now] = [split.newStyle?.sectionBreak, blockById(was, split.at.blockId)?.style.sectionBreak];
    ops = [old && now ? { ...split, newStyle: { ...split.newStyle!, sectionBreak: { ...old, props: now.props } } } : split];
  } else if (op.type === "splitParagraph") {
    // Join what the break has made with whatever is before it now.
    const around = blocksAround(doc, op.newBlockId);
    const at = around.findIndex((b) => b.id === op.newBlockId);
    const [before, came] = [around[at - 1], around[at]];
    ops = before?.kind === "paragraph" ? [completeOp(doc, { type: "mergeParagraphs", firstBlockId: before.id })] : [];
    // A section that ends with the second half ends with both. Where its break is gone by now,
    // it isn't to come back with the first half.
    if (before?.kind === "paragraph" && came?.kind === "paragraph") {
      const [had, ends] = [before.style.sectionBreak, came.style.sectionBreak];
      if (ends ? had !== ends : had && !blockById(was, before.id)?.style.sectionBreak) ops.push(...wireOps([{ type: "setParaStyle", blockId: before.id, patch: { sectionBreak: ends } }]));
    }
  } else if (onTheWay && op.type === "insertBlock") {
    const index = doc.blocks.findIndex((b) => b.id === op.block.id);
    if (index >= 0) onTheWay.blocks.set(op.block.id, doc.blocks[index]!);
    ops = index >= 0 ? [{ type: "removeBlock", blockId: op.block.id, moved: true, index }] : [];
  } else if (onTheWay && op.type === "removeBlock" && inverse.type === "insertBlock") {
    const block = onTheWay.blocks.get(op.blockId);
    // Part of a list of sources left it by being moved, and is in it again at its old place.
    const { fieldId } = inverse.block;
    const back = block && fieldId !== undefined && block.fieldId === undefined && doc.fields?.[fieldId] ? { ...block, fieldId } : block;
    const index = (inverse.where ?? "body") === "body" ? placeBefore(doc.blocks, inverse, onTheWay.elsewhere) : inverse.index;
    ops = back ? [{ ...inverse, index, ...neighbours(doc.blocks, index), block: back, moved: true }] : [];
  } else if (op.type === "removeBlock" && inverse.type === "insertBlock" && s.structural.was) {
    const by = endOf(doc, s.structural);
    const next = containerOf(doc, blockExists(doc, by) ? by : s.anchor.start.blockId);
    if (next && next.where === (inverse.where ?? "body")) ops = [{ ...inverse, index: next.index + (s.structural.was === "after" ? 1 : 0) }];
  } else if (op.type === "insertTableRow" && inverse.type === "removeTableRow") {
    const ids = new Set(op.row.cells.flatMap((c) => paragraphIds(c.blocks)));
    const table = tableById(doc, op.tableId);
    const rowIndex = table?.rows.findIndex((r) => r.cells.some((c) => paragraphIds(c.blocks).some((id) => ids.has(id)))) ?? -1;
    ops = table && rowIndex >= 0 ? [lineOpFor(table, { ...inverse, rowIndex })] : [];
  } else if (op.type === "removeTableRow" && inverse.type === "insertTableRow") {
    const table = tableById(doc, op.tableId);
    ops = table ? rowBack(table, inverse, s.structural.beside) : [];
  } else if ((op.type === "insertTableColumn" || op.type === "removeTableColumn" || op.type === "setTableStructure") && inverse.type === "setTableStructure") {
    // The inverse has the whole table with the text from back then.
    const table = tableById(doc, op.tableId);
    const back = table && lineTakenBack(table, op, inverse);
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

/** The records that only move a block: one takes it out, another of the same step puts it in.
 *  An older editor doesn't say so (`moved`), but then the block is the same in both. */
function movesIn(suggestions: readonly Suggestion[]): Set<Suggestion> {
  const moves = new Set<Suggestion>();
  const left = new Map(suggestions.flatMap((s) => (s.structural?.op.type === "removeBlock" ? [[`${s.groupId} ${s.structural.op.blockId}`, s] as const] : [])));
  for (const came of suggestions) {
    const op = came.structural?.op;
    if (op?.type !== "insertBlock" || came.groupId === undefined) continue;
    const went = left.get(`${came.groupId} ${op.block.id}`);
    const inverse = went?.structural?.inverse;
    if (went && inverse?.type === "insertBlock" && (op.moved || sameContent(op.block, inverse.block))) moves.add(came).add(went);
  }
  return moves;
}

/** Whether it takes paragraphs, rows or columns away, or the break between two paragraphs. */
function isRemoval({ structural }: Suggestion): boolean {
  const op = structural?.op;
  if (op?.type === "setTableStructure") return (op.change?.row ?? op.change?.column)?.back === false;
  return ["mergeParagraphs", "removeBlock", "removeTableRow", "removeTableColumn"].includes(op?.type ?? "");
}

/** The step that a suggestion was made in. Those of one step used to have only the time in common,
 *  which says nothing for what comes from Word: there it is the same for a whole minute. */
const stepOf = (s: Suggestion): string => s.groupId ?? (isFileAuthor(s.author) ? s.id : `${s.author.id} ${s.createdAt}`);

/** What is accepted or rejected together has the same name. A change of sections or page setup, or
 *  a move, is only whole with everything that was done to the structure in the same step, and a
 *  deletion with all that it took: put back one by one, paragraphs can come in another order.
 *  What one step did to the look of a paragraph and its text, as making it a heading does, is
 *  one change; so is the look that an empty paragraph takes over from the one joined to it. */
export function wholes(review: ReviewLayer): (s: Suggestion) => string {
  const steps = (of: readonly Suggestion[]): Set<string> => new Set(of.map(stepOf));
  const pages = steps([...review.suggestions.filter(isPageLayout), ...movesIn(review.suggestions)]);
  const deletions = steps(review.suggestions.filter(isRemoval));
  const lookOf = (s: Suggestion): string | undefined => (s.kind === "format" ? s.anchor.start.blockId : isParagraphLook(s) ? s.structural!.blockId : undefined);
  const joined = new Set(review.suggestions.flatMap((s) => (s.structural?.op.type === "mergeParagraphs" ? [`${stepOf(s)} ${s.structural.op.firstBlockId}`] : [])));
  const withPages = new Set(review.suggestions.filter((s) => pages.has(stepOf(s)) && isParagraphLook(s)).map((s) => `${stepOf(s)} ${lookOf(s)}`));
  return (s) => {
    const [step, look] = [stepOf(s), lookOf(s)];
    if (pages.has(step) && (s.kind === "structural" || withPages.has(`${step} ${look}`))) return step;
    if (deletions.has(step) && (s.kind === "delete" || isRemoval(s) || (isParagraphLook(s) && joined.has(`${step} ${look}`)))) return step;
    return look === undefined || s.groupId === undefined ? s.id : `${step} ${look}`;
  };
}

/** What is accepted or rejected together with a suggestion. */
export function settledWith(review: ReviewLayer, s: Suggestion): Suggestion[] {
  const group = review.suggestions.filter((x) => stepOf(x) === stepOf(s));
  const whole = wholes({ ...review, suggestions: group });
  return group.filter((x) => whole(x) === whole(s));
}

/** The suggestions to show somebody: one for what is settled together, and none about a block
 *  or text that is gone, as when somebody deleted what another had inserted. */
export function shownSuggestions(doc: Document, review: ReviewLayer): Suggestion[] {
  const whole = wholes(review);
  const seen = new Set<string>();
  return review.suggestions.filter((s) => {
    if (s.structural) {
      const { op, blockId } = s.structural;
      const stays = pageLayoutStays(doc, s) ?? (op.type === "removeBlock" || (op.type === "mergeParagraphs" && s.anchor.start.offset > 0) || blockExists(doc, blockId));
      if (!stays) return false;
    } else if (!rangesOf(s).some((r) => isThere(doc, r.start.blockId))) return false;
    const name = whole(s);
    return !seen.has(name) && !!seen.add(name);
  });
}

export function acceptSuggestion(doc: Document, review: ReviewLayer, id: string): Resolution | null {
  const s = review.suggestions.find((x) => x.id === id);
  if (!s) return null;
  const { ops, reviewOps } = settle(doc, review, settledWith(review, s), acceptOne);
  return { ops, reviewOps };
}

export function rejectSuggestion(doc: Document, review: ReviewLayer, id: string): Resolution | null {
  const s = review.suggestions.find((x) => x.id === id);
  if (!s) return null;
  const gone = settledWith(review, s);
  const { ops, reviewOps, left, doc: after } = settle(doc, review, gone, rejectOne);
  // Rejecting a later one doesn't bring this one back.
  for (const later of review.suggestions) {
    const now = left.suggestions.find((x) => x.id === later.id);
    if (!now) continue;
    const next = gone.reduce((l, g) => (madeAt(l) > madeAt(g) ? withoutRejected(after, l, g) : l), now);
    if (next !== now) reviewOps.push({ type: "addSuggestion", s: next });
  }
  return { ops, reviewOps };
}

/** The record goes once its text is changed. Text that is gone with its paragraph can come back,
 *  so that part stays suggested. */
function dropWithText(doc: Document, s: Suggestion): ReviewOp[] {
  const ranges = rangesOf(s);
  const gone = ranges.filter((r) => !isThere(doc, r.start.blockId));
  if (gone.length === 0) return [drop(s.id)];
  return gone.length < ranges.length ? [{ type: "addSuggestion", s: withRanges(s, gone) }] : [];
}

type SettleOne = (doc: Document, review: ReviewLayer, id: string, was: Document, onTheWay?: OnTheWay) => Resolution | null;

function acceptOne(doc: Document, review: ReviewLayer, id: string): Resolution | null {
  const s = review.suggestions.find((x) => x.id === id);
  if (!s) return null;
  // structural + format + insert are already applied to the live doc → accept is
  // a pure record drop. Only a tracked DELETE still needs its destructive op.
  return s.kind === "delete" ? { ops: deleteAnchorOp(doc, s), reviewOps: dropWithText(doc, s) } : { ops: [], reviewOps: [drop(id)] };
}

function rejectOne(doc: Document, review: ReviewLayer, id: string, was: Document, onTheWay?: OnTheWay): Resolution | null {
  const s = review.suggestions.find((x) => x.id === id);
  if (!s) return null;
  if (s.kind === "insert") return { ops: deleteAnchorOp(doc, s), reviewOps: dropWithText(doc, s) };
  if (s.kind === "format") return { ops: formatRejectOp(doc, s), reviewOps: dropWithText(doc, s) };
  if (s.kind === "structural") return { ops: structuralRejectOps(doc, s, was, onTheWay), reviewOps: [drop(id)] };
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

/** The structural ones, the last made first. Those of one step can have the same time: then the
 *  later in the list is the later. */
export const newestFirst = (suggestions: readonly Suggestion[]): Suggestion[] =>
  suggestions.filter((s) => s.kind === "structural" && s.structural).reverse().sort((a, b) => madeAt(b) - madeAt(a));

function settle(doc: Document, review: ReviewLayer, which: readonly Suggestion[], one: SettleOne, after?: (id: string, doc: Document, left: ReviewLayer) => void, toShow = false): Resolution & { doc: Document; left: ReviewLayer } {
  // STRUCTURAL records first, newest-first: each structural op was applied on the
  // post-state of the previous (a paste = split then insert), so its inverse must
  // unwind in reverse creation order — exactly like undo. Doing them before the
  // text records keeps block indices/identities the text anchors reference valid
  // (a structural reject can re-add or remove whole blocks).
  const structural = newestFirst(which);
  // FORMATS newest first too: each knows how the text looked right before it.
  const formats = which.filter((s) => s.kind === "format").reverse().sort((a, b) => b.createdAt - a.createdAt);
  // TEXT records back-to-front in document order so earlier ranges stay valid as
  // later ones collapse.
  const text = which.filter((s) => s.kind === "insert" || s.kind === "delete").sort((a, b) => orderKey(doc, b) - orderKey(doc, a));

  // Resolve against a RUNNING doc + review: each resolution's core ops are applied
  // to the running doc and the remaining record anchors are rebased through them
  // (mirroring the commit pipeline). This is what makes a structural reject — which
  // re-merges/re-inserts whole blocks — compose with the text rejects whose anchors
  // live on those blocks (e.g. rejecting a multi-block paste). One Transaction is
  // still emitted: the ops accumulate in resolution order.
  let runDoc = doc;
  let runReview = review;
  let last: { doc: Document; groupId?: string | undefined } = { doc };
  const moves = movesIn(which);
  const others = movesIn(review.suggestions.filter((s) => !which.includes(s)));
  const onTheWay: OnTheWay = { blocks: new Map(), elsewhere: new Set([...others].flatMap((s) => (s.structural!.op.type === "insertBlock" ? [s.structural!.op.block.id] : []))) };
  // One that is gone comes back with the same text.
  const texts = new Map(structural.length > 0 ? [...formats, ...text].filter((s) => rangesOf(s).every((r) => isThere(doc, r.start.blockId))).map((s) => [s.id, anchoredText(doc, s)]) : []);
  const ops: Op[] = [];
  const reviewOps: ReviewOp[] = [];
  const all = which.length === review.suggestions.length; // then nothing brings anything back
  const inner = new Set<string>(); // the paragraphs changed in tables within tables
  for (const s of [...structural, ...formats, ...text]) {
    const { id, groupId } = s;
    const was = groupId !== undefined && groupId === last.groupId ? last.doc : runDoc;
    last = { doc: runDoc, groupId };
    const r = one(runDoc, runReview, id, was, moves.has(s) ? onTheWay : undefined);
    if (!r) continue;
    if (all) r.reviewOps = [drop(id)];
    // What came back can have other text at that place: then it stays.
    const about = texts.get(id);
    const now = about !== undefined && runReview.suggestions.find((x) => x.id === id);
    if (r.ops.length > 0 && now && !isLeftOf(anchoredText(runDoc, now), about)) r.ops = [];
    for (const op of r.ops) {
      const within = innerOps(runDoc, op);
      for (const o of within ?? [op]) {
        const res = applyOp(runDoc, o);
        runDoc = res.doc;
        runReview = rebaseReview(runReview, res.mapPosition); // remaining anchors travel
      }
      if (!within) ops.push(op);
      else {
        addInnerOps(ops, within);
        if ("blockId" in op) inner.add(op.blockId);
      }
    }
    for (const rop of r.reviewOps) runReview = applyReviewOp(runReview, rop).layer;
    reviewOps.push(...r.reviewOps);
    after?.(id, runDoc, runReview);
  }
  // Older editors can't tell from these ops where the others in such a paragraph are now.
  if (inner.size > 0) {
    const were = new Map(review.suggestions.map((s) => [s.id, s]));
    for (const s of runReview.suggestions) {
      const was = were.get(s.id);
      if (was && rangesOf(s).some((r) => inner.has(r.start.blockId)) && JSON.stringify(rangesOf(was)) !== JSON.stringify(rangesOf(s))) reviewOps.push({ type: "addSuggestion", s, moved: true });
    }
  }
  for (const op of toShow ? [] : renumberedNotes(doc, runDoc)) {
    const res = applyOp(runDoc, op);
    runDoc = res.doc;
    runReview = rebaseReview(runReview, res.mapPosition);
    ops.push(op);
  }
  return { ops, reviewOps, doc: runDoc, left: runReview };
}

/** What suggestions have taken out of the document: by the block that is gone, removed or joined
 *  with the one before it. */
export function deletedBlocks(doc: Document, review: ReviewLayer): Map<string, Suggestion> {
  const gone = new Map<string, Suggestion>();
  const structural = review.suggestions.filter((s) => s.structural?.op.type === "removeBlock" || s.structural?.op.type === "mergeParagraphs");
  if (structural.length === 0) return gone;
  const [moves, here] = [movesIn(review.suggestions), new Set<string>()];
  collectBlockIds(doc.blocks, here);
  for (const s of structural) {
    const { op, inverse } = s.structural!;
    const id = op.type === "removeBlock" ? (op.moved || moves.has(s) ? undefined : op.blockId) : inverse.type === "splitParagraph" ? inverse.newBlockId : undefined;
    if (id !== undefined && !here.has(id)) gone.set(id, s);
  }
  return gone;
}

/** The table that a suggestion has taken a row out of. */
export function rowTakenFrom({ structural }: Suggestion): string | undefined {
  const op = structural?.op;
  return op?.type === "removeTableRow" || (op?.type === "setTableStructure" && op.change?.row?.back === false) ? op.tableId : undefined;
}

/** The document with that in it again, each where rejecting it would put it back. For showing it:
 *  notes keep the number they had. */
export const withDeleted = (doc: Document, review: ReviewLayer, deletions: readonly Suggestion[]): Document =>
  settle(doc, { ...review, suggestions: [...deletions], threads: [] }, deletions, rejectOne, undefined, true).doc;

export const acceptAllSuggestions = (doc: Document, review: ReviewLayer): Resolution => {
  const { ops, reviewOps } = settle(doc, review, review.suggestions, acceptOne);
  return { ops, reviewOps };
};
export const rejectAllSuggestions = (doc: Document, review: ReviewLayer): Resolution => {
  const { ops, reviewOps } = settle(doc, review, review.suggestions, rejectOne);
  return { ops, reviewOps };
};

/** The document as it is right after each change of the structure is taken back, when all are
 *  rejected, with what is suggested then. For who has to say where something was. */
export function statesBefore(doc: Document, review: ReviewLayer): Map<string, { doc: Document; review: ReviewLayer }> {
  const states = new Map<string, { doc: Document; review: ReviewLayer }>();
  settle(doc, review, review.suggestions.filter((s) => s.kind === "structural"), rejectOne, (id, then, left) => states.set(id, { doc: then, review: left }));
  return states;
}
