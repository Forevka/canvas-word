// Suggestion-mode interceptor. A PURE transform sitting at the commit boundary:
// when the editor is in "suggest" mode, it rewrites a Transaction so destructive
// edits become non-destructive overlay records. When off it is never called
// (the runtime passes the transaction straight through).
//
//   intercept(trn, review, doc, author, now) -> { core, reviewOps }
//
// `core` is a normal Transaction the runtime commits exactly as today (undoable,
// recorded, synced). `reviewOps` mutate the review layer and are applied +
// broadcast AFTER the core ops (so their anchors are in post-core coordinates).
//
// The non-obvious lever: the runtime's rebaseReviewLayer already shifts existing
// anchors through each applied core op (the rebaseBookmarks path). So:
//  - text that is put in carries the id of the suggestion it is part of. Typing at the
//    END of (or INSIDE) the author's own pending insertion names that one, which grows
//    with it (mapSuggestion); no other suggestion takes it in.
//  - really deleting text that lies inside the author's own insertion auto-
//    shrinks that record (and GC drops it if it collapses) — we just emit the
//    core delete and add nothing.
//
// Tracked (see REVIEW.md §5.2): text insert/delete, style-only setRuns, a change of
// case, the structural ops (split/merge/block/table row+column), page setup, section,
// page and column breaks (setSectionProps and that part of setParaStyle), the look of
// paragraphs (the rest of setParaStyle), AND multi-op transactions
// — paste and cross-paragraph deletes are decomposed per-op through the same
// logic and bundled under one groupId. Only non-tracked op kinds (e.g.
// table-structure, props) and ops on missing blocks pass through; `untracked`
// says so when nothing of the transaction was tracked.

import {
  applyOp,
  applyReviewOp,
  blockById,
  mapSuggestion,
  rangesOf,
  rebaseReview,
  textOfRuns,
  type CharStyle,
  type DocPosition,
  type Document,
  type MapPosition,
  type Op,
  type Run,
  type ReviewOp,
  type ReviewLayer,
  type StructuralChange,
  type Suggestion,
  type UserInfo,
  besideRow,
  containerOf,
  freshId,
  isParagraphLook,
  layoutChanges,
  sliceRuns,
} from "@cw/shared";
import type { Transaction } from "../editor/state";
import { struckIn, unstruck, type Stretch } from "./struck";

export interface InterceptResult {
  core: Transaction;
  reviewOps: ReviewOp[];
  /** It changes something that can't be suggested, so it is simply done. */
  untracked?: boolean;
}

const pos = (blockId: string, offset: number) => ({ blockId, offset });

/** Author's insertion-suggestion intervals in one block (current coordinates). */
function authorInsertsIn(review: ReviewLayer, blockId: string, authorId: string): Array<{ start: number; end: number }> {
  return review.suggestions.filter((s) => s.kind === "insert" && s.author.id === authorId).flatMap((s) => within(s, blockId));
}

/** A suggestion's text in one block. */
const within = (s: Suggestion, blockId: string): Array<{ start: number; end: number }> =>
  rangesOf(s).filter((r) => r.start.blockId === blockId && r.end.blockId === blockId).map((r) => ({ start: r.start.offset, end: r.end.offset }));

/** Is [s,e) fully covered by the union of the given intervals? */
function fullyCovered(s: number, e: number, intervals: Array<{ start: number; end: number }>): boolean {
  if (s >= e) return true;
  // Sweep: sort, merge, check a single merged interval contains [s,e).
  const sorted = intervals.slice().sort((a, b) => a.start - b.start);
  let cursor = s;
  for (const iv of sorted) {
    if (iv.start > cursor) break; // gap before cursor → not covered
    if (iv.end > cursor) cursor = iv.end;
    if (cursor >= e) return true;
  }
  return cursor >= e;
}

/** The author's own insertion that text at this offset goes on with: at its end (append, the
 *  typing case) or strictly inside. */
const ownInsertAt = (review: ReviewLayer, { blockId, offset }: DocPosition, authorId: string): Suggestion | undefined =>
  review.suggestions.find((s) => s.kind === "insert" && s.author.id === authorId && within(s, blockId).some((iv) => offset > iv.start && offset <= iv.end));

/** An op of an edit that isn't suggested. What it puts into the author's own insertion, as when
 *  correcting it, is part of that. An insertion made by an earlier version would take in
 *  whatever comes behind it, unless told otherwise. */
export function unsuggested(op: Op, review: ReviewLayer, authorId: string): Op {
  if ((op.type !== "insertText" && op.type !== "insertRuns") || op.suggestion !== undefined) return op;
  const { blockId, offset } = op.at;
  const touched = review.suggestions.filter((s) => s.kind === "insert" && within(s, blockId).some((iv) => offset > iv.start && offset <= iv.end));
  const own = touched.find((s) => s.author.id === authorId && within(s, blockId).some((iv) => offset > iv.start && offset < iv.end));
  return own || touched.some((s) => !s.exact) ? { ...op, suggestion: own?.id ?? "" } : op;
}

/** The keys whose values differ between two styles, with old (inverse) + new
 *  (patch) values. */
function styleDelta(oldS: CharStyle, newS: CharStyle): { patch: Partial<CharStyle>; inverse: Partial<CharStyle> } {
  const patch: Partial<CharStyle> = {};
  const inverse: Partial<CharStyle> = {};
  const keys = new Set<keyof CharStyle>([...(Object.keys(oldS) as (keyof CharStyle)[]), ...(Object.keys(newS) as (keyof CharStyle)[])]);
  for (const k of keys) {
    if (oldS[k] !== newS[k]) {
      // @ts-expect-error keyed copy
      patch[k] = newS[k];
      // @ts-expect-error keyed copy
      inverse[k] = oldS[k];
    }
  }
  return { patch, inverse };
}

/** What the inverse clears, in a form that can be sent. */
const unsetIn = (inverse: Partial<CharStyle>): Partial<Suggestion> => {
  const inverseUnset = (Object.keys(inverse) as (keyof CharStyle)[]).filter((k) => inverse[k] === undefined);
  return inverseUnset.length ? { inverseUnset } : {};
};

interface Restyled extends Stretch {
  patch: Partial<CharStyle>;
  inverse: Partial<CharStyle>;
}

/** What a pure style change (text identical, styles differ) did: a stretch for each text that
 *  changed in the same way, so that rejecting gives every word the look it had. None if it's a
 *  text change. */
function restyled(oldRuns: Run[], newRuns: Run[]): Restyled[] {
  if (textOfRuns(oldRuns) !== textOfRuns(newRuns)) return []; // not a pure restyle
  const out: Restyled[] = [];
  let was = "";
  let [i, j, from, endOfOld, endOfNew] = [0, 0, 0, oldRuns[0]?.text.length ?? 0, newRuns[0]?.text.length ?? 0];
  while (i < oldRuns.length && j < newRuns.length) {
    const to = Math.min(endOfOld, endOfNew);
    const delta = styleDelta(oldRuns[i]!.style, newRuns[j]!.style);
    if (to > from && Object.keys(delta.patch).length > 0) {
      const look = JSON.stringify([Object.entries(delta.patch), Object.entries(delta.inverse)]);
      const last = out.at(-1);
      if (last?.end === from && look === was) last.end = to;
      else out.push({ start: from, end: to, ...delta });
      was = look;
    }
    from = to;
    if (endOfOld === to) endOfOld += oldRuns[++i]?.text.length ?? 0;
    if (endOfNew === to) endOfNew += newRuns[++j]?.text.length ?? 0;
  }
  return out;
}

function mkSuggestion(kind: Suggestion["kind"], blockId: string, s: number, e: number, author: UserInfo, now: number, extra?: Partial<Suggestion>): Suggestion {
  return { id: freshId(), kind, anchor: { start: pos(blockId, s), end: pos(blockId, e) }, author, createdAt: now, ...(kind === "insert" || kind === "delete" ? { exact: true } : {}), ...extra };
}

/** The block a structural op hangs on for GC (its disappearance kills the
 *  record): the created / merged-into / host-table block. */
function structuralBlockId(op: Op): string | null {
  switch (op.type) {
    case "splitParagraph":
      return op.newBlockId;
    case "mergeParagraphs":
      return op.firstBlockId;
    case "insertBlock":
      return op.block.id;
    case "removeBlock":
      return op.blockId;
    case "insertTableRow":
    case "removeTableRow":
    case "insertTableColumn":
    case "removeTableColumn":
      return op.tableId;
    case "setTableStructure":
      return op.change?.row || op.change?.column ? op.tableId : null; // merging and dividing aren't suggestions
    default:
      return null;
  }
}

/** Build a structural suggestion for an already-buildable core op, harvesting
 *  the op's EXACT inverse from applyOp (run against the pre-op doc — the result
 *  doc is discarded; we only keep the inverse). The forward op stays in core so
 *  the doc stays live; reject re-applies the stored inverse. */
function mkStructural(op: Op, review: ReviewLayer, doc: Document, author: UserInfo, now: number, groupId?: string): Suggestion | null {
  let blockId = structuralBlockId(op);
  if (blockId === null) return null;
  let done: ReturnType<typeof applyOp>;
  try {
    // The author's own new text in a removed block goes for good, as when deleting it.
    let upTo = Infinity;
    const id = blockId;
    const own = op.type === "removeBlock" && !op.moved ? authorInsertsIn(review, id, author.id).sort((a, b) => b.start - a.start) : [];
    const before = own.reduce((d, { start, end }) => {
      const next = applyOp(d, { type: "deleteRange", blockId: id, start, end: Math.min(end, upTo) }).doc;
      upTo = start;
      return next;
    }, doc);
    done = applyOp(before, op);
  } catch {
    return null; // op can't apply to this doc → don't track (caller passes through)
  }
  const { inverse } = done;
  let was: StructuralChange["was"];
  if (inverse.type === "insertBlock" && !inverse.moved) {
    // It hangs on what is next to the removed block.
    blockId = done.mapPosition(pos(blockId, 0)).blockId;
    was = (containerOf(done.doc, blockId)?.index ?? 0) < inverse.index ? "after" : "before";
  }
  const structural: StructuralChange = { op, inverse, blockId, ...(was ? { was } : {}), ...besideRow(doc, op) };
  const extra: Partial<Suggestion> = { structural };
  if (groupId !== undefined) extra.groupId = groupId;
  // Degenerate point anchor on the block; paint uses a block-level change-bar. For a merge
  // it is the seam, so that rejecting it later divides the paragraph in the right place.
  const seam = op.type === "mergeParagraphs" && inverse.type === "splitParagraph" ? inverse.at.offset : 0;
  if (op.type === "mergeParagraphs") structural.seam = true;
  return mkSuggestion("structural", blockId, seam, seam, author, now, extra);
}

/** Where paragraphs were joined within a block that is now removed: the anchor loses that place,
 *  so rejecting goes by the inverse again. */
function seamsIn(op: Op, review: ReviewLayer, doc: Document): ReviewOp[] {
  const lost = op.type === "removeBlock" && !op.moved ? review.suggestions.filter((s) => s.structural?.seam && s.anchor.start.blockId === op.blockId) : [];
  return lost.map((s) => {
    const at = applyOp(doc, op).mapPosition(s.anchor.start);
    return { type: "addSuggestion", s: { ...s, anchor: { start: at, end: at }, structural: { ...s.structural!, seam: false } } };
  });
}

/** The pass-through result (no tracking). */
const passThrough = (trn: Transaction): InterceptResult => ({ core: trn, reviewOps: [] });

/** One op's contribution to the rewrite: the core ops to actually run (the op
 *  itself, or [] when it became a non-destructive overlay) and the review ops to
 *  emit. Anchors are in the CURRENT running-doc coordinates; the driver rebases
 *  them forward through later ops (mirroring commitCore's per-op rebase). */
interface OpRewrite {
  coreOps: Op[];
  reviewOps: ReviewOp[];
}

/** Route ONE op through the tracked/structural logic against the running doc +
 *  running review. Pure: returns the rewrite; the driver advances the run state.
 *  `groupId` (multi-op transactions) bundles every record from one user action. */
function interceptOne(op: Op, review: ReviewLayer, doc: Document, author: UserInfo, now: number, groupId?: string): OpRewrite {
  const grouped: Partial<Suggestion> = groupId !== undefined ? { groupId } : {};
  switch (op.type) {
    case "insertText":
    case "insertRuns": {
      const blockId = op.at.blockId;
      const offset = op.at.offset;
      if (!blockById(doc, blockId)) return { coreOps: [op], reviewOps: [] }; // dangling target → don't anchor
      const len = op.type === "insertText" ? op.text.length : textOfRuns(op.runs).length;
      if (len === 0) return { coreOps: [op], reviewOps: [] };
      const own = ownInsertAt(review, op.at, author.id);
      if (own) return { coreOps: [{ ...op, suggestion: own.id }], reviewOps: [] };
      // Fresh insertion point: anchor is the inserted span in POST-insert coords.
      const s = mkSuggestion("insert", blockId, offset, offset + len, author, now, grouped);
      return { coreOps: [{ ...op, suggestion: s.id }], reviewOps: [{ type: "addSuggestion", s }] };
    }

    case "deleteRange": {
      const { blockId, start, end } = op;
      if (start >= end || !blockById(doc, blockId)) return { coreOps: [op], reviewOps: [] };
      const covered = fullyCovered(start, end, authorInsertsIn(review, blockId, author.id));
      if (covered) {
        // Deleting only the author's own pending insertion → REAL delete; rebase
        // shrinks/drops those insertion records automatically.
        return { coreOps: [op], reviewOps: [] };
      }
      // Touches original / others' text → non-destructive: drop the core delete,
      // keep the text, mark it deleted.
      // Going on with a key is one suggestion that grows, not one for each letter.
      const near = groupId === undefined && review.suggestions.find((x) => x.kind === "delete" && !x.parts && x.author.id === author.id && x.groupId === undefined && now - x.createdAt < 60_000
        && [x.anchor.start, x.anchor.end].every((p) => p.blockId === blockId) && (x.anchor.end.offset === start || x.anchor.start.offset === end));
      const s = near ? { ...near, createdAt: now, anchor: { start: pos(blockId, Math.min(start, near.anchor.start.offset)), end: pos(blockId, Math.max(end, near.anchor.end.offset)) } }
        : mkSuggestion("delete", blockId, start, end, author, now, grouped);
      return { coreOps: [], reviewOps: [{ type: "addSuggestion", s }] };
    }

    case "setRuns": {
      const block = blockById(doc, op.blockId);
      if (!block) return { coreOps: [op], reviewOps: [] };
      const all = op.range ? [] : restyled(block.runs, op.runs); // text change (sdt, the number of a note) → untracked
      const together = all.length > 1 ? { groupId: groupId ?? freshId() } : grouped;
      return {
        coreOps: [op],
        reviewOps: all.map(({ start, end, patch, inverse }) => ({
          type: "addSuggestion", s: mkSuggestion("format", op.blockId, start, end, author, now, { patch, inverse, ...unsetIn(inverse), ...together }),
        })),
      };
    }

    case "splitParagraph":
    case "mergeParagraphs":
    case "insertBlock":
    case "removeBlock":
    case "insertTableRow":
    case "removeTableRow":
    case "insertTableColumn":
    case "removeTableColumn":
    case "setTableStructure": {
      // Structural edits stay in core (the doc stays live) and are tracked as a
      // structural suggestion carrying the op + its exact inverse. Reject
      // re-applies the inverse; accept just drops the record.
      const s = mkStructural(op, review, doc, author, now, groupId);
      if (!s) return { coreOps: [op], reviewOps: [] };
      return { coreOps: [op], reviewOps: [{ type: "addSuggestion", s }, ...seamsIn(op, review, doc)] };
    }

    case "setParaStyle":
    case "setSectionProps": {
      const changes = layoutChanges(doc, op).map(({ change, at }) => mkSuggestion("structural", at.blockId, at.offset, at.offset, author, now, { structural: change, ...grouped }))
        // A paragraph of one's own that is suggested itself has never looked otherwise.
        .filter((s) => !isParagraphLook(s) || !madeBy(review, s.structural!.blockId, author.id));
      return { coreOps: [op], reviewOps: changes.map((s) => ({ type: "addSuggestion", s: changes.length > 1 && !groupId ? { ...s, groupId: changes[0]!.id } : s })) };
    }

    default:
      return { coreOps: [op], reviewOps: [] }; // table-structure, props…: untracked
  }
}

/** Has this author suggested the paragraph itself? */
const madeBy = (review: ReviewLayer, blockId: string, authorId: string): boolean =>
  review.suggestions.some(({ author, structural }) => author.id === authorId
    && ((structural?.op.type === "splitParagraph" && structural.op.newBlockId === blockId) || (structural?.op.type === "insertBlock" && structural.op.block.id === blockId)));

/** Text in other letters is other text: the words that change are deleted, and written anew before
 *  that. Null if `op` does something else. `moved` says where a place in the paragraph is then. */
function recased(op: Op, review: ReviewLayer, doc: Document, authorId: string): { ops: Op[]; moved: (offset: number) => number } | null {
  const block = op.type === "setRuns" && !op.range ? blockById(doc, op.blockId) : undefined;
  if (op.type !== "setRuns" || !block) return null;
  const [was, now] = [textOfRuns(block.runs), textOfRuns(op.runs)];
  if (was === now || was.length !== now.length || (was.toUpperCase() !== now.toUpperCase() && was.toLowerCase() !== now.toLowerCase())) return null;
  // The number of a note, a field or a formula would be there twice.
  const kept: Stretch[] = struckIn(review, block.id);
  let at = 0;
  for (const { text, style } of block.runs) {
    if (style.footnoteRef !== undefined || style.endnoteRef !== undefined || style.fieldId !== undefined || text.includes("\ufffc")) kept.push({ start: at, end: at + text.length });
    at += text.length;
  }
  const changed: Stretch[] = [];
  for (const part of unstruck({ start: 0, end: was.length }, kept.sort((a, b) => a.start - b.start))) {
    let near: Stretch | undefined;
    for (const word of was.slice(part.start, part.end).matchAll(/\S+/g)) {
      const start = part.start + word.index;
      const end = start + word[0].length;
      if (now.slice(start, end) === word[0]) near = undefined;
      else if (near) near.end = end; // several words in a row are one change
      else changed.push((near = { start, end }));
    }
  }
  const own = authorInsertsIn(review, block.id, authorId);
  return {
    // From the last on, so that the places before stay.
    ops: [...changed].reverse().flatMap(({ start, end }): Op[] => [{ type: "deleteRange", blockId: block.id, start, end }, { type: "insertRuns", at: pos(block.id, start), runs: sliceRuns(op.runs, start, end) }]),
    moved: (offset) => changed.reduce((to, { start, end }) => (end < offset && !fullyCovered(start, end, own) ? to + end - start : to), offset),
  };
}

/** Rebase an addSuggestion review op's anchor forward through a core op's
 *  position-mapper. Only addSuggestion carries an anchor that drifts; the others
 *  intercept emits (it emits none here) are id-keyed and immune. */
const rebaseReviewOp = (rop: ReviewOp, mapPosition: MapPosition): ReviewOp =>
  rop.type === "addSuggestion" ? { ...rop, s: mapSuggestion(rop.s, mapPosition) } : rop;

/** What needs no record: typing on in one's own suggestion, deleting from it, and page setup
 *  that is as it was. */
const TRACKED: readonly Op["type"][] = ["insertText", "insertRuns", "deleteRange", "setSectionProps", "setParaStyle"];
/** What a paragraph's look can need first. */
const DEFINES: readonly Op["type"][] = ["setListDefinition", "setStylesheet"];

export function intercept(trn: Transaction, review: ReviewLayer, doc: Document, author: UserInfo, now: number): InterceptResult {
  const r = rewrite(withCaseAsText(trn, review, doc, author.id), review, doc, author, now);
  const known = trn.ops.some((op) => op.type === "setParaStyle") ? [...TRACKED, ...DEFINES] : TRACKED;
  return r.reviewOps.length === 0 && r.core.ops.some((op) => !known.includes(op.type)) ? { ...r, untracked: true } : r;
}

function withCaseAsText(trn: Transaction, review: ReviewLayer, doc: Document, authorId: string): Transaction {
  const places = new Map<string, (offset: number) => number>();
  const ops = trn.ops.flatMap((op) => {
    const r = recased(op, review, doc, authorId);
    if (!r || op.type !== "setRuns") return [op];
    places.set(op.blockId, r.moved);
    return r.ops;
  });
  if (places.size === 0) return trn;
  const moved = ({ blockId, offset }: DocPosition): DocPosition => pos(blockId, places.get(blockId)?.(offset) ?? offset);
  const sel = trn.selectionAfter;
  return { ...trn, ops, selectionAfter: sel && { ...sel, anchor: moved(sel.anchor), focus: moved(sel.focus) } };
}

function rewrite(trn: Transaction, review: ReviewLayer, doc: Document, author: UserInfo, now: number): InterceptResult {
  if (trn.ops.length === 0) return passThrough(trn);

  // Single-op fast path: no coordinate drift, no group needed — keep the original
  // transaction object so callers/tests that identity-compare `r.core` still see it.
  if (trn.ops.length === 1) {
    const rw = interceptOne(trn.ops[0]!, review, doc, author, now);
    if (rw.reviewOps.length === 0 && rw.coreOps.length === 1 && rw.coreOps[0] === trn.ops[0]) {
      return passThrough(trn); // untracked → unchanged transaction
    }
    const stays = rw.coreOps.length === 0 && trn.selectionIfKept;
    return { core: { ops: rw.coreOps, selectionAfter: stays || trn.selectionAfter, origin: trn.origin }, reviewOps: rw.reviewOps };
  }

  // Multi-op (paste, cross-paragraph delete): decompose. Route each op through the
  // SAME logic against a RUNNING doc + review so later ops see earlier ones'
  // post-state, and rebase already-emitted record anchors forward through each
  // applied core op (coordinate drift — mirrors commitCore's per-op rebase). One
  // shared groupId bundles the whole transaction into a single accept/reject unit.
  const groupId = freshId();
  let runDoc = doc;
  let runReview = review;
  const coreOps: Op[] = [];
  let reviewOps: ReviewOp[] = [];
  let made = 0;

  for (const op of trn.ops) {
    const rw = interceptOne(op, runReview, runDoc, author, now, groupId);
    // Advance the running doc by the CORE ops this op contributed (a dropped
    // delete leaves the text in place — runDoc must not move past it). Rebase the
    // PREVIOUSLY-emitted records through each — but NOT this op's own new records:
    // interceptOne already expressed those in post-core coordinates.
    for (const cop of rw.coreOps) {
      const res = applyOp(runDoc, cop);
      runDoc = res.doc;
      runReview = rebaseReview(runReview, res.mapPosition);
      reviewOps = reviewOps.map((r) => rebaseReviewOp(r, res.mapPosition));
      coreOps.push(cop);
    }
    // Now stage this op's new records (post-core coords) into both accumulators. They build on
    // each other: rejecting starts with the last.
    for (const rop of rw.reviewOps) {
      if (rop.type === "addSuggestion" && rop.s.structural && !runReview.suggestions.some((s) => s.id === rop.s.id)) rop.s.structural.order = now + made++ / 4096;
    }
    for (const rop of rw.reviewOps) runReview = applyReviewOp(runReview, rop).layer;
    reviewOps.push(...rw.reviewOps);
  }

  return { core: { ops: coreOps, selectionAfter: trn.selectionAfter, origin: trn.origin }, reviewOps };
}
