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
// Tracked (see REVIEW.md §5.2): text insert/delete, style-only setRuns, the
// structural ops (split/merge/block/table row+column), page setup, section, page and
// column breaks (setSectionProps and that part of setParaStyle), AND multi-op transactions
// — paste and cross-paragraph deletes are decomposed per-op through the same
// logic and bundled under one groupId. Only non-tracked op kinds (e.g. the rest of
// setParaStyle, table-structure, props) and ops on missing blocks pass through; `untracked`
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
  containerOf,
  freshId,
  pageLayoutChanges,
} from "@cw/shared";
import type { Transaction } from "../editor/state";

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

/** Per-character style of run list at UTF-16 index i (the run containing i). */
function styleAtChar(runs: Run[], i: number): CharStyle | undefined {
  let cum = 0;
  for (const r of runs) {
    const end = cum + r.text.length;
    if (i >= cum && i < end) return r.style;
    cum = end;
  }
  return runs[runs.length - 1]?.style;
}

/** The keys whose values differ between two styles, with old (inverse) + new
 *  (patch) values. Approximate for mixed-style ranges (uses the style at the
 *  range start) — exact for the common uniform-format case. */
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

/** Detect a pure style change (text identical, styles differ) and return the
 *  covered [first,last) range + the style delta, or null if it's a text change. */
function detectFormat(oldRuns: Run[], newRuns: Run[]): { start: number; end: number; patch: Partial<CharStyle>; inverse: Partial<CharStyle> } | null {
  if (textOfRuns(oldRuns) !== textOfRuns(newRuns)) return null; // not a pure restyle
  const len = textOfRuns(oldRuns).length;
  let first = -1;
  let last = -1;
  for (let i = 0; i < len; i++) {
    const a = styleAtChar(oldRuns, i)!;
    const b = styleAtChar(newRuns, i)!;
    if (Object.keys(styleDelta(a, b).patch).length > 0) {
      if (first < 0) first = i;
      last = i + 1;
    }
  }
  if (first < 0) return null; // identical
  const a = styleAtChar(oldRuns, first)!;
  const b = styleAtChar(newRuns, first)!;
  const { patch, inverse } = styleDelta(a, b);
  return { start: first, end: last, patch, inverse };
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
  const structural: StructuralChange = { op, inverse, blockId, ...(was ? { was } : {}) };
  const extra: Partial<Suggestion> = { structural };
  if (groupId !== undefined) extra.groupId = groupId;
  // Degenerate point anchor on the block; paint uses a block-level change-bar. For a merge
  // it is the seam, so that rejecting it later divides the paragraph in the right place. For
  // what stood behind a paragraph it is the end of that.
  const before = was === "after" ? blockById(done.doc, blockId) : undefined;
  const seam = op.type === "mergeParagraphs" && inverse.type === "splitParagraph" ? inverse.at.offset : before ? textOfRuns(before.runs).length : 0;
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
      const s = mkSuggestion("delete", blockId, start, end, author, now, grouped);
      return { coreOps: [], reviewOps: [{ type: "addSuggestion", s }] };
    }

    case "setRuns": {
      const block = blockById(doc, op.blockId);
      if (!block) return { coreOps: [op], reviewOps: [] };
      const fmt = detectFormat(block.runs, op.runs);
      if (!fmt) return { coreOps: [op], reviewOps: [] }; // text change (case/sdt) → untracked
      const s = mkSuggestion("format", op.blockId, fmt.start, fmt.end, author, now, { patch: fmt.patch, inverse: fmt.inverse, ...unsetIn(fmt.inverse), ...grouped });
      return { coreOps: [op], reviewOps: [{ type: "addSuggestion", s }] };
    }

    case "splitParagraph":
    case "mergeParagraphs":
    case "insertBlock":
    case "removeBlock":
    case "insertTableRow":
    case "removeTableRow":
    case "insertTableColumn":
    case "removeTableColumn": {
      // Structural edits stay in core (the doc stays live) and are tracked as a
      // structural suggestion carrying the op + its exact inverse. Reject
      // re-applies the inverse; accept just drops the record.
      const s = mkStructural(op, review, doc, author, now, groupId);
      if (!s) return { coreOps: [op], reviewOps: [] };
      return { coreOps: [op], reviewOps: [{ type: "addSuggestion", s }, ...seamsIn(op, review, doc)] };
    }

    case "setParaStyle":
    case "setSectionProps":
      return {
        coreOps: [op],
        reviewOps: pageLayoutChanges(doc, op).map(({ change, at }) => ({
          type: "addSuggestion", s: mkSuggestion("structural", at.blockId, at.offset, at.offset, author, now, { structural: change, ...grouped }),
        })),
      };

    default:
      return { coreOps: [op], reviewOps: [] }; // table-structure, props…: untracked
  }
}

/** Rebase an addSuggestion review op's anchor forward through a core op's
 *  position-mapper. Only addSuggestion carries an anchor that drifts; the others
 *  intercept emits (it emits none here) are id-keyed and immune. */
const rebaseReviewOp = (rop: ReviewOp, mapPosition: MapPosition): ReviewOp =>
  rop.type === "addSuggestion" ? { ...rop, s: mapSuggestion(rop.s, mapPosition) } : rop;

/** What needs no record: typing on in one's own suggestion, deleting from it, and page setup
 *  that is as it was. */
const TRACKED: readonly Op["type"][] = ["insertText", "insertRuns", "deleteRange", "setSectionProps"];

export function intercept(trn: Transaction, review: ReviewLayer, doc: Document, author: UserInfo, now: number): InterceptResult {
  const r = rewrite(trn, review, doc, author, now);
  return r.reviewOps.length === 0 && r.core.ops.some((op) => !TRACKED.includes(op.type)) ? { ...r, untracked: true } : r;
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
    return { core: { ops: rw.coreOps, selectionAfter: trn.selectionAfter, origin: trn.origin }, reviewOps: rw.reviewOps };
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
