// Undo manager: stacks of op groups with their inverses. Consecutive "typing"
// transactions coalesce into one undo step, broken by a >1s pause or any
// non-typing transaction (Word behavior). Transient (IME preview) transactions
// never reach this module.

import { mapPositionThrough, mappersOf, mapReviewOpAnchors, transformBoth, type Op } from "@cw/shared";
import type { DocSelection } from "@cw/shared";
import type { ReviewOp } from "@cw/shared";
import type { TransactionOrigin } from "./state";

export interface UndoEntry {
  /** Forward ops (for redo), in application order. */
  ops: Op[];
  /** Inverse ops (for undo), already in reverse application order. */
  inverseOps: Op[];
  /** Review-layer forward ops this action also applied (suggest mode), in
   *  application order — replayed on redo. Empty for plain text edits. */
  reviewOps?: ReviewOp[];
  /** Review-layer inverses, in reverse application order — replayed on undo,
   *  AFTER the text inverses (so anchors are valid when records are restored). */
  reviewInverses?: ReviewOp[];
  selectionBefore: DocSelection | null;
  selectionAfter: DocSelection | null;
  origin: TransactionOrigin;
  time: number;
  /** Which citation cited which source once this was undone, to tell those made since. */
  citing?: string[];
  /** Collaborators' edits made since this entry reached the top of its stack. They
   *  are worked in when the entry is popped, then passed to the one below. */
  foreign?: Op[];
  /** Undoes what the server did at this user's request, which has no ops here. `changed`:
   *  somebody else has edited the document since, and it should only say that it can't. */
  takeBack?: (changed: boolean) => void;
}

const moveSelection = (sel: DocSelection | null, past: Op[]): DocSelection | null => {
  if (!sel || past.length === 0) return sel;
  const { all: _, ...rest } = sel; // what others made since isn't selected
  return { ...rest, anchor: mapPositionThrough(sel.anchor, past), focus: mapPositionThrough(sel.focus, past) };
};

/** What an op does to which record; anchors move, so ops can't be compared as they are. */
const recordOf = (op: ReviewOp): string =>
  `${op.type} ${"t" in op ? op.t.id : "s" in op ? op.s.id : "c" in op ? op.c.id : "commentId" in op ? op.commentId : "threadId" in op ? op.threadId : op.id}`;

const COALESCE_MS = 1000;

export class UndoManager {
  private undoStack: UndoEntry[] = [];
  private redoStack: UndoEntry[] = [];
  // While a typing run coalesces, its accumulated inverses live here in
  // APPLICATION order, so each keystroke is an O(its own ops) append — the old
  // prepend-and-respread (`[...entry.inverseOps, ...last.inverseOps]`) copied
  // the whole run per keystroke, O(n²) array churn across a long burst. They
  // fold back into the entry, in the documented reverse-application order, the
  // moment the run closes (a non-coalescing record, or a pop).
  private runInverses: Op[] | null = null;
  private runReviewInverses: ReviewOp[] | null = null;

  /** Fold an open typing run's accumulated inverses back onto its entry. */
  private closeRun(): void {
    if (!this.runInverses && !this.runReviewInverses) return;
    const last = this.undoStack[this.undoStack.length - 1];
    if (last && this.runInverses) last.inverseOps = this.runInverses.reverse();
    if (last && this.runReviewInverses) last.reviewInverses = this.runReviewInverses.reverse();
    this.runInverses = null;
    this.runReviewInverses = null;
  }

  record(entry: UndoEntry): void {
    this.redoStack.length = 0;
    const last = this.undoStack[this.undoStack.length - 1];
    if (
      last &&
      !last.foreign?.length &&
      last.origin === "typing" &&
      entry.origin === "typing" &&
      // A suggestion that is put back as it was belongs into the text as it was just then.
      !entry.reviewInverses?.some((op) => op.type === "addSuggestion") &&
      entry.time - last.time < COALESCE_MS
    ) {
      last.ops.push(...entry.ops);
      // entry.inverseOps is reverse-ordered within the entry; the run buffer is
      // application-ordered, so append the entry's inverses reversed.
      this.runInverses ??= last.inverseOps.slice().reverse();
      for (let i = entry.inverseOps.length - 1; i >= 0; i--) this.runInverses.push(entry.inverseOps[i]!);
      if (entry.reviewOps?.length) {
        if (!last.reviewOps) last.reviewOps = [];
        last.reviewOps.push(...entry.reviewOps);
      }
      if (entry.reviewInverses?.length) {
        this.runReviewInverses ??= (last.reviewInverses ?? []).slice().reverse();
        for (let i = entry.reviewInverses.length - 1; i >= 0; i--) this.runReviewInverses.push(entry.reviewInverses[i]!);
      }
      last.selectionAfter = entry.selectionAfter;
      last.time = entry.time;
      return;
    }
    this.closeRun();
    this.undoStack.push(entry);
  }

  /** The server refused this comment or its like: there is nothing to undo or do again. Returns
   *  what would have undone it. */
  forget(op: ReviewOp): ReviewOp[] | undefined {
    this.closeRun();
    const what = recordOf(op);
    let back: ReviewOp[] | undefined;
    for (const stack of [this.undoStack, this.redoStack]) {
      const at = stack.map((e) => e.ops.length === 0 && e.reviewOps?.length === 1 && recordOf(e.reviewOps[0]!) === what).lastIndexOf(true);
      if (at < 0) continue;
      const [{ foreign = [], reviewInverses }] = stack.splice(at, 1) as [UndoEntry];
      back = reviewInverses;
      const below = stack[at - 1];
      if (below) below.foreign = [...(below.foreign ?? []), ...foreign];
    }
    return back;
  }

  /** A collaborator's edit was applied. Entries hold ops for the document as it was;
   *  replaying them unchanged would undo in the wrong place, or undo someone else. */
  rebase(ops: Op[]): void {
    if (ops.length === 0) return;
    this.closeRun();
    for (const stack of [this.undoStack, this.redoStack]) {
      const top = stack[stack.length - 1];
      if (top) top.foreign = [...(top.foreign ?? []), ...ops];
    }
  }

  /** The document was replaced as a whole: nothing recorded fits what is there now. */
  clear(): void {
    this.closeRun();
    this.undoStack.length = 0;
    this.redoStack.length = 0;
  }

  /** The entry to undo, its inverse ops ready to apply now. The caller applies them
   *  and hands back `redo`, the ops that would reverse that. */
  popUndo(): UndoEntry | null {
    this.closeRun(); // the popped entry may be the still-open typing run
    const entry = this.undoStack.pop();
    if (!entry) return null;
    const [inverseOps, below] = this.settle(this.undoStack, entry, entry.inverseOps, entry.ops);
    const reviewInverses = entry.reviewInverses?.map((op) => mapReviewOpAnchors(op, ...mappersOf(below)));
    const now: UndoEntry = {
      ...entry,
      inverseOps,
      ...(reviewInverses ? { reviewInverses } : {}),
      selectionBefore: moveSelection(entry.selectionBefore, below),
      foreign: [],
    };
    this.redoStack.push(now);
    return now;
  }

  popRedo(): UndoEntry | null {
    const entry = this.redoStack.pop();
    if (!entry) return null;
    const [ops, below] = this.settle(this.redoStack, entry, entry.ops, entry.inverseOps);
    const reviewOps = entry.reviewOps?.map((op) => mapReviewOpAnchors(op, ...mappersOf(below)));
    const now: UndoEntry = {
      ...entry,
      ops,
      ...(reviewOps ? { reviewOps } : {}),
      selectionAfter: moveSelection(entry.selectionAfter, below),
      foreign: [],
    };
    this.undoStack.push(now);
    return now;
  }

  /** Move a popped entry's ops past the foreign edits, and those edits past it. `done`: what `ops`
   *  would take back. */
  private settle(stack: UndoEntry[], entry: UndoEntry, ops: Op[], done: Op[]): [Op[], Op[]] {
    const foreign = entry.foreign ?? [];
    // Putting text back puts its bookmarks back as well. One that somebody else has moved or
    // deleted since stays as they left it.
    const taken = new Set(foreign.flatMap((op) => (op.type === "setBookmark" ? [op.name] : [])));
    // So does a box, a choice or another control that somebody else has filled in since. Put back
    // beside what is in it now, the old text would be there twice.
    const filled = new Set(foreign.flatMap((op) => (op.type === "setSdtProps" ? [op.id] : [])));
    const stays = !entry.reviewOps?.length && entry.ops.length === 3 && entry.ops.every((op) => ["deleteRange", "insertText", "insertRuns", "setSdtProps"].includes(op.type)) && entry.ops.some((op) => op.type === "setSdtProps" && filled.has(op.id));
    const own = taken.size > 0 ? ops.filter((op) => op.type !== "setBookmark" || !taken.has(op.name)) : ops;
    // What stays is in the document for the entries below, like what others did.
    const [mine, theirs] = stays ? [[], [...done, ...foreign]] : transformBoth(own, foreign, "right");
    const below = stack[stack.length - 1];
    if (below && theirs.length > 0) below.foreign = [...(below.foreign ?? []), ...theirs];
    return [mine, theirs];
  }

  /** The entry popUndo / popRedo would return, as recorded. */
  get nextUndo(): UndoEntry | undefined {
    return this.undoStack.at(-1);
  }
  get nextRedo(): UndoEntry | undefined {
    return this.redoStack.at(-1);
  }

  get canUndo(): boolean {
    return this.undoStack.length > 0;
  }
  get canRedo(): boolean {
    return this.redoStack.length > 0;
  }
}
