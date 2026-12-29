// Review-layer mutation. Unlike core ops, these never move text — they are
// record-level upserts/deletes keyed by id, so any two ReviewOps commute (OT
// between them is the identity) and re-delivery is idempotent. The clean
// separation that lets the review layer be an extension instead of a fork of the
// OT core: CORE ops move text and rebase review anchors (see ./rebase); REVIEW
// ops mutate records and never move text. Neither transforms against the other.
//
// applyReviewOp returns the new layer plus the op's exact INVERSE, mirroring the
// core applyOp contract, so the editor's (separate) review-undo channel is free.

import type { DocPosition } from "../model/position";
import type { UserInfo } from "../change";
import { isCollapsedAnchor, rangesOf, type Comment, type CommentThread, type Fragment, type ReviewLayer, type Suggestion, type ThreadStatus } from "./model";

export type ReviewOp =
  /** `moved`: only its places are others, so if somebody has settled it meanwhile, it stays that. */
  | { type: "addSuggestion"; s: Suggestion; moved?: true }
  | { type: "removeSuggestion"; id: string }
  | { type: "growSuggestion"; id: string; end: DocPosition }
  | { type: "addThread"; t: CommentThread }
  | { type: "removeThread"; id: string }
  | { type: "addComment"; threadId: string; c: Comment }
  | { type: "removeComment"; threadId: string; commentId: string }
  | { type: "editComment"; threadId: string; commentId: string; body: Fragment }
  | { type: "setThreadStatus"; threadId: string; status: ThreadStatus };

/** A review op as it travels for sync/persist: tagged with the core document
 *  version its anchor depends on (causal delivery — the receiver holds it until
 *  its doc has reached that version) and the author. Shared by the frontend sync
 *  client and the backend review store. */
export interface ReviewOpEnvelope {
  /** Client-minted; lets the server recognise a resend. */
  id?: string;
  op: ReviewOp;
  dependsOnSeq: number;
  author?: UserInfo;
  /** With an op that resolves a thread: the ids of the comments that whoever resolves it had
   *  before them. Editors up to 0.15 don't say it. */
  seen?: string[];
}

/** Whether `env` resolves `thread` without knowing of an answer in it. Then the thread stays as
 *  it is: open, or nobody would see that answer, or resolved by somebody who has. */
export const overlooksAnswer = ({ op, seen }: Pick<ReviewOpEnvelope, "op" | "seen">, thread: CommentThread | undefined): boolean =>
  op.type === "setThreadStatus" && op.status === "resolved" && Array.isArray(seen) && !!thread?.comments.some((c) => !seen.includes(c.id));

export interface ReviewApplyResult {
  layer: ReviewLayer;
  /** Exact inverse for the review-undo channel; a no-op inverse (e.g. removing a
   *  record that was already absent) round-trips to the same op so undo is safe. */
  inverse: ReviewOp;
}

const findSuggestion = (l: ReviewLayer, id: string): Suggestion | undefined =>
  l.suggestions.find((s) => s.id === id);
const findThread = (l: ReviewLayer, id: string): CommentThread | undefined =>
  l.threads.find((t) => t.id === id);

/** Upsert a suggestion by id (replace if present → idempotent on re-delivery). */
function putSuggestion(l: ReviewLayer, s: Suggestion): ReviewLayer {
  const i = l.suggestions.findIndex((x) => x.id === s.id);
  const suggestions = l.suggestions.slice();
  if (i >= 0) suggestions[i] = s;
  else suggestions.push(s);
  return { ...l, suggestions };
}

function putThread(l: ReviewLayer, t: CommentThread): ReviewLayer {
  const i = l.threads.findIndex((x) => x.id === t.id);
  const threads = l.threads.slice();
  if (i >= 0) threads[i] = t;
  else threads.push(t);
  return { ...l, threads };
}

function replaceThread(l: ReviewLayer, id: string, fn: (t: CommentThread) => CommentThread): ReviewLayer {
  const i = l.threads.findIndex((x) => x.id === id);
  if (i < 0) return l;
  const threads = l.threads.slice();
  threads[i] = fn(threads[i]!);
  return { ...l, threads };
}

/** Whether another place of a suggestion is one. Its text can have gone and come back on the way
 *  to it: then the place it has is the right one. */
const hasPlace = (s: Suggestion): boolean => !rangesOf(s).every(isCollapsedAnchor);

export function applyReviewOp(layer: ReviewLayer, op: ReviewOp): ReviewApplyResult {
  switch (op.type) {
    case "addSuggestion": {
      const prev = findSuggestion(layer, op.s.id);
      if (op.moved) return prev && hasPlace(op.s) ? { layer: putSuggestion(layer, op.s), inverse: { ...op, s: prev } } : { layer, inverse: op };
      return {
        layer: putSuggestion(layer, op.s),
        // Re-adding over an existing record: inverse restores the prior one.
        inverse: prev ? { type: "addSuggestion", s: prev } : { type: "removeSuggestion", id: op.s.id },
      };
    }

    case "removeSuggestion": {
      const prev = findSuggestion(layer, op.id);
      if (!prev) return { layer, inverse: { type: "removeSuggestion", id: op.id } };
      return {
        layer: { ...layer, suggestions: layer.suggestions.filter((s) => s.id !== op.id) },
        inverse: { type: "addSuggestion", s: prev },
      };
    }

    case "growSuggestion": {
      const prev = findSuggestion(layer, op.id);
      if (!prev) return { layer, inverse: { type: "growSuggestion", id: op.id, end: op.end } };
      const oldEnd = prev.anchor.end;
      return {
        layer: putSuggestion(layer, { ...prev, anchor: { ...prev.anchor, end: op.end } }),
        inverse: { type: "growSuggestion", id: op.id, end: oldEnd },
      };
    }

    case "addThread": {
      const prev = findThread(layer, op.t.id);
      return {
        layer: putThread(layer, op.t),
        inverse: prev ? { type: "addThread", t: prev } : { type: "removeThread", id: op.t.id },
      };
    }

    case "removeThread": {
      const prev = findThread(layer, op.id);
      if (!prev) return { layer, inverse: { type: "removeThread", id: op.id } };
      return {
        layer: { ...layer, threads: layer.threads.filter((t) => t.id !== op.id) },
        inverse: { type: "addThread", t: prev },
      };
    }

    case "addComment": {
      const t = findThread(layer, op.threadId);
      if (!t) return { layer, inverse: { type: "removeComment", threadId: op.threadId, commentId: op.c.id } };
      // Idempotent: a re-delivered comment replaces in place, never duplicates.
      const exists = t.comments.some((c) => c.id === op.c.id);
      const comments = exists
        ? t.comments.map((c) => (c.id === op.c.id ? op.c : c))
        : [...t.comments, op.c];
      return {
        // A new answer to a resolved comment opens it again, or nobody would see it.
        layer: replaceThread(layer, op.threadId, (th) => ({ ...th, status: exists ? th.status : "open", comments })),
        inverse: { type: "removeComment", threadId: op.threadId, commentId: op.c.id },
      };
    }

    case "removeComment": {
      const t = findThread(layer, op.threadId);
      const prev = t?.comments.find((c) => c.id === op.commentId);
      if (!t || !prev) {
        return { layer, inverse: { type: "removeComment", threadId: op.threadId, commentId: op.commentId } };
      }
      return {
        layer: replaceThread(layer, op.threadId, (th) => ({
          ...th,
          comments: th.comments.filter((c) => c.id !== op.commentId),
        })),
        inverse: { type: "addComment", threadId: op.threadId, c: prev },
      };
    }

    case "editComment": {
      const t = findThread(layer, op.threadId);
      const prev = t?.comments.find((c) => c.id === op.commentId);
      if (!t || !prev) {
        return { layer, inverse: { type: "editComment", threadId: op.threadId, commentId: op.commentId, body: op.body } };
      }
      return {
        layer: replaceThread(layer, op.threadId, (th) => ({
          ...th,
          comments: th.comments.map((c) => (c.id === op.commentId ? { ...c, body: op.body } : c)),
        })),
        inverse: { type: "editComment", threadId: op.threadId, commentId: op.commentId, body: prev.body },
      };
    }

    case "setThreadStatus": {
      const t = findThread(layer, op.threadId);
      if (!t) return { layer, inverse: { type: "setThreadStatus", threadId: op.threadId, status: op.status } };
      return {
        layer: replaceThread(layer, op.threadId, (th) => ({ ...th, status: op.status })),
        inverse: { type: "setThreadStatus", threadId: op.threadId, status: t.status },
      };
    }
  }
}

/** A list whose items are found by id, and changed in place. Nothing keeps a thread from
 *  coming with two comments of one id, so there can be several. */
class ById<T extends { id: string }> {
  private readonly items: (T | undefined)[];
  private readonly at = new Map<string, number[]>();

  constructor(items: readonly T[]) {
    this.items = [...items];
    items.forEach((x, i) => {
      const same = this.at.get(x.id);
      if (same) same.push(i);
      else this.at.set(x.id, [i]);
    });
  }

  /** The first, which is also the one that `put` replaces. */
  get(id: string): T | undefined {
    const [i] = this.at.get(id) ?? [];
    return i === undefined ? undefined : this.items[i];
  }

  put(x: T): void {
    const [i] = this.at.get(x.id) ?? [];
    if (i !== undefined) this.items[i] = x;
    else this.at.set(x.id, [this.items.push(x) - 1]);
  }

  /** Change all of them. False if there is none. */
  change(id: string, fn: (x: T) => T): boolean {
    const all = this.at.get(id) ?? [];
    for (const i of all) this.items[i] = fn(this.items[i]!);
    return all.length > 0;
  }

  delete(id: string): void {
    for (const i of this.at.get(id) ?? []) this.items[i] = undefined;
    this.at.delete(id);
  }

  list(): T[] {
    return this.items.filter((x) => x !== undefined);
  }
}

/** Apply a run of review ops, returning the final layer (inverses discarded). It is what
 *  applyReviewOp gives one by one, but that copies the list for every op: half a minute
 *  for a log of 50,000. */
export function applyReviewOps(layer: ReviewLayer, ops: readonly ReviewOp[]): ReviewLayer {
  if (ops.length === 0) return layer;
  const suggestions = new ById(layer.suggestions);
  const threads = new ById(layer.threads);
  const comments = new Map<string, ById<Comment>>(); // of the threads that ops look into
  for (const op of ops) {
    switch (op.type) {
      case "addSuggestion":
        if (!op.moved || (suggestions.get(op.s.id) && hasPlace(op.s))) suggestions.put(op.s);
        break;
      case "removeSuggestion":
        suggestions.delete(op.id);
        break;
      case "growSuggestion": {
        const s = suggestions.get(op.id);
        if (s) suggestions.put({ ...s, anchor: { ...s.anchor, end: op.end } });
        break;
      }
      case "addThread":
        threads.put(op.t);
        comments.delete(op.t.id);
        break;
      case "removeThread":
        threads.delete(op.id);
        comments.delete(op.id);
        break;
      default: {
        const t = threads.get(op.threadId);
        if (!t) break;
        if (op.type === "setThreadStatus") {
          threads.put({ ...t, status: op.status });
          break;
        }
        const own = comments.get(t.id) ?? new ById(t.comments);
        comments.set(t.id, own);
        if (op.type === "removeComment") own.delete(op.commentId);
        else if (op.type === "editComment") own.change(op.commentId, (c) => ({ ...c, body: op.body }));
        else if (!own.change(op.c.id, () => op.c)) {
          own.put(op.c);
          threads.put({ ...t, status: "open" });
        }
      }
    }
  }
  const whole = (t: CommentThread): CommentThread => {
    const own = comments.get(t.id);
    return own ? { ...t, comments: own.list() } : t;
  };
  return { ...layer, suggestions: suggestions.list(), threads: threads.list().map(whole) };
}
