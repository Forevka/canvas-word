// What an op on comments or suggestions means to people. The op alone doesn't tell: undoing
// a deletion adds a comment again, and two people can resolve the same thread. So it is
// looked at together with everything that came before it.
import { applyReviewOps, emptyReview, WEBHOOK_EVENT, type Comment, type ReviewLayer, type Suggestion, type UserInfo, type WebhookEvent } from "@cw/shared";
import type { ReviewBatch, StoredReviewOp } from "../store/ChangeStore";

export interface CommentEvent {
  event: WebhookEvent;
  threadId: string;
  /** The new comment, or the one that started the thread. */
  comment: Comment;
  /** Ids of everybody who had written in the thread. */
  participants: string[];
}

/** What happened with the op of this id, or null if that is nothing new to anybody.
 *  @param first what the document was created with
 *  @param log all ops since */
export function commentEvent(first: ReviewLayer | undefined, log: readonly StoredReviewOp[], id: string): CommentEvent | null {
  const at = log.findIndex((e) => e.id === id);
  if (at < 0) return null;
  const before = log.slice(0, at);
  const layer = applyReviewOps(first ?? emptyReview(""), before.map((e) => e.op));
  const known = new Set((first?.threads ?? []).flatMap((t) => t.comments.map((c) => c.id)));
  for (const { op } of before) {
    if (op.type === "addComment") known.add(op.c.id);
    else if (op.type === "addThread") for (const c of op.t.comments) known.add(c.id);
  }
  const { op } = log[at]!;
  if (op.type === "addThread") {
    const comment = op.t.comments[0];
    // Of a copy, pasted with its text, everybody was told when it was written.
    return comment && !known.has(comment.id) && !known.has(comment.copyOf ?? "") ? { event: WEBHOOK_EVENT.CommentCreated, threadId: op.t.id, comment, participants: [] } : null;
  }
  if (op.type !== "addComment" && op.type !== "setThreadStatus") return null;
  const thread = layer.threads.find((t) => t.id === op.threadId);
  if (!thread) return null;
  const about = { threadId: thread.id, participants: [...new Set(thread.comments.map((c) => c.author.id))] };
  if (op.type === "addComment") return known.has(op.c.id) ? null : { event: WEBHOOK_EVENT.CommentReplied, comment: op.c, ...about };
  const comment = thread.comments[0];
  if (!comment || thread.status === op.status) return null;
  return { event: op.status === "resolved" ? WEBHOOK_EVENT.CommentResolved : WEBHOOK_EVENT.CommentReopened, comment, ...about };
}

/** Whose doing an op is. */
export const actorOf = ({ author, op }: Pick<StoredReviewOp, "author" | "op">): UserInfo | null =>
  author ?? (op.type === "addSuggestion" ? op.s.author : null);

/** What came of a user's work on suggestions during a batch: the ones they made that still
 *  stand, and the ones they accepted or rejected. What they made and took back within
 *  the batch is neither.
 *  @param open ids of the suggestions there are now */
export function suggestionEvents(first: ReviewLayer | undefined, log: readonly StoredReviewOp[], batch: ReviewBatch, open: ReadonlySet<string>): { created: Suggestion[]; resolved: Suggestion[] } {
  const made = new Map((first?.suggestions ?? []).map((s) => [s.id, { s, serial: 0, by: s.author.id }]));
  const present = new Set(made.keys());
  const removed = new Set<string>();
  for (const env of log) {
    if (env.serial > batch.upTo) break;
    const by = actorOf(env)?.id ?? "";
    if (env.op.type === "addSuggestion") {
      if (env.op.moved) continue; // it says where one is, not that there is one
      const { s } = env.op;
      if (!made.has(s.id)) made.set(s.id, { s, serial: env.serial, by });
      present.add(s.id);
      removed.delete(s.id);
    } else if (env.op.type === "removeSuggestion" && present.delete(env.op.id)) {
      if (env.serial > batch.after && by === batch.user.id) removed.add(env.op.id);
    }
  }
  const own = [...made.values()].filter((m) => m.serial > batch.after && m.by === batch.user.id);
  const ownNow = new Set(own.map((m) => m.s.id));
  return {
    created: own.filter((m) => open.has(m.s.id)).map((m) => m.s),
    resolved: [...removed].filter((id) => !open.has(id) && !ownNow.has(id)).map((id) => made.get(id)!.s),
  };
}
