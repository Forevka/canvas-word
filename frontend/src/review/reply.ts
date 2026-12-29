// A reply opens a resolved comment again. Taking the reply back resolves it again, unless somebody
// else has answered meanwhile: nobody would see that.
import { applyReviewOp, type ReviewLayer, type ReviewOp } from "@cw/shared";

/** What undoes `op`, done to `before`, in that order. */
export function undoingReview(before: ReviewLayer, op: ReviewOp): ReviewOp[] {
  const { inverse } = applyReviewOp(before, op);
  const thread = op.type === "addComment" ? before.threads.find((t) => t.id === op.threadId) : undefined;
  return thread?.status === "resolved" ? [inverse, { type: "setThreadStatus", threadId: thread.id, status: "resolved" }] : [inverse];
}

/** Those of `ops`, which undo something, that fit what is there now. */
export const fittingReview = (now: ReviewLayer, ops: readonly ReviewOp[]): ReviewOp[] =>
  ops.filter((op, i) => {
    const reply = ops[i - 1];
    if (op.type !== "setThreadStatus" || reply?.type !== "removeComment" || reply.threadId !== op.threadId) return true;
    return now.threads.find((t) => t.id === op.threadId)?.comments.at(-1)?.id === reply.commentId;
  });
