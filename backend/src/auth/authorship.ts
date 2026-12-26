// Attribution for writes that come with a verified identity: the client's claims
// about who wrote something are replaced, not trusted.
import { applyReviewOp, emptyReview, soundReview, soundReviewOp, type Change, type Comment, type ReviewLayer, type ReviewOp, type ReviewOpEnvelope } from "@cw/shared";
import type { ChangeStore } from "../store/ChangeStore";
import { allows, type Principal } from "./access";

/** Thrown when a role does not cover a write. */
export class ForbiddenError extends Error {
  readonly statusCode = 403;
}

/** Everything that was ever written, by id, as last edited, whether or not it has been
 *  removed since; and the overlay as it stands. `first` is what the document was created
 *  with: comments of a Word file, or of the document it is a copy of. */
function recall(docId: string, first: ReviewLayer | undefined, log: ReviewOpEnvelope[]) {
  let layer = first ? soundReview(first) : emptyReview(docId);
  const suggestions = new Map(layer.suggestions.map((s) => [s.id, s]));
  const comments = new Map(layer.threads.flatMap((t) => t.comments).map((c) => [c.id, c]));
  const keep = (c: Comment): void => {
    const known = comments.get(c.id);
    if (!known || known.author.id === c.author.id) comments.set(c.id, c);
  };
  for (const env of log) {
    const op = soundReviewOp(env.op);
    if (!op) continue;
    layer = applyReviewOp(layer, op).layer;
    if (op.type === "addSuggestion" && !suggestions.has(op.s.id)) suggestions.set(op.s.id, op.s);
    else if (op.type === "addComment") keep(op.c);
    else if (op.type === "addThread") op.t.comments.forEach(keep);
    else if (op.type === "editComment") {
      const c = comments.get(op.commentId);
      if (c) comments.set(c.id, { ...c, body: op.body });
    }
  }
  return { suggestions, comments, threads: new Map(layer.threads.map((t) => [t.id, t])) };
}

/** The envelope as it may be stored, or a ForbiddenError. Without a verified user
 *  the envelope is only checked against the role. */
export async function authoriseReviewOp(
  store: ChangeStore,
  docId: string,
  p: Principal,
  env: ReviewOpEnvelope,
): Promise<ReviewOpEnvelope> {
  // An anchor can't refer to a version that does not exist. Editors from before 0.13
  // count their own edits here, which can come out higher.
  const dependsOnSeq = Math.min(Math.max(0, Math.trunc(Number(env.dependsOnSeq)) || 0), (await store.getHead(docId)) ?? 0);
  const { op } = env;
  const canWrite = allows(p, "write");
  if (!canWrite && /Suggestion$/.test(op.type)) throw new ForbiddenError("your role can only comment");
  const user = p.user;
  if (!user) {
    if (!canWrite && /^(remove|edit)/.test(op.type)) throw new ForbiddenError("your role can only add comments");
    return { ...env, dependsOnSeq };
  }

  // Most ops add something new of the user's own, or touch nobody's words. Those need
  // no look at the log.
  const claims = op.type === "addSuggestion" ? [op.s.author] : op.type === "addComment" ? [op.c.author] : op.type === "addThread" ? op.t.comments.map((c) => c.author) : [];
  const simple = canWrite && op.type !== "editComment" && claims.every((c) => c?.id === user.id);
  const known = simple
    ? recall(docId, undefined, [])
    : recall(docId, (await store.getReviewSnapshot(docId, 0))?.layer, await store.getReviewOps(docId));

  const mine = (c: Comment | undefined): boolean => !c || c.author.id === user.id;
  /** A comment being added. Undoing a removal re-adds what somebody else wrote: that
   *  is put back as they wrote it. */
  const comment = (c: Comment): Comment => {
    const old = known.comments.get(c.id);
    if (mine(old)) return { ...c, author: user };
    if (!canWrite) throw new ForbiddenError("you can only change your own comments");
    return old!;
  };
  /** Removing or replacing a thread does away with every reply in it. */
  const wholeThread = (id: string): void => {
    const others = known.threads.get(id)?.comments.some((c) => !mine(c)) ?? false;
    if (!canWrite && others) throw new ForbiddenError("others have commented in this thread");
  };

  let stamped: ReviewOp = op;
  switch (op.type) {
    case "addSuggestion": {
      const old = known.suggestions.get(op.s.id);
      stamped = { ...op, s: { ...op.s, author: old && old.author.id !== user.id ? old.author : user } };
      break;
    }
    case "addComment":
      stamped = { ...op, c: comment(op.c) };
      break;
    case "addThread":
      wholeThread(op.t.id);
      stamped = { ...op, t: { ...op.t, comments: op.t.comments.map(comment) } };
      break;
    case "removeThread":
      wholeThread(op.id);
      break;
    case "removeComment":
      if (!canWrite && !mine(known.comments.get(op.commentId))) throw new ForbiddenError("you can only change your own comments");
      break;
    case "editComment": // nobody gets to put words in somebody else's mouth
      if (!mine(known.comments.get(op.commentId))) throw new ForbiddenError("you can only change your own comments");
      break;
  }
  return { ...env, dependsOnSeq, op: stamped, author: user };
}

/** The change as it may be stored, or a ForbiddenError. */
export function authoriseChange(p: Principal, change: Change): Change {
  if (!allows(p, "write")) throw new ForbiddenError("your role cannot edit");
  if (!p.user) return change;
  const { userId: _claimed, ...rest } = change;
  return { ...rest, userId: p.user.id };
}

/** Every mediaId anywhere inside a JSON value. */
export function mediaIdsIn(value: unknown): string[] {
  const ids = new Set<string>();
  const walk = (v: unknown): void => {
    if (!v || typeof v !== "object") return;
    for (const [k, child] of Object.entries(v)) {
      if (k === "mediaId" && typeof child === "string") ids.add(child);
      else walk(child);
    }
  };
  walk(value);
  return [...ids];
}
