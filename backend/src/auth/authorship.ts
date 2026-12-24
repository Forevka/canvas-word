// Attribution for writes that come with a verified identity: the client's claims
// about who wrote something are replaced, not trusted.
import type { Change, Comment, ReviewOp, ReviewOpEnvelope, UserInfo } from "@cw/shared";
import type { ChangeStore } from "../store/ChangeStore";
import { allows, type Principal } from "./access";

/** Thrown when a role does not cover a write. */
export class ForbiddenError extends Error {
  readonly statusCode = 403;
}

/** Author of every suggestion and comment ever added, and each thread's opener. */
function authorsIn(log: ReviewOpEnvelope[]): Map<string, UserInfo> {
  const m = new Map<string, UserInfo>();
  const add = (id: string, u: UserInfo): void => void (m.has(id) || m.set(id, u));
  for (const { op } of log) {
    if (op.type === "addSuggestion") add(op.s.id, op.s.author);
    else if (op.type === "addComment") add(op.c.id, op.c.author);
    else if (op.type === "addThread") {
      for (const c of op.t.comments) add(c.id, c.author);
      if (op.t.comments[0]) add(op.t.id, op.t.comments[0].author);
    }
  }
  return m;
}

/** The envelope as it may be stored, or a ForbiddenError. Without a verified user
 *  the envelope is only checked against the role. */
export async function authoriseReviewOp(
  store: ChangeStore,
  docId: string,
  p: Principal,
  env: ReviewOpEnvelope,
): Promise<ReviewOpEnvelope> {
  const { op } = env;
  const canWrite = allows(p, "write");
  if (!canWrite && /Suggestion$/.test(op.type)) throw new ForbiddenError("your role can only comment");
  const user = p.user;
  if (!user) {
    if (!canWrite && /^(remove|edit)/.test(op.type)) throw new ForbiddenError("your role can only add comments");
    return env;
  }

  // A writer's own new record needs no lookup, which is nearly every op.
  const claims =
    op.type === "addSuggestion" ? [op.s.author]
    : op.type === "addComment" ? [op.c.author]
    : op.type === "addThread" ? op.t.comments.map((c) => c.author)
    : [];
  const trivial = canWrite && claims.every((c) => c?.id === user.id);
  const authors = trivial ? new Map<string, UserInfo>() : authorsIn(await store.getReviewOps(docId));
  // Undoing a removal re-adds the record under its first author, who may be someone
  // else. Anything the log has not seen before was written by this user.
  const authorOf = (id: string): UserInfo => {
    const known = authors.get(id);
    return known && known.id !== user.id ? known : user;
  };
  const own = (id: string): void => {
    if (!canWrite && authorOf(id).id !== user.id) throw new ForbiddenError("you can only change your own comments");
  };
  const comment = (c: Comment): Comment => {
    own(c.id);
    return { ...c, author: authorOf(c.id) };
  };

  let stamped: ReviewOp = op;
  if (op.type === "addSuggestion") stamped = { ...op, s: { ...op.s, author: authorOf(op.s.id) } };
  else if (op.type === "addComment") stamped = { ...op, c: comment(op.c) };
  else if (op.type === "addThread") {
    own(op.t.id);
    stamped = { ...op, t: { ...op.t, comments: op.t.comments.map(comment) } };
  } else if (op.type === "removeThread") own(op.id);
  else if (op.type === "removeComment" || op.type === "editComment") own(op.commentId);
  return { ...env, op: stamped, author: user };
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
