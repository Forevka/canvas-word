// Attribution for writes that come with a verified identity: the client's claims
// about who wrote something are replaced, not trusted.
import { applyReviewOps, emptyReview, overlooksAnswer, soundReview, soundReviewOp, type Change, type Comment, type ReviewLayer, type ReviewOp, type ReviewOpEnvelope } from "@cw/shared";
import type { ChangeStore } from "../store/ChangeStore";
import { withStored } from "../store/refused";
import { allows, type Principal } from "./access";

/** Thrown when a role does not cover a write. */
export class ForbiddenError extends Error {
  readonly statusCode = 403;
}

/** Thrown for a reply, or another change, to something that is not there any more. Accepted,
 *  it would do nothing, and what somebody wrote would be lost. They get to read this. */
export class DeletedError extends Error {
  readonly statusCode = 409;
}

/** Everything that was ever written, by id, as last edited, whether or not it has been
 *  removed since; and the overlay as it stands. `first` is what the document was created
 *  with: comments of a Word file, or of the document it is a copy of. */
function recall(docId: string, first: ReviewLayer | undefined, log: ReviewOpEnvelope[]) {
  const start = first ? soundReview(first) : emptyReview(docId);
  const ops = log.flatMap((env) => soundReviewOp(env.op) ?? []);
  const layer = applyReviewOps(start, ops);
  const suggestions = new Map(start.suggestions.map((s) => [s.id, s]));
  const comments = new Map(start.threads.flatMap((t) => t.comments).map((c) => [c.id, c]));
  const keep = (c: Comment): void => {
    const known = comments.get(c.id);
    if (!known || known.author.id === c.author.id) comments.set(c.id, c);
  };
  for (const op of ops) {
    if (op.type === "addSuggestion" && !suggestions.has(op.s.id)) suggestions.set(op.s.id, op.s);
    else if (op.type === "addComment") keep(op.c);
    else if (op.type === "addThread") op.t.comments.forEach(keep);
    else if (op.type === "editComment") {
      const c = comments.get(op.commentId);
      if (c) comments.set(c.id, { ...c, body: op.body });
    }
  }
  return { suggestions, comments, ids: new Set(log.map((env) => env.id)), threads: new Map(layer.threads.map((t) => [t.id, t])) };
}

/** Comments that were written here, or came with the document, and aren't there any more. */
export async function deletedComments(store: ChangeStore, docId: string, now: ReviewLayer): Promise<Comment[]> {
  const [first, log] = await Promise.all([store.getReviewSnapshot(docId, 0), store.getReviewOps(docId)]);
  const there = new Set(now.threads.flatMap((t) => t.comments.map((c) => c.id)));
  return [...withStored(() => recall(docId, first?.layer, log)).comments.values()].filter((c) => !there.has(c.id));
}

/** The envelope as it may be stored, or a ForbiddenError or DeletedError. Without a verified
 *  user nobody's words are checked, only the role. `seen` is there if that depends on the ops
 *  stored before: it holds as long as the one with this serial is the last. */
export async function authoriseReviewOp(
  store: ChangeStore,
  docId: string,
  p: Principal,
  env: ReviewOpEnvelope,
): Promise<{ env: ReviewOpEnvelope; seen?: number }> {
  // An anchor can't refer to a version that does not exist. Editors from before 0.13
  // count their own edits here, which can come out higher.
  const dependsOnSeq = Math.min(Math.max(0, Math.trunc(Number(env.dependsOnSeq)) || 0), (await store.getHead(docId)) ?? 0);
  const { op } = env;
  const canWrite = allows(p, "write");
  if (!canWrite && /Suggestion$/.test(op.type)) throw new ForbiddenError("your role can only comment");
  const user = p.user;
  let seen: { seen?: number } = {};
  const load = async () => {
    const log = await store.getReviewOps(docId);
    seen = { seen: log.at(-1)?.serial ?? 0 };
    const first = (await store.getReviewSnapshot(docId, 0))?.layer;
    return withStored(() => recall(docId, first, log));
  };
  /** Removing what is gone is fine. So is what was stored before and comes again, since the
   *  confirmation got lost, whatever happened to the thread in between. */
  const mustBeThere = ({ threads, ids }: Awaited<ReturnType<typeof load>>): void => {
    if (op.type !== "addComment" && op.type !== "editComment" && op.type !== "setThreadStatus") return;
    if (env.id && ids.has(env.id)) return;
    const thread = threads.get(op.threadId);
    if (!thread || (op.type === "editComment" && !thread.comments.some((c) => c.id === op.commentId))) throw new DeletedError("This comment was deleted.");
  };
  /** Resolved by somebody who hadn't seen the last answer, it is stored with the status that the
   *  thread has: what every version of the editor understands. */
  const asSeen = ({ threads }: Awaited<ReturnType<typeof load>>): ReviewOp => {
    const thread = op.type === "setThreadStatus" ? threads.get(op.threadId) : undefined;
    return op.type === "setThreadStatus" && thread && overlooksAnswer(env, thread) ? { ...op, status: thread.status } : op;
  };
  const pointsToThread = "threadId" in op && op.type !== "removeComment";
  if (!user) {
    if (!canWrite && /^(remove|edit)/.test(op.type)) throw new ForbiddenError("your role can only add comments");
    if (!pointsToThread) return { env: { ...env, dependsOnSeq } };
    const known = await load();
    mustBeThere(known);
    return { env: { ...env, dependsOnSeq, op: asSeen(known) }, ...seen };
  }

  // Most ops add something new of the user's own, or touch nobody's words. Those need
  // no look at the log.
  const claims = op.type === "addSuggestion" ? [op.s.author] : op.type === "addComment" ? [op.c.author] : op.type === "addThread" ? op.t.comments.map((c) => c.author) : [];
  const copies = op.type === "addThread" ? op.t.comments.some((c) => c.copyOf) : op.type === "addComment" && !!op.c.copyOf;
  const simple = canWrite && !pointsToThread && !copies && claims.every((c) => c?.id === user.id);
  const known = simple ? recall(docId, undefined, []) : await load();

  const mine = (c: Comment | undefined): boolean => !c || c.author.id === user.id;
  /** A comment being added. Undoing a removal re-adds what somebody else wrote: that
   *  is put back as they wrote it. So is a copy, pasted with its text; nothing else counts as
   *  one, since nobody is told of a copy. */
  const comment = ({ copyOf, ...c }: Comment): Comment => {
    const old = known.comments.get(c.id);
    const copied = !old && canWrite && copyOf ? known.comments.get(copyOf) : undefined;
    if (copied) return { ...copied, id: c.id, copyOf: copied.id };
    if (mine(old)) return { ...c, author: user };
    if (!canWrite) throw new ForbiddenError("you can only change your own comments");
    return old!;
  };
  /** Removing or replacing a thread does away with every reply in it. */
  const wholeThread = (id: string): void => {
    const others = known.threads.get(id)?.comments.some((c) => !mine(c)) ?? false;
    if (!canWrite && others) throw new ForbiddenError("others have commented in this thread");
  };

  let stamped = asSeen(known);
  switch (op.type) {
    case "addSuggestion": {
      // One that comes back, by an undo or with text that was cut and pasted, stays its author's.
      // Anything else is the sender's, whatever it says.
      const old = known.suggestions.get(op.s.id);
      const same = old?.kind === op.s.kind && old.structural?.op.type === op.s.structural?.op.type;
      stamped = { ...op, s: { ...op.s, author: old && same && old.author.id !== user.id ? old.author : user } };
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
  mustBeThere(known);
  return { env: { ...env, dependsOnSeq, op: stamped, author: user }, ...seen };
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
