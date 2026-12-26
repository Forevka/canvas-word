// The one way a change, a comment or a suggestion gets into a document, whichever
// transport brought it: checked, stored, and broadcast. Changes are broadcast in the
// order the store gave them.
import { randomUUID } from "node:crypto";
import type { WebSocket } from "ws";
import { blockExists, canCite, definitionOps, isPossibleOp, locateParagraph, mappersOf, mapReviewOpAnchors, placeBlocks, transformOps, type Change, type ReviewOpEnvelope } from "@cw/shared";
import type { Principal } from "../auth/access";
import { authoriseChange, authoriseReviewOp, DeletedError, mediaIdsIn } from "../auth/authorship";
import type { ChangeStore } from "../store/ChangeStore";
import { checkpoint, CHECKPOINT_EVERY, CHECKPOINT_OPS, loadDocument } from "../store/history";
import { storable } from "../store/storable";
import type { WebhookDispatcher } from "../webhooks/dispatcher";
import type { Broadcaster } from "./Broadcaster";

/** A request the server understood and won't carry out. */
export class RefusedError extends Error {
  constructor(
    readonly statusCode: 400 | 409,
    message: string,
  ) {
    super(message);
  }
}

/** Reject what could never have come from an editor, of any version. Whether an op fits the
 *  document isn't checked: one that doesn't does nothing (see shared tryApplyEdit). */
function validate(change: Change): void {
  const ok =
    typeof change.id === "string" && change.id.length > 0 && change.id.length <= 200 &&
    typeof change.siteId === "string" &&
    Number.isInteger(change.baseVersion) && change.baseVersion >= 0 &&
    Array.isArray(change.ops) &&
    change.ops.every((op) => op !== null && typeof op === "object" && typeof op.type === "string" && isPossibleOp(op));
  if (!ok) throw new RefusedError(400, "malformed change");
}

/** Documents whose last checkpoint is remembered. For others only the regular ones count. */
const REMEMBERED = 1_000;
/** How many changes a late comment is moved past before others get their turn. */
const STRETCH = 100;

export class Documents {
  /** The last queued work per document, for its changes and for its comments. */
  private readonly queues = new Map<string, Promise<unknown>>();
  /** Per document, the last checkpoint written here and the ops stored here since. */
  private readonly since = new Map<string, { version: number; ops: number }>();

  constructor(
    private readonly store: ChangeStore,
    private readonly bcast: Broadcaster,
    private readonly dispatcher: WebhookDispatcher,
  ) {}

  /** Store a change and send it to the room. `repeated` means it was stored before:
   *  the room has seen it, and only its sender still needs the confirmation. */
  submit(docId: string, p: Principal, change: Change): Promise<{ change: Change; repeated: boolean }> {
    return this.inOrder(docId, async () => {
      validate(change);
      const store = this.store.scoped(p.namespace);
      const checked = authoriseChange(p, storable(change));
      const head = await store.getHead(docId);
      if (head !== null && change.baseVersion > head) {
        throw new RefusedError(409, "the change was made on a version this server does not have");
      }
      // Whoever may not see the history doesn't have the sources of deleted citations. If they
      // need one all the same, as in a list of all sources, everybody has to get it.
      if (p.history === false && change.ops.some(canCite)) {
        const now = await loadDocument(store, docId);
        const ops = (now ? definitionOps(now.doc, change.ops) : []).filter((op) => op.type === "setSource");
        if (now && ops.length > 0) {
          const lost = await store.appendChange(docId, { id: randomUUID(), docId, baseVersion: now.version, siteId: "server", origin: "command", ts: Date.now(), ops });
          this.bcast.publish(p.namespace, docId, lost);
          this.countTowardsCheckpoint(store, docId, lost);
        }
      }
      const accepted = await store.appendChange(docId, await this.placed(store, docId, checked));
      const repeated = head !== null && accepted.seq! < head;
      // It is in the log now, so the room hears of it whatever happens next.
      if (!repeated) {
        this.bcast.publish(p.namespace, docId, accepted);
        this.dispatcher.onChange(docId, p.namespace, accepted.userId);
        this.countTowardsCheckpoint(store, docId, accepted);
      }
      // Clients of an open server upload images outside any document; connect them here.
      // On a resend too: the first attempt may have failed at exactly this point.
      if (p.open) await store.linkMedia(docId, mediaIdsIn(change.ops));
      return { change: accepted, repeated };
    });
  }

  /** The change on top of the newest version, if it has new blocks and others have changed the
   *  document meanwhile. Only the document tells at which index their neighbours are now. */
  private async placed(store: ChangeStore, docId: string, change: Change): Promise<Change> {
    if (!change.ops.some((op) => op.type === "insertBlock")) return change;
    if (change.baseVersion >= ((await store.getHead(docId)) ?? 0)) return change;
    const now = await loadDocument(store, docId);
    if (!now) return change;
    const since = (await store.getChanges(docId, change.baseVersion, now.version)).flatMap((c) => c.ops);
    return { ...change, baseVersion: now.version, ops: placeBlocks(now.doc, transformOps(change.ops, since, "right")) };
  }

  private countTowardsCheckpoint(store: ChangeStore, docId: string, { seq, ops }: Change): void {
    const { version = 0, ops: before = 0 } = this.since.get(docId) ?? {};
    const due = before + ops.length >= CHECKPOINT_OPS || (seq! + 1) % CHECKPOINT_EVERY === 0;
    this.remember(docId, version, due ? 0 : before + ops.length);
    // Before the next change, or a burst of large ones would be replayed over and over.
    if (due) void this.inOrder(docId, async () => this.remember(docId, (await checkpoint(store, docId)) ?? version, 0));
  }

  private remember(docId: string, version: number, ops: number): void {
    this.since.delete(docId); // so that the first one is the longest untouched
    this.since.set(docId, { version, ops });
    if (this.since.size > REMEMBERED) this.since.delete(this.since.keys().next().value!);
  }

  /** Store an op on a comment or suggestion, and tell the room (except the sender, who has
   *  it) and the webhooks. One that was stored before is not told again. One at a time, so
   *  that nobody replies to a thread that is just being deleted. */
  async review(docId: string, p: Principal, env: ReviewOpEnvelope, sender?: WebSocket): Promise<void> {
    if (typeof env.op?.type !== "string" || !isPossibleOp(env.op)) throw new RefusedError(400, "malformed comment or suggestion");
    const store = this.store.scoped(p.namespace);
    let op = storable(env.id ? env : { ...env, id: randomUUID() }); // events refer to the id
    // Somebody who was away for a day may have many of these, and each takes a while. Nobody
    // else waits for that, and only one of a document is worked on.
    if (!(op.dependsOnSeq >= (await this.recent(store, docId)))) {
      op = await this.inOrder(`${docId} late`, async () => this.upToDate(store, docId, (await authoriseReviewOp(store, docId, p, op)).env));
    }
    return this.inOrder(`${docId} review`, () => this.reviewNow(store, docId, p, op, sender));
  }

  private async reviewNow(store: ChangeStore, docId: string, p: Principal, env: ReviewOpEnvelope, sender?: WebSocket): Promise<void> {
    const { env: checked, seen } = await authoriseReviewOp(store, docId, p, env);
    const review = await this.upToDate(store, docId, checked);
    const suggestion = /Suggestion$/.test(review.op.type);
    if (suggestion) await this.dispatcher.beforeSuggestion(docId, p.namespace, review);
    const stored = await store.appendReviewOp(docId, review, seen);
    if (stored === null) return this.reviewNow(store, docId, p, env, sender); // another process was faster
    if (!stored) return;
    this.bcast.publishReview(p.namespace, docId, review, sender);
    if (suggestion) this.dispatcher.onSuggestion(docId, p.namespace, review);
    else void this.dispatcher.onReviewOp(docId, p.namespace, review);
  }

  /** An op from before the last checkpoint, moved to where its text is now. As it is,
   *  everybody who opens the document would have to replay all changes since. */
  private async upToDate(store: ChangeStore, docId: string, env: ReviewOpEnvelope): Promise<ReviewOpEnvelope> {
    const from = await this.recent(store, docId);
    if (env.dependsOnSeq >= from) return env;
    let { op } = env;
    if (op.type !== "addSuggestion" && op.type !== "addThread" && op.type !== "growSuggestion") return { ...env, dependsOnSeq: from };
    let at = env.dependsOnSeq;
    for (let more = true; more; ) {
      const changes = await store.getChanges(docId, at, at + STRETCH);
      for (const m of mappersOf(changes.flatMap((c) => c.ops))) op = mapReviewOpAnchors(op, m) as typeof op;
      at += changes.length;
      more = changes.length === STRETCH;
    }
    const ends = op.type === "growSuggestion" ? [op.end] : Object.values(op.type === "addThread" ? op.t.anchor : op.s.anchor);
    const now = await loadDocument(store, docId);
    if (now && !ends.every((p) => locateParagraph(now.doc, p.blockId) || blockExists(now.doc, p.blockId))) {
      // A resend was stored while its text was still there.
      if (!(await store.getReviewOps(docId)).some((known) => known.id === env.id)) throw new DeletedError("The text this belongs to was deleted.");
    }
    return { ...env, op, dependsOnSeq: at };
  }

  /** The version of the last checkpoint, as far as is known here. */
  private async recent(store: ChangeStore, docId: string): Promise<number> {
    const head = (await store.getHead(docId)) ?? 0;
    return Math.max(Math.min(this.since.get(docId)?.version ?? 0, head), head - (head % CHECKPOINT_EVERY));
  }

  /** Run work on one document at a time. Without this, two changes stored one after
   *  the other could be broadcast the other way round. */
  private inOrder<T>(key: string, work: () => Promise<T>): Promise<T> {
    const run = (this.queues.get(key) ?? Promise.resolve()).then(work, work);
    const settled = run.catch(() => undefined).finally(() => {
      if (this.queues.get(key) === settled) this.queues.delete(key);
    });
    this.queues.set(key, settled);
    return run;
  }

  /** Resolves when everything accepted so far is stored. */
  async idle(): Promise<void> {
    await Promise.all(this.queues.values());
  }
}
