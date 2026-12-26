// The one way a change, a comment or a suggestion gets into a document, whichever
// transport brought it: checked, stored, and broadcast. Changes are broadcast in the
// order the store gave them.
import { randomUUID } from "node:crypto";
import type { WebSocket } from "ws";
import type { Change, ReviewOpEnvelope } from "@cw/shared";
import type { Principal } from "../auth/access";
import { authoriseChange, authoriseReviewOp, mediaIdsIn } from "../auth/authorship";
import type { ChangeStore } from "../store/ChangeStore";
import { maybeCheckpoint } from "../store/history";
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

/** Reject what could never have come from an editor. Ops are not checked in detail:
 *  one that does not fit the document does nothing (see shared tryApplyEdit). */
function validate(change: Change): void {
  const ok =
    typeof change.id === "string" && change.id.length > 0 && change.id.length <= 200 &&
    typeof change.siteId === "string" &&
    Number.isInteger(change.baseVersion) && change.baseVersion >= 0 &&
    Array.isArray(change.ops) &&
    change.ops.every((op) => op !== null && typeof op === "object" && typeof op.type === "string") &&
    // Replaces everything, so a hollow one would leave no document at all.
    change.ops.every((op) => op.type !== "setDocument" || (Array.isArray(op.doc?.blocks) && typeof op.doc.section === "object"));
  if (!ok) throw new RefusedError(400, "malformed change");
}

export class Documents {
  /** The last queued work per document, for its changes and for its comments. */
  private readonly queues = new Map<string, Promise<unknown>>();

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
      const checked = authoriseChange(p, change);
      const head = await store.getHead(docId);
      if (head !== null && change.baseVersion > head) {
        throw new RefusedError(409, "the change was made on a version this server does not have");
      }
      const accepted = await store.appendChange(docId, checked);
      const repeated = head !== null && accepted.seq! < head;
      // It is in the log now, so the room hears of it whatever happens next.
      if (!repeated) {
        this.bcast.publish(p.namespace, docId, accepted);
        this.dispatcher.onChange(docId, p.namespace, accepted.userId);
        void maybeCheckpoint(store, docId, accepted.seq!);
      }
      // Clients of an open server upload images outside any document; connect them here.
      // On a resend too: the first attempt may have failed at exactly this point.
      if (p.open) await store.linkMedia(docId, mediaIdsIn(change.ops));
      return { change: accepted, repeated };
    });
  }

  /** Store an op on a comment or suggestion, and tell the room (except the sender, who has
   *  it) and the webhooks. One that was stored before is not told again. One at a time, so
   *  that nobody replies to a thread that is just being deleted. */
  review(docId: string, p: Principal, env: ReviewOpEnvelope, sender?: WebSocket): Promise<void> {
    return this.inOrder(`${docId} review`, () => this.reviewNow(docId, p, env, sender));
  }

  private async reviewNow(docId: string, p: Principal, env: ReviewOpEnvelope, sender?: WebSocket): Promise<void> {
    const store = this.store.scoped(p.namespace);
    const checked = await authoriseReviewOp(store, docId, p, env);
    const review = checked.id ? checked : { ...checked, id: randomUUID() }; // events refer to it
    const suggestion = /Suggestion$/.test(review.op.type);
    if (suggestion) await this.dispatcher.beforeSuggestion(docId, p.namespace, review);
    if (!(await store.appendReviewOp(docId, review))) return;
    this.bcast.publishReview(p.namespace, docId, review, sender);
    if (suggestion) this.dispatcher.onSuggestion(docId, p.namespace, review);
    else void this.dispatcher.onReviewOp(docId, p.namespace, review);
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
