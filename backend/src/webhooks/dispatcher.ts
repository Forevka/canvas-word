// Webhook dispatch: the last editor of a document disconnected (see the Broadcaster's
// room-empty debounce), somebody commented, somebody made or decided suggestions.
// Notifies every active, subscribed endpoint, with an HMAC-signed body
// (X-CW-Signature). Every delivery is logged, for the dashboard, and one that failed
// waits in that log to be tried again, by whichever server is there then.

import { createHash, createHmac, randomUUID } from "node:crypto";
import { ALL_WEBHOOK_EVENTS, rangeText, WEBHOOK_EVENT, type Document, type ReviewLayer, type ReviewOpEnvelope, type Suggestion, type UserInfo, type WebhookEvent } from "@cw/shared";
import type { ExportLinks } from "../auth/exportLink";
import { cut } from "../export/plainText";
import { logged, type Report } from "../report";
import { loadWithReview } from "../store/history";
import type { ChangeStore, ClaimedDelivery, DeliveryOutcome, DeliveryRecord, DocumentActivity, DocumentBrief, WebhookRecord } from "../store/ChangeStore";
import { actorOf, commentEvent, suggestionEvents, type CommentEvent } from "./reviewEvents";

export const SESSION_ENDED_EVENT = WEBHOOK_EVENT.SessionEnded;
/** Fired when a comment (or reply) @-mentions one or more users, so a third-party
 *  system can notify them. Embedders subscribe a webhook with this event. */
export const MENTION_EVENT = WEBHOOK_EVENT.CommentMention;
export const TEST_EVENT = WEBHOOK_EVENT.Test;
/** How long an endpoint may take to answer. */
const TIMEOUT_MS = 15_000;
/** How much of a comment, and of the passage it is about, an event quotes. */
const MAX_TEXT = 2000;
const MAX_QUOTE = 500;
const MAX_ATTEMPTS = Number(process.env.WEBHOOK_MAX_ATTEMPTS ?? 6);
// Pauses of 1 s, 5 s, 25 s, 2 min and 10 min: a receiver that is being deployed is back by then.
const WEBHOOK_BACKOFF_BASE_MS = Number(process.env.WEBHOOK_BACKOFF_BASE_MS ?? 1000);
const WEBHOOK_BACKOFF_MAX_MS = Number(process.env.WEBHOOK_BACKOFF_MAX_MS ?? 600_000);
/** How many deliveries one server tries again at the same time. The others stay in the log. */
const MAX_RETRYING = 100;
const MAX_RETRYING_PER_WEBHOOK = 5;
/** So that one customer whose receivers don't answer leaves room for the others. */
const MAX_RETRYING_PER_NAMESPACE = 20;
/** How long to wait when the host can't say whether something may be sent. */
const ASK_AGAIN_MS = 60_000;
/** Longer than a try takes; then another server takes over. */
const LEASE_MS = 4 * TIMEOUT_MS;
/** How often to look for deliveries that a server which is gone left behind. */
const LOOK_MS = 30_000;
/** Something that waited longer, since no server was running, is not worth telling any more. */
const TOO_OLD_MS = 24 * 60 * 60 * 1000;
/** How long requests under way may take when the server is stopped. */
const CLOSE_MS = 2000;

export interface EditorRef {
  id?: string;
  firstName?: string;
  lastName?: string;
}

export interface SessionEndContext {
  namespace: string;
  /** The participant whose disconnect emptied the room, if known. */
  lastEditor?: EditorRef | undefined;
}

const COMMENT_EVENTS: readonly WebhookEvent[] = [
  WEBHOOK_EVENT.CommentCreated, WEBHOOK_EVENT.CommentReplied, WEBHOOK_EVENT.CommentResolved, WEBHOOK_EVENT.CommentReopened, MENTION_EVENT,
];
/** Ops that name no author, from an API key or an open server. */
const NOBODY: UserInfo = { id: "", firstName: "", lastName: "" };
/** Comment ops on one document that are worked out together. */
interface CommentBatch {
  envs: ReviewOpEnvelope[];
  /** Whether the document has been asked for: later ops may not be in what comes. */
  started: boolean;
  looked: Promise<void>;
  told: Promise<void>;
}
const suggestingKey = (namespace: string, docId: string, userId: string): string => JSON.stringify([namespace, docId, userId]);

/** What a `Retry-After` header asks for: seconds, or a date. */
const askedMs = (header: string | null): number => {
  const ms = /^\s*\d+\s*$/.test(header ?? "") ? Number(header) * 1000 : Date.parse(header ?? "") - Date.now();
  return Number.isFinite(ms) ? ms : 0;
};
const pauseMs = (attempts: number, asked: number): number =>
  Math.min(Math.max(WEBHOOK_BACKOFF_BASE_MS * 5 ** (attempts - 1), asked), WEBHOOK_BACKOFF_MAX_MS);
/** Whether another try can go better: the endpoint is away or busy, rather than saying no. */
const isPassing = (status: number): boolean => status >= 500 || status === 408 || status === 429;

const wants = (w: WebhookRecord, event: WebhookEvent): boolean => w.active && (w.events.includes(event) || w.events.includes(ALL_WEBHOOK_EVENTS));
/** The same for the same happening, whoever works it out. */
const eventId = (...what: (string | number)[]): string => createHash("sha256").update(JSON.stringify(what)).digest("hex").slice(0, 32);
const shorten = (text: string, max: number): string => (text.length <= max ? text : `${cut(text, max)}…`);
/** Who did it. Both are empty if nobody is known: a request with an API key that names no author. */
const named = (u: UserInfo | null): { id: string; name: string } => ({ id: u?.id ?? "", name: [u?.firstName, u?.lastName].filter(Boolean).join(" ") });
const idsOf = (people: readonly { id: string }[]): string[] => [...new Set(people.map((p) => p.id))];

export interface WebhookDispatcherOptions {
  report?: Report;
  /** How long somebody has to leave suggestions alone before they are announced. */
  suggestionQuietMs?: number;
  /** See AppOptions. */
  mayDeliver?: MayDeliver;
}
/** Whether webhooks of this namespace may be called now. */
export type MayDeliver = (namespace: string) => boolean | Promise<boolean>;

export class WebhookDispatcher {
  /** Who is working on suggestions, by namespace, document and user. */
  private readonly suggesting = new Map<string, { by: UserInfo | null; timer: ReturnType<typeof setTimeout> }>();
  /** The last batch of comments, by namespace and document. */
  private readonly commenting = new Map<string, CommentBatch>();
  private readonly report: Report;
  private readonly quietMs: number;
  private readonly mayDeliver: MayDeliver | undefined;
  /** What is being sent again right now, by webhook. */
  private readonly retrying = new Map<string, { namespace: string; count: number }>();
  private readonly running = new Set<Promise<unknown>>();
  private readonly stopping = new AbortController();
  private claiming: Promise<void> = Promise.resolve();
  private closed = false;
  private timer: ReturnType<typeof setTimeout> | undefined;
  private wakeAt = Infinity;

  /** @param send how to reach a webhook's URL. A server that lets strangers register
   *  webhooks should pass one that refuses private addresses (see publicFetch). */
  constructor(
    private readonly store: ChangeStore,
    private readonly links: ExportLinks,
    private readonly send: typeof fetch = fetch,
    opts: WebhookDispatcherOptions = {},
  ) {
    this.report = opts.report ?? logged;
    this.quietMs = opts.suggestionQuietMs ?? 120_000;
    this.mayDeliver = opts.mayDeliver;
    this.wake(1000); // for what the last run left
  }

  /** Build + send the session-ended notification. Safe to call fire-and-forget;
   *  it swallows its own errors (delivery failures are logged to the store). */
  async onSessionEnded(docId: string, ctx: SessionEndContext): Promise<void> {
    await this.track(Promise.all([this.sessionEnded(docId, ctx), this.tellSuggestions(ctx.namespace, docId)]));
  }

  private async sessionEnded(docId: string, ctx: SessionEndContext): Promise<void> {
    try {
      const store = this.store.scoped(ctx.namespace);
      const activity = await store.getActivity(docId);
      // Nothing to notify about if the doc is missing or saw no edits this life.
      if (!activity || activity.entries.length === 0) return;

      const subscribed = (await store.listWebhooks()).filter((w) => wants(w, SESSION_ENDED_EVENT));
      if (subscribed.length === 0) return;

      const [title, now] = await Promise.all([store.getDocumentTitle(docId), loadWithReview(store, docId)]);
      if (!now) return;
      const { review } = now;
      const editors = dedupeEditors(activity);
      const payload = {
        id: randomUUID(),
        event: SESSION_ENDED_EVENT,
        docId,
        title,
        version: now.version,
        editors,
        lastEditor: ctx.lastEditor ?? editors[0] ?? null,
        // Track-changes + comments state at session end (overlay, not the doc).
        review: {
          suggestionCount: review.suggestions.length,
          openThreadCount: review.threads.filter((t) => t.status === "open").length,
          suggestions: review.suggestions,
          threads: review.threads,
        },
        downloadUrls: {
          docx: this.links.sign(ctx.namespace, docId, "docx"),
          pdf: this.links.sign(ctx.namespace, docId, "pdf"),
        },
        ts: Date.now(),
      };
      const body = JSON.stringify(payload);
      await Promise.all(subscribed.map((w) => this.deliver(store, ctx.namespace, w, docId, SESSION_ENDED_EVENT, body)));
    } catch {
      // Never let webhook dispatch take down the connection handler.
    }
  }

  /** Tell subscribers what an op that has just been stored, for the first time, did to a
   *  comment thread. Fire-and-forget; swallows its own errors. What comes while the document
   *  is being read for others waits, and is then worked out with one more look at it. */
  onReviewOp(docId: string, namespace: string, env: ReviewOpEnvelope): Promise<void> {
    if (!env.id || !/^(addThread|addComment|setThreadStatus)$/.test(env.op.type)) return Promise.resolve();
    const key = JSON.stringify([namespace, docId]);
    const last = this.commenting.get(key);
    if (last && !last.started) {
      last.envs.push(env);
      return last.told;
    }
    const batch = { envs: [env], started: false } as CommentBatch;
    const work = (async () => {
      await last?.looked;
      batch.started = true;
      return this.lookAtComments(docId, namespace, batch.envs);
    })();
    batch.looked = work.then(() => {
      if (this.commenting.get(key) === batch) this.commenting.delete(key);
    });
    batch.told = this.track(work.then((tell) => tell?.()));
    this.commenting.set(key, batch);
    return batch.told;
  }

  /** What there is to say about these ops; calling the result says it. */
  private async lookAtComments(docId: string, namespace: string, envs: readonly ReviewOpEnvelope[]): Promise<(() => Promise<void>) | undefined> {
    try {
      const store = this.store.scoped(namespace);
      const hooks = (await store.listWebhooks()).filter((w) => COMMENT_EVENTS.some((e) => wants(w, e)));
      if (hooks.length === 0) return;
      const [first, log] = await Promise.all([store.getReviewSnapshot(docId, 0), store.getReviewOps(docId)]);
      const known = envs.flatMap((env) => {
        const what = commentEvent(first?.layer, log, env.id!);
        return what ? [{ env, what }] : [];
      });
      if (known.length === 0) return;
      const [about, now] = await Promise.all([store.getBrief(docId), loadWithReview(store, docId)]);
      if (!about || !now) return;
      const said = known.flatMap(({ env, what }) => this.aboutComment(docId, about, now, env, what));
      return async () => void (await Promise.all(said.map(([event, id, payload]) => this.toAll(store, namespace, hooks, docId, event, id, payload))));
    } catch (e) {
      this.report("could not tell webhooks about a comment", e);
    }
  }

  private aboutComment(
    docId: string, about: DocumentBrief, now: { doc: Document; review: ReviewLayer }, env: ReviewOpEnvelope, what: CommentEvent,
  ): [event: WebhookEvent, id: string, payload: object][] {
    const { event, threadId, comment, participants } = what;
    const text = comment.body.map((r) => r.text).join("");
    const isNew = event === WEBHOOK_EVENT.CommentCreated || event === WEBHOOK_EVENT.CommentReplied;
    const mentions = isNew ? (comment.mentions ?? []) : [];
    const anchor = now.review.threads.find((t) => t.id === threadId)?.anchor;
    const by = env.author ?? (isNew ? comment.author : null);
    const common = {
      docId,
      title: about.title,
      createdBy: about.createdBy,
      threadId,
      commentId: comment.id,
      by: named(by),
      text: shorten(text, MAX_TEXT),
      quote: anchor ? shorten(rangeText(now.doc, { anchor: anchor.start, focus: anchor.end }), MAX_QUOTE) : "",
      participants,
      mentions: idsOf(mentions),
      ts: Date.now(),
    };
    const events: [WebhookEvent, object][] = [[event, common]];
    if (mentions.length > 0) {
      // `author`, `body` and whole people in `mentions` are what this event has always had.
      events.push([MENTION_EVENT, { ...common, author: comment.author, body: text, mentions }]);
    }
    return events.map(([e, payload]) => [e, eventId(e, docId, env.id!), payload]);
  }

  /** To be called before an op on a suggestion is stored: whatever comes from now on is
   *  something to tell. */
  async beforeSuggestion(docId: string, namespace: string, env: ReviewOpEnvelope, store = this.store.scoped(namespace)): Promise<void> {
    const user = actorOf(env)?.id ?? "";
    if (this.suggesting.has(suggestingKey(namespace, docId, user))) return;
    // Losing an event is better than refusing an edit.
    await store.openReviewBatch(docId, user).catch((e: unknown) => this.report("could not note a suggestion", e));
  }

  /** An op on a suggestion was stored. Every key makes one, so it is told once its author
   *  has stopped, or the session ends. */
  onSuggestion(docId: string, namespace: string, env: ReviewOpEnvelope): void {
    this.wait(namespace, docId, actorOf(env));
  }

  /** Somebody edited the document. If they are writing a suggestion, they still are. */
  onChange(docId: string, namespace: string, userId: string | undefined): void {
    const known = this.suggesting.get(suggestingKey(namespace, docId, userId ?? ""));
    if (known) this.wait(namespace, docId, known.by);
  }

  private wait(namespace: string, docId: string, by: UserInfo | null): void {
    const key = suggestingKey(namespace, docId, by?.id ?? "");
    clearTimeout(this.suggesting.get(key)?.timer);
    const timer = setTimeout(() => {
      this.suggesting.delete(key);
      void this.track(this.tellSuggestions(namespace, docId, by ?? NOBODY));
    }, this.quietMs);
    timer.unref();
    this.suggesting.set(key, { by, timer });
  }

  /** Announce what one user, or everybody, did with suggestions since the last time. */
  private async tellSuggestions(namespace: string, docId: string, user?: UserInfo): Promise<void> {
    const names = new Map(user ? [[user.id, user]] : []);
    if (!user) {
      for (const [key, { by, timer }] of this.suggesting) {
        const [ns, doc] = JSON.parse(key) as [string, string];
        if (ns !== namespace || doc !== docId) continue;
        clearTimeout(timer);
        this.suggesting.delete(key);
        if (by) names.set(by.id, by);
      }
    }
    try {
      const store = this.store.scoped(namespace);
      const batches = await store.claimReviewBatches(docId, user?.id);
      if (batches.length === 0) return;
      const { SuggestionCreated, SuggestionResolved } = WEBHOOK_EVENT;
      const hooks = (await store.listWebhooks()).filter((w) => wants(w, SuggestionCreated) || wants(w, SuggestionResolved));
      if (hooks.length === 0) return;
      const [first, log, now, about] = await Promise.all([store.getReviewSnapshot(docId, 0), store.getReviewOps(docId), loadWithReview(store, docId), store.getBrief(docId)]);
      if (!now || !about) return;
      const open = new Set(now.review.suggestions.map((s) => s.id));
      await Promise.all(
        batches.map(async (batch) => {
          const { created, resolved } = suggestionEvents(first?.layer, log, batch, open);
          const { id } = batch.user;
          const by = named(names.get(id) ?? batch.user);
          const tell = (event: WebhookEvent, suggestions: readonly Suggestion[]): Promise<unknown> =>
            this.toAll(store, namespace, hooks, docId, event, eventId(event, docId, id, batch.after, batch.upTo), {
              docId, title: about.title, createdBy: about.createdBy, by, count: suggestions.length, authors: idsOf(suggestions.map((s) => s.author)), ts: Date.now(),
            });
          if (created.length > 0) await tell(SuggestionCreated, created);
          if (resolved.length > 0) await tell(SuggestionResolved, resolved);
        }),
      );
    } catch (e) {
      this.report("could not tell webhooks about suggestions", e);
    }
  }

  /** Stop. What people didn't finish is told with the end of the next session. Requests
   *  under way get a moment; the others wait in the log for the next server. */
  async close(): Promise<void> {
    this.closed = true;
    clearTimeout(this.timer);
    for (const { timer } of this.suggesting.values()) clearTimeout(timer);
    this.suggesting.clear();
    const stop = setTimeout(() => this.stopping.abort(), CLOSE_MS);
    while (this.running.size > 0) await Promise.allSettled(this.running);
    clearTimeout(stop);
    this.stopping.abort();
  }

  private track<T>(work: Promise<T>): Promise<T> {
    this.running.add(work);
    const done = (): void => void this.running.delete(work);
    work.then(done, done);
    return work;
  }

  private async toAll(store: ChangeStore, namespace: string, hooks: readonly WebhookRecord[], docId: string, event: WebhookEvent, id: string, payload: object): Promise<void> {
    const body = JSON.stringify({ id, event, ...payload });
    // One that is deleted meanwhile can't log its delivery. The others are to hear all the same.
    const lost = (e: unknown): void => this.report("could not log a webhook delivery", e);
    await Promise.all(hooks.filter((w) => wants(w, event)).map((w) => this.deliver(store, namespace, w, docId, event, body).catch(lost)));
  }

  /** Send a test event, once, whether or not the webhook is active. Null if there is no
   *  such webhook. */
  async sendTest(namespace: string, webhookId: string): Promise<DeliveryRecord | null> {
    const store = this.store.scoped(namespace);
    const w = (await store.listWebhooks()).find((w) => w.id === webhookId);
    return w ? this.deliver(store, namespace, w, null, TEST_EVENT, JSON.stringify({ event: TEST_EVENT, webhookId, ts: Date.now() }), false) : null;
  }

  /** Send a past delivery again, once. Null if it is unknown or no longer kept. */
  async resend(namespace: string, deliveryId: string): Promise<DeliveryRecord | null> {
    const store = this.store.scoped(namespace);
    const d = await store.getDelivery(deliveryId);
    const w = d?.body ? (await store.listWebhooks()).find((w) => w.id === d.webhookId) : undefined;
    if (!d?.body || !w) return null;
    const sent = await this.deliver(store, namespace, w, d.docId, d.event, d.body, false);
    // Then it needn't be tried again by itself.
    if (d.retryAt !== null && sent.status === "success") await store.updateDelivery(d.id, d);
    return sent;
  }

  /** The first try. If it fails and `again` is set, the log says when the next one is. */
  private async deliver(store: ChangeStore, namespace: string, webhook: WebhookRecord, docId: string | null, event: string, body: string, again = true): Promise<DeliveryRecord> {
    const outcome = await this.attempt(namespace, webhook, event, body, 0);
    if (!again) outcome.retryInMs = null;
    const sent = await store.recordDelivery({ webhookId: webhook.id, docId, event, body, ...outcome });
    if (outcome.retryInMs != null) this.wake(outcome.retryInMs);
    return sent;
  }

  private async attempt(namespace: string, { url, secret }: WebhookRecord, event: string, body: string, before: number): Promise<DeliveryOutcome> {
    const attempts = before + 1;
    const headers = {
      "content-type": "application/json",
      "x-cw-signature": "sha256=" + createHmac("sha256", secret).update(body).digest("hex"),
      "x-cw-event": event,
    };
    const failed = (responseCode: number | null, lastError: string, asked: number): DeliveryOutcome =>
      ({ status: "failed", responseCode, attempts, lastError, retryInMs: attempts < MAX_ATTEMPTS ? pauseMs(attempts, asked) : null });
    try {
      const may = await this.allowed(namespace);
      if (may === false) return { status: "failed", responseCode: null, attempts: before, lastError: "not sent: webhooks are held back here" };
      if (may === undefined) return { ...failed(null, "not sent yet: could not find out whether it may be", 0), attempts: before, retryInMs: ASK_AGAIN_MS };
      const res = await this.send(url, { method: "POST", headers, body, signal: AbortSignal.any([AbortSignal.timeout(TIMEOUT_MS), this.stopping.signal]) });
      await res.body?.cancel();
      if (res.ok) return { status: "success", responseCode: res.status, attempts, lastError: null };
      const outcome = failed(res.status, `HTTP ${res.status}`, askedMs(res.headers.get("retry-after")));
      return isPassing(res.status) ? outcome : { ...outcome, retryInMs: null };
    } catch (e) {
      // Our doing, so it doesn't count.
      if (this.stopping.signal.aborted) return { ...failed(null, "the server was stopped", 0), attempts: Math.max(before, 1), retryInMs: 0 };
      return failed(null, e instanceof Error ? e.message : String(e), 0);
    }
  }

  /** What the host says about this namespace; undefined if it can't say. */
  private async allowed(namespace: string): Promise<boolean | undefined> {
    if (!this.mayDeliver) return true;
    const { signal } = this.stopping;
    signal.throwIfAborted();
    let giveUp = (_why?: unknown): void => undefined;
    const tooLong = new Promise<never>((_, reject) => (giveUp = reject));
    const stopped = (): void => giveUp(signal.reason);
    const timer = setTimeout(() => giveUp(new Error("mayDeliver takes too long")), TIMEOUT_MS);
    signal.addEventListener("abort", stopped);
    try {
      const may: unknown = await Promise.race([this.mayDeliver(namespace), tooLong]);
      if (typeof may !== "boolean") throw new Error("mayDeliver has to answer true or false");
      return may;
    } catch (e) {
      if (signal.aborted) throw e;
      this.report("could not ask whether webhooks may be sent", e);
      return undefined;
    } finally {
      clearTimeout(timer);
      signal.removeEventListener("abort", stopped);
    }
  }

  // ---- trying again --------------------------------------------------------------

  /** Look for deliveries to try again in `ms`, or sooner. */
  private wake(ms: number): void {
    // A moment later, so that it is due by the database's clock too.
    const at = Date.now() + ms + 50;
    if (this.closed || at >= this.wakeAt) return;
    clearTimeout(this.timer);
    this.wakeAt = at;
    this.timer = setTimeout(() => {
      this.wakeAt = Infinity;
      this.claiming = this.track(this.claiming.then(() => this.retryDue()));
    }, at - Date.now());
    this.timer.unref();
  }

  private async retryDue(): Promise<void> {
    if (this.closed) return;
    let nextInMs: number | null = null;
    try {
      const running = [...this.retrying].map(([webhookId, r]) => ({ webhookId, ...r }));
      const limit = MAX_RETRYING - running.reduce((n, r) => n + r.count, 0);
      if (limit <= 0) return;
      const claimed = await this.store.claimRetries({ limit, running, perWebhook: MAX_RETRYING_PER_WEBHOOK, perNamespace: MAX_RETRYING_PER_NAMESPACE, leaseMs: LEASE_MS });
      nextInMs = claimed.nextInMs;
      for (const id of new Set(claimed.due.map((d) => d.webhookId))) {
        const mine = claimed.due.filter((d) => d.webhookId === id);
        this.retrying.set(id, { namespace: mine[0]!.namespace, count: mine.length });
        void this.track(Promise.all(mine.map((d) => this.retry(d)))).then(() => {
          this.retrying.delete(id);
          this.wake(0); // it may have more, and so may its namespace
        });
      }
    } catch (e) {
      this.report("could not look for webhook deliveries to try again", e);
    } finally {
      this.wake(Math.min(Math.max(nextInMs ?? LOOK_MS, 100), LOOK_MS));
    }
  }

  private async retry(d: ClaimedDelivery): Promise<void> {
    try {
      const store = this.store.scoped(d.namespace);
      const wanted = wants(d.webhook, d.event as WebhookEvent) && Date.now() - d.createdAt < TOO_OLD_MS && (d.docId === null || (await store.hasDocument(d.docId)));
      const outcome = d.body !== null && wanted ? await this.attempt(d.namespace, d.webhook, d.event, d.body, d.attempts) : { ...d, retryInMs: null };
      await store.updateDelivery(d.id, outcome, d.retryAt);
      if (outcome.retryInMs != null) this.wake(outcome.retryInMs);
    } catch (e) {
      this.report("could not log a webhook delivery", e); // tried again when the lease is over
    }
  }
}

/** Distinct authors (by user id) in most-recent-first order, with display names. */
function dedupeEditors(activity: DocumentActivity): EditorRef[] {
  const seen = new Map<string, EditorRef>();
  for (const e of activity.entries) {
    if (e.userId && !seen.has(e.userId)) {
      seen.set(e.userId, { id: e.userId, firstName: e.firstName, lastName: e.lastName });
    }
  }
  return [...seen.values()];
}
