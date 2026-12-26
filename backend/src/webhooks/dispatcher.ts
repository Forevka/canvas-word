// Webhook dispatch: the last editor of a document disconnected (see the Broadcaster's
// room-empty debounce), somebody commented, somebody made or decided suggestions.
// Notifies every active, subscribed endpoint, with an HMAC-signed body
// (X-CW-Signature) and bounded retries. Every attempt cluster is logged so the
// dashboard can show delivery history.

import { createHash, createHmac, randomUUID } from "node:crypto";
import { ALL_WEBHOOK_EVENTS, rangeText, WEBHOOK_EVENT, type ReviewOpEnvelope, type Suggestion, type UserInfo, type WebhookEvent } from "@cw/shared";
import type { ExportLinks } from "../auth/exportLink";
import { cut } from "../export/plainText";
import { logged, type Report } from "../report";
import { loadWithReview } from "../store/history";
import type { ChangeStore, DeliveryRecord, DocumentActivity, WebhookRecord } from "../store/ChangeStore";
import { actorOf, commentEvent, person, suggestionEvents } from "./reviewEvents";

export const SESSION_ENDED_EVENT = WEBHOOK_EVENT.SessionEnded;
/** Fired when a comment (or reply) @-mentions one or more users, so a third-party
 *  system can notify them. Embedders subscribe a webhook with this event. */
export const MENTION_EVENT = WEBHOOK_EVENT.CommentMention;
export const TEST_EVENT = WEBHOOK_EVENT.Test;
/** How long an endpoint may take to answer. */
const TIMEOUT_MS = 15_000;
/** How much of a comment, and of the passage it is about, an event quotes. */
const MAX_TEXT = 2000;
const MAX_PASSAGE = 500;
const MAX_ATTEMPTS = Number(process.env.WEBHOOK_MAX_ATTEMPTS ?? 3);
// Retry backoff: base doubles each attempt, capped. Env-overridable like the others.
const WEBHOOK_BACKOFF_BASE_MS = Number(process.env.WEBHOOK_BACKOFF_BASE_MS ?? 1000);
const WEBHOOK_BACKOFF_MAX_MS = Number(process.env.WEBHOOK_BACKOFF_MAX_MS ?? 8000);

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
const suggestingKey = (namespace: string, docId: string, userId: string): string => JSON.stringify([namespace, docId, userId]);

const delay = (ms: number): Promise<void> => new Promise((r) => setTimeout(r, ms));
const backoffMs = (attempt: number): number =>
  Math.min(WEBHOOK_BACKOFF_BASE_MS * 2 ** (attempt - 1), WEBHOOK_BACKOFF_MAX_MS);

const wants = (w: WebhookRecord, event: WebhookEvent): boolean => w.active && (w.events.includes(event) || w.events.includes(ALL_WEBHOOK_EVENTS));
/** The same for the same happening, whoever works it out. */
const eventId = (...what: (string | number)[]): string => createHash("sha256").update(JSON.stringify(what)).digest("hex").slice(0, 32);
const quote = (text: string, max: number): string => (text.length <= max ? text : `${cut(text, max)}…`);
/** Each person once, with how many of these suggestions are theirs. */
const tally = (suggestions: readonly Suggestion[]): (UserInfo & { count: number })[] => {
  const people = new Map<string, UserInfo & { count: number }>();
  for (const { author } of suggestions) people.set(author.id, { ...person(author), count: (people.get(author.id)?.count ?? 0) + 1 });
  return [...people.values()];
};

export interface WebhookDispatcherOptions {
  report?: Report;
  /** How long somebody has to leave suggestions alone before they are announced. */
  suggestionQuietMs?: number;
}

export class WebhookDispatcher {
  /** Who is working on suggestions, by namespace, document and user. */
  private readonly suggesting = new Map<string, { by: UserInfo | null; timer: ReturnType<typeof setTimeout> }>();
  private readonly report: Report;
  private readonly quietMs: number;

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
  }

  /** Build + send the session-ended notification. Safe to call fire-and-forget;
   *  it swallows its own errors (delivery failures are logged to the store). */
  async onSessionEnded(docId: string, ctx: SessionEndContext): Promise<void> {
    await Promise.all([this.sessionEnded(docId, ctx), this.tellSuggestions(ctx.namespace, docId)]);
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
      await Promise.all(subscribed.map((w) => this.deliver(store, w, docId, SESSION_ENDED_EVENT, body)));
    } catch {
      // Never let webhook dispatch take down the connection handler.
    }
  }

  /** Tell subscribers what an op that has just been stored, for the first time, did to a
   *  comment thread. Fire-and-forget; swallows its own errors. */
  async onReviewOp(docId: string, namespace: string, env: ReviewOpEnvelope): Promise<void> {
    if (!env.id || !/^(addThread|addComment|setThreadStatus)$/.test(env.op.type)) return;
    try {
      const store = this.store.scoped(namespace);
      const hooks = (await store.listWebhooks()).filter((w) => COMMENT_EVENTS.some((e) => wants(w, e)));
      if (hooks.length === 0) return;
      const [first, log] = await Promise.all([store.getReviewSnapshot(docId, 0), store.getReviewOps(docId)]);
      const what = commentEvent(first?.layer, log, env.id);
      if (!what) return;
      const [about, now] = await Promise.all([store.getBrief(docId), loadWithReview(store, docId)]);
      if (!about || !now) return;
      const { event, threadId, comment, participants } = what;
      const text = comment.body.map((r) => r.text).join("");
      const isNew = event === WEBHOOK_EVENT.CommentCreated || event === WEBHOOK_EVENT.CommentReplied;
      const mentions = isNew ? (comment.mentions ?? []).map(person) : [];
      const anchor = now.review.threads.find((t) => t.id === threadId)?.anchor;
      const by = env.author ?? (isNew ? comment.author : null);
      const common = {
        docId,
        title: about.title,
        createdBy: about.createdBy,
        threadId,
        commentId: comment.id,
        by: by && person(by),
        text: quote(text, MAX_TEXT),
        passage: anchor ? quote(rangeText(now.doc, { anchor: anchor.start, focus: anchor.end }), MAX_PASSAGE) : "",
        participants,
        mentions,
        ts: Date.now(),
      };
      const events: [WebhookEvent, object][] = [[event, common]];
      if (mentions.length > 0) {
        // `author` and `body` are what this event has always had.
        events.push([MENTION_EVENT, { ...common, author: comment.author, body: text }]);
      }
      await Promise.all(events.map(([e, payload]) => this.toAll(store, hooks, docId, e, eventId(e, docId, env.id!), payload)));
    } catch (e) {
      this.report("could not tell webhooks about a comment", e);
    }
  }

  /** To be called before an op on a suggestion is stored: whatever comes from now on is
   *  something to tell. */
  async beforeSuggestion(docId: string, namespace: string, env: ReviewOpEnvelope): Promise<void> {
    const user = actorOf(env)?.id ?? "";
    if (this.suggesting.has(suggestingKey(namespace, docId, user))) return;
    // Losing an event is better than refusing an edit.
    await this.store.scoped(namespace).openReviewBatch(docId, user).catch((e: unknown) => this.report("could not note a suggestion", e));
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
      void this.tellSuggestions(namespace, docId, by ?? NOBODY);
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
          const by = id === "" ? null : person(names.get(id) ?? batch.user);
          const tell = (event: WebhookEvent, count: number, more: object = {}): Promise<unknown> =>
            this.toAll(store, hooks, docId, event, eventId(event, docId, id, batch.after, batch.upTo), {
              docId, title: about.title, createdBy: about.createdBy, by, count, ...more, ts: Date.now(),
            });
          if (created.length > 0) await tell(SuggestionCreated, created.length);
          if (resolved.length > 0) await tell(SuggestionResolved, resolved.length, { authors: tally(resolved) });
        }),
      );
    } catch (e) {
      this.report("could not tell webhooks about suggestions", e);
    }
  }

  /** Stop waiting for people to finish. What was not told yet is told with the end of the
   *  next session. */
  close(): void {
    for (const { timer } of this.suggesting.values()) clearTimeout(timer);
    this.suggesting.clear();
  }

  private async toAll(store: ChangeStore, hooks: readonly WebhookRecord[], docId: string, event: WebhookEvent, id: string, payload: object): Promise<void> {
    const body = JSON.stringify({ id, event, ...payload });
    // One that is deleted meanwhile can't log its delivery. The others are to hear all the same.
    const lost = (e: unknown): void => this.report("could not log a webhook delivery", e);
    await Promise.all(hooks.filter((w) => wants(w, event)).map((w) => this.deliver(store, w, docId, event, body).catch(lost)));
  }

  /** Send a test event, once, whether or not the webhook is active. Null if there is no
   *  such webhook. */
  async sendTest(namespace: string, webhookId: string): Promise<DeliveryRecord | null> {
    const store = this.store.scoped(namespace);
    const w = (await store.listWebhooks()).find((w) => w.id === webhookId);
    return w ? this.deliver(store, w, null, TEST_EVENT, JSON.stringify({ event: TEST_EVENT, webhookId, ts: Date.now() }), 1) : null;
  }

  /** Send a past delivery again, once. Null if it is unknown or no longer kept. */
  async resend(namespace: string, deliveryId: string): Promise<DeliveryRecord | null> {
    const store = this.store.scoped(namespace);
    const d = await store.getDelivery(deliveryId);
    const w = d?.body ? (await store.listWebhooks()).find((w) => w.id === d.webhookId) : undefined;
    return d?.body && w ? this.deliver(store, w, d.docId, d.event, d.body, 1) : null;
  }

  private async deliver(
    store: ChangeStore,
    { id: webhookId, url, secret }: WebhookRecord,
    docId: string | null,
    event: string,
    body: string,
    maxAttempts = MAX_ATTEMPTS,
  ): Promise<DeliveryRecord> {
    const headers = {
      "content-type": "application/json",
      "x-cw-signature": "sha256=" + createHmac("sha256", secret).update(body).digest("hex"),
      "x-cw-event": event,
    };
    let responseCode: number | null = null;
    let lastError: string | null = null;
    for (let attempts = 1; ; attempts++) {
      try {
        const res = await this.send(url, { method: "POST", headers, body, signal: AbortSignal.timeout(TIMEOUT_MS) });
        await res.body?.cancel();
        responseCode = res.status;
        lastError = res.ok ? null : `HTTP ${res.status}`;
      } catch (e) {
        responseCode = null;
        lastError = e instanceof Error ? e.message : String(e);
      }
      if (lastError === null || attempts >= maxAttempts) {
        const status = lastError === null ? "success" : "failed";
        return store.recordDelivery({ webhookId, docId, event, status, responseCode, attempts, lastError, body });
      }
      await delay(backoffMs(attempts));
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
