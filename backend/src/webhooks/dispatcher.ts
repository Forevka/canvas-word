// Webhook dispatch. Fired when the last editor of a document disconnects (see
// the Broadcaster's room-empty debounce). Notifies every active, subscribed
// endpoint that the document was edited and can be downloaded, with an
// HMAC-signed body (X-CW-Signature) and bounded retries. Every attempt cluster
// is logged so the dashboard can show delivery history.

import { createHmac } from "node:crypto";
import { WEBHOOK_EVENT, type Comment, type ReviewOp } from "@cw/shared";
import type { ExportLinks } from "../auth/exportLink";
import { loadWithReview } from "../store/history";
import type { ChangeStore, DeliveryRecord, DocumentActivity, WebhookRecord } from "../store/ChangeStore";

export const SESSION_ENDED_EVENT = WEBHOOK_EVENT.SessionEnded;
/** Fired when a comment (or reply) @-mentions one or more users, so a third-party
 *  system can notify them. Embedders subscribe a webhook with this event. */
export const MENTION_EVENT = WEBHOOK_EVENT.CommentMention;
export const TEST_EVENT = WEBHOOK_EVENT.Test;
/** How long an endpoint may take to answer. */
const TIMEOUT_MS = 15_000;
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

const delay = (ms: number): Promise<void> => new Promise((r) => setTimeout(r, ms));
const backoffMs = (attempt: number): number =>
  Math.min(WEBHOOK_BACKOFF_BASE_MS * 2 ** (attempt - 1), WEBHOOK_BACKOFF_MAX_MS);

export class WebhookDispatcher {
  /** @param send how to reach a webhook's URL. A server that lets strangers register
   *  webhooks should pass one that refuses private addresses (see publicFetch). */
  constructor(
    private readonly store: ChangeStore,
    private readonly links: ExportLinks,
    private readonly send: typeof fetch = fetch,
  ) {}

  /** Build + send the session-ended notification. Safe to call fire-and-forget;
   *  it swallows its own errors (delivery failures are logged to the store). */
  async onSessionEnded(docId: string, ctx: SessionEndContext): Promise<void> {
    try {
      const store = this.store.scoped(ctx.namespace);
      const activity = await store.getActivity(docId);
      // Nothing to notify about if the doc is missing or saw no edits this life.
      if (!activity || activity.entries.length === 0) return;

      const subscribed = (await store.listWebhooks()).filter(
        (w) => w.active && w.events.includes(SESSION_ENDED_EVENT),
      );
      if (subscribed.length === 0) return;

      const [title, now] = await Promise.all([store.getDocumentTitle(docId), loadWithReview(store, docId)]);
      if (!now) return;
      const { review } = now;
      const editors = dedupeEditors(activity);
      const payload = {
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

  /** Notify subscribers when a comment/reply @-mentions users, so a third-party
   *  system can ping them. Fire-and-forget; swallows its own errors. */
  async onReviewOp(docId: string, namespace: string, op: ReviewOp): Promise<void> {
    try {
      const store = this.store.scoped(namespace);
      const m = mentionFromOp(op);
      if (!m || !m.comment.mentions || m.comment.mentions.length === 0) return;
      const subscribed = (await store.listWebhooks()).filter(
        (w) => w.active && w.events.includes(MENTION_EVENT),
      );
      if (subscribed.length === 0) return;
      const c = m.comment;
      const payload = {
        event: MENTION_EVENT,
        docId,
        threadId: m.threadId,
        commentId: c.id,
        author: c.author,
        body: c.body.map((r) => r.text).join(""),
        mentions: c.mentions,
        ts: Date.now(),
      };
      const body = JSON.stringify(payload);
      await Promise.all(subscribed.map((w) => this.deliver(store, w, docId, MENTION_EVENT, body)));
    } catch {
      // Never let webhook dispatch take down the connection handler.
    }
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

/** The comment carrying mentions from a review op (a new thread's root comment or
 *  an added reply), or null for ops without a comment. */
function mentionFromOp(op: ReviewOp): { threadId: string; comment: Comment } | null {
  if (op.type === "addThread") {
    const root = op.t.comments[0];
    return root ? { threadId: op.t.id, comment: root } : null;
  }
  if (op.type === "addComment") return { threadId: op.threadId, comment: op.c };
  return null;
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
