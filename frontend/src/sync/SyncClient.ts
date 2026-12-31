// SyncClient — live collaboration over WebSocket (Jupiter / ShareDB model).
//
// The server holds the canonical total order and assigns each change a seq. The
// client applies its own edits optimistically:
//
//   - One change is in flight (sent, awaiting ack) at a time; later local ops
//     queue in `buffer` and are sent once the in-flight one is acked.
//   - `confirmed` is the document as the server's log defines it. What the user
//     sees is always `confirmed` + inflight + buffer. A REMOTE change is applied
//     to `confirmed`, the local ops are rebased past it exactly as the server will
//     do, and the visible document is rebuilt from the two.
//
// So clients converge because each of them ends up with the server's log applied to
// the same start, whatever the edits were. The transform functions decide how well
// an edit keeps its meaning, not whether the documents agree.
//
// Connection lifecycle. Losing the socket loses nothing: edits keep queueing, and
// every (re)connect runs the same steps —
//
//   get token → open → hello → admitted → fetch changes since our version →
//   resend what was never acknowledged, under its original id → online
//
// The server ignores an id it has already stored, so resending is safe even when
// only the acknowledgement was lost. Changes are applied strictly in seq order; a
// gap triggers the same catch-up.
//
// It also relays PRESENCE (ephemeral, never persisted): the local user and caret
// out (throttled), and roster/presence/leave in → the editor (which owns + rebases
// peer caret positions) plus userEntered/userLeave/presence callbacks.

import {
  applyOps,
  applyReviewOp,
  currentSiteId,
  freshId,
  insertedBy,
  mappersOf,
  mapReviewAnchorsAll,
  mappersOn,
  isCollapsedAnchor,
  rangesOf,
  mapReviewOpAnchors,
  overlooksAnswer,
  wireOps,
  PROTOCOL_VERSION,
  WS_CLOSE,
  WS_MSG,
  type Change,
  type CommentThread,
  type DocPosition,
  type DocSelection,
  type Document,
  type MapPosition,
  type Op,
  type ReviewLayer,
  type ReviewOp,
  type UserInfo,
  soundReview,
  soundReviewOp,
} from "@cw/shared";
import type { ReviewOpEnvelope } from "../index";
import { endOfTyped, endPast, type PeerSelection } from "./caret";
import { rightsIn, type DocumentRights, type DocumentRole } from "./collab";
import { opsOf, pastOthers, placeEdits, undoing, type Edit } from "./edits";
import { lostText, takesParagraphs } from "./lostText";

export interface SyncEditor {
  /** The document as shown: every local edit applied. */
  getDocument(): Document;
  /** Show `next`, which differs by a collaborator's change. `via` is that change in
   *  terms of the current document, for moving carets and anchors along. `typedNow`: where in
   *  `next` ends what was typed and isn't saved yet. */
  applyRemote(next: Document, via: Op[], ownEnd?: DocPosition | null, by?: string, typedNow?: DocPosition | null): void;
  /** The review overlay as shown. */
  getReview(): ReviewLayer;
  /** Replace the review overlay with the server's. */
  seedReview(layer: ReviewLayer): void;
  /** Apply a review op (suggestion/comment) from a collaborator. */
  applyRemoteReviewOp(op: ReviewOp): void;
  /** Upsert a peer's caret (the editor rebases it through edits + renders it). */
  setPeerPresence(siteId: string, user: UserInfo | undefined, selection: PeerSelection | null): void;
  /** Remove a peer's caret (they left). */
  removePeer(siteId: string): void;
}

/** - connecting: first connection under way
 *  - online: in the room and caught up
 *  - reconnecting: the connection dropped a moment ago
 *  - offline: it has stayed down for a while; still retrying
 *  - failed: the server refused us; retrying won't help */
export type ConnectionState = "connecting" | "online" | "reconnecting" | "offline" | "failed";

export interface ConnectionStatus {
  state: ConnectionState;
  /** Edits and comments the server has not confirmed yet. */
  pending: number;
  /** The server failed to store what we sent: a moment ago, or that has gone on for
   *  minutes. It is sent again until that works. */
  unsaved?: "briefly" | "long" | undefined;
}

export interface SyncClientOptions {
  /** ws:// base, e.g. ws://localhost:8787 */
  wsUrl: string;
  docId: string;
  editor: SyncEditor;
  /** Server version (head) the initial document was loaded at. */
  startVersion: number;
  /** The document at that version, if the editor has moved on since. Report the edits
   *  in between with localEdit(). Default: what the editor shows. */
  startDocument?: Document | undefined;
  /** Local user identity (attribution + presence). */
  user?: UserInfo | undefined;
  /** The credential to present; `renew` asks for a fresh one. */
  getToken?: ((renew: boolean) => Promise<string | undefined>) | undefined;
  /** How many ms that one still lasts, if it says so itself, and if it was new when it came. */
  tokenLeft?: (() => number | undefined) | undefined;
  /** Changes with seq >= since, in order. Without it a reconnect cannot catch up. */
  fetchChanges?: ((since: number) => Promise<Change[]>) | undefined;
  /** The review overlay, and the version its anchors refer to. */
  fetchReview?: (() => Promise<{ layer: ReviewLayer; version: number }>) | undefined;
  /** The editor's overlay is already right for the first connection (the document
   *  was just shared from here), so only fetch it after a reconnect. */
  reviewSeeded?: boolean | undefined;
  /** Send what is too large for a socket. Resolves with the change as it is stored; throws
   *  an error with the `status` of the answer. */
  post?: ((what: Large) => Promise<Change | undefined>) | undefined;
  /** Images travel separately from the ops that place them. */
  media?:
    | {
        /** Make the images of outgoing ops available to others; undefined if none are new. */
        upload(ops: Op[]): Promise<void> | undefined;
        /** Get the images of incoming ops; undefined if all are here. */
        download(ops: Op[]): Promise<void> | undefined;
        /** Strip what only this session understands from outgoing ops. */
        toWire(ops: Op[]): Op[];
        /** Point incoming ops at this session's copies (in place). */
        fromWire(ops: Op[]): void;
      }
    | undefined;
  /** Notified on every applied remote change (e.g. activity panel). */
  onRemote?: ((change: Change) => void) | undefined;
  /** The change took away paragraphs with text that was typed here and wasn't saved yet, so it
   *  is nowhere else. `by`: who made it, if they are here. */
  onLost?: ((text: string, change: Change, by: UserInfo | undefined) => void) | undefined;
  onStatus?: ((status: ConnectionStatus) => void) | undefined;
  /** False: the comments and suggestions couldn't be loaded, though we are connected, so the
   *  overlay lacks some. It is tried again until this says true. */
  onReviewLoaded?: ((loaded: boolean) => void) | undefined;
  /** The server granted this role (on connect, and again after a token refresh). */
  onRole?: ((role: DocumentRole, rights: DocumentRights) => void) | undefined;
  /** The server refused the connection or an edit (state becomes "failed"), or this
   *  review op, which is not sent again. The overlay is loaded anew afterwards. */
  onRefused?: ((code: number, message: string, op?: ReviewOp) => void) | undefined;
  onUserEntered?: ((siteId: string, user: UserInfo | undefined) => void) | undefined;
  onUserLeave?: ((siteId: string, user: UserInfo | undefined) => void) | undefined;
  onPresence?: ((participants: Array<{ siteId: string; user?: UserInfo | undefined }>) => void) | undefined;
}

export type Large = { change: Change } | { review: ReviewOpEnvelope };

interface ServerMsg {
  protocol?: number;
  maxMessage?: number;
  seen?: boolean;
  type: string;
  change?: Change;
  review?: ReviewOpEnvelope;
  siteId?: string;
  user?: UserInfo;
  selection?: PeerSelection | null;
  entries?: Array<{ siteId: string; user?: UserInfo; selection?: PeerSelection | null }>;
  role?: DocumentRole;
  history?: boolean;
  comments?: boolean;
  expiresAt?: number;
  expiresIn?: number;
  head?: number;
  code?: number;
  message?: string;
  changeId?: string;
  reviewId?: string;
}

/** A local review op the server has not confirmed. Its anchor refers to the document
 *  including some local edits, so it can only be sent once those are on the server. */
interface OutboundReview {
  env: ReviewOpEnvelope;
  /** The last local edit it builds on is: on the server / in flight / in the buffer. */
  after: "confirmed" | "inflight" | "buffer";
  /** The number of that edit. */
  edit: number;
  sentOn?: WebSocket;
}

/** Changes kept for moving late review ops past them. */
const RECENT_CHANGES = 500;
const PRESENCE_THROTTLE_MS = 80;
const BACKOFF_BASE_MS = 500;
const BACKOFF_MAX_MS = 30_000;
/** Longer each time, with jitter, so a server restart isn't followed by every client at the same instant. */
const pauseBefore = (attempt: number): number => Math.min(BACKOFF_MAX_MS, BACKOFF_BASE_MS * 2 ** (attempt - 1)) * (0.5 + Math.random() / 2);
/** Failed attempts before "reconnecting" is honestly "offline". */
const OFFLINE_AFTER = 4;
/** A socket can look open long after the network is gone. No answer to an edit for
 *  this long means it is dead. */
const ACK_TIMEOUT_MS = 15_000;
/** And as much longer as a slow line takes to send it: 50 bytes a millisecond. */
const SLOW_LINE = 50;
/** The largest message that a server takes, in bytes, if it doesn't say. */
const MAX_MESSAGE = 16 * 1024 * 1024;
/** The same for a server that doesn't let us in, and doesn't refuse either. */
const READY_TIMEOUT_MS = 30_000;
/** Failed tries before something has been unsaved for "long": some three minutes. */
const LONG_UNSAVED = 12;
/** Before version 2 a server also said that it failed when it was the edit that can't be
 *  stored. There it is taken for refused after this many tries, which take half an hour. */
const OLD_SERVER_TRIES = 90;
/** Renew a token this long before it expires. */
const RENEW_MARGIN_MS = 30_000;
/** Unless the server refused one, a new token isn't asked for sooner after the last if nothing says how long
 *  they last. */
const RENEW_PAUSE_MS = 30_000;
/** Nor sooner than this if something does. Tokens can last as little as 4 seconds, and lose up to one of
 *  them, as they end at a whole second. */
const RENEW_FLOOR_MS = 2_000;

/** An HTTP request that failed, as the socket would say it. No answer, a token that has run
 *  out and a limit say nothing about what was sent. */
const failure = (e: unknown, about: { changeId?: string; reviewId?: string }): ServerMsg => {
  const status = (e as { status?: number }).status ?? 500;
  const code = [401, 408, 429].includes(status) ? 500 : status;
  return { type: WS_MSG.Error, code, message: code === 413 ? "it is too large" : (e as Error).message, ...about };
};

export class SyncClient {
  private ws: WebSocket | null = null;
  private version: number;
  /** The server's document at `version`. */
  private confirmed: Document;
  private inflight: { id: string; edits: Edit[]; sentOn?: WebSocket } | null = null;
  private buffer: Edit[] = [];
  private lastEdit = 0;
  /** What we typed last, in the document as it is shown: text put right behind it continues it. */
  private typed: { start: DocPosition; end: DocPosition } | null = null;
  /** How many edits may be sent as one change: fewer after one with several was refused. */
  private together = Infinity;
  private readonly opts: SyncClientOptions;

  private state: ConnectionState = "connecting";
  private lastStatus = "";
  /** The server let this socket into the room. */
  private admitted = false;
  /** The server is new enough to confirm review ops. */
  private confirmsReview = false;
  /** What the server speaks. An older one must not be sent what it doesn't know. */
  serverProtocol = 1;
  /** The server heeds which comments we had seen when we resolved a thread. */
  private heedsSeen = false;
  private maxMessage = MAX_MESSAGE;
  /** The size of the largest message given to this socket. */
  private largest = 0;
  /** What is being posted because it is too large for a socket. That goes on when the socket is lost. */
  private readonly posting = new Set<string>();
  /** The edit in flight was refused. Without it, everything else could go on. */
  refusedEdit = false;
  private attempts = 0;
  private refusedTokens = 0;
  /** The last token was refused: whoever connects next, and for whatever reason, needs a new one. */
  private needsNewToken = false;
  private destroyed = false;
  private retryTimer: ReturnType<typeof setTimeout> | null = null;
  private renewTimer: ReturnType<typeof setTimeout> | null = null;
  private renewedAt = -Infinity;
  private token: string | undefined;
  /** It isn't the one before, and was asked for because that ran out. */
  private isNew = false;
  private ackTimer: ReturnType<typeof setTimeout> | null = null;
  private readyTimer: ReturnType<typeof setTimeout> | null = null;
  private readonly listeners = new AbortController();

  /** Live changes that have to wait: for "ready", for a catch-up to finish, or for the editor. */
  private held: Change[] = [];
  private catchingUp = false;
  private paused = false;
  private resumeWaiters: Array<() => void> = [];
  /** Remote changes whose images are still loading, applied in order. */
  private incoming: Promise<void> | null = null;

  /** The latest applied changes, oldest first. */
  private readonly recent: { seq: number; mappers: MapPosition[] }[] = [];
  // Known peers (for entered/left dedup + the participants list).
  private readonly peers = new Map<string, UserInfo | undefined>();
  private presenceTimer: ReturnType<typeof setTimeout> | null = null;
  private lastSelection: DocSelection | null = null;
  /** Inbound review ops waiting for the overlay to be fetched, or for our document
   *  to reach the version their anchor was made against. */
  private reviewBuffer: ReviewOpEnvelope[] = [];
  private reviewReady: boolean;
  private reviewWaits: Array<() => void> = [];
  private loadingReview = false;
  private reviewTimer: ReturnType<typeof setTimeout> | null = null;
  /** How often in a row the overlay couldn't be loaded. */
  private reviewTries = 0;
  /** Whether the server lets us have comments; unknown until it says so. */
  private comments: boolean | undefined;
  private storedWhileLoading: OutboundReview[] = [];
  private readonly outboundReview = new Map<string, OutboundReview>();
  /** How often the server failed to store an edit or review op of ours, by id. */
  private readonly failures = new Map<string, number>();
  private unsavedLong = false;

  constructor(opts: SyncClientOptions) {
    this.opts = opts;
    this.version = opts.startVersion;
    this.confirmed = opts.startDocument ?? opts.editor.getDocument();
    this.reviewReady = opts.reviewSeeded === true || !opts.fetchReview;
    if (typeof window !== "undefined") {
      const signal = this.listeners.signal;
      window.addEventListener("online", () => this.retryNow(), { signal });
      // Timers stand still in a tab in the background, as on a phone while another app is open.
      if (typeof document !== "undefined") document.addEventListener("visibilitychange", () => document.hidden || this.retryNow(), { signal });
      window.addEventListener("offline", () => this.ws && this.giveUp(this.ws), { signal });
    }
  }

  // ---- connection -------------------------------------------------------------

  connect(): void {
    void this.open();
  }

  /** Try again right away instead of waiting out the backoff. */
  retryNow(): void {
    if (this.ws || this.destroyed || this.state === "failed") return;
    this.connect();
  }

  /** Resolves when the comments are here, when they won't come, or after `limit` ms. */
  reviewSettled(limit: number): Promise<void> {
    if (this.reviewReady || this.destroyed || this.state === "failed") return Promise.resolve();
    return new Promise((resolve) => {
      this.reviewWaits.push(resolve);
      setTimeout(resolve, limit);
    });
  }

  private endReviewWaits(): void {
    for (const resolve of this.reviewWaits.splice(0)) resolve();
  }

  status(): ConnectionStatus {
    const tries = this.state === "failed" ? 0 : Math.max(0, ...this.failures.values());
    // Later it may not even let us in, so the tries to connect count as well. They begin anew
    // once it does, but what has been unsaved for long still is.
    this.unsavedLong = tries > 0 && (this.unsavedLong || Math.max(tries, this.attempts) >= LONG_UNSAVED);
    return {
      state: this.state,
      pending: (this.inflight?.edits.length ?? 0) + this.buffer.length + this.outboundReview.size,
      ...(tries > 0 ? { unsaved: this.unsavedLong ? "long" : "briefly" } : {}),
    };
  }

  private setState(state: ConnectionState): void {
    this.state = state;
    this.notify();
  }

  private notify(): void {
    const s = this.status();
    const key = `${s.state}:${s.pending}:${s.unsaved}`;
    if (key === this.lastStatus) return;
    this.lastStatus = key;
    this.opts.onStatus?.(s);
  }

  private async open(): Promise<void> {
    if (this.retryTimer) clearTimeout(this.retryTimer);
    this.retryTimer = null;
    let token: string | undefined;
    const isRenewed = this.needsNewToken;
    if (this.opts.getToken) {
      try {
        token = await this.askToken(isRenewed);
      } catch (e) {
        // The host's own endpoint failed, most likely for the same reason we are offline.
        console.warn("[collab] getAuthToken failed", e);
        // Unless another try, which began later, has been faster, or was turned away for good.
        return this.ws || this.state === "failed" ? undefined : this.scheduleRetry();
      }
    }
    if (this.destroyed || this.ws || this.state === "failed") return;
    if (this.needsNewToken && !isRenewed) return; // refused meanwhile; the next try has a new one
    const ws = new WebSocket(`${this.opts.wsUrl}/ws?doc=${encodeURIComponent(this.opts.docId)}`);
    this.ws = ws;
    if (isRenewed) this.needsNewToken = false;
    this.largest = 0;
    this.readyTimer = setTimeout(() => this.giveUp(ws), READY_TIMEOUT_MS);
    ws.onopen = () => {
      this.sendMsg({ type: WS_MSG.Hello, protocol: PROTOCOL_VERSION, siteId: currentSiteId(), user: this.opts.user, ...(token ? { token } : {}) });
      if (this.lastSelection) this.localPresence(this.lastSelection);
    };
    ws.onmessage = (ev) => {
      if (this.ws === ws) this.onMessage(JSON.parse(ev.data as string) as ServerMsg);
    };
    ws.onclose = (ev) => {
      if (this.ws === ws) this.onClose((ev as CloseEvent | undefined)?.code ?? 1006, (ev as CloseEvent | undefined)?.reason ?? "");
    };
  }

  private onClose(code: number, reason: string): void {
    this.reset();
    if (this.destroyed) return;
    if (code === WS_CLOSE.Forbidden || code === WS_CLOSE.NotFound || code === WS_CLOSE.UpgradeRequired) return this.fail(code, reason);
    // An expired token is routine. A brand-new one being refused twice is not.
    if (code === WS_CLOSE.Unauthorized && ++this.refusedTokens > 1) return this.fail(code, reason);
    // A message was too large for it, or for something on the way there.
    if (code === 1009 && this.largest > 0) this.maxMessage = Math.min(this.maxMessage, this.largest - 1);
    // With a new token it lets us in, however long we were away.
    if (code === WS_CLOSE.Unauthorized) {
      this.needsNewToken = true;
      return this.scheduleRetry(pauseBefore(1));
    }
    this.scheduleRetry();
  }

  /** It doesn't answer. Closing it can take half a minute then, which nobody has to wait for. */
  private giveUp(ws: WebSocket): void {
    if (this.ws !== ws) return;
    this.onClose(1006, "");
    ws.close();
  }

  /** Forget the connection. */
  private reset(): void {
    this.ws = null;
    this.admitted = false;
    this.held = [];
    this.catchingUp = false;
    if (this.opts.fetchReview && this.state !== "connecting") this.reviewReady = false;
    for (const t of [this.renewTimer, this.ackTimer, this.readyTimer, this.reviewTimer]) if (t) clearTimeout(t);
    this.renewTimer = this.ackTimer = this.readyTimer = this.reviewTimer = null;
    for (const siteId of [...this.peers.keys()]) this.removePeer(siteId);
  }

  private fail(code: number, reason: string): void {
    this.setState("failed");
    this.opts.onRefused?.(code, reason || "the server refused the connection");
    this.endReviewWaits();
  }

  private scheduleRetry(pause?: number): void {
    if (this.destroyed) return;
    this.attempts++;
    this.setState(this.attempts > OFFLINE_AFTER ? "offline" : "reconnecting");
    if (this.retryTimer) clearTimeout(this.retryTimer);
    this.retryTimer = setTimeout(() => void this.open(), pause ?? pauseBefore(this.attempts));
  }

  private sendMsg(msg: object): void {
    if (this.ws?.readyState === WebSocket.OPEN) this.ws.send(JSON.stringify(msg));
  }

  private onMessage(msg: ServerMsg): void {
    switch (msg.type) {
      case WS_MSG.Ready:
        this.confirmsReview = true;
        this.serverProtocol = msg.protocol ?? 1;
        this.heedsSeen = msg.seen === true;
        if (this.serverProtocol < 2) this.continueNothing();
        if (msg.maxMessage) this.maxMessage = msg.maxMessage;
        if (msg.role) this.opts.onRole?.(msg.role, rightsIn(msg));
        this.scheduleRenewal(msg);
        this.onAdmitted(msg.head);
        this.onComments(rightsIn(msg).comments);
        break;
      case WS_MSG.Roster:
        this.onAdmitted(undefined); // servers that predate Ready
        for (const e of msg.entries ?? []) this.applyPeer(e.siteId, e.user, e.selection ?? null);
        break;
      case WS_MSG.Change:
        if (msg.change) this.receive(msg.change);
        break;
      case WS_MSG.Review:
        if (msg.review) this.onServerReview(msg.review);
        break;
      case WS_MSG.ReviewAck:
        if (msg.reviewId) this.reviewStored(msg.reviewId);
        break;
      case WS_MSG.Presence:
        if (msg.siteId) this.applyPeer(msg.siteId, msg.user, msg.selection ?? null);
        break;
      case WS_MSG.Leave:
        if (msg.siteId) this.removePeer(msg.siteId);
        break;
      case WS_MSG.Error:
        this.onError(msg);
        break;
    }
  }

  private onError(msg: ServerMsg): void {
    const code = msg.code ?? 500;
    let message = msg.message ?? "refused";
    const id = msg.reviewId ?? msg.changeId;
    if (code >= 500 && id) {
      // The server failed to store it, which says nothing about the edit: keep it, and
      // try again on a new connection.
      const tries = (this.failures.get(id) ?? 0) + 1;
      this.failures.set(id, tries);
      if (this.serverProtocol > 1 || tries < OLD_SERVER_TRIES) return this.ws?.close();
      message = msg.reviewId ? "the server could not store it" : "the server could not store your last change";
    }
    if (msg.reviewId) {
      // Refused. Nothing builds on a review op, so drop it and carry on.
      const op = this.outboundReview.get(msg.reviewId)?.env.op;
      this.outboundReview.delete(msg.reviewId);
      this.settled(msg.reviewId);
      this.opts.onRefused?.(code, message, op); // first: "nothing pending" would sound as if it was saved
      this.notify();
      this.reloadReview();
    } else if (msg.changeId && msg.changeId === this.inflight?.id) {
      if (code !== 401 && code !== 403 && code !== 404 && this.divide()) return;
      // Everything after this edit builds on it, so this document can no longer be
      // synchronised.
      const ws = this.ws;
      this.reset();
      ws?.close();
      this.refusedEdit = true;
      this.fail(code, message);
    }
  }

  /** A change with several edits was refused, and nothing of it is stored. Most of them are
   *  sound: send them in smaller parts, until the one that is refused is by itself. */
  private divide(): boolean {
    const { id, edits: all } = this.inflight!;
    const edits = all.filter((e) => e.ops.length > 0);
    if (edits.length < 2) return false;
    this.moveAnchors("inflight", applyOps(this.confirmed, opsOf(edits)), opsOf(this.buffer));
    for (const o of this.outboundReview.values()) if (o.after === "inflight") o.after = "buffer";
    this.together = edits.length >> 1;
    this.buffer = [...edits, ...this.buffer];
    this.inflight = null;
    this.settled(id);
    this.stopAckTimer();
    this.flush();
    this.notify();
    return true;
  }

  /** Go on as if the refused edit had been undone at once: what came after it stays, but for
   *  what was done to what it had put in. */
  leaveOutRefused(): void {
    if (!this.refusedEdit || !this.inflight || this.destroyed) return;
    const { id } = this.inflight;
    const ops = opsOf(this.inflight.edits);
    const back = undoing(this.confirmed, ops);
    const [moved, via] = pastOthers(this.buffer, back);
    const rest = placeEdits(this.confirmed, moved);
    for (const [key, o] of this.outboundReview) {
      // Suggestions that it made, accepted or rejected are as they were. Comments stay.
      if (o.after === "inflight" && /Suggestion/.test(o.env.op.type)) this.outboundReview.delete(key);
    }
    this.moveAnchors("inflight", applyOps(this.confirmed, ops), back);
    this.moveAnchors("buffer", null, via);
    this.settled(id);
    this.inflight = null;
    this.buffer = rest;
    for (const o of this.outboundReview.values()) if (o.after === "inflight") this.settleReview(o, "confirmed");
    if (rest.length === 0) this.bufferGone();
    this.show(via);
    this.shareConfirmed();
    this.refusedEdit = false;
    this.attempts = 0;
    if (this.opts.fetchReview) this.reviewReady = false;
    this.setState("reconnecting");
    this.connect();
  }

  /** The text of a message, unless it is too large for the socket: that is posted. */
  private fit(msg: { type: string } & Large): string | undefined {
    const text = JSON.stringify(msg);
    // A character takes three bytes at most, so most needn't be measured.
    const bytes = text.length * 3 > this.maxMessage ? new TextEncoder().encode(text).length : text.length;
    if (bytes > this.maxMessage && this.opts.post) return void this.post(msg);
    this.largest = Math.max(this.largest, bytes);
    return text;
  }

  private async post(what: Large): Promise<void> {
    const about = "change" in what ? { changeId: what.change.id } : { reviewId: what.review.id! };
    const id = about.changeId ?? about.reviewId;
    if (this.posting.has(id)) return;
    this.posting.add(id);
    let failed: ServerMsg | undefined;
    const stored = await this.opts.post!(what).catch((e: unknown) => void (failed = failure(e, about)));
    this.posting.delete(id);
    if (this.destroyed || this.state === "failed") return;
    if (failed) this.onError(failed);
    else if (about.reviewId) this.reviewStored(about.reviewId);
    else if (stored && this.admitted) this.receive(stored); // or else catching up brings it
  }

  /** No longer sent, so it can't be what keeps failing. */
  private settled(id: string): void {
    if (this.failures.delete(id) && this.failures.size === 0) this.attempts = 0;
  }

  private async askToken(renew: boolean): Promise<string | undefined> {
    if (renew) this.renewedAt = performance.now();
    const token = await this.opts.getToken!(renew);
    this.isNew = renew && token !== this.token;
    return (this.token = token);
  }

  /** The clock of this computer can be an hour off, or be set meanwhile. So what counts is how long
   *  the token still lasts, and only where nobody says that, the time at which it ends. An older server
   *  doesn't say it, and the token only says how long it lasts in all: the host can have kept it for a while,
   *  which the clock shows. But if a new one seems to be as near its end, it is the clock that is wrong. */
  private scheduleRenewal({ expiresAt, expiresIn }: ServerMsg): void {
    if (this.renewTimer) clearTimeout(this.renewTimer);
    this.renewTimer = null;
    if (expiresAt === undefined || !this.opts.getToken) return;
    const byClock = expiresAt - Date.now();
    const inAll = this.opts.tokenLeft?.();
    const isOff = byClock <= 0 || (this.isNew && (byClock * 2) / 3 < RENEW_PAUSE_MS);
    const known = expiresIn ?? (inAll === undefined || isOff ? inAll : Math.min(inAll, byClock));
    const left = known ?? byClock;
    // Short-lived tokens are renewed two thirds through rather than immediately. The server has just
    // taken this one, so if it seems to have ended, it is the clock that is wrong.
    const due = left > 0 ? Math.max(left - RENEW_MARGIN_MS, (left * 2) / 3) : RENEW_PAUSE_MS;
    // A host can give the same one until shortly before it ends, so it is asked again before that.
    const pause = known === undefined ? RENEW_PAUSE_MS : RENEW_FLOOR_MS;
    const wait = Math.max(due, this.renewedAt + pause - performance.now());
    const ws = this.ws;
    this.renewTimer = setTimeout(() => {
      this.askToken(true).then(
        (token) => {
          if (this.ws === ws) this.sendMsg({ type: WS_MSG.Auth, token });
        },
        // The socket closes when the token runs out; reconnecting asks again.
        (e: unknown) => console.warn("[collab] getAuthToken failed", e),
      );
    }, Math.min(wait, 2 ** 31 - 1));
  }

  /** Comments were taken away or given: the overlay here has too many or too few. */
  private onComments(comments: boolean): void {
    const changed = this.comments !== undefined && this.comments !== comments;
    this.comments = comments;
    if (changed) this.reloadReview();
  }

  private reloadReview(): void {
    if (!this.opts.fetchReview) return;
    this.reviewReady = false;
    if (!this.catchingUp) void this.loadReview(); // or else the end of that does
  }

  /** In the room: from here on nothing is missed, so close the gap behind us. */
  private onAdmitted(head: number | undefined): void {
    if (this.admitted) return;
    this.admitted = true;
    if (this.readyTimer) clearTimeout(this.readyTimer);
    this.readyTimer = null;
    this.refusedTokens = 0;
    if (head !== undefined && head < this.version) {
      return this.fail(409, "the server has an older version of this document");
    }
    void this.catchUp(head);
  }

  /** Fetch and apply what we missed, then send what the server missed. */
  private async catchUp(head?: number): Promise<void> {
    const ws = this.ws;
    this.catchingUp = true;
    if (this.opts.fetchChanges && head !== this.version) {
      try {
        for (const c of await this.opts.fetchChanges(this.version)) {
          await this.whenResumed();
          if (this.ws !== ws) return;
          this.deliver(c);
        }
      } catch (e) {
        console.warn("[collab] catch-up failed", e);
        if (this.ws !== ws) return;
        if ((e as { status?: number }).status !== 403) return ws ? this.giveUp(ws) : undefined;
        // Refused: what we missed is not for us, and asking again won't change that.
        this.onClose(WS_CLOSE.Forbidden, (e as Error).message);
        ws?.close();
        return;
      }
    }
    await this.whenResumed();
    if (this.ws !== ws) return;
    this.catchingUp = false;
    this.deliverHeld();
    await this.incoming;
    if (this.ws !== ws || this.catchingUp) return;
    this.attempts = Math.max(0, ...this.failures.values()); // or it would be sent twice a second
    this.setState("online");
    // Whatever this socket hasn't been given yet: what earlier ones left unconfirmed,
    // and what came up while we were catching up.
    if (this.inflight) this.transmit();
    else this.flush();
    for (const o of this.outboundReview.values()) this.transmitReview(o);
    if (!this.reviewReady) void this.loadReview();
  }

  // ---- receiving --------------------------------------------------------------

  private receive(change: Change): void {
    if (change.id === this.inflight?.id) this.stopAckTimer(); // the server is alive
    this.held.push(change);
    this.deliverHeld();
  }

  private deliverHeld(): void {
    // One can come before "ready", and be newer than the head that says.
    if (!this.admitted || this.catchingUp || this.paused) return;
    for (const c of this.held.splice(0)) this.deliver(c);
  }

  /** Hold remote changes while the editor shows something it has not recorded (text
   *  being composed, a border being dragged): what it shows then is not the document
   *  the changes would be applied to. */
  setPaused(paused: boolean): void {
    this.paused = paused;
    if (paused) return;
    for (const w of this.resumeWaiters.splice(0)) w();
    this.deliverHeld();
  }

  private whenResumed(): Promise<void> | void {
    if (this.paused) return new Promise((resolve) => this.resumeWaiters.push(resolve));
  }

  /** Apply a change now, or behind earlier ones whose images are still loading. */
  private deliver(change: Change): void {
    const wait = this.incoming ? undefined : this.prepare(change);
    if (!this.incoming && !wait) return this.onServerChange(change);
    const step: Promise<void> = (this.incoming ?? Promise.resolve())
      .then(() => wait ?? this.prepare(change))
      // The user may have started composing or dragging while the images loaded.
      .then(() => this.whenResumed())
      .then(() => {
        if (!this.destroyed) this.onServerChange(change);
      })
      .finally(() => {
        if (this.incoming === step) this.incoming = null;
      });
    this.incoming = step;
  }

  private prepare(change: Change): Promise<void> | undefined {
    return change.id === this.inflight?.id ? undefined : this.opts.media?.download(change.ops);
  }

  private onServerChange(change: Change): void {
    const seq = change.seq ?? this.version;
    if (seq < this.version) return; // already have it
    if (seq > this.version && this.opts.fetchChanges) {
      if (!this.catchingUp) void this.catchUp();
      return; // the catch-up brings this one too
    }
    this.opts.media?.fromWire(change.ops);
    this.version = seq + 1;
    if (this.inflight && change.id === this.inflight.id) this.onAck(change);
    else this.onRemoteChange(change);
    this.drainReview();
  }

  private confirm(change: Change): void {
    const { doc, mappers } = mappersOn(this.confirmed, change.ops);
    this.confirmed = doc;
    this.recent.push({ seq: this.version - 1, mappers });
    if (this.recent.length > RECENT_CHANGES) this.recent.shift();
  }

  /** Our in-flight change took its place in the log. */
  private onAck(change: Change): void {
    const expected = JSON.stringify(wireOps(opsOf(this.inflight!.edits)));
    this.settled(change.id);
    this.inflight = null;
    this.together *= 2;
    this.stopAckTimer();
    this.confirm(change);
    // The server rebased it as we did, so the user already sees the result. If not
    // (another version of the transform), the log is right.
    if (JSON.stringify(change.ops) !== expected) this.show([]);
    this.shareConfirmed();
    for (const o of this.outboundReview.values()) if (o.after === "inflight") this.settleReview(o, "confirmed");
    this.flush();
    this.notify();
  }

  private onRemoteChange(change: Change): void {
    // The buffer was made on top of the in-flight ops, so it meets the remote change
    // as those ops leave it.
    const restored = change.ops.some((op) => op.type === "setDocument" && op.replaced);
    const undecided = restored ? this.beforeRestore() : [];
    const [saved, pending] = [this.confirmed, this.opts.onLost && takesParagraphs(change.ops) ? this.pendingOps() : []];
    const mine = pending.length > 0 ? this.withPending() : undefined;
    const [inflight, pastInflight] = pastOthers(this.inflight?.edits ?? [], change.ops);
    let [buffer, via] = pastOthers(this.buffer, pastInflight);
    // What we typed is still ours to delete, though it was sent.
    if (restored) buffer = pastOthers([...(this.inflight?.edits ?? []), ...this.buffer], change.ops)[0].slice(inflight.length);
    if (this.outboundReview.size > 0) {
      const sent = applyOps(this.confirmed, opsOf(this.inflight?.edits));
      this.moveAnchors("inflight", sent, pastInflight);
      this.moveAnchors("buffer", applyOps(sent, opsOf(this.buffer)), via);
    }
    this.confirm(change);
    const placed = placeEdits(this.confirmed, inflight);
    if (this.inflight) this.inflight.edits = placed;
    this.buffer = placeEdits(applyOps(this.confirmed, opsOf(placed)), buffer).filter((e) => e.ops.length > 0);
    if (this.buffer.length === 0) this.bufferGone();
    this.show(via, change.siteId);
    this.shareConfirmed();
    this.opts.onRemote?.(change);
    const left = this.pendingOps();
    const lost = mine && lostText(saved, mine, pending, this.confirmed, applyOps(this.confirmed, left), left);
    if (lost) this.opts.onLost!(lost, change, [...this.peers.values()].find((u) => u && u.id === change.userId) ?? this.peers.get(change.siteId));
    this.takeBack(undecided);
  }

  /** What was decided about suggestions, or suggested, and waits for our edits: an earlier
   *  version comes back with its own. What we typed since stays, and so does that it is suggested. */
  private beforeRestore(): OutboundReview[] {
    const ofOurs = new Map<string, boolean>();
    return [...this.outboundReview.values()].filter(({ env: { op }, after }) => {
      if (op.type !== "addSuggestion" && op.type !== "removeSuggestion" && op.type !== "growSuggestion") return false;
      const id = op.type === "addSuggestion" ? op.s.id : op.id;
      if (!ofOurs.has(id)) ofOurs.set(id, op.type === "addSuggestion" && op.s.kind === "insert" && this.typedByUs(op, after));
      return after !== "confirmed" && !ofOurs.get(id);
    });
  }

  /** Whether nothing is left of a suggestion's text without our unconfirmed edits. */
  private typedByUs(op: Extract<ReviewOp, { type: "addSuggestion" }>, after: OutboundReview["after"]): boolean {
    const ops = [...(after === "confirmed" ? [] : opsOf(this.inflight?.edits)), ...(after === "buffer" ? opsOf(this.buffer) : [])];
    const was = mapReviewOpAnchors(op, ...mappersOn(applyOps(this.confirmed, ops), undoing(this.confirmed, ops)).mappers);
    return was.type === "addSuggestion" && rangesOf(was.s).every(isCollapsedAnchor);
  }

  private takeBack(ops: readonly OutboundReview[]): void {
    if (ops.length === 0) return;
    for (const { env } of ops) {
      this.outboundReview.delete(env.id!);
      this.settled(env.id!);
      this.opts.onRefused?.(409, "An earlier version was restored meanwhile.", env.op);
    }
    this.notify();
    this.reloadReview();
  }

  /** A remote change can leave nothing of our queued edits (it deleted what they
   *  deleted, or put back what they put back). Then there is nothing to wait for either. */
  private bufferGone(): void {
    for (const o of this.outboundReview.values()) if (o.after === "buffer") this.settleReview(o, this.inflight ? "inflight" : "confirmed");
    this.notify();
  }

  /** The edits a review op builds on have moved along. */
  private settleReview(o: OutboundReview, after: "inflight" | "confirmed"): void {
    o.after = after;
    if (after === "inflight") return;
    o.env = { ...o.env, dependsOnSeq: this.version };
    this.transmitReview(o);
  }

  private stopAckTimer(): void {
    if (this.ackTimer) clearTimeout(this.ackTimer);
    this.ackTimer = null;
  }

  private pendingOps(): Op[] {
    return [...opsOf(this.inflight?.edits), ...opsOf(this.buffer)];
  }

  private show(via: Op[], by?: string): void {
    const ownEnd = this.typed?.end ?? null;
    this.typedPast(via);
    const pending = this.pendingOps();
    this.opts.editor.applyRemote(applyOps(this.confirmed, pending), via, ownEnd, by, via.some((op) => op.type === "setDocument") ? endOfTyped(pending) : null);
  }

  /** With nothing pending the visible document is the confirmed one; use the same
   *  objects, so that comparing the two later only visits what changed since. */
  private shareConfirmed(): void {
    if (!this.inflight && this.buffer.length === 0) this.confirmed = this.opts.editor.getDocument();
  }

  // ---- sending ----------------------------------------------------------------

  /** Feed local edits (the editor's recorded ops) into the sync pipeline. */
  localEdit(ops: Op[]): void {
    if (ops.length === 0) return;
    ops = ops.map((op) => this.continuing(op));
    // A comment waiting on the buffer will be sent after all of it.
    const next = this.moveAnchors("buffer", null, ops);
    this.buffer.push({ no: ++this.lastEdit, ops });
    this.keepLatest(next);
    this.flush();
    this.notify();
  }

  /** `op`, saying so if it continues what we typed. A server of version 1 would order it otherwise. */
  private continuing(op: Op): Op {
    const put = insertedBy(op);
    if (!put || put.length === 0) {
      this.typedPast([op]);
      return op;
    }
    const { at, length } = put;
    const before = this.typed?.end.blockId === at.blockId && this.typed.end.offset === at.offset ? this.typed : null;
    this.typed = { start: before?.start ?? at, end: { ...at, offset: at.offset + length } };
    return before && this.serverProtocol > 1 ? ({ ...op, continues: true } as Op) : op;
  }

  /** A server of version 1 has come back meanwhile: what waits is ordered as it does that, or a deletion
   *  of ours would take what somebody else put there. */
  private continueNothing(): void {
    for (const e of [...(this.inflight?.edits ?? []), ...this.buffer]) {
      e.ops = e.ops.map((op) => {
        if ((op.type !== "insertText" && op.type !== "insertRuns") || !op.continues) return op;
        const { continues: _, ...rest } = op;
        return rest;
      });
    }
  }

  /** Our text goes along with other edits. */
  private typedPast(ops: readonly Op[]): void {
    for (const op of ops) {
      if (!this.typed) return;
      const [mapPosition] = mappersOf([op]);
      const [start, end] = [mapPosition!(this.typed.start), endPast(this.typed.end, op, mapPosition!)];
      const from = start.blockId === end.blockId ? start.offset : 0; // it was divided
      this.typed = op.type !== "setDocument" && from < end.offset ? { start: { ...end, offset: from }, end } : null;
    }
  }

  private get canSend(): boolean {
    return this.admitted && !this.catchingUp && this.ws?.readyState === WebSocket.OPEN;
  }

  private flush(): void {
    if (this.inflight || this.buffer.length === 0 || !this.canSend) return;
    const edits = this.buffer.slice(0, this.together);
    const later = this.buffer.slice(this.together);
    const next = later[0]?.no ?? Infinity;
    this.inflight = { id: freshId(), edits };
    this.buffer = later;
    for (const o of this.outboundReview.values()) if (o.after === "buffer" && o.edit < next) o.after = "inflight";
    if (later.length > 0) {
      // Their anchors are in the document with all edits, and now go without the later ones.
      const sent = applyOps(this.confirmed, opsOf(edits));
      this.moveAnchors("inflight", applyOps(sent, opsOf(later)), undoing(sent, opsOf(later)));
    }
    this.transmit();
  }

  /** Send the in-flight change, once per connection. */
  private transmit(): void {
    const [ws, id] = [this.ws, this.inflight!.id];
    if (this.inflight!.sentOn === ws) return;
    const send = (): void => {
      // An upload takes time: read the ops and version as they are now.
      if (!ws || this.ws !== ws || this.inflight?.id !== id || !this.canSend || this.inflight.sentOn === ws) return;
      this.inflight.sentOn = ws;
      const ops = wireOps(opsOf(this.inflight.edits));
      const change: Change = {
        id,
        docId: this.opts.docId,
        baseVersion: this.version,
        siteId: currentSiteId(),
        ...(this.opts.user ? { userId: this.opts.user.id } : {}),
        origin: "command",
        ts: Date.now(),
        ops: this.opts.media?.toWire(ops) ?? ops,
      };
      if (this.ackTimer) clearTimeout(this.ackTimer);
      const text = this.fit({ type: WS_MSG.Submit, change });
      if (text === undefined) return;
      ws.send(text);
      this.ackTimer = setTimeout(() => this.giveUp(ws), ACK_TIMEOUT_MS + text.length / SLOW_LINE);
    };
    const upload = this.opts.media?.upload(opsOf(this.inflight!.edits));
    if (!upload) return send();
    upload.then(send, (e: unknown) => {
      console.warn("[collab] image upload failed", e);
      if (this.ws === ws) this.onError(failure(e, { changeId: id })); // retried on a new connection, or refused
    });
  }

  /** Broadcast the local caret (throttled). */
  localPresence(selection: DocSelection | null): void {
    this.lastSelection = selection;
    if (this.presenceTimer) return;
    this.presenceTimer = setTimeout(() => {
      this.presenceTimer = null;
      const ahead = this.inflight || this.buffer.length > 0;
      const selection = this.lastSelection && ahead ? { ...this.lastSelection, ahead: true } : this.lastSelection;
      this.sendMsg({ type: WS_MSG.Presence, siteId: currentSiteId(), user: this.opts.user, selection });
    }, PRESENCE_THROTTLE_MS);
  }

  // ---- review -----------------------------------------------------------------

  /** Ship a locally-authored review op (suggestion/comment). Its anchor refers to
   *  the document as shown now. Call after localEdit for the edit it belongs to. */
  localReviewOp(op: ReviewOp): void {
    const id = freshId();
    const env: ReviewOpEnvelope = { id, op, dependsOnSeq: this.version, ...(this.opts.user ? { author: this.opts.user } : {}) };
    const resolved = op.type === "setThreadStatus" && op.status === "resolved" ? this.shownThread(op.threadId) : undefined;
    if (resolved) env.seen = resolved.comments.map((c) => c.id);
    const o: OutboundReview = { env, edit: this.lastEdit, after: this.buffer.length > 0 ? "buffer" : this.inflight ? "inflight" : "confirmed" };
    this.outboundReview.set(id, o);
    this.transmitReview(o);
    this.notify();
  }

  private shownThread(id: string): CommentThread | undefined {
    return this.opts.editor.getReview().threads.find((t) => t.id === id);
  }

  /** Somebody else replied while we were resolving the thread. Whichever the server has first, it is
   *  open: resolved, nobody would see the reply. A server up to 0.3.1 has to be told. Others leave the
   *  thread as it is, and somebody who has seen the reply can have resolved it. */
  private openIfAnswered(threadId: string): void {
    if (this.heedsSeen) return;
    const last = [...this.storedWhileLoading, ...this.outboundReview.values()].filter(({ env: { op } }) => op.type === "setThreadStatus" && op.threadId === threadId).at(-1);
    if (!last || !overlooksAnswer(last.env, this.shownThread(threadId))) return;
    const op: ReviewOp = { type: "setThreadStatus", threadId, status: "open" };
    this.opts.editor.applyRemoteReviewOp(op);
    this.localReviewOp(op);
  }

  private transmitReview(o: OutboundReview): void {
    if (o.after !== "confirmed" || !this.canSend || o.sentOn === this.ws) return;
    o.sentOn = this.ws!;
    const text = this.fit({ type: WS_MSG.Review, review: o.env });
    if (text === undefined) return;
    this.ws!.send(text);
    if (!this.confirmsReview) this.outboundReview.delete(o.env.id!);
  }

  private reviewStored(id: string): void {
    const o = this.outboundReview.get(id);
    // An overlay on its way here may have been read before this op was stored.
    if (o && this.loadingReview) this.storedWhileLoading.push(o);
    this.outboundReview.delete(id);
    this.settled(id);
    this.notify();
  }

  /** `on` is the document that the ops apply to; null: with all that is pending. Returns the
   *  one after them, if anything waits. */
  private moveAnchors(after: OutboundReview["after"], on: Document | null, ops: Op[]): Document | undefined {
    const waiting = [...this.outboundReview.values()].filter((o) => o.after === after);
    if (waiting.length === 0) return undefined;
    const { doc, mappers } = mappersOn(on ?? this.withPending(), ops);
    for (const o of waiting) o.env = { ...o.env, op: mapReviewOpAnchors(o.env.op, ...mappers) };
    return doc;
  }

  /** The document with all that is pending. Kept while somebody types, as applying all of it at
   *  every key gets slower with each one; anything else that happens makes it out of date. */
  private latest: { doc: Document; of: readonly unknown[] } | undefined;
  private withPending(): Document {
    const now = this.pendingState();
    const kept = this.latest;
    return kept && kept.of.every((x, i) => x === now[i]) ? kept.doc : applyOps(this.confirmed, this.pendingOps());
  }
  private keepLatest(doc: Document | undefined): void {
    this.latest = doc && { doc, of: this.pendingState() };
  }
  private pendingState(): unknown[] {
    return [this.confirmed, this.inflight?.edits, this.buffer, this.buffer.length];
  }

  /** What leads from the server's document at `version` to the one on screen. */
  private since(version: number): MapPosition[] {
    return [...this.recent.filter((c) => c.seq >= version).flatMap((c) => c.mappers), ...mappersOn(this.confirmed, this.pendingOps()).mappers];
  }

  private onServerReview(env: ReviewOpEnvelope): void {
    this.reviewBuffer.push(env);
    this.drainReview();
  }

  /** Apply inbound review ops our document is ready for, moving their anchors past
   *  whatever happened since they were made. (ReviewOps commute, so no OT.) */
  private drainReview(): void {
    if (!this.reviewReady || this.reviewBuffer.length === 0) return;
    const ready = this.reviewBuffer.filter((e) => e.dependsOnSeq <= this.version);
    this.reviewBuffer = this.reviewBuffer.filter((e) => e.dependsOnSeq > this.version);
    for (const env of ready) {
      const op = soundReviewOp(env.op);
      if (!op) continue;
      // By way of another server, it can come after an answer that the server had later.
      if (op.type === "setThreadStatus" && overlooksAnswer(env, this.shownThread(op.threadId))) continue;
      const { editor } = this.opts;
      editor.applyRemoteReviewOp(mapReviewOpAnchors(op, ...this.since(env.dependsOnSeq)));
      if (!("threadId" in op)) continue;
      // What we have said there and isn't stored yet comes after it for everybody else.
      for (const { env } of this.outboundReview.values()) {
        const own = env.op;
        if (!("threadId" in own) || own.threadId !== op.threadId || overlooksAnswer(env, this.shownThread(own.threadId))) continue;
        if (own.type === "addComment") editor.applyRemoteReviewOp({ type: "removeComment", threadId: own.threadId, commentId: own.c.id });
        editor.applyRemoteReviewOp(own);
      }
      if (op.type === "addComment") this.openIfAnswered(op.threadId);
    }
  }

  /** Replace the overlay with the server's plus our own unconfirmed records. Live
   *  review ops wait meanwhile; they are id-keyed, so one that is already part of
   *  the fetched overlay does no harm. */
  private async loadReview(): Promise<void> {
    if (this.loadingReview) return;
    if (this.reviewTimer) clearTimeout(this.reviewTimer);
    this.reviewTimer = null;
    this.loadingReview = true;
    let loaded = false;
    const [ws, comments] = [this.ws, this.comments];
    try {
      let { layer, version } = await this.opts.fetchReview!();
      if (this.ws === ws && version > this.version) await this.catchUp();
      if (this.ws !== ws || version > this.version) return;
      layer = mapReviewAnchorsAll(soundReview(layer), this.since(version));
      // Resolved before a reply that is in it: applied once more, that would last, since the reply
      // doesn't open the thread a second time.
      const has = new Set(layer.threads.flatMap((t) => t.comments.map((c) => c.id)));
      this.reviewBuffer = this.reviewBuffer.filter(({ op }, i, all) => op.type !== "setThreadStatus"
        || !all.slice(i + 1).some(({ op: later }) => later.type === "addComment" && later.threadId === op.threadId && has.has(later.c.id)));
      for (const { env, after } of [...this.storedWhileLoading, ...this.outboundReview.values()]) {
        const { op } = env;
        if (op.type === "setThreadStatus" && overlooksAnswer(env, layer.threads.find((t) => t.id === op.threadId))) continue;
        const since = after === "confirmed" ? this.since(env.dependsOnSeq)
          : after === "inflight" ? mappersOn(applyOps(this.confirmed, opsOf(this.inflight?.edits)), opsOf(this.buffer)).mappers : [];
        layer = applyReviewOp(layer, mapReviewOpAnchors(env.op, ...since)).layer;
      }
      const known = new Set(this.opts.editor.getReview().threads.flatMap((t) => t.comments.map((c) => c.id)));
      this.opts.editor.seedReview(layer);
      for (const t of layer.threads) if (t.comments.some((c) => !known.has(c.id))) this.openIfAnswered(t.id);
      loaded = true;
    } catch (e) {
      console.error("[collab] comments could not be loaded", e);
    } finally {
      this.storedWhileLoading = [];
      this.loadingReview = false;
      // The next connection loads them, unless it is there already and left it to this.
      if (this.ws && this.ws !== ws && this.state === "online") void this.loadReview();
    }
    if (this.ws !== ws) return;
    if (this.comments !== comments) return this.loadReview();
    if (!loaded) {
      this.reviewTimer = setTimeout(() => void this.loadReview(), pauseBefore(++this.reviewTries));
      this.opts.onReviewLoaded?.(false);
      return;
    }
    if (this.reviewTries > 0) this.opts.onReviewLoaded?.(true);
    this.reviewTries = 0;
    this.reviewReady = true;
    this.drainReview();
    this.endReviewWaits();
  }

  // ---- presence ---------------------------------------------------------------

  private applyPeer(siteId: string, user: UserInfo | undefined, selection: PeerSelection | null): void {
    if (siteId === currentSiteId()) return; // never show our own caret
    const isNew = !this.peers.has(siteId);
    this.peers.set(siteId, user);
    this.opts.editor.setPeerPresence(siteId, user, selection);
    if (isNew) this.opts.onUserEntered?.(siteId, user);
    this.emitPresence();
  }

  private removePeer(siteId: string): void {
    const user = this.peers.get(siteId);
    if (!this.peers.delete(siteId)) return;
    this.opts.editor.removePeer(siteId);
    this.opts.onUserLeave?.(siteId, user);
    this.emitPresence();
  }

  private emitPresence(): void {
    this.opts.onPresence?.([...this.peers.entries()].map(([siteId, user]) => ({ siteId, user })));
  }

  getVersion(): number {
    return this.version;
  }

  destroy(): void {
    this.destroyed = true;
    this.listeners.abort();
    for (const t of [this.presenceTimer, this.retryTimer, this.renewTimer, this.ackTimer, this.readyTimer, this.reviewTimer]) if (t) clearTimeout(t);
    const ws = this.ws;
    this.ws = null;
    ws?.close();
    this.endReviewWaits();
  }
}
