// Collaboration wire protocol constants, shared by the editor's SyncClient and
// the server's Broadcaster + /ws route. Both ends compare a raw `msg.type`
// string, so centralizing the discriminators here is what stops the two from
// drifting. Payload shapes live with each end (see SyncClient / Broadcaster).

/** Version of the protocol described in docs/PROTOCOL.md. The editor states its own in
 *  `hello`, and learns the server's from `ready`. Raise it for anything the other side
 *  has to know about; additions that can be ignored need no new version. Snapshots written
 *  under a lower one are not used (see migration V12), so raising it takes a migration that
 *  marks those there are with the new one. */
export const PROTOCOL_VERSION = 2;
/** The oldest editor this server still talks to. */
export const MIN_PROTOCOL_VERSION = 1;

/** WebSocket message `type` discriminators. Direction noted per entry. */
export const WS_MSG = {
  /** client → server: identify (siteId + user + `protocol`), request roster. */
  Hello: "hello",
  /** client → server: a fresh token for a connection whose token is about to expire. */
  Auth: "auth",
  /** client → server: submit a change for the canonical order. */
  Submit: "submit",
  /** both ways: ephemeral caret/selection presence. */
  Presence: "presence",
  /** both ways: a review op (suggestion/comment). */
  Review: "review",
  /** server → client: the connection is in the room. Carries the granted
   *  `role`, the document's `head` version and, when the token expires, `expiresAt`
   *  (epoch ms) and `expiresIn` (ms from now, as the clock over there may be wrong). Also the server's `protocol`,
   *  and `seen` if it heeds what a review op says of the comments that its author had seen. */
  Ready: "ready",
  /** server → client: a review op was stored (`reviewId`). */
  ReviewAck: "reviewAck",
  /** server → client: a message was refused: `code`, `message`, and the `changeId` or
   *  `reviewId` it concerns. */
  Error: "error",
  /** server → client: full roster snapshot on join. */
  Roster: "roster",
  /** server → client: an accepted change (also the sender's ack). */
  Change: "change",
  /** server → client: a peer left the room. */
  Leave: "leave",
} as const;

/** Application close codes on /ws. */
export const WS_CLOSE = {
  /** No valid token, or it expired. Reconnect with a fresh one. */
  Unauthorized: 4401,
  /** The token is valid but does not cover this document. */
  Forbidden: 4403,
  NotFound: 4404,
  /** The editor is too old for this server; reconnecting will not help. */
  UpgradeRequired: 4426,
} as const;

export type WsMsgType = (typeof WS_MSG)[keyof typeof WS_MSG];

/** Webhook event names dispatched to third-party integrations. */
export const WEBHOOK_EVENT = {
  /** The last collaborator left a document (debounced). */
  SessionEnded: "document.session_ended",
  /** A review op @-mentioned someone. */
  CommentMention: "comment.mention",
  /** Somebody started a thread, or answered in one. */
  CommentCreated: "comment.created",
  CommentReplied: "comment.replied",
  /** A thread was resolved, or opened again. */
  CommentResolved: "comment.resolved",
  CommentReopened: "comment.reopened",
  /** Somebody made suggestions, or accepted or rejected some, and has stopped. */
  SuggestionCreated: "suggestion.created",
  SuggestionResolved: "suggestion.resolved",
  /** Sent on request, to try an endpoint out. */
  Test: "webhook.test",
} as const;

/** Subscribes a webhook to every event, those of later versions included. */
export const ALL_WEBHOOK_EVENTS = "*";

export type WebhookEvent = (typeof WEBHOOK_EVENT)[keyof typeof WEBHOOK_EVENT];
