// ChangeStore — the persistence layer for the collaboration backend.
//
// A document is stored as a base snapshot (version 0) plus an append-only,
// totally-ordered change log; the server assigns each accepted change its
// canonical seq. Reconstructing a version = newest snapshot + replay of the
// changes after it (see shared/replay). Media is content-addressed (sha256).
//
// The interface is narrow so the Postgres impl below can later be swapped for a
// different store without touching the server.

import type { Pool, PoolClient } from "pg";
import { PROTOCOL_VERSION, SNAPSHOT_VERSION, transformOps, type Change, type EditAmounts, type Op, type ReviewLayer, type ReviewOpEnvelope, type SerializedDocument, type UserInfo } from "@cw/shared";
import type { ResolvedFontsConfig } from "@forevka/wordcanvas/export";
import { mediaKey, type MediaStorage } from "../media/MediaStorage";
import { RefusedError, withStored } from "./refused";
import { toJson } from "./storable";

export type { ResolvedFontsConfig } from "@forevka/wordcanvas/export";

export interface DocSnapshotRecord {
  docId: string;
  /** Document version this snapshot represents (0 = base, N = after N changes). */
  version: number;
  snapshot: SerializedDocument;
}

export interface MediaRecord {
  hash: string;
  mime: string;
  bytes: Uint8Array;
}

/** One row of a document's edit history (for the activity panel). */
export interface ActivityEntry {
  seq: number;
  userId: string | null;
  firstName: string;
  lastName: string;
  ts: number;
  origin: Change["origin"];
  opCount: number;
  /** In a page of the history only, as the next one. */
  amounts?: EditAmounts;
  /** It put another document in the place of this one. */
  whole?: boolean;
}

/** A stretch of the log: at most `limit` edits, the newest of those before `before` and not before `from`. */
export interface ActivityPage {
  limit: number;
  before?: number;
  from?: number;
}

export interface DocumentActivity {
  docId: string;
  createdBy: string | null;
  creatorFirstName: string;
  creatorLastName: string;
  createdAt: number;
  entries: ActivityEntry[];
}

/** One row of the dashboard's document list. */
export interface DocumentSummary {
  docId: string;
  title: string | null;
  createdBy: string | null;
  creatorFirstName: string;
  creatorLastName: string;
  createdAt: number;
  headVersion: number;
  /** Distinct authors who have a recorded change (NULL authors excluded). */
  contributorCount: number;
  /** ts of the most recent change, or null if none. */
  lastEditedAt: number | null;
  /** When it was moved to the trash, or null. */
  trashedAt: number | null;
}

export interface ListDocumentsQuery {
  /** Part of the title, or a whole document id. */
  search?: string;
  /** List the trash instead. */
  trashed?: boolean;
  limit?: number;
  offset?: number;
}

/** What a namespace holds, the trash included. */
export interface NamespaceUsage {
  documents: number;
  /** Bytes of stored images. */
  mediaBytes: number;
  /** Bytes of document content and history, as the database stores them. */
  contentBytes: number;
}

/** What is quick to find out about a document. */
export interface DocumentBrief {
  title: string | null;
  createdBy: string | null;
  /** Another one after every edit, comment and suggestion, and never one that a deleted
   *  document of the same id had. */
  revision: string;
  /** Tells it from a deleted document of the same id. Without it, those who may not see the
   *  history have to open the document again after a lost connection. */
  created?: string;
}

/** What a document takes up, and when it was last worked on. */
export interface DocumentInfo {
  docId: string;
  title: string | null;
  createdBy: string | null;
  createdAt: number;
  trashedAt: number | null;
  /** The newest version: how many changes there have been. */
  version: number;
  /** How many versions somebody named. */
  namedVersions: number;
  /** As the database stores them. Images that other documents use too count for each. */
  bytes: { snapshots: number; changes: number; images: number };
  /** `by` is null if nobody was named; its names are empty if only the id is known. */
  lastChange: { at: number; by: UserInfo | null } | null;
}

/** The review ops, by serial, that a user's suggestion events have not covered yet. */
export interface ReviewBatch {
  user: UserInfo;
  after: number;
  upTo: number;
}

export interface DocumentRef {
  namespace: string;
  docId: string;
}

/** One row of the dashboard's user list. */
export interface UserSummary {
  id: string;
  firstName: string;
  lastName: string;
  docsCreated: number;
  changeCount: number;
  lastActive: number | null;
}

export interface WebhookRecord {
  id: string;
  url: string;
  secret: string;
  events: string[];
  active: boolean;
  createdAt: number;
}

export interface DeliveryRecord {
  id: string;
  webhookId: string;
  docId: string | null;
  event: string;
  status: "success" | "failed";
  responseCode: number | null;
  attempts: number;
  lastError: string | null;
  createdAt: number;
  /** When it is tried again; null if it isn't. */
  retryAt: number | null;
}

/** A delivery with what was sent; null once that is no longer kept. */
export type StoredDelivery = DeliveryRecord & { body: string | null };

/** How the last try went, and in how long there is another; without `retryInMs` there is none. */
export type DeliveryOutcome = Pick<DeliveryRecord, "status" | "responseCode" | "attempts" | "lastError"> & { retryInMs?: number | null };
export type NewDelivery = Pick<StoredDelivery, "webhookId" | "docId" | "event" | "body"> & DeliveryOutcome;

/** Which deliveries to take on: see claimRetries. */
export interface RetryClaim {
  limit: number;
  /** What the caller is at already, by webhook. Those get no more. */
  running: readonly { webhookId: string; namespace: string; count: number }[];
  /** At most this many for the same webhook, and for the same namespace with `running`. */
  perWebhook: number;
  perNamespace: number;
  /** Nobody else gets them for this long. */
  leaseMs: number;
}
export type ClaimedDelivery = StoredDelivery & { namespace: string; webhook: WebhookRecord };

/** Those that get nothing more until something of theirs is done. */
export function fullNamespaces(running: RetryClaim["running"], due: readonly ClaimedDelivery[], perNamespace: number): string[] {
  const n = new Map<string, number>();
  for (const { namespace, count } of [...running, ...due.map((d) => ({ namespace: d.namespace, count: 1 }))]) n.set(namespace, (n.get(namespace) ?? 0) + count);
  return [...n].flatMap(([namespace, count]) => (count >= perNamespace ? [namespace] : []));
}

/** A 3rd-party integration token (API key). The hash is never returned. */
export interface ApiTokenRecord {
  id: string;
  name: string;
  prefix: string;
  active: boolean;
  createdAt: number;
  lastUsedAt: number | null;
}

/** A review op with its position in the log. */
export type StoredReviewOp = ReviewOpEnvelope & { serial: number };

/** The review overlay folded up to `lastOp`, anchored to document `version`. */
export interface ReviewSnapshotRecord {
  version: number;
  lastOp: number;
  layer: ReviewLayer;
}

/** A point in a document's history that somebody named. */
export interface VersionRecord {
  id: string;
  version: number;
  name: string;
  createdBy: string | null;
  firstName: string;
  lastName: string;
  createdAt: number;
}

/** The namespace used when nothing says otherwise (and by an open server). */
export const DEFAULT_NAMESPACE = "default";

/** createDocument was given an id that is already taken. */
export class DocumentExistsError extends Error {
  readonly statusCode = 409;
  constructor(docId: string) {
    super(`document ${docId} already exists`);
  }
}

export interface CreateDocumentOptions {
  docId?: string;
  createdBy?: string;
  title?: string;
  fontsConfig?: ResolvedFontsConfig;
  /** Images the document uses (see linkMedia). */
  media?: string[];
  /** Suggestions and comments that belong to its first version. */
  review?: ReviewLayer;
}

/** A store is bound to one namespace: it never returns or changes rows of another. */
export interface ChangeStore {
  /** The same store bound to another namespace. */
  scoped(namespace: string): ChangeStore;
  /** Whether the document exists in this namespace and is not in the trash. */
  hasDocument(docId: string): Promise<boolean>;
  /** Create a document from a base snapshot (stored as version 0). */
  createDocument(
    base: SerializedDocument,
    opts?: CreateDocumentOptions,
  ): Promise<{ docId: string; version: number }>;
  /** Rename a document (dashboard / upload filename). */
  setDocumentTitle(docId: string, title: string): Promise<void>;
  /** The document's saved custom-font config, or null if none. */
  getFontsConfig(docId: string): Promise<ResolvedFontsConfig | null>;
  /** Set (or clear) the document's custom-font config. */
  setFontsConfig(docId: string, cfg: ResolvedFontsConfig | null): Promise<void>;
  /** A document's title (for export filenames), or null if unset/missing. */
  getDocumentTitle(docId: string): Promise<string | null>;
  /** Null if there is no such document. */
  getBrief(docId: string): Promise<DocumentBrief | null>;
  /** Those of the given documents that exist, in the trash or not, in the given order. */
  getDocumentInfo(docIds: string[]): Promise<DocumentInfo[]>;
  /** Documents, newest first. Everything outside the trash if no query is given. */
  listDocuments(query?: ListDocumentsQuery): Promise<DocumentSummary[]>;
  countDocuments(query?: Pick<ListDocumentsQuery, "search" | "trashed">): Promise<number>;
  /** Move a document to the trash, or back. False if there was nothing to do. */
  setTrashed(docId: string, trashed: boolean): Promise<boolean>;
  /** Delete a document and its whole history for good, in the trash or not. */
  deleteDocument(docId: string): Promise<boolean>;
  usage(): Promise<NamespaceUsage>;
  /** Delete everything in this namespace: documents, images, users, webhooks, API keys. */
  deleteNamespace(): Promise<void>;
  /** User list for the dashboard, most-recently-seen first. */
  listUsers(): Promise<UserSummary[]>;
  /** Registered webhook endpoints. */
  listWebhooks(): Promise<WebhookRecord[]>;
  createWebhook(input: { url: string; secret: string; events: string[] }): Promise<WebhookRecord>;
  deleteWebhook(id: string): Promise<void>;
  setWebhookActive(id: string, active: boolean): Promise<void>;
  setWebhookEvents(id: string, events: string[]): Promise<void>;
  /** Append a webhook delivery to the log, after the first try. */
  recordDelivery(rec: NewDelivery): Promise<DeliveryRecord>;
  /** Note how a further try went. With `claimed`, the `retryAt` that claimRetries gave, only
   *  if nobody else has taken the delivery on since. */
  updateDelivery(id: string, outcome: DeliveryOutcome, claimed?: number | null): Promise<void>;
  /** Take on deliveries, in every namespace, that are due for another try. Namespaces take
   *  turns, and so do the webhooks of each, with the longest due first. No two callers get the
   *  same one. `nextInMs`: when to ask again for the webhooks that are neither in `running` nor
   *  in the answer, in namespaces with room for more; null if nothing of theirs waits. */
  claimRetries(claim: RetryClaim): Promise<{ due: ClaimedDelivery[]; nextInMs: number | null }>;
  /** Delivery log, newest first, optionally scoped to one webhook. */
  listDeliveries(webhookId?: string): Promise<DeliveryRecord[]>;
  getDelivery(id: string): Promise<StoredDelivery | null>;
  /** Integration tokens (API keys) for machine-to-machine upload. */
  createApiToken(input: { name: string; tokenHash: string; prefix: string }): Promise<ApiTokenRecord>;
  listApiTokens(): Promise<ApiTokenRecord[]>;
  revokeApiToken(id: string): Promise<void>;
  /** The namespace an active token belongs to, or null if the hash matches none.
   *  Looks across namespaces (the token is what selects one); touches last_used_at. */
  verifyApiToken(tokenHash: string): Promise<string | null>;
  /** Newest snapshot (base or checkpoint), optionally none later than `atMost`. Leaves out
   *  checkpoints by a server with a lower PROTOCOL_VERSION that ran on the same data after the
   *  upgrade: it doesn't know all edits, and they are missing there. The same goes for
   *  getReviewSnapshot. Version 0 always counts. */
  getSnapshot(docId: string, atMost?: number): Promise<DocSnapshotRecord | null>;
  /** Store the document as it is at `version`. A no-op if that version has one, unless it is
   *  one that getSnapshot leaves out: that is replaced. */
  putSnapshot(docId: string, version: number, snapshot: SerializedDocument): Promise<void>;
  /** Changes with sinceSeq <= seq (< beforeSeq), in seq order. */
  getChanges(docId: string, sinceSeq: number, beforeSeq?: number): Promise<Change[]>;
  /** Append a change: assign the next canonical seq, bump head_version, return
   *  the change with its seq. Idempotent on change.id (re-submits are no-ops). */
  appendChange(docId: string, change: Change): Promise<Change>;
  /** Append a change together with what it does to comments and suggestions, and name the
   *  version before it, unless that has a name already: all of it or nothing. `before` is the
   *  id of that named version. Null, and nothing is stored, if there is a newer version than
   *  the one the change was made on, or a review op after `seen`, or if it is another document
   *  with the same id: one that wasn't `created` then (see getBrief). */
  appendWithReview(
    docId: string, change: Change, review: ReviewOpEnvelope[], seen: number, keep: { name: string; createdBy?: string }, created?: string,
  ): Promise<{ change: Change; before: string } | null>;
  /** Do something while no other process can store an edit, a comment or a suggestion in the
   *  document. Only `appendWithReview` of the store that `work` is given can. */
  held<T>(docId: string, work: (store: ChangeStore) => Promise<T>): Promise<T>;
  /** Latest version (number of accepted changes), or null if no such document. */
  getHead(docId: string): Promise<number | null>;
  /** Upsert a caller-supplied user (id + names) for attribution. */
  upsertUser(user: UserInfo): Promise<void>;
  /** Edit history with author names, newest first, or null if the document is missing. All of it
   *  without `page`; with it, each entry also says how much it wrote and deleted. */
  getActivity(docId: string, page?: ActivityPage): Promise<DocumentActivity | null>;
  /** False if this namespace had the image already. */
  putMedia(rec: MediaRecord): Promise<boolean>;
  getMedia(hash: string): Promise<MediaRecord | null>;
  /** Record that a document uses these images, which makes them readable through it. */
  linkMedia(docId: string, hashes: string[]): Promise<void>;
  documentHasMedia(docId: string, hash: string): Promise<boolean>;
  /** Delete documents, in every namespace, that the server accepted nothing for since
   *  `before` (epoch ms). */
  purgeIdleDocuments(before: number): Promise<DocumentRef[]>;
  /** Delete documents, in every namespace, that were trashed before `before`. */
  purgeTrash(before: number): Promise<DocumentRef[]>;
  /** Delete, in every namespace, images stored before `before` that no document uses,
   *  and what webhooks sent before then (the log of deliveries stays). */
  purgeLeftovers(before: number): Promise<void>;
  // ---- review layer (track changes + comments) ----------------------------
  /** Append a review op to the document's review log (separate from changes).
   *  Idempotent on env.id: false means it was stored before. With `seen`, the serial of the
   *  last one the caller knows of, null means that there are newer ones, and that it was not
   *  stored: another process may just have deleted the thread that this one replies to. With
   *  `head` the same goes for a version restored since that one. */
  appendReviewOp(docId: string, env: ReviewOpEnvelope, seen?: number, head?: number): Promise<boolean | null>;
  /** The review op log in append order — fold through applyReviewOp to rebuild
   *  the overlay (a late joiner then fast-forwards anchors to head). `after` skips
   *  the ones up to that serial. */
  getReviewOps(docId: string, after?: number): Promise<StoredReviewOp[]>;
  /** The newest folded overlay, if one was written, optionally for no version later than
   *  `atMost`. At 0 it is what the document was created with. */
  getReviewSnapshot(docId: string, atMost?: number): Promise<ReviewSnapshotRecord | null>;
  putReviewSnapshot(docId: string, rec: ReviewSnapshotRecord): Promise<void>;
  /** From here on, what this user does with suggestions waits to be told (see
   *  claimReviewBatches). A no-op if something is waiting, or was told, already. */
  openReviewBatch(docId: string, userId: string): Promise<void>;
  /** What of one user, or of everybody, nobody was told of yet. Each op is given out once,
   *  however many processes ask. */
  claimReviewBatches(docId: string, userId?: string): Promise<ReviewBatch[]>;
  // ---- named versions -------------------------------------------------------
  /** Newest first. */
  listVersions(docId: string): Promise<VersionRecord[]>;
  /** A named version, with the serial of the last review op there was when it was named, or
   *  null if the document has none of that id and number. */
  getNamedVersion(docId: string, id: string, version: number): Promise<{ name: string; lastOp: number } | null>;
  /** Name a version, with the suggestions there were at the end of it. */
  createVersion(docId: string, input: { version: number; name: string; createdBy?: string }): Promise<VersionRecord>;
}

/** What amountsOf (shared) says, of an op `o`. A version that takes the place of everything isn't read. */
const TEXT_IN = "(SELECT coalesce(sum(char_length(t #>> '{}')), 0) FROM jsonb_path_query(o, 'strict $.**.runs[*].text') t WHERE jsonb_typeof(t) = 'string')";
const AMOUNTS = `
  SELECT coalesce(sum(n), 0) AS written, coalesce(sum(n) FILTER (WHERE o ? 'suggestion'), 0) AS suggested,
         CASE WHEN bool_or(gone) THEN NULL ELSE coalesce(sum(less), 0) END AS deleted
    FROM (
      SELECT o,
        CASE WHEN o->>'type' = 'insertText' THEN char_length(o->>'text')
             WHEN o->>'type' IN ('insertRuns', 'insertBlock', 'insertTableRow', 'insertTableColumn') AND o->'moved' IS DISTINCT FROM 'true' THEN ${TEXT_IN} END AS n,
        CASE WHEN o->>'type' = 'deleteRange' AND jsonb_typeof(o->'start') = 'number' AND jsonb_typeof(o->'end') = 'number'
             THEN greatest((o->>'end')::numeric - (o->>'start')::numeric, 0) END AS less,
        o->>'type' IN ('removeBlock', 'removeTableRow', 'removeTableColumn') AND o->'moved' IS DISTINCT FROM 'true' AS gone
      FROM jsonb_array_elements(CASE WHEN c.ops->0->>'type' = 'setDocument' THEN '[]' ELSE c.ops END) o
    ) each_op`;

const DELIVERY_COLS = `v.id, v.webhook_id, v.doc_id, v.event, v.status, v.response_code, v.attempts, v.last_error,
              (extract(epoch from v.created_at) * 1000)::bigint AS created_at, (extract(epoch from v.retry_at) * 1000)::bigint AS retry_at`;
const CHANGE_COLS = "seq, change_id, base_version, site_id, user_id, origin, ts, ops, selection";

export interface PgStoreOptions {
  namespace?: string;
  /** Keep image bytes here rather than in Postgres. Images already in Postgres are
   *  still read from there until moveMedia() has moved them. */
  media?: MediaStorage;
}

/** For a connection that is lost while nothing is asked of it. Without this the process would
 *  end; the next query says it too. */
const lost = (): void => {};

export class PgChangeStore implements ChangeStore {
  private readonly namespace: string;
  private readonly media: MediaStorage | undefined;

  constructor(
    private readonly pool: Pool,
    opts: PgStoreOptions = {},
    /** The connection that holds a document, in `held`. */
    private readonly holder?: PoolClient,
  ) {
    this.namespace = opts.namespace ?? DEFAULT_NAMESPACE;
    this.media = opts.media;
  }

  scoped(namespace: string): ChangeStore {
    if (namespace === this.namespace) return this;
    return new PgChangeStore(this.pool, { namespace, ...(this.media ? { media: this.media } : {}) });
  }

  async hasDocument(docId: string): Promise<boolean> {
    const res = await this.pool.query("SELECT 1 FROM documents WHERE id = $1 AND namespace = $2 AND deleted_at IS NULL", [docId, this.namespace]);
    return (res.rowCount ?? 0) > 0;
  }

  async createDocument(
    base: SerializedDocument,
    opts: CreateDocumentOptions = {},
  ): Promise<{ docId: string; version: number }> {
    const { docId, createdBy = null, title = null, fontsConfig, media = [], review } = opts;
    const fonts = fontsConfig ? toJson(fontsConfig) : null;
    const client = await this.pool.connect();
    try {
      await client.query("BEGIN");
      const row = docId
        ? await client.query<{ id: string }>(
            "INSERT INTO documents (id, created_by, title, fonts_config, namespace) VALUES ($1, $2, $3, $4, $5) ON CONFLICT (id) DO NOTHING RETURNING id",
            [docId, createdBy, title, fonts, this.namespace],
          )
        : await client.query<{ id: string }>(
            "INSERT INTO documents (created_by, title, fonts_config, namespace) VALUES ($1, $2, $3, $4) RETURNING id",
            [createdBy, title, fonts, this.namespace],
          );
      if (docId && row.rows.length === 0) throw new DocumentExistsError(docId);
      const id = row.rows[0]!.id;
      await client.query("INSERT INTO snapshots (doc_id, version, doc, protocol) VALUES ($1, 0, $2, $3)", [
        id,
        toJson(base.doc),
        PROTOCOL_VERSION,
      ]);
      await client.query("INSERT INTO document_media (doc_id, hash) SELECT $1, unnest($2::text[]) ON CONFLICT DO NOTHING", [id, media]);
      // Together with the text: a document that keeps deleted words makes no sense without it.
      if (review) await client.query("INSERT INTO review_snapshots (doc_id, version, last_op, layer, protocol) VALUES ($1, 0, 0, $2, $3)", [id, toJson({ ...review, docId: id }), PROTOCOL_VERSION]);
      await client.query("COMMIT");
      return { docId: id, version: 0 };
    } catch (e) {
      await client.query("ROLLBACK");
      throw e;
    } finally {
      client.release();
    }
  }

  async getSnapshot(docId: string, atMost?: number): Promise<DocSnapshotRecord | null> {
    const res = await this.pool.query<{ version: string; doc: unknown }>(
      "SELECT version, doc FROM snapshots WHERE doc_id IN (SELECT id FROM documents WHERE id = $1 AND namespace = $2) AND ($3::bigint IS NULL OR version <= $3) AND (protocol >= $4 OR version = 0) ORDER BY version DESC LIMIT 1",
      [docId, this.namespace, atMost ?? null, PROTOCOL_VERSION],
    );
    if ((res.rowCount ?? 0) === 0) return null;
    const r = res.rows[0]!;
    return {
      docId,
      version: Number(r.version),
      snapshot: { version: SNAPSHOT_VERSION, doc: r.doc as SerializedDocument["doc"] },
    };
  }

  async putSnapshot(docId: string, version: number, snapshot: SerializedDocument): Promise<void> {
    await this.pool.query(
      `INSERT INTO snapshots AS old (doc_id, version, doc, protocol)
       SELECT id, $3, $4, $5 FROM documents WHERE id = $1 AND namespace = $2
       ON CONFLICT (doc_id, version) DO UPDATE SET doc = excluded.doc, protocol = excluded.protocol, created_at = now()
        WHERE old.version > 0 AND coalesce(old.protocol, 0) < excluded.protocol`,
      [docId, this.namespace, version, toJson(snapshot.doc), PROTOCOL_VERSION],
    );
  }

  async getChanges(docId: string, sinceSeq: number, beforeSeq?: number): Promise<Change[]> {
    const res = await this.pool.query(
      `SELECT ${CHANGE_COLS} FROM changes WHERE doc_id IN (SELECT id FROM documents WHERE id = $1 AND namespace = $2) AND seq >= $3 AND ($4::bigint IS NULL OR seq < $4) ORDER BY seq ASC`,
      [docId, this.namespace, sinceSeq, beforeSeq ?? null],
    );
    return res.rows.map((r) => this.rowToChange(docId, r));
  }

  async appendChange(docId: string, change: Change): Promise<Change> {
    const client = await this.pool.connect();
    try {
      await client.query("BEGIN");
      // Lock the document row to serialize seq assignment.
      const doc = await client.query<{ head_version: string }>(
        // Whoever still had it open when it went to the trash must not change it there.
        "SELECT head_version FROM documents WHERE id = $1 AND namespace = $2 AND deleted_at IS NULL FOR UPDATE",
        [docId, this.namespace],
      );
      if ((doc.rowCount ?? 0) === 0) throw new RefusedError(404, "document not found");
      // Idempotency: a re-submitted change (same id) returns the stored one.
      const existing = await client.query(
        `SELECT ${CHANGE_COLS} FROM changes WHERE doc_id = $1 AND change_id = $2`,
        [docId, change.id],
      );
      if ((existing.rowCount ?? 0) > 0) {
        await client.query("COMMIT");
        return this.rowToChange(docId, existing.rows[0]);
      }
      const seq = Number(doc.rows[0]!.head_version);

      // OT: if the change was generated against an older version, rebase its ops
      // onto current head by transforming against the changes committed since —
      // same transform + side the client used, so the two agree (TP1).
      let ops: Op[] = change.ops;
      if (change.baseVersion < seq) {
        const concurrent = await client.query<{ ops: Op[] }>(
          "SELECT ops FROM changes WHERE doc_id = $1 AND seq >= $2 AND seq < $3 ORDER BY seq ASC",
          [docId, change.baseVersion, seq],
        );
        const against = concurrent.rows.flatMap((r) => r.ops);
        ops = withStored(() => transformOps(change.ops, against, "right"), () => transformOps(change.ops, change.ops, "right"));
      }

      const stored = { ...change, ops, seq };
      await this.insertChange(client, docId, stored);
      await client.query("COMMIT");
      return stored;
    } catch (e) {
      await client.query("ROLLBACK");
      throw e;
    } finally {
      client.release();
    }
  }

  private async insertChange(client: PoolClient, docId: string, change: Change & { seq: number }): Promise<void> {
    await client.query(
      `INSERT INTO changes (doc_id, ${CHANGE_COLS})
       VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9, $10)`,
      [
        docId,
        change.seq,
        change.id,
        change.baseVersion,
        change.siteId,
        change.userId ?? null,
        change.origin,
        change.ts,
        toJson(change.ops),
        change.selectionAfter != null ? toJson(change.selectionAfter) : null,
      ],
    );
    await client.query("UPDATE documents SET head_version = $1, updated_at = now() WHERE id = $2", [change.seq + 1, docId]);
  }

  async appendWithReview(
    docId: string, change: Change, review: ReviewOpEnvelope[], seen: number, keep: { name: string; createdBy?: string }, created?: string,
  ): Promise<{ change: Change; before: string } | null> {
    const append = async (client: PoolClient): Promise<{ change: Change; before: string } | null> => {
      const doc = await client.query<{ head_version: string; created: string }>(
        "SELECT head_version, extract(epoch from created_at)::text AS created FROM documents WHERE id = $1 AND namespace = $2 AND deleted_at IS NULL FOR UPDATE",
        [docId, this.namespace],
      );
      if (!doc.rows[0]) throw new RefusedError(404, "document not found");
      if (created !== undefined && doc.rows[0].created !== created) return null;
      const seq = Number(doc.rows[0].head_version);
      const newer = await client.query("SELECT 1 FROM review_ops WHERE doc_id = $1 AND id > $2 LIMIT 1", [docId, seen]);
      if (seq !== change.baseVersion || newer.rows.length > 0) return null;
      const named = await client.query<{ id: string }>("SELECT id FROM document_versions WHERE doc_id = $1 AND version = $2 AND last_op = $3 LIMIT 1", [docId, seq, seen]);
      const kept = named.rows[0] ?? (await client.query<{ id: string }>(
        "INSERT INTO document_versions (doc_id, version, name, created_by, last_op) VALUES ($1, $2, $3, $4, $5) RETURNING id",
        [docId, seq, keep.name, keep.createdBy ?? null, seen],
      )).rows[0]!;
      const stored = { ...change, seq };
      await this.insertChange(client, docId, stored);
      await client.query(
        `INSERT INTO review_ops (doc_id, op, depends_on_seq, author_id, op_id)
         SELECT $1, e->'op', (e->>'dependsOnSeq')::bigint, e->'author'->>'id', e->>'id' FROM jsonb_array_elements($2::jsonb) WITH ORDINALITY AS t(e, n) ORDER BY n`,
        [docId, toJson(review)],
      );
      return { change: stored, before: kept.id };
    };
    return this.holder ? append(this.holder) : this.transaction(append);
  }

  async held<T>(docId: string, work: (store: ChangeStore) => Promise<T>): Promise<T> {
    // For all that `work` does besides. Taken before the row is locked: those who wait for the
    // row then could have every other connection, and would never give one back.
    const own = await this.pool.connect();
    own.on("error", lost);
    try {
      return await this.transaction(async (client) => {
        // Not FOR UPDATE: what refers to the document, such as a checkpoint, can still be stored.
        await client.query("SELECT 1 FROM documents WHERE id = $1 AND namespace = $2 FOR NO KEY UPDATE", [docId, this.namespace]);
        const only = { query: own.query.bind(own), connect: () => Promise.reject(new Error("no further connection while a document is held")) } as unknown as Pool;
        return work(new PgChangeStore(only, { namespace: this.namespace, ...(this.media ? { media: this.media } : {}) }, client));
      });
    } finally {
      own.release();
      own.off("error", lost);
    }
  }

  private async transaction<T>(work: (client: PoolClient) => Promise<T>): Promise<T> {
    const client = await this.pool.connect();
    client.on("error", lost);
    try {
      await client.query("BEGIN");
      const result = await work(client);
      await client.query("COMMIT");
      return result;
    } catch (e) {
      await client.query("ROLLBACK");
      throw e;
    } finally {
      client.release();
      client.off("error", lost);
    }
  }

  async getHead(docId: string): Promise<number | null> {
    const res = await this.pool.query<{ head_version: string }>(
      "SELECT head_version FROM documents WHERE id = $1 AND namespace = $2",
      [docId, this.namespace],
    );
    return (res.rowCount ?? 0) > 0 ? Number(res.rows[0]!.head_version) : null;
  }

  async putMedia(rec: MediaRecord): Promise<boolean> {
    if (this.media) {
      const known = await this.pool.query("UPDATE media SET created_at = now() WHERE namespace = $1 AND hash = $2", [this.namespace, rec.hash]);
      if ((known.rowCount ?? 0) > 0) return false;
      // Bytes first: a row promises that they can be read.
      await this.media.put(mediaKey(this.namespace, rec.hash), rec.bytes, rec.mime);
    }
    // An image stored again is about to be used, so purgeLeftovers must see it as new.
    const res = await this.pool.query<{ fresh: boolean }>(
      `INSERT INTO media (namespace, hash, mime, bytes, size) VALUES ($1, $2, $3, $4, $5)
       ON CONFLICT (namespace, hash) DO UPDATE SET created_at = now() RETURNING xmax = 0 AS fresh`,
      [this.namespace, rec.hash, rec.mime, this.media ? null : Buffer.from(rec.bytes), rec.bytes.byteLength],
    );
    return res.rows[0]!.fresh;
  }

  async getMedia(hash: string): Promise<MediaRecord | null> {
    const res = await this.pool.query<{ mime: string; bytes: Buffer | null }>(
      "SELECT mime, bytes FROM media WHERE hash = $1 AND namespace = $2",
      [hash, this.namespace],
    );
    const r = res.rows[0];
    if (!r) return null;
    if (r.bytes) return { hash, mime: r.mime, bytes: new Uint8Array(r.bytes) };
    if (!this.media) throw new Error("this image is in object storage, which is not configured");
    const bytes = await this.media.get(mediaKey(this.namespace, hash));
    return bytes && { hash, mime: r.mime, bytes };
  }

  /** Move image bytes of every namespace out of Postgres, while the server runs.
   *  Can be stopped and run again. Returns how many were moved. */
  async moveMedia(onMoved?: (count: number) => void): Promise<number> {
    if (!this.media) throw new Error("no media storage to move images to");
    for (let count = 0; ; count++, onMoved?.(count)) {
      const res = await this.pool.query<{ namespace: string; hash: string; mime: string; bytes: Buffer }>(
        "SELECT namespace, hash, mime, bytes FROM media WHERE bytes IS NOT NULL LIMIT 1",
      );
      const r = res.rows[0];
      if (!r) return count;
      await this.media.put(mediaKey(r.namespace, r.hash), new Uint8Array(r.bytes), r.mime);
      await this.pool.query("UPDATE media SET bytes = NULL, size = octet_length(bytes) WHERE namespace = $1 AND hash = $2", [r.namespace, r.hash]);
    }
  }

  async linkMedia(docId: string, hashes: string[]): Promise<void> {
    if (hashes.length === 0) return;
    await this.pool.query(
      `INSERT INTO document_media (doc_id, hash)
       SELECT d.id, h FROM documents d, unnest($3::text[]) h WHERE d.id = $1 AND d.namespace = $2
       ON CONFLICT DO NOTHING`,
      [docId, this.namespace, hashes],
    );
  }

  async documentHasMedia(docId: string, hash: string): Promise<boolean> {
    const res = await this.pool.query(
      `SELECT 1 FROM document_media WHERE doc_id IN (SELECT id FROM documents WHERE id = $1 AND namespace = $2) AND hash = $3`,
      [docId, this.namespace, hash],
    );
    return (res.rowCount ?? 0) > 0;
  }

  async purgeIdleDocuments(before: number): Promise<DocumentRef[]> {
    return this.purge("updated_at", before);
  }

  async purgeTrash(before: number): Promise<DocumentRef[]> {
    return this.purge("deleted_at", before);
  }

  private async purge(column: "updated_at" | "deleted_at", before: number): Promise<DocumentRef[]> {
    const res = await this.pool.query<{ id: string; namespace: string }>(
      `DELETE FROM documents WHERE ${column} < $1 RETURNING id, namespace`,
      [new Date(before)],
    );
    return res.rows.map((r) => ({ namespace: r.namespace, docId: r.id }));
  }

  async purgeLeftovers(before: number): Promise<void> {
    const cutoff = new Date(before);
    const unused = `m.created_at < $1 AND NOT EXISTS (
         SELECT 1 FROM document_media dm JOIN documents d ON d.id = dm.doc_id
          WHERE dm.hash = m.hash AND d.namespace = m.namespace)`;
    await this.pool.query(`DELETE FROM media m WHERE ${unused} AND bytes IS NOT NULL`, [cutoff]);
    if (this.media) {
      const stored = await this.pool.query<{ namespace: string; hash: string }>(`SELECT namespace, hash FROM media m WHERE ${unused}`, [cutoff]);
      for (const r of stored.rows) await this.purgeStored(unused, cutoff, r);
    }
    await this.pool.query("UPDATE webhook_deliveries SET body = NULL WHERE body IS NOT NULL AND created_at < $1", [cutoff]);
  }

  /** Delete an image from object storage together with its row. The row stays locked until
   *  the object is gone, so that somebody who stores the same image meanwhile waits, and
   *  then stores it anew; and if the object can't be deleted, the row stays to say so. */
  private async purgeStored(unused: string, cutoff: Date, { namespace, hash }: { namespace: string; hash: string }): Promise<void> {
    const client = await this.pool.connect();
    try {
      await client.query("BEGIN");
      const row = await client.query(`DELETE FROM media m WHERE ${unused} AND namespace = $2 AND hash = $3`, [cutoff, namespace, hash]);
      if (row.rowCount) await this.media!.delete(mediaKey(namespace, hash));
      await client.query("COMMIT");
    } catch (e) {
      await client.query("ROLLBACK");
      throw e;
    } finally {
      client.release();
    }
  }

  async setTrashed(docId: string, trashed: boolean): Promise<boolean> {
    const res = await this.pool.query(
      `UPDATE documents SET deleted_at = CASE WHEN $3 THEN now() END, updated_at = now()
        WHERE id = $1 AND namespace = $2 AND (deleted_at IS NULL) = $3`,
      [docId, this.namespace, trashed],
    );
    return (res.rowCount ?? 0) > 0;
  }

  async deleteDocument(docId: string): Promise<boolean> {
    const res = await this.pool.query("DELETE FROM documents WHERE id = $1 AND namespace = $2", [docId, this.namespace]);
    return (res.rowCount ?? 0) > 0;
  }

  async deleteNamespace(): Promise<void> {
    // Object storage first. If it fails, the rows still say what is left to delete.
    if (this.media) {
      const res = await this.pool.query<{ hash: string }>("SELECT hash FROM media WHERE namespace = $1 AND bytes IS NULL", [this.namespace]);
      for (const { hash } of res.rows) await this.media.delete(mediaKey(this.namespace, hash));
    }
    for (const table of ["documents", "media", "users", "webhooks", "api_tokens"]) {
      await this.pool.query(`DELETE FROM ${table} WHERE namespace = $1`, [this.namespace]);
    }
  }

  async usage(): Promise<NamespaceUsage> {
    const res = await this.pool.query<{ documents: string; media: string; content: string }>(
      `WITH d AS (SELECT id FROM documents WHERE namespace = $1)
       SELECT (SELECT count(*) FROM d) AS documents,
              (SELECT coalesce(sum(coalesce(size, octet_length(bytes))), 0) FROM media WHERE namespace = $1) AS media,
              (SELECT coalesce(sum(pg_column_size(s.doc)), 0) FROM snapshots s JOIN d ON d.id = s.doc_id)
              + (SELECT coalesce(sum(pg_column_size(c.ops)), 0) FROM changes c JOIN d ON d.id = c.doc_id) AS content`,
      [this.namespace],
    );
    const r = res.rows[0]!;
    return { documents: Number(r.documents), mediaBytes: Number(r.media), contentBytes: Number(r.content) };
  }

  async appendReviewOp(docId: string, env: ReviewOpEnvelope, seen?: number, head?: number): Promise<boolean | null> {
    const client = await this.pool.connect();
    try {
      await client.query("BEGIN");
      // Holding the document makes ids commit in the order they are handed out.
      // Otherwise a checkpoint could see op 8 before op 7 is there, and record that it
      // has everything up to 8.
      const doc = await client.query("UPDATE documents SET updated_at = now() WHERE id = $1 AND namespace = $2 AND deleted_at IS NULL", [docId, this.namespace]);
      if (doc.rowCount === 0) throw new RefusedError(404, "document not found");
      const res = await client.query<{ id: string }>(
        `INSERT INTO review_ops (doc_id, op, depends_on_seq, author_id, op_id) VALUES ($1, $2, $3, $4, $5)
         ON CONFLICT (doc_id, op_id) DO NOTHING RETURNING id`,
        [docId, toJson(env.op), env.dependsOnSeq, env.author?.id ?? null, env.id ?? null],
      );
      if (seen !== undefined && res.rows[0]) {
        const newer = await client.query("SELECT 1 FROM review_ops WHERE doc_id = $1 AND id > $2 AND id < $3 LIMIT 1", [docId, seen, res.rows[0].id]);
        if (newer.rows.length > 0) {
          await client.query("ROLLBACK");
          return null;
        }
      }
      if (head !== undefined && res.rows[0]) {
        const restored = await client.query("SELECT 1 FROM changes WHERE doc_id = $1 AND seq >= $2 AND site_id = 'server' LIMIT 1", [docId, head]);
        if (restored.rows.length > 0) {
          await client.query("ROLLBACK");
          return null;
        }
      }
      await client.query("COMMIT");
      return (res.rowCount ?? 0) > 0;
    } catch (e) {
      await client.query("ROLLBACK");
      throw e;
    } finally {
      client.release();
    }
  }

  async getReviewOps(docId: string, after = 0): Promise<StoredReviewOp[]> {
    const res = await this.pool.query<{ id: string; op_id: string | null; op: unknown; depends_on_seq: string; author_id: string | null }>(
      `SELECT id, op_id, op, depends_on_seq, author_id FROM review_ops
        WHERE doc_id IN (SELECT id FROM documents WHERE id = $1 AND namespace = $2) AND id > $3 ORDER BY id ASC`,
      [docId, this.namespace, after],
    );
    return res.rows.map((r) => ({
      serial: Number(r.id),
      ...(r.op_id ? { id: r.op_id } : {}),
      op: r.op as ReviewOpEnvelope["op"],
      dependsOnSeq: Number(r.depends_on_seq),
      ...(r.author_id ? { author: { id: r.author_id, firstName: "", lastName: "" } } : {}),
    }));
  }

  async getReviewSnapshot(docId: string, atMost?: number): Promise<ReviewSnapshotRecord | null> {
    const res = await this.pool.query<{ version: string; last_op: string; layer: ReviewLayer }>(
      `SELECT version, last_op, layer FROM review_snapshots
        WHERE doc_id IN (SELECT id FROM documents WHERE id = $1 AND namespace = $2) AND ($3::bigint IS NULL OR version <= $3)
          AND (protocol >= $4 OR version = 0)
        ORDER BY version DESC LIMIT 1`,
      [docId, this.namespace, atMost ?? null, PROTOCOL_VERSION],
    );
    const r = res.rows[0];
    return r ? { version: Number(r.version), lastOp: Number(r.last_op), layer: r.layer } : null;
  }

  async putReviewSnapshot(docId: string, rec: ReviewSnapshotRecord): Promise<void> {
    await this.pool.query(
      `INSERT INTO review_snapshots AS old (doc_id, version, last_op, layer, protocol)
       SELECT id, $3, $4, $5, $6 FROM documents WHERE id = $1 AND namespace = $2
       ON CONFLICT (doc_id, version) DO UPDATE SET last_op = excluded.last_op, layer = excluded.layer, protocol = excluded.protocol, created_at = now()
        WHERE old.version > 0 AND coalesce(old.protocol, 0) < excluded.protocol`,
      [docId, this.namespace, rec.version, rec.lastOp, toJson(rec.layer), PROTOCOL_VERSION],
    );
  }

  async openReviewBatch(docId: string, userId: string): Promise<void> {
    await this.pool.query(
      `INSERT INTO review_batches (doc_id, user_id, told)
       SELECT d.id, $3, coalesce((SELECT max(id) FROM review_ops WHERE doc_id = d.id), 0) FROM documents d WHERE d.id = $1 AND d.namespace = $2
       ON CONFLICT DO NOTHING`,
      [docId, this.namespace, userId],
    );
  }

  async claimReviewBatches(docId: string, userId?: string): Promise<ReviewBatch[]> {
    const client = await this.pool.connect();
    try {
      await client.query("BEGIN");
      const mine = await client.query<{ user_id: string; told: string; first_name: string | null; last_name: string | null }>(
        `SELECT b.user_id, b.told, u.first_name, u.last_name FROM review_batches b
           LEFT JOIN users u ON u.id = b.user_id AND u.namespace = $2
          WHERE b.doc_id IN (SELECT id FROM documents WHERE id = $1 AND namespace = $2) AND ($3::text IS NULL OR b.user_id = $3)
          ORDER BY b.user_id FOR UPDATE OF b`,
        [docId, this.namespace, userId ?? null],
      );
      // Asked for once the rows are ours, so that it is no older than what another process told.
      const top = await client.query<{ id: string }>("SELECT coalesce(max(id), 0) AS id FROM review_ops WHERE doc_id = $1", [docId]);
      const upTo = Number(top.rows[0]!.id);
      const batches = mine.rows
        .filter((r) => Number(r.told) < upTo)
        .map((r) => ({ user: { id: r.user_id, firstName: r.first_name ?? "", lastName: r.last_name ?? "" }, after: Number(r.told), upTo }));
      if (batches.length > 0) {
        await client.query("UPDATE review_batches SET told = $2 WHERE doc_id = $1 AND user_id = ANY($3)", [docId, upTo, batches.map((b) => b.user.id)]);
      }
      await client.query("COMMIT");
      return batches;
    } catch (e) {
      await client.query("ROLLBACK");
      throw e;
    } finally {
      client.release();
    }
  }

  async listVersions(docId: string): Promise<VersionRecord[]> {
    const res = await this.pool.query<VersionRow>(
      `SELECT ${VERSION_COLS} FROM document_versions v
         LEFT JOIN users u ON u.id = v.created_by AND u.namespace = $2
        WHERE v.doc_id IN (SELECT id FROM documents WHERE id = $1 AND namespace = $2) ORDER BY v.version DESC, v.created_at DESC`,
      [docId, this.namespace],
    );
    return res.rows.map(rowToVersion);
  }

  async getNamedVersion(docId: string, id: string, version: number): Promise<{ name: string; lastOp: number } | null> {
    const res = await this.pool.query<{ name: string; last_op: string }>(
      `SELECT v.name, coalesce(v.last_op, (SELECT max(r.id) FROM review_ops r WHERE r.doc_id = v.doc_id AND r.created_at <= v.created_at), 0) AS last_op
         FROM document_versions v JOIN documents d ON d.id = v.doc_id
        WHERE v.doc_id = $1 AND d.namespace = $2 AND v.id = $3 AND v.version = $4`,
      [docId, this.namespace, id, version],
    );
    return res.rows[0] ? { name: res.rows[0].name, lastOp: Number(res.rows[0].last_op) } : null;
  }

  async createVersion(docId: string, input: { version: number; name: string; createdBy?: string }): Promise<VersionRecord> {
    const res = await this.pool.query<VersionRow>(
      `WITH v AS (
         INSERT INTO document_versions (doc_id, version, name, created_by, last_op)
         SELECT id, $3, $4, $5, coalesce((SELECT max(r.id) FROM review_ops r WHERE r.doc_id = documents.id AND r.depends_on_seq <= $3), 0) FROM documents WHERE id = $1 AND namespace = $2 RETURNING *)
       SELECT ${VERSION_COLS} FROM v LEFT JOIN users u ON u.id = v.created_by AND u.namespace = $2`,
      [docId, this.namespace, input.version, input.name, input.createdBy ?? null],
    );
    if (!res.rows[0]) throw new Error(`document ${docId} not found`);
    return rowToVersion(res.rows[0]);
  }

  async upsertUser(user: UserInfo): Promise<void> {
    if (!user.id) return;
    await this.pool.query(
      `INSERT INTO users (namespace, id, first_name, last_name, updated_at) VALUES ($1, $2, $3, $4, $5)
       ON CONFLICT (namespace, id) DO UPDATE SET first_name = EXCLUDED.first_name,
         last_name = EXCLUDED.last_name, updated_at = EXCLUDED.updated_at`,
      [this.namespace, user.id, user.firstName ?? "", user.lastName ?? "", Date.now()],
    );
  }

  async getActivity(docId: string, page?: ActivityPage): Promise<DocumentActivity | null> {
    const docRes = await this.pool.query<{ created_by: string | null; created_at: string }>(
      `SELECT d.created_by, (extract(epoch from d.created_at) * 1000)::bigint AS created_at
       FROM documents d WHERE d.id = $1 AND d.namespace = $2`,
      [docId, this.namespace],
    );
    if ((docRes.rowCount ?? 0) === 0) return null;
    const d = docRes.rows[0]!;

    const creator = d.created_by
      ? await this.pool.query<{ first_name: string; last_name: string }>(
          "SELECT first_name, last_name FROM users WHERE id = $1 AND namespace = $2",
          [d.created_by, this.namespace],
        )
      : null;

    const rows = await this.pool.query<{
      seq: string;
      user_id: string | null;
      first_name: string | null;
      last_name: string | null;
      ts: string;
      origin: string;
      op_count: string;
      written?: string;
      suggested?: string;
      deleted?: string | null;
      whole?: boolean | null;
    }>(
      `SELECT c.seq, c.user_id, u.first_name, u.last_name, c.ts, c.origin,
              jsonb_array_length(c.ops) AS op_count${page ? ", a.*, c.ops->0->>'type' = 'setDocument' AS whole" : ""}
       FROM changes c LEFT JOIN users u ON u.id = c.user_id AND u.namespace = $2
       ${page ? `CROSS JOIN LATERAL (${AMOUNTS}) a` : ""}
       WHERE c.doc_id = $1 ${page ? "AND c.seq >= $3 AND ($4::bigint IS NULL OR c.seq < $4)" : ""}
       ORDER BY c.seq DESC ${page ? "LIMIT $5" : ""}`,
      [docId, this.namespace, ...(page ? [page.from ?? 0, page.before ?? null, page.limit] : [])],
    );

    return {
      docId,
      createdBy: d.created_by,
      creatorFirstName: creator?.rows[0]?.first_name ?? "",
      creatorLastName: creator?.rows[0]?.last_name ?? "",
      createdAt: Number(d.created_at),
      entries: rows.rows.map((r) => ({
        seq: Number(r.seq),
        userId: r.user_id,
        firstName: r.first_name ?? "",
        lastName: r.last_name ?? "",
        ts: Number(r.ts),
        origin: r.origin as Change["origin"],
        opCount: Number(r.op_count),
        ...(!page ? {} : r.whole ? { whole: true } : {
          amounts: { written: Number(r.written), suggested: Number(r.suggested), deleted: r.deleted == null ? null : Number(r.deleted) },
        }),
      })),
    };
  }

  async setDocumentTitle(docId: string, title: string): Promise<void> {
    await this.pool.query("UPDATE documents SET title = $1 WHERE id = $2 AND namespace = $3", [title, docId, this.namespace]);
  }

  async getDocumentTitle(docId: string): Promise<string | null> {
    const res = await this.pool.query<{ title: string | null }>(
      "SELECT title FROM documents WHERE id = $1 AND namespace = $2",
      [docId, this.namespace],
    );
    return (res.rowCount ?? 0) > 0 ? (res.rows[0]!.title ?? null) : null;
  }

  async getBrief(docId: string): Promise<DocumentBrief | null> {
    const res = await this.pool.query<{ title: string | null; created_by: string | null; revision: string; created: string }>(
      `SELECT d.title, d.created_by, extract(epoch from d.created_at)::text AS created,
              concat_ws('.', extract(epoch from d.created_at), d.head_version, (SELECT max(id) FROM review_ops WHERE doc_id = d.id)) AS revision
         FROM documents d WHERE d.id = $1 AND d.namespace = $2`,
      [docId, this.namespace],
    );
    const r = res.rows[0];
    return r ? { title: r.title, createdBy: r.created_by, revision: r.revision, created: r.created } : null;
  }

  async getDocumentInfo(docIds: string[]): Promise<DocumentInfo[]> {
    const res = await this.pool.query<InfoRow>(
      `SELECT d.id, d.title, d.created_by, d.head_version,
              (extract(epoch from d.created_at) * 1000)::bigint AS created_at,
              (extract(epoch from d.deleted_at) * 1000)::bigint AS trashed_at,
              (SELECT count(*) FROM document_versions v WHERE v.doc_id = d.id) AS named,
              (SELECT coalesce(sum(pg_column_size(s.doc)), 0) FROM snapshots s WHERE s.doc_id = d.id) AS snapshots,
              (SELECT coalesce(sum(pg_column_size(c.ops)), 0) FROM changes c WHERE c.doc_id = d.id) AS changes,
              (SELECT coalesce(sum(coalesce(m.size, octet_length(m.bytes))), 0)
                 FROM document_media dm JOIN media m ON m.hash = dm.hash AND m.namespace = d.namespace WHERE dm.doc_id = d.id) AS images,
              l.ts AS last_at, l.user_id AS last_by, u.first_name, u.last_name
         FROM unnest($2::uuid[]) WITH ORDINALITY AS asked(id, place)
         JOIN documents d ON d.id = asked.id AND d.namespace = $1
         LEFT JOIN LATERAL (SELECT ts, user_id FROM changes WHERE doc_id = d.id ORDER BY seq DESC LIMIT 1) l ON true
         LEFT JOIN users u ON u.id = l.user_id AND u.namespace = d.namespace
        ORDER BY asked.place`,
      [this.namespace, docIds],
    );
    return res.rows.map((r) => ({
      docId: r.id,
      title: r.title,
      createdBy: r.created_by,
      createdAt: Number(r.created_at),
      trashedAt: r.trashed_at != null ? Number(r.trashed_at) : null,
      version: Number(r.head_version),
      namedVersions: Number(r.named),
      bytes: { snapshots: Number(r.snapshots), changes: Number(r.changes), images: Number(r.images) },
      lastChange: r.last_at != null
        ? { at: Number(r.last_at), by: r.last_by ? { id: r.last_by, firstName: r.first_name ?? "", lastName: r.last_name ?? "" } : null }
        : null,
    }));
  }

  async getFontsConfig(docId: string): Promise<ResolvedFontsConfig | null> {
    const res = await this.pool.query<{ fonts_config: ResolvedFontsConfig | null }>(
      "SELECT fonts_config FROM documents WHERE id = $1 AND namespace = $2",
      [docId, this.namespace],
    );
    return (res.rowCount ?? 0) > 0 ? (res.rows[0]!.fonts_config ?? null) : null;
  }

  async setFontsConfig(docId: string, cfg: ResolvedFontsConfig | null): Promise<void> {
    await this.pool.query("UPDATE documents SET fonts_config = $1 WHERE id = $2 AND namespace = $3", [
      cfg ? toJson(cfg) : null,
      docId,
      this.namespace,
    ]);
  }

  /** The WHERE clause of a document query over `d`, using $1 to $3. */
  private listFilter(q: ListDocumentsQuery): { where: string; params: unknown[] } {
    const search = q.search?.trim() || null;
    return {
      where: `d.namespace = $1 AND (d.deleted_at IS NOT NULL) = $2
        AND ($3::text IS NULL OR position(lower($3) in lower(coalesce(d.title, ''))) > 0 OR d.id::text = lower($3))`,
      params: [this.namespace, q.trashed ?? false, search],
    };
  }

  async countDocuments(query: Pick<ListDocumentsQuery, "search" | "trashed"> = {}): Promise<number> {
    const { where, params } = this.listFilter(query);
    const res = await this.pool.query<{ n: string }>(`SELECT count(*) AS n FROM documents d WHERE ${where}`, params);
    return Number(res.rows[0]!.n);
  }

  async listDocuments(query: ListDocumentsQuery = {}): Promise<DocumentSummary[]> {
    const { where, params } = this.listFilter(query);
    const res = await this.pool.query<{
      id: string;
      title: string | null;
      created_by: string | null;
      head_version: string;
      created_at: string;
      trashed_at: string | null;
      creator_first: string | null;
      creator_last: string | null;
      contributor_count: string;
      last_edited_at: string | null;
    }>(
      `SELECT d.id, d.title, d.created_by, d.head_version,
              (extract(epoch from d.created_at) * 1000)::bigint AS created_at,
              (extract(epoch from d.deleted_at) * 1000)::bigint AS trashed_at,
              cu.first_name AS creator_first, cu.last_name AS creator_last,
              (SELECT count(DISTINCT c.user_id) FROM changes c WHERE c.doc_id = d.id) AS contributor_count,
              (SELECT max(c.ts) FROM changes c WHERE c.doc_id = d.id) AS last_edited_at
       FROM documents d
       LEFT JOIN users cu ON cu.id = d.created_by AND cu.namespace = d.namespace
       WHERE ${where}
       ORDER BY d.created_at DESC, d.id LIMIT $4 OFFSET $5`,
      [...params, query.limit ?? null, query.offset ?? 0],
    );
    return res.rows.map((r) => ({
      docId: r.id,
      title: r.title,
      createdBy: r.created_by,
      creatorFirstName: r.creator_first ?? "",
      creatorLastName: r.creator_last ?? "",
      createdAt: Number(r.created_at),
      headVersion: Number(r.head_version),
      contributorCount: Number(r.contributor_count),
      lastEditedAt: r.last_edited_at != null ? Number(r.last_edited_at) : null,
      trashedAt: r.trashed_at != null ? Number(r.trashed_at) : null,
    }));
  }

  async listUsers(): Promise<UserSummary[]> {
    const res = await this.pool.query<{
      id: string;
      first_name: string;
      last_name: string;
      docs_created: string;
      change_count: string;
      last_active: string | null;
    }>(
      `SELECT u.id, u.first_name, u.last_name,
              (SELECT count(*) FROM documents d WHERE d.created_by = u.id AND d.namespace = $1) AS docs_created,
              a.change_count, a.last_active
       FROM users u
       CROSS JOIN LATERAL (
         SELECT count(*) AS change_count, max(c.ts) AS last_active
           FROM changes c JOIN documents d ON d.id = c.doc_id AND d.namespace = $1
          WHERE c.user_id = u.id) a
       WHERE u.namespace = $1
       ORDER BY u.updated_at DESC`,
      [this.namespace],
    );
    return res.rows.map((r) => ({
      id: r.id,
      firstName: r.first_name,
      lastName: r.last_name,
      docsCreated: Number(r.docs_created),
      changeCount: Number(r.change_count),
      lastActive: r.last_active != null ? Number(r.last_active) : null,
    }));
  }

  async listWebhooks(): Promise<WebhookRecord[]> {
    const res = await this.pool.query<WebhookRow>(
      `SELECT id, url, secret, events, active,
              (extract(epoch from created_at) * 1000)::bigint AS created_at
       FROM webhooks WHERE namespace = $1 ORDER BY created_at DESC`,
      [this.namespace],
    );
    return res.rows.map(rowToWebhook);
  }

  async createWebhook(input: { url: string; secret: string; events: string[] }): Promise<WebhookRecord> {
    const res = await this.pool.query<WebhookRow>(
      `INSERT INTO webhooks (url, secret, events, namespace) VALUES ($1, $2, $3, $4)
       RETURNING id, url, secret, events, active,
                 (extract(epoch from created_at) * 1000)::bigint AS created_at`,
      [input.url, input.secret, input.events, this.namespace],
    );
    return rowToWebhook(res.rows[0]!);
  }

  async deleteWebhook(id: string): Promise<void> {
    await this.pool.query("DELETE FROM webhooks WHERE id = $1 AND namespace = $2", [id, this.namespace]);
  }

  async setWebhookActive(id: string, active: boolean): Promise<void> {
    await this.pool.query("UPDATE webhooks SET active = $1 WHERE id = $2 AND namespace = $3", [active, id, this.namespace]);
  }

  async setWebhookEvents(id: string, events: string[]): Promise<void> {
    await this.pool.query("UPDATE webhooks SET events = $1 WHERE id = $2 AND namespace = $3", [events, id, this.namespace]);
  }

  async recordDelivery(rec: NewDelivery): Promise<DeliveryRecord> {
    const res = await this.pool.query<DeliveryRow>(
      `INSERT INTO webhook_deliveries AS v
         (webhook_id, doc_id, event, status, response_code, attempts, last_error, body, retry_at)
       SELECT id, $3, $4, $5, $6, $7, $8, $9, now() + $10 * interval '1 ms' FROM webhooks WHERE id = $1 AND namespace = $2
       RETURNING ${DELIVERY_COLS}`,
      [rec.webhookId, this.namespace, rec.docId, rec.event, rec.status, rec.responseCode, rec.attempts, rec.lastError, rec.body, rec.retryInMs ?? null],
    );
    if (!res.rows[0]) throw new Error("the webhook was deleted");
    return rowToDelivery(res.rows[0]);
  }

  async updateDelivery(id: string, o: DeliveryOutcome, claimed: number | null = null): Promise<void> {
    await this.pool.query(
      `UPDATE webhook_deliveries v SET status = $3, response_code = $4, attempts = $5, last_error = $6, retry_at = now() + $7 * interval '1 ms'
         FROM webhooks w WHERE v.id = $1 AND w.id = v.webhook_id AND w.namespace = $2
          AND ($8::bigint IS NULL OR (extract(epoch from v.retry_at) * 1000)::bigint = $8)`,
      [id, this.namespace, o.status, o.responseCode, o.attempts, o.lastError, o.retryInMs ?? null, claimed],
    );
  }

  async claimRetries({ limit, running, perWebhook, perNamespace, leaseMs }: RetryClaim): Promise<{ due: ClaimedDelivery[]; nextInMs: number | null }> {
    const busy = running.map((r) => r.webhookId);
    const claimed = await this.pool.query<DeliveryRow & { body: string | null; namespace: string; url: string; secret: string; events: string[]; active: boolean; hook_created_at: string }>(
      `WITH running AS (
         SELECT namespace, sum(n) AS n FROM unnest($5::text[], $6::int[]) AS r (namespace, n) GROUP BY namespace
       ), due AS (
         SELECT id, webhook_id, retry_at, row_number() OVER (PARTITION BY webhook_id ORDER BY retry_at) AS nth
           FROM webhook_deliveries WHERE retry_at <= now() AND webhook_id <> ALL($1::uuid[])
       ), turns AS (
         SELECT due.id, coalesce(running.n, 0) + row_number() OVER (PARTITION BY w.namespace ORDER BY due.nth, due.retry_at) AS turn
           FROM due JOIN webhooks w ON w.id = due.webhook_id LEFT JOIN running USING (namespace) WHERE due.nth <= $2
       ), mine AS (
         SELECT d.id FROM webhook_deliveries d JOIN turns USING (id)
          WHERE turns.turn <= $7 AND d.retry_at <= now() ORDER BY turns.turn, d.retry_at LIMIT $3 FOR UPDATE OF d SKIP LOCKED
       )
       UPDATE webhook_deliveries v SET retry_at = now() + $4 * interval '1 ms'
         FROM mine, webhooks w WHERE v.id = mine.id AND w.id = v.webhook_id
       RETURNING ${DELIVERY_COLS}, v.body, w.namespace, w.url, w.secret, w.events, w.active, (extract(epoch from w.created_at) * 1000)::bigint AS hook_created_at`,
      [busy, perWebhook, limit, leaseMs, running.map((r) => r.namespace), running.map((r) => r.count), perNamespace],
    );
    const due = claimed.rows.map((r) => ({
      ...rowToDelivery(r), body: r.body, namespace: r.namespace,
      webhook: rowToWebhook({ id: r.webhook_id, url: r.url, secret: r.secret, events: r.events, active: r.active, created_at: r.hook_created_at }),
    }));
    const next = await this.pool.query<{ ms: string | null }>(
      `SELECT extract(epoch from min(v.retry_at) - now()) * 1000 AS ms FROM webhook_deliveries v JOIN webhooks w ON w.id = v.webhook_id
        WHERE v.retry_at IS NOT NULL AND v.webhook_id <> ALL($1::uuid[]) AND w.namespace <> ALL($2::text[])`,
      [[...busy, ...due.map((d) => d.webhookId)], fullNamespaces(running, due, perNamespace)],
    );
    const ms = next.rows[0]?.ms ?? null;
    return { due, nextInMs: ms === null ? null : Math.max(0, Math.ceil(Number(ms))) };
  }

  async listDeliveries(webhookId?: string): Promise<DeliveryRecord[]> {
    const res = await this.pool.query<DeliveryRow>(
      `SELECT ${DELIVERY_COLS}
       FROM webhook_deliveries v JOIN webhooks w ON w.id = v.webhook_id
       WHERE w.namespace = $1 AND ($2::uuid IS NULL OR v.webhook_id = $2)
       ORDER BY v.created_at DESC LIMIT 200`,
      [this.namespace, webhookId ?? null],
    );
    return res.rows.map(rowToDelivery);
  }

  async getDelivery(id: string): Promise<StoredDelivery | null> {
    const res = await this.pool.query<DeliveryRow & { body: string | null }>(
      `SELECT ${DELIVERY_COLS}, v.body FROM webhook_deliveries v JOIN webhooks w ON w.id = v.webhook_id
        WHERE v.id = $1 AND w.namespace = $2`,
      [id, this.namespace],
    );
    const r = res.rows[0];
    return r ? { ...rowToDelivery(r), body: r.body } : null;
  }

  async createApiToken(input: { name: string; tokenHash: string; prefix: string }): Promise<ApiTokenRecord> {
    const res = await this.pool.query<ApiTokenRow>(
      `INSERT INTO api_tokens (name, token_hash, prefix, namespace) VALUES ($1, $2, $3, $4)
       RETURNING id, name, prefix, active,
                 (extract(epoch from created_at) * 1000)::bigint AS created_at,
                 (extract(epoch from last_used_at) * 1000)::bigint AS last_used_at`,
      [input.name, input.tokenHash, input.prefix, this.namespace],
    );
    return rowToApiToken(res.rows[0]!);
  }

  async listApiTokens(): Promise<ApiTokenRecord[]> {
    const res = await this.pool.query<ApiTokenRow>(
      `SELECT id, name, prefix, active,
              (extract(epoch from created_at) * 1000)::bigint AS created_at,
              (extract(epoch from last_used_at) * 1000)::bigint AS last_used_at
       FROM api_tokens WHERE namespace = $1 ORDER BY created_at DESC`,
      [this.namespace],
    );
    return res.rows.map(rowToApiToken);
  }

  async revokeApiToken(id: string): Promise<void> {
    await this.pool.query("DELETE FROM api_tokens WHERE id = $1 AND namespace = $2", [id, this.namespace]);
  }

  async verifyApiToken(tokenHash: string): Promise<string | null> {
    const res = await this.pool.query<{ namespace: string }>(
      "UPDATE api_tokens SET last_used_at = now() WHERE token_hash = $1 AND active = true RETURNING namespace",
      [tokenHash],
    );
    return res.rows[0]?.namespace ?? null;
  }

  private rowToChange(docId: string, r: Record<string, unknown>): Change {
    return {
      id: r.change_id as string,
      docId,
      baseVersion: Number(r.base_version),
      seq: Number(r.seq),
      siteId: r.site_id as string,
      ...(r.user_id ? { userId: r.user_id as string } : {}),
      origin: r.origin as Change["origin"],
      ts: Number(r.ts),
      ops: r.ops as Change["ops"],
      selectionAfter: (r.selection as Change["selectionAfter"]) ?? null,
    };
  }
}

interface InfoRow {
  id: string;
  title: string | null;
  created_by: string | null;
  head_version: string;
  created_at: string;
  trashed_at: string | null;
  named: string;
  snapshots: string;
  changes: string;
  images: string;
  last_at: string | null;
  last_by: string | null;
  first_name: string | null;
  last_name: string | null;
}

// --- webhook / delivery row mappers (module-level: no instance state) --------

interface WebhookRow {
  id: string;
  url: string;
  secret: string;
  events: string[];
  active: boolean;
  created_at: string;
}

interface DeliveryRow {
  id: string;
  webhook_id: string;
  doc_id: string | null;
  event: string;
  status: string;
  response_code: number | null;
  attempts: number;
  last_error: string | null;
  created_at: string;
  retry_at: string | null;
}

function rowToWebhook(r: WebhookRow): WebhookRecord {
  return {
    id: r.id,
    url: r.url,
    secret: r.secret,
    events: r.events,
    active: r.active,
    createdAt: Number(r.created_at),
  };
}

function rowToDelivery(r: DeliveryRow): DeliveryRecord {
  return {
    id: r.id,
    webhookId: r.webhook_id,
    docId: r.doc_id,
    event: r.event,
    status: r.status === "success" ? "success" : "failed",
    responseCode: r.response_code,
    attempts: r.attempts,
    lastError: r.last_error,
    createdAt: Number(r.created_at),
    retryAt: r.retry_at === null ? null : Number(r.retry_at),
  };
}

interface ApiTokenRow {
  id: string;
  name: string;
  prefix: string;
  active: boolean;
  created_at: string;
  last_used_at: string | null;
}

function rowToApiToken(r: ApiTokenRow): ApiTokenRecord {
  return {
    id: r.id,
    name: r.name,
    prefix: r.prefix,
    active: r.active,
    createdAt: Number(r.created_at),
    lastUsedAt: r.last_used_at != null ? Number(r.last_used_at) : null,
  };
}

const VERSION_COLS = `v.id, v.version, v.name, v.created_by, u.first_name, u.last_name,
  (extract(epoch from v.created_at) * 1000)::bigint AS created_at`;

interface VersionRow {
  id: string;
  version: string;
  name: string;
  created_by: string | null;
  first_name: string | null;
  last_name: string | null;
  created_at: string;
}

function rowToVersion(r: VersionRow): VersionRecord {
  return {
    id: r.id,
    version: Number(r.version),
    name: r.name,
    createdBy: r.created_by,
    firstName: r.first_name ?? "",
    lastName: r.last_name ?? "",
    createdAt: Number(r.created_at),
  };
}
