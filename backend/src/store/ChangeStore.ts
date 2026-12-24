// ChangeStore — the persistence layer for the collaboration backend.
//
// A document is stored as a base snapshot (version 0) plus an append-only,
// totally-ordered change log; the server assigns each accepted change its
// canonical seq. Reconstructing a version = newest snapshot + replay of the
// changes after it (see shared/replay). Media is content-addressed (sha256).
//
// The interface is narrow so the Postgres impl below can later be swapped for a
// different store without touching the server.

import type { Pool } from "pg";
import { SNAPSHOT_VERSION, transformOps, type Change, type Op, type ReviewLayer, type ReviewOpEnvelope, type SerializedDocument, type UserInfo } from "@cw/shared";
import type { ResolvedFontsConfig } from "@forevka/wordcanvas/export";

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
}

/** A store is bound to one namespace: it never returns or changes rows of another. */
export interface ChangeStore {
  /** The same store bound to another namespace. */
  scoped(namespace: string): ChangeStore;
  /** Whether the document exists in this namespace. */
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
  /** Document list for the dashboard, newest first. */
  listDocuments(): Promise<DocumentSummary[]>;
  /** User list for the dashboard, most-recently-seen first. */
  listUsers(): Promise<UserSummary[]>;
  /** Registered webhook endpoints. */
  listWebhooks(): Promise<WebhookRecord[]>;
  createWebhook(input: { url: string; secret: string; events: string[] }): Promise<WebhookRecord>;
  deleteWebhook(id: string): Promise<void>;
  setWebhookActive(id: string, active: boolean): Promise<void>;
  /** Append a webhook delivery attempt to the log. */
  recordDelivery(rec: Omit<DeliveryRecord, "id" | "createdAt">): Promise<void>;
  /** Delivery log, newest first, optionally scoped to one webhook. */
  listDeliveries(webhookId?: string): Promise<DeliveryRecord[]>;
  /** Integration tokens (API keys) for machine-to-machine upload. */
  createApiToken(input: { name: string; tokenHash: string; prefix: string }): Promise<ApiTokenRecord>;
  listApiTokens(): Promise<ApiTokenRecord[]>;
  revokeApiToken(id: string): Promise<void>;
  /** The namespace an active token belongs to, or null if the hash matches none.
   *  Looks across namespaces (the token is what selects one); touches last_used_at. */
  verifyApiToken(tokenHash: string): Promise<string | null>;
  /** Newest snapshot (base or checkpoint), optionally none later than `atMost`. */
  getSnapshot(docId: string, atMost?: number): Promise<DocSnapshotRecord | null>;
  /** Store the document as it is at `version`. A no-op if that version has one. */
  putSnapshot(docId: string, version: number, snapshot: SerializedDocument): Promise<void>;
  /** Changes with sinceSeq <= seq (< beforeSeq), in seq order. */
  getChanges(docId: string, sinceSeq: number, beforeSeq?: number): Promise<Change[]>;
  /** Append a change: assign the next canonical seq, bump head_version, return
   *  the change with its seq. Idempotent on change.id (re-submits are no-ops). */
  appendChange(docId: string, change: Change): Promise<Change>;
  /** Latest version (number of accepted changes), or null if no such document. */
  getHead(docId: string): Promise<number | null>;
  /** Upsert a caller-supplied user (id + names) for attribution. */
  upsertUser(user: UserInfo): Promise<void>;
  /** Full edit history with author names, or null if the document is missing. */
  getActivity(docId: string): Promise<DocumentActivity | null>;
  putMedia(rec: MediaRecord): Promise<void>;
  getMedia(hash: string): Promise<MediaRecord | null>;
  /** Record that a document uses these images, which makes them readable through it. */
  linkMedia(docId: string, hashes: string[]): Promise<void>;
  documentHasMedia(docId: string, hash: string): Promise<boolean>;
  /** Delete documents, in every namespace, that the server accepted nothing for since
   *  `before` (epoch ms), and images no document uses any more. Returns their ids. */
  purgeIdleDocuments(before: number): Promise<string[]>;
  // ---- review layer (track changes + comments) ----------------------------
  /** Append a review op to the document's review log (separate from changes).
   *  Idempotent on env.id: false means it was stored before. */
  appendReviewOp(docId: string, env: ReviewOpEnvelope): Promise<boolean>;
  /** The review op log in append order — fold through applyReviewOp to rebuild
   *  the overlay (a late joiner then fast-forwards anchors to head). `after` skips
   *  the ones up to that serial. */
  getReviewOps(docId: string, after?: number): Promise<StoredReviewOp[]>;
  /** The newest folded overlay, if one was written. */
  getReviewSnapshot(docId: string): Promise<ReviewSnapshotRecord | null>;
  putReviewSnapshot(docId: string, rec: ReviewSnapshotRecord): Promise<void>;
  // ---- named versions -------------------------------------------------------
  /** Newest first. */
  listVersions(docId: string): Promise<VersionRecord[]>;
  createVersion(docId: string, input: { version: number; name: string; createdBy?: string }): Promise<VersionRecord>;
}

const CHANGE_COLS = "seq, change_id, base_version, site_id, user_id, origin, ts, ops, selection";

export class PgChangeStore implements ChangeStore {
  constructor(
    private readonly pool: Pool,
    private readonly namespace: string = DEFAULT_NAMESPACE,
  ) {}

  scoped(namespace: string): ChangeStore {
    return namespace === this.namespace ? this : new PgChangeStore(this.pool, namespace);
  }

  async hasDocument(docId: string): Promise<boolean> {
    const res = await this.pool.query("SELECT 1 FROM documents WHERE id = $1 AND namespace = $2", [docId, this.namespace]);
    return (res.rowCount ?? 0) > 0;
  }

  async createDocument(
    base: SerializedDocument,
    opts: CreateDocumentOptions = {},
  ): Promise<{ docId: string; version: number }> {
    const { docId, createdBy = null, title = null, fontsConfig, media = [] } = opts;
    const fonts = fontsConfig ? JSON.stringify(fontsConfig) : null;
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
      await client.query("INSERT INTO snapshots (doc_id, version, doc) VALUES ($1, 0, $2)", [
        id,
        JSON.stringify(base.doc),
      ]);
      await client.query("INSERT INTO document_media (doc_id, hash) SELECT $1, unnest($2::text[]) ON CONFLICT DO NOTHING", [id, media]);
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
      "SELECT version, doc FROM snapshots WHERE doc_id IN (SELECT id FROM documents WHERE id = $1 AND namespace = $2) AND ($3::bigint IS NULL OR version <= $3) ORDER BY version DESC LIMIT 1",
      [docId, this.namespace, atMost ?? null],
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
      `INSERT INTO snapshots (doc_id, version, doc)
       SELECT id, $3, $4 FROM documents WHERE id = $1 AND namespace = $2
       ON CONFLICT DO NOTHING`,
      [docId, this.namespace, version, JSON.stringify(snapshot.doc)],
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
        "SELECT head_version FROM documents WHERE id = $1 AND namespace = $2 FOR UPDATE",
        [docId, this.namespace],
      );
      if ((doc.rowCount ?? 0) === 0) throw new Error(`document ${docId} not found`);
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
        ops = transformOps(change.ops, against, "right");
      }

      await client.query(
        `INSERT INTO changes (doc_id, ${CHANGE_COLS})
         VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9, $10)`,
        [
          docId,
          seq,
          change.id,
          change.baseVersion,
          change.siteId,
          change.userId ?? null,
          change.origin,
          change.ts,
          JSON.stringify(ops),
          change.selectionAfter != null ? JSON.stringify(change.selectionAfter) : null,
        ],
      );
      await client.query("UPDATE documents SET head_version = $1, updated_at = now() WHERE id = $2", [seq + 1, docId]);
      await client.query("COMMIT");
      return { ...change, ops, seq };
    } catch (e) {
      await client.query("ROLLBACK");
      throw e;
    } finally {
      client.release();
    }
  }

  async getHead(docId: string): Promise<number | null> {
    const res = await this.pool.query<{ head_version: string }>(
      "SELECT head_version FROM documents WHERE id = $1 AND namespace = $2",
      [docId, this.namespace],
    );
    return (res.rowCount ?? 0) > 0 ? Number(res.rows[0]!.head_version) : null;
  }

  async putMedia(rec: MediaRecord): Promise<void> {
    await this.pool.query(
      "INSERT INTO media (namespace, hash, mime, bytes) VALUES ($1, $2, $3, $4) ON CONFLICT (namespace, hash) DO NOTHING",
      [this.namespace, rec.hash, rec.mime, Buffer.from(rec.bytes)],
    );
  }

  async getMedia(hash: string): Promise<MediaRecord | null> {
    const res = await this.pool.query<{ mime: string; bytes: Buffer }>(
      "SELECT mime, bytes FROM media WHERE hash = $1 AND namespace = $2",
      [hash, this.namespace],
    );
    if ((res.rowCount ?? 0) === 0) return null;
    const r = res.rows[0]!;
    return { hash, mime: r.mime, bytes: new Uint8Array(r.bytes) };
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

  async purgeIdleDocuments(before: number): Promise<string[]> {
    const cutoff = new Date(before);
    const res = await this.pool.query<{ id: string }>("DELETE FROM documents WHERE updated_at < $1 RETURNING id", [cutoff]);
    await this.pool.query(
      `DELETE FROM media m WHERE m.created_at < $1 AND NOT EXISTS (
         SELECT 1 FROM document_media dm JOIN documents d ON d.id = dm.doc_id
          WHERE dm.hash = m.hash AND d.namespace = m.namespace)`,
      [cutoff],
    );
    return res.rows.map((r) => r.id);
  }

  async appendReviewOp(docId: string, env: ReviewOpEnvelope): Promise<boolean> {
    const client = await this.pool.connect();
    try {
      await client.query("BEGIN");
      // Holding the document makes ids commit in the order they are handed out.
      // Otherwise a checkpoint could see op 8 before op 7 is there, and record that it
      // has everything up to 8.
      const doc = await client.query("UPDATE documents SET updated_at = now() WHERE id = $1 AND namespace = $2", [docId, this.namespace]);
      if (doc.rowCount === 0) throw new Error(`document ${docId} not found`);
      const res = await client.query(
        `INSERT INTO review_ops (doc_id, op, depends_on_seq, author_id, op_id) VALUES ($1, $2, $3, $4, $5)
         ON CONFLICT (doc_id, op_id) DO NOTHING`,
        [docId, JSON.stringify(env.op), env.dependsOnSeq, env.author?.id ?? null, env.id ?? null],
      );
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

  async getReviewSnapshot(docId: string): Promise<ReviewSnapshotRecord | null> {
    const res = await this.pool.query<{ version: string; last_op: string; layer: ReviewLayer }>(
      `SELECT version, last_op, layer FROM review_snapshots
        WHERE doc_id IN (SELECT id FROM documents WHERE id = $1 AND namespace = $2) ORDER BY version DESC LIMIT 1`,
      [docId, this.namespace],
    );
    const r = res.rows[0];
    return r ? { version: Number(r.version), lastOp: Number(r.last_op), layer: r.layer } : null;
  }

  async putReviewSnapshot(docId: string, rec: ReviewSnapshotRecord): Promise<void> {
    await this.pool.query(
      `INSERT INTO review_snapshots (doc_id, version, last_op, layer)
       SELECT id, $3, $4, $5 FROM documents WHERE id = $1 AND namespace = $2
       ON CONFLICT DO NOTHING`,
      [docId, this.namespace, rec.version, rec.lastOp, JSON.stringify(rec.layer)],
    );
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

  async createVersion(docId: string, input: { version: number; name: string; createdBy?: string }): Promise<VersionRecord> {
    const res = await this.pool.query<VersionRow>(
      `WITH v AS (
         INSERT INTO document_versions (doc_id, version, name, created_by)
         SELECT id, $3, $4, $5 FROM documents WHERE id = $1 AND namespace = $2 RETURNING *)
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

  async getActivity(docId: string): Promise<DocumentActivity | null> {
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
    }>(
      `SELECT c.seq, c.user_id, u.first_name, u.last_name, c.ts, c.origin,
              jsonb_array_length(c.ops) AS op_count
       FROM changes c LEFT JOIN users u ON u.id = c.user_id AND u.namespace = $2
       WHERE c.doc_id = $1 ORDER BY c.seq DESC`,
      [docId, this.namespace],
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

  async getFontsConfig(docId: string): Promise<ResolvedFontsConfig | null> {
    const res = await this.pool.query<{ fonts_config: ResolvedFontsConfig | null }>(
      "SELECT fonts_config FROM documents WHERE id = $1 AND namespace = $2",
      [docId, this.namespace],
    );
    return (res.rowCount ?? 0) > 0 ? (res.rows[0]!.fonts_config ?? null) : null;
  }

  async setFontsConfig(docId: string, cfg: ResolvedFontsConfig | null): Promise<void> {
    await this.pool.query("UPDATE documents SET fonts_config = $1 WHERE id = $2 AND namespace = $3", [
      cfg ? JSON.stringify(cfg) : null,
      docId,
      this.namespace,
    ]);
  }

  async listDocuments(): Promise<DocumentSummary[]> {
    const res = await this.pool.query<{
      id: string;
      title: string | null;
      created_by: string | null;
      head_version: string;
      created_at: string;
      creator_first: string | null;
      creator_last: string | null;
      contributor_count: string;
      last_edited_at: string | null;
    }>(
      `SELECT d.id, d.title, d.created_by, d.head_version,
              (extract(epoch from d.created_at) * 1000)::bigint AS created_at,
              cu.first_name AS creator_first, cu.last_name AS creator_last,
              (SELECT count(DISTINCT c.user_id) FROM changes c WHERE c.doc_id = d.id) AS contributor_count,
              (SELECT max(c.ts) FROM changes c WHERE c.doc_id = d.id) AS last_edited_at
       FROM documents d
       LEFT JOIN users cu ON cu.id = d.created_by AND cu.namespace = d.namespace
       WHERE d.namespace = $1
       ORDER BY d.created_at DESC`,
      [this.namespace],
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

  async recordDelivery(rec: Omit<DeliveryRecord, "id" | "createdAt">): Promise<void> {
    await this.pool.query(
      `INSERT INTO webhook_deliveries
         (webhook_id, doc_id, event, status, response_code, attempts, last_error)
       VALUES ($1, $2, $3, $4, $5, $6, $7)`,
      [rec.webhookId, rec.docId, rec.event, rec.status, rec.responseCode, rec.attempts, rec.lastError],
    );
  }

  async listDeliveries(webhookId?: string): Promise<DeliveryRecord[]> {
    const res = await this.pool.query<DeliveryRow>(
      `SELECT v.id, v.webhook_id, v.doc_id, v.event, v.status, v.response_code, v.attempts, v.last_error,
              (extract(epoch from v.created_at) * 1000)::bigint AS created_at
       FROM webhook_deliveries v JOIN webhooks w ON w.id = v.webhook_id
       WHERE w.namespace = $1 AND ($2::uuid IS NULL OR v.webhook_id = $2)
       ORDER BY v.created_at DESC LIMIT 200`,
      [this.namespace, webhookId ?? null],
    );
    return res.rows.map(rowToDelivery);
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
