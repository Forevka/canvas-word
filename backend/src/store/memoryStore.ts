// In-memory ChangeStore — a dependency-free implementation of the full store
// interface. Used by tests (no Postgres required) and usable as a zero-config
// dev backend. Mirrors PgChangeStore's semantics, including OT rebase on append.

import { randomUUID } from "node:crypto";
import { amountsOf, transformOps, type Change, type ReviewOpEnvelope, type SerializedDocument, type UserInfo } from "@cw/shared";
import { DEFAULT_NAMESPACE, DocumentExistsError, fullNamespaces } from "./ChangeStore";
import { RefusedError, withStored } from "./refused";
import type {
  ActivityPage,
  ApiTokenRecord,
  ChangeStore,
  CreateDocumentOptions,
  ClaimedDelivery,
  DeliveryOutcome,
  DeliveryRecord,
  NewDelivery,
  RetryClaim,
  DocumentBrief,
  DocumentInfo,
  DocSnapshotRecord,
  DocumentActivity,
  DocumentSummary,
  ReviewBatch,
  ReviewSnapshotRecord,
  StoredReviewOp,
  VersionRecord,
  MediaRecord,
  ResolvedFontsConfig,
  DocumentRef,
  ListDocumentsQuery,
  NamespaceUsage,
  StoredDelivery,
  UserSummary,
  WebhookRecord,
} from "./ChangeStore";

interface DocRow {
  id: string;
  /** Tells it from an earlier document of the same id. */
  nonce: string;
  namespace: string;
  title: string | null;
  createdBy: string | null;
  createdAt: number;
  /** When anything was last accepted for it. */
  updatedAt: number;
  trashedAt: number | null;
  head: number;
  snapshot: SerializedDocument;
  fontsConfig: ResolvedFontsConfig | null;
}

/** Rows of every namespace; each MemoryChangeStore is a view of one namespace. */
class Tables {
  readonly docs = new Map<string, DocRow>();
  readonly log = new Map<string, Change[]>();
  // Keyed by JSON [namespace, id].
  readonly users = new Map<string, UserInfo & { namespace: string; updatedAt: number }>();
  readonly media = new Map<string, MediaRecord & { namespace: string; createdAt: number }>();
  readonly documentMedia = new Map<string, Set<string>>();
  readonly webhooks = new Map<string, WebhookRecord & { namespace: string }>();
  readonly deliveries: StoredDelivery[] = [];
  readonly apiTokens = new Map<string, ApiTokenRecord & { tokenHash: string; namespace: string }>();
  readonly reviewOps = new Map<string, ReviewOpEnvelope[]>();
  // Later snapshots, newest last (the base one is on the document row).
  readonly snapshots = new Map<string, DocSnapshotRecord[]>();
  // Oldest first.
  readonly reviewSnapshots = new Map<string, ReviewSnapshotRecord[]>();
  /** Per document and user: the last review op its suggestion events have covered. */
  readonly reviewBatches = new Map<string, Map<string, number>>();
  readonly versions = new Map<string, (VersionRecord & { lastOp: number })[]>();
}

export class MemoryChangeStore implements ChangeStore {
  constructor(
    private readonly namespace: string = DEFAULT_NAMESPACE,
    private readonly t: Tables = new Tables(),
  ) {}

  scoped(namespace: string): ChangeStore {
    return namespace === this.namespace ? this : new MemoryChangeStore(namespace, this.t);
  }

  private key(id: string): string {
    return JSON.stringify([this.namespace, id]);
  }
  private doc(docId: string): DocRow | undefined {
    const d = this.t.docs.get(docId);
    return d?.namespace === this.namespace ? d : undefined;
  }
  private logOf(docId: string): Change[] {
    return this.doc(docId) ? this.t.log.get(docId)! : [];
  }
  private docsHere(): DocRow[] {
    return [...this.t.docs.values()].filter((d) => d.namespace === this.namespace);
  }

  async hasDocument(docId: string): Promise<boolean> {
    return this.doc(docId)?.trashedAt === null;
  }

  async createDocument(
    base: SerializedDocument,
    opts: CreateDocumentOptions = {},
  ): Promise<{ docId: string; version: number }> {
    const docId = opts.docId ?? randomUUID();
    if (this.t.docs.has(docId)) throw new DocumentExistsError(docId);
    this.t.docs.set(docId, {
      id: docId,
      nonce: randomUUID(),
      namespace: this.namespace,
      title: opts.title ?? null,
      createdBy: opts.createdBy ?? null,
      createdAt: Date.now(),
      updatedAt: Date.now(),
      trashedAt: null,
      head: 0,
      snapshot: base,
      fontsConfig: opts.fontsConfig ?? null,
    });
    this.t.log.set(docId, []);
    this.t.documentMedia.set(docId, new Set(opts.media));
    if (opts.review) this.t.reviewSnapshots.set(docId, [{ version: 0, lastOp: 0, layer: { ...opts.review, docId } }]);
    return { docId, version: 0 };
  }

  async setDocumentTitle(docId: string, title: string): Promise<void> {
    const d = this.doc(docId);
    if (d) d.title = title;
  }

  async getDocumentTitle(docId: string): Promise<string | null> {
    return this.doc(docId)?.title ?? null;
  }

  async getBrief(docId: string): Promise<DocumentBrief | null> {
    const d = this.doc(docId);
    return d ? { title: d.title, createdBy: d.createdBy, revision: `${d.nonce}.${d.head}.${this.t.reviewOps.get(docId)?.length ?? 0}`, created: d.nonce } : null;
  }

  async getDocumentInfo(docIds: string[]): Promise<DocumentInfo[]> {
    const size = (v: unknown): number => JSON.stringify(v).length;
    return docIds.flatMap((docId) => {
      const d = this.doc(docId);
      if (!d) return [];
      const log = this.logOf(docId);
      const last = log.at(-1);
      const snapshots = [d.snapshot, ...(this.t.snapshots.get(docId) ?? []).map((s) => s.snapshot)];
      const images = [...(this.t.documentMedia.get(docId) ?? [])].map((h) => this.t.media.get(this.key(h))?.bytes.byteLength ?? 0);
      return [{
        docId,
        title: d.title,
        createdBy: d.createdBy,
        createdAt: d.createdAt,
        trashedAt: d.trashedAt,
        version: d.head,
        namedVersions: this.t.versions.get(docId)?.length ?? 0,
        bytes: {
          snapshots: snapshots.reduce((n, s) => n + size(s), 0),
          changes: log.reduce((n, c) => n + size(c.ops), 0),
          images: images.reduce((n, b) => n + b, 0),
        },
        lastChange: last ? { at: last.ts, by: last.userId ? this.user(last.userId) : null } : null,
      }];
    });
  }

  private user(id: string): UserInfo {
    const u = this.t.users.get(this.key(id));
    return { id, firstName: u?.firstName ?? "", lastName: u?.lastName ?? "" };
  }

  async getFontsConfig(docId: string): Promise<ResolvedFontsConfig | null> {
    return this.doc(docId)?.fontsConfig ?? null;
  }

  async setFontsConfig(docId: string, cfg: ResolvedFontsConfig | null): Promise<void> {
    const d = this.doc(docId);
    if (d) d.fontsConfig = cfg;
  }

  async getSnapshot(docId: string, atMost = Infinity): Promise<DocSnapshotRecord | null> {
    const d = this.doc(docId);
    if (!d) return null;
    const later = (this.t.snapshots.get(docId) ?? []).filter((s) => s.version <= atMost);
    return later.at(-1) ?? { docId, version: 0, snapshot: d.snapshot };
  }

  async putSnapshot(docId: string, version: number, snapshot: SerializedDocument): Promise<void> {
    if (!this.doc(docId)) return;
    const list = this.t.snapshots.get(docId) ?? [];
    if (!list.some((s) => s.version === version)) list.push({ docId, version, snapshot });
    this.t.snapshots.set(docId, list.sort((a, b) => a.version - b.version));
  }

  async getChanges(docId: string, sinceSeq: number, beforeSeq = Infinity): Promise<Change[]> {
    return this.logOf(docId).filter((c) => c.seq! >= sinceSeq && c.seq! < beforeSeq);
  }

  async appendChange(docId: string, change: Change): Promise<Change> {
    const d = this.doc(docId);
    if (!d || d.trashedAt !== null) throw new RefusedError(404, "document not found");
    const log = this.t.log.get(docId)!;
    const existing = log.find((c) => c.id === change.id);
    if (existing) return existing;
    const seq = d.head;
    let ops = change.ops;
    if (change.baseVersion < seq) {
      const against = log
        .filter((c) => (c.seq ?? 0) >= change.baseVersion && (c.seq ?? 0) < seq)
        .flatMap((c) => c.ops);
      ops = withStored(() => transformOps(change.ops, against, "right"), () => transformOps(change.ops, change.ops, "right"));
    }
    const stored: Change = { ...change, ops, seq };
    log.push(stored);
    d.head = seq + 1;
    d.updatedAt = Date.now();
    return stored;
  }

  async appendWithReview(
    docId: string, change: Change, review: ReviewOpEnvelope[], seen: number, keep: { name: string; createdBy?: string }, created?: string,
  ): Promise<{ change: Change; before: string } | null> {
    const d = this.doc(docId);
    if (!d || d.trashedAt !== null) throw new RefusedError(404, "document not found");
    const log = this.t.reviewOps.get(docId) ?? [];
    if (change.baseVersion !== d.head || log.length > seen || (created !== undefined && created !== d.nonce)) return null;
    const named = this.t.versions.get(docId)?.find((v) => v.version === d.head && v.lastOp === log.length);
    const { id: before } = named ?? (await this.createVersion(docId, { version: d.head, ...keep }));
    this.t.reviewOps.set(docId, [...log, ...review]);
    return { change: await this.appendChange(docId, change), before };
  }

  async held<T>(_docId: string, work: (store: ChangeStore) => Promise<T>): Promise<T> {
    return work(this);
  }

  async getHead(docId: string): Promise<number | null> {
    return this.doc(docId)?.head ?? null;
  }

  async upsertUser(user: UserInfo): Promise<void> {
    if (user.id) this.t.users.set(this.key(user.id), { ...user, namespace: this.namespace, updatedAt: Date.now() });
  }

  async getActivity(docId: string, page?: ActivityPage): Promise<DocumentActivity | null> {
    const d = this.doc(docId);
    if (!d) return null;
    const creator = d.createdBy ? this.t.users.get(this.key(d.createdBy)) : undefined;
    const entries = [...this.logOf(docId)]
      .filter((c) => !page || ((c.seq ?? 0) >= (page.from ?? 0) && (c.seq ?? 0) < (page.before ?? Infinity)))
      .sort((a, b) => (b.seq ?? 0) - (a.seq ?? 0))
      .slice(0, page?.limit)
      .map((c) => {
        const u = c.userId ? this.t.users.get(this.key(c.userId)) : undefined;
        return {
          seq: c.seq ?? 0,
          userId: c.userId ?? null,
          firstName: u?.firstName ?? "",
          lastName: u?.lastName ?? "",
          ts: c.ts,
          origin: c.origin,
          opCount: c.ops.length,
          ...(!page ? {} : c.ops[0]?.type === "setDocument" ? { whole: true } : { amounts: amountsOf(c.ops) }),
        };
      });
    return {
      docId,
      createdBy: d.createdBy,
      creatorFirstName: creator?.firstName ?? "",
      creatorLastName: creator?.lastName ?? "",
      createdAt: d.createdAt,
      entries,
    };
  }

  async putMedia(rec: MediaRecord): Promise<boolean> {
    const key = this.key(rec.hash);
    const known = this.t.media.get(key);
    if (known) known.createdAt = Date.now();
    if (known) return false;
    this.t.media.set(key, { ...rec, bytes: new Uint8Array(rec.bytes), namespace: this.namespace, createdAt: Date.now() });
    return true;
  }

  async getMedia(hash: string): Promise<MediaRecord | null> {
    const m = this.t.media.get(this.key(hash));
    return m ? { hash: m.hash, mime: m.mime, bytes: m.bytes } : null;
  }

  async linkMedia(docId: string, hashes: string[]): Promise<void> {
    if (!this.doc(docId)) return;
    const links = this.t.documentMedia.get(docId) ?? new Set<string>();
    for (const h of hashes) links.add(h);
    this.t.documentMedia.set(docId, links);
  }

  async documentHasMedia(docId: string, hash: string): Promise<boolean> {
    return this.doc(docId) !== undefined && (this.t.documentMedia.get(docId)?.has(hash) ?? false);
  }

  private drop(d: DocRow): DocumentRef {
    const { docs, log, documentMedia, reviewOps, snapshots, reviewSnapshots, reviewBatches, versions } = this.t;
    for (const table of [docs, log, documentMedia, reviewOps, snapshots, reviewSnapshots, reviewBatches, versions]) table.delete(d.id);
    return { namespace: d.namespace, docId: d.id };
  }

  async purgeIdleDocuments(before: number): Promise<DocumentRef[]> {
    return [...this.t.docs.values()].filter((d) => d.updatedAt < before).map((d) => this.drop(d));
  }

  async purgeTrash(before: number): Promise<DocumentRef[]> {
    return [...this.t.docs.values()].filter((d) => d.trashedAt !== null && d.trashedAt < before).map((d) => this.drop(d));
  }

  async purgeLeftovers(before: number): Promise<void> {
    const used = new Set<string>();
    for (const d of this.t.docs.values()) {
      for (const h of this.t.documentMedia.get(d.id) ?? []) used.add(JSON.stringify([d.namespace, h]));
    }
    for (const [k, m] of this.t.media) if (m.createdAt < before && !used.has(k)) this.t.media.delete(k);
    for (const d of this.t.deliveries) if (d.createdAt < before) d.body = null;
  }

  async setTrashed(docId: string, trashed: boolean): Promise<boolean> {
    const d = this.doc(docId);
    if (!d || (d.trashedAt !== null) === trashed) return false;
    d.updatedAt = Date.now();
    d.trashedAt = trashed ? d.updatedAt : null;
    return true;
  }

  async deleteDocument(docId: string): Promise<boolean> {
    const d = this.doc(docId);
    if (d) this.drop(d);
    return d !== undefined;
  }

  async deleteNamespace(): Promise<void> {
    for (const d of this.docsHere()) this.drop(d);
    const kept = this.t.deliveries.filter((d) => this.t.webhooks.get(d.webhookId)?.namespace !== this.namespace);
    this.t.deliveries.splice(0, Infinity, ...kept);
    for (const table of [this.t.media, this.t.users, this.t.webhooks, this.t.apiTokens]) {
      for (const [k, row] of table) if (row.namespace === this.namespace) table.delete(k);
    }
  }

  async usage(): Promise<NamespaceUsage> {
    const docs = this.docsHere();
    const size = (v: unknown): number => JSON.stringify(v).length;
    return {
      documents: docs.length,
      mediaBytes: [...this.t.media.values()].reduce((n, m) => n + (m.namespace === this.namespace ? m.bytes.byteLength : 0), 0),
      contentBytes: docs.reduce((n, d) => n + size(d.snapshot) + size(this.t.log.get(d.id)), 0),
    };
  }

  async appendReviewOp(docId: string, env: ReviewOpEnvelope, seen?: number, head = Infinity): Promise<boolean | null> {
    const d = this.doc(docId);
    if (!d || d.trashedAt !== null) throw new RefusedError(404, "document not found");
    const log = this.t.reviewOps.get(docId) ?? [];
    this.t.reviewOps.set(docId, log);
    d.updatedAt = Date.now();
    if (env.id !== undefined && log.some((e) => e.id === env.id)) return false;
    if (seen !== undefined && log.length > seen) return null;
    if (this.logOf(docId).some((c) => c.seq! >= head && c.siteId === "server")) return null;
    log.push(env);
    return true;
  }

  async getReviewOps(docId: string, after = 0): Promise<StoredReviewOp[]> {
    if (!this.doc(docId)) return [];
    return (this.t.reviewOps.get(docId) ?? []).map((env, i) => ({ ...env, serial: i + 1 })).slice(after);
  }

  async getReviewSnapshot(docId: string, atMost = Infinity): Promise<ReviewSnapshotRecord | null> {
    if (!this.doc(docId)) return null;
    return (this.t.reviewSnapshots.get(docId) ?? []).filter((s) => s.version <= atMost).at(-1) ?? null;
  }

  async putReviewSnapshot(docId: string, rec: ReviewSnapshotRecord): Promise<void> {
    if (!this.doc(docId)) return;
    const list = this.t.reviewSnapshots.get(docId) ?? [];
    if (!list.some((s) => s.version === rec.version)) list.push(rec);
    this.t.reviewSnapshots.set(docId, list.sort((a, b) => a.version - b.version));
  }

  async openReviewBatch(docId: string, userId: string): Promise<void> {
    if (!this.doc(docId)) return;
    const told = this.t.reviewBatches.get(docId) ?? new Map<string, number>();
    this.t.reviewBatches.set(docId, told);
    if (!told.has(userId)) told.set(userId, this.t.reviewOps.get(docId)?.length ?? 0);
  }

  async claimReviewBatches(docId: string, userId?: string): Promise<ReviewBatch[]> {
    const told = this.doc(docId) ? this.t.reviewBatches.get(docId) : undefined;
    const upTo = this.t.reviewOps.get(docId)?.length ?? 0;
    const batches: ReviewBatch[] = [];
    for (const [id, after] of told ?? []) {
      if (after >= upTo || (userId !== undefined && id !== userId)) continue;
      batches.push({ user: this.user(id), after, upTo });
      told!.set(id, upTo);
    }
    return batches;
  }

  async listVersions(docId: string): Promise<VersionRecord[]> {
    const versions = this.doc(docId) ? (this.t.versions.get(docId) ?? []) : [];
    return versions.map(({ lastOp: _, ...v }) => v).reverse().sort((a, b) => b.version - a.version);
  }

  async getNamedVersion(docId: string, id: string, version: number): Promise<{ name: string; lastOp: number } | null> {
    const versions = this.doc(docId) ? (this.t.versions.get(docId) ?? []) : [];
    return versions.find((v) => v.id === id && v.version === version) ?? null;
  }

  async createVersion(docId: string, input: { version: number; name: string; createdBy?: string }): Promise<VersionRecord> {
    if (!this.doc(docId)) throw new Error(`document ${docId} not found`);
    const u = input.createdBy ? this.t.users.get(this.key(input.createdBy)) : undefined;
    const rec: VersionRecord = {
      id: randomUUID(),
      version: input.version,
      name: input.name,
      createdBy: input.createdBy ?? null,
      firstName: u?.firstName ?? "",
      lastName: u?.lastName ?? "",
      createdAt: Date.now(),
    };
    const lastOp = (this.t.reviewOps.get(docId) ?? []).map((env) => env.dependsOnSeq <= input.version).lastIndexOf(true) + 1;
    this.t.versions.set(docId, [...(this.t.versions.get(docId) ?? []), { ...rec, lastOp }]);
    return rec;
  }

  private find({ search, trashed = false }: ListDocumentsQuery): DocRow[] {
    const s = search?.trim().toLowerCase();
    return this.docsHere().filter(
      (d) => (d.trashedAt !== null) === trashed && (!s || d.id === s || (d.title ?? "").toLowerCase().includes(s)),
    );
  }

  async countDocuments(query: Pick<ListDocumentsQuery, "search" | "trashed"> = {}): Promise<number> {
    return this.find(query).length;
  }

  async listDocuments(query: ListDocumentsQuery = {}): Promise<DocumentSummary[]> {
    const { limit = Infinity, offset = 0 } = query;
    return this.find(query)
      .sort((a, b) => b.createdAt - a.createdAt)
      .slice(offset, offset + limit)
      .map((d) => {
        const log = this.logOf(d.id);
        const creator = d.createdBy ? this.t.users.get(this.key(d.createdBy)) : undefined;
        const contributors = new Set(log.map((c) => c.userId).filter((x): x is string => !!x));
        const lastEditedAt = log.length ? Math.max(...log.map((c) => c.ts)) : null;
        return {
          docId: d.id,
          title: d.title,
          createdBy: d.createdBy,
          creatorFirstName: creator?.firstName ?? "",
          creatorLastName: creator?.lastName ?? "",
          createdAt: d.createdAt,
          headVersion: d.head,
          contributorCount: contributors.size,
          lastEditedAt,
          trashedAt: d.trashedAt,
        };
      });
  }

  async listUsers(): Promise<UserSummary[]> {
    return [...this.t.users.values()].filter((u) => u.namespace === this.namespace).map((u) => {
      let docsCreated = 0;
      const docs = this.docsHere();
      for (const d of docs) if (d.createdBy === u.id) docsCreated++;
      let changeCount = 0;
      let lastActive = 0;
      for (const log of docs.map((d) => this.logOf(d.id))) {
        for (const c of log) {
          if (c.userId === u.id) {
            changeCount++;
            lastActive = Math.max(lastActive, c.ts);
          }
        }
      }
      return {
        id: u.id,
        firstName: u.firstName,
        lastName: u.lastName,
        docsCreated,
        changeCount,
        lastActive: changeCount ? lastActive : null,
      };
    });
  }

  async listWebhooks(): Promise<WebhookRecord[]> {
    return [...this.t.webhooks.values()]
      .filter((w) => w.namespace === this.namespace)
      .map(({ namespace: _, ...w }) => w)
      .sort((a, b) => b.createdAt - a.createdAt);
  }

  async createWebhook(input: { url: string; secret: string; events: string[] }): Promise<WebhookRecord> {
    const w: WebhookRecord = {
      id: randomUUID(),
      url: input.url,
      secret: input.secret,
      events: input.events,
      active: true,
      createdAt: Date.now(),
    };
    this.t.webhooks.set(w.id, { ...w, namespace: this.namespace });
    return w;
  }

  async deleteWebhook(id: string): Promise<void> {
    if (this.t.webhooks.get(id)?.namespace === this.namespace) this.t.webhooks.delete(id);
  }

  async setWebhookActive(id: string, active: boolean): Promise<void> {
    const w = this.t.webhooks.get(id);
    if (w?.namespace === this.namespace) w.active = active;
  }

  async setWebhookEvents(id: string, events: string[]): Promise<void> {
    const w = this.t.webhooks.get(id);
    if (w?.namespace === this.namespace) w.events = events;
  }

  async recordDelivery({ retryInMs, ...rec }: NewDelivery): Promise<DeliveryRecord> {
    if (this.t.webhooks.get(rec.webhookId)?.namespace !== this.namespace) throw new Error("the webhook was deleted");
    const stored = { ...rec, id: randomUUID(), createdAt: Date.now(), retryAt: retryInMs == null ? null : Date.now() + retryInMs };
    this.t.deliveries.push(stored);
    return withoutBody(stored);
  }

  async updateDelivery(id: string, { status, responseCode, attempts, lastError, retryInMs }: DeliveryOutcome, claimed: number | null = null): Promise<void> {
    const d = this.t.deliveries.find((d) => d.id === id);
    if (d && this.t.webhooks.get(d.webhookId)?.namespace === this.namespace && (claimed === null || d.retryAt === claimed)) Object.assign(d, { status, responseCode, attempts, lastError, retryAt: retryInMs == null ? null : Date.now() + retryInMs });
  }

  async claimRetries({ limit, running, perWebhook, perNamespace, leaseMs }: RetryClaim): Promise<{ due: ClaimedDelivery[]; nextInMs: number | null }> {
    const now = Date.now();
    const busy = new Set(running.map((r) => r.webhookId));
    const waiting = this.t.deliveries
      .flatMap((d) => {
        const w = this.t.webhooks.get(d.webhookId);
        return d.retryAt !== null && w && !busy.has(d.webhookId) ? [{ d, at: d.retryAt, namespace: w.namespace, nth: 0, turn: 0 }] : [];
      })
      .sort((a, b) => a.at - b.at);
    const count = new Map<string, number>();
    const add = (key: string, n = 1): number => count.set(key, (count.get(key) ?? 0) + n).get(key)!;
    const ready = waiting.filter((x) => x.at <= now && (x.nth = add(x.d.webhookId)) <= perWebhook).sort((a, b) => a.nth - b.nth || a.at - b.at);
    for (const r of running) add(`in ${r.namespace}`, r.count);
    for (const x of ready) x.turn = add(`in ${x.namespace}`);
    const due = ready
      .filter((x) => x.turn <= perNamespace)
      .sort((a, b) => a.turn - b.turn || a.at - b.at)
      .slice(0, limit)
      .map(({ d }): ClaimedDelivery => {
        d.retryAt = now + leaseMs;
        const { namespace, ...webhook } = this.t.webhooks.get(d.webhookId)!;
        return { ...d, namespace, webhook };
      });
    const taken = new Set(due.map((d) => d.webhookId));
    const full = fullNamespaces(running, due, perNamespace);
    const next = waiting.find((x) => !taken.has(x.d.webhookId) && !full.includes(x.namespace));
    return { due, nextInMs: next ? Math.max(0, next.at - now) : null };
  }

  async getDelivery(id: string): Promise<StoredDelivery | null> {
    const d = this.t.deliveries.find((d) => d.id === id);
    return d && this.t.webhooks.get(d.webhookId)?.namespace === this.namespace ? { ...d } : null;
  }

  async listDeliveries(webhookId?: string): Promise<DeliveryRecord[]> {
    return this.t.deliveries
      .filter((d) => this.t.webhooks.get(d.webhookId)?.namespace === this.namespace)
      .filter((d) => !webhookId || d.webhookId === webhookId)
      .sort((a, b) => b.createdAt - a.createdAt)
      .map(withoutBody);
  }

  async createApiToken(input: { name: string; tokenHash: string; prefix: string }): Promise<ApiTokenRecord> {
    const rec: ApiTokenRecord = {
      id: randomUUID(),
      name: input.name,
      prefix: input.prefix,
      active: true,
      createdAt: Date.now(),
      lastUsedAt: null,
    };
    this.t.apiTokens.set(rec.id, { ...rec, tokenHash: input.tokenHash, namespace: this.namespace });
    return rec;
  }

  async listApiTokens(): Promise<ApiTokenRecord[]> {
    return [...this.t.apiTokens.values()]
      .filter((t) => t.namespace === this.namespace)
      .map((t) => ({
        id: t.id,
        name: t.name,
        prefix: t.prefix,
        active: t.active,
        createdAt: t.createdAt,
        lastUsedAt: t.lastUsedAt,
      }))
      .sort((a, b) => b.createdAt - a.createdAt);
  }

  async revokeApiToken(id: string): Promise<void> {
    if (this.t.apiTokens.get(id)?.namespace === this.namespace) this.t.apiTokens.delete(id);
  }

  async verifyApiToken(tokenHash: string): Promise<string | null> {
    for (const t of this.t.apiTokens.values()) {
      if (t.active && t.tokenHash === tokenHash) {
        t.lastUsedAt = Date.now();
        return t.namespace;
      }
    }
    return null;
  }
}

const withoutBody = ({ body: _, ...d }: StoredDelivery): DeliveryRecord => d;
