// Namespace isolation, run against both stores. Two namespaces deliberately use the
// same user id, image and content; nothing of one may show up in the other.
import { randomUUID } from "node:crypto";
import { mediaIdForBytes, serializeDocument, type Change, type Document } from "@cw/shared";
import { afterAll, describe, expect, it, vi } from "vitest";
import { createPool } from "../db";
import { DocumentExistsError, PgChangeStore, type ChangeStore, type ListDocumentsQuery } from "./ChangeStore";
import { loadDocument } from "./history";
import { MemoryChangeStore } from "./memoryStore";

const pool = createPool();
const dbUp = !process.env.SKIP_DB_TESTS && (await pool.query("SELECT 1").then(() => true, () => false));
afterAll(() => pool.end());

const snapshot = () =>
  serializeDocument({ section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 0, right: 0, bottom: 0, left: 0 } }, blocks: [] } as Document);
const NS = (): string => `ns-${randomUUID()}`;
const change = (id: string, userId: string): Change => ({ id, docId: "", baseVersion: 0, siteId: "s", userId, origin: "typing", ts: Date.now(), ops: [] });

const stores: Array<[string, boolean, () => ChangeStore]> = [
  ["MemoryChangeStore", true, () => new MemoryChangeStore()],
  ["PgChangeStore", dbUp, () => new PgChangeStore(pool)],
];

describe.each(stores)("%s namespaces", (_name, enabled, make) => {
  const setup = async () => {
    const root = make();
    const [nsA, nsB] = [`a-${randomUUID()}`, `b-${randomUUID()}`];
    const [a, b] = [root.scoped(nsA), root.scoped(nsB)];
    const { docId } = await a.createDocument(snapshot(), { title: "A's plan", createdBy: "1" });
    return { root, a, b, nsA, docId };
  };

  it.runIf(enabled)("hides a document, its history and its settings", async () => {
    const { a, b, docId } = await setup();
    await a.appendChange(docId, change("c1", "1"));
    await a.appendReviewOp(docId, { op: { type: "removeThread", id: "t" }, dependsOnSeq: 0 });

    expect([await a.hasDocument(docId), await b.hasDocument(docId)]).toEqual([true, false]);
    expect(await b.getSnapshot(docId)).toBeNull();
    expect(await b.getHead(docId)).toBeNull();
    expect(await b.getChanges(docId, 0)).toEqual([]);
    expect(await b.getReviewOps(docId)).toEqual([]);
    expect(await b.getActivity(docId)).toBeNull();
    expect(await b.getDocumentTitle(docId)).toBeNull();
    expect(await b.listDocuments()).toEqual([]);

    await expect(b.appendChange(docId, change("c2", "1"))).rejects.toThrow("not found");
    // Not even by replaying an id that exists there.
    await expect(b.appendChange(docId, change("c1", "1"))).rejects.toThrow("not found");
    await expect(b.appendReviewOp(docId, { op: { type: "removeThread", id: "t" }, dependsOnSeq: 0 })).rejects.toThrow("not found");
    await b.setDocumentTitle(docId, "taken over");
    expect(await a.getDocumentTitle(docId)).toBe("A's plan");
    expect(await a.getHead(docId)).toBe(1);
  });

  it.runIf(enabled)("refuses a document id that is taken, in any namespace", async () => {
    const { a, b, docId } = await setup();
    await expect(a.createDocument(snapshot(), { docId })).rejects.toBeInstanceOf(DocumentExistsError);
    await expect(b.createDocument(snapshot(), { docId })).rejects.toBeInstanceOf(DocumentExistsError);
  });

  it.runIf(enabled)("keeps users with the same id apart", async () => {
    const { a, b, docId } = await setup();
    await a.upsertUser({ id: "1", firstName: "Ada", lastName: "" });
    await b.upsertUser({ id: "1", firstName: "Bob", lastName: "" });
    await a.appendChange(docId, change("c1", "1"));
    expect((await a.getActivity(docId))!.entries[0]!.firstName).toBe("Ada");
    expect(await b.listUsers()).toMatchObject([{ id: "1", firstName: "Bob", docsCreated: 0, changeCount: 0, lastActive: null }]);
    expect(await a.listUsers()).toMatchObject([{ id: "1", firstName: "Ada", docsCreated: 1, changeCount: 1 }]);
  });

  it.runIf(enabled)("reads an image only through a document it was stored for", async () => {
    const { a, b, docId } = await setup();
    const bytes = new TextEncoder().encode(randomUUID());
    const hash = await mediaIdForBytes(bytes);
    await a.putMedia({ hash, mime: "image/png", bytes });
    expect(await b.getMedia(hash)).toBeNull();
    expect(await a.documentHasMedia(docId, hash)).toBe(false);
    await b.linkMedia(docId, [hash]);
    expect(await a.documentHasMedia(docId, hash)).toBe(false);
    await a.linkMedia(docId, [hash]);
    await a.linkMedia(docId, [hash]);
    expect([await a.documentHasMedia(docId, hash), await b.documentHasMedia(docId, hash)]).toEqual([true, false]);
  });

  it.runIf(enabled)("separates webhooks, deliveries and API keys", async () => {
    const { root, a, b, nsA } = await setup();
    const w = await a.createWebhook({ url: "https://x", secret: "s", events: ["e"] });
    await a.recordDelivery({ webhookId: w.id, docId: null, event: "e", status: "success", responseCode: 200, attempts: 1, lastError: null , body: null});
    const tokenHash = randomUUID();
    const t = await a.createApiToken({ name: "n", tokenHash, prefix: "cwk_" });

    expect([await b.listWebhooks(), await b.listDeliveries(), await b.listDeliveries(w.id), await b.listApiTokens()]).toEqual([[], [], [], []]);
    await b.setWebhookActive(w.id, false);
    await b.deleteWebhook(w.id);
    await b.revokeApiToken(t.id);
    expect(await a.listWebhooks()).toMatchObject([{ id: w.id, active: true }]);
    expect(await a.listDeliveries()).toHaveLength(1);
    // The key itself is what selects the namespace.
    expect(await root.verifyApiToken(tokenHash)).toBe(nsA);
  });
});

describe.each(stores)("%s", (_name, enabled, make) => {
  it.runIf(enabled)("recognises a review op it has already stored", async () => {
    const store = make();
    const { docId } = await store.createDocument(snapshot());
    const env = { id: "r1", op: { type: "removeThread", id: "t" } as const, dependsOnSeq: 0 };
    expect([await store.appendReviewOp(docId, env), await store.appendReviewOp(docId, env)]).toEqual([true, false]);
    // Going by what was there before `env`: only a repeat is fine.
    expect([await store.appendReviewOp(docId, { ...env, id: "late" }, 0), await store.appendReviewOp(docId, env, 0)]).toEqual([null, false]);
    const { serial } = (await store.getReviewOps(docId))[0]!;
    expect(await store.appendReviewOp(docId, { ...env, id: "late" }, serial)).toBe(true);
    expect(await store.getReviewOps(docId)).toHaveLength(2);
  });

  it.runIf(enabled)("doesn't store a review op if a version was restored that its sender doesn't know of", async () => {
    const store = make();
    const { docId } = await store.createDocument(snapshot());
    const env = (id: string) => ({ id, op: { type: "removeSuggestion", id: "s" } as const, dependsOnSeq: 0 });
    const change = (siteId: string, baseVersion: number) => ({ id: crypto.randomUUID(), docId, baseVersion, siteId, origin: "command" as const, ts: 1, ops: [] });
    await store.appendChange(docId, change("somebody", 0));
    expect(await store.appendReviewOp(docId, env("1"), 0, 0)).toBe(true);
    const { serial } = (await store.getReviewOps(docId))[0]!;
    await store.appendChange(docId, change("server", 1));
    expect(await store.appendReviewOp(docId, env("2"), serial, 1)).toBeNull();
    expect(await store.appendReviewOp(docId, env("1"), serial, 1)).toBe(false);
    expect(await store.appendReviewOp(docId, env("2"), serial, 2)).toBe(true);
  });

  it.runIf(enabled)("reads only the part of the history a version needs", async () => {
    const store = make();
    const { docId } = await store.createDocument(snapshot());
    for (const i of [0, 1, 2]) await store.appendChange(docId, { ...change(`c${i}`, "1"), baseVersion: i });
    expect((await store.getChanges(docId, 0, 1)).map((c) => c.id)).toEqual(["c0"]);
    expect((await loadDocument(store, docId, 2))!.version).toBe(2);
    expect(await loadDocument(store, docId, 4)).toBeNull();
  });
});

describe.each(stores)("%s", (_name, enabled, make) => {
  it.runIf(enabled)("keeps trashed documents out of sight until they are restored or deleted", async () => {
    const [store, other] = [make().scoped(NS()), make().scoped(NS())];
    const { docId } = await store.createDocument(snapshot(), { title: "Quarterly Report" });
    await store.createDocument(snapshot(), { title: "Minutes" });
    const titles = async (q?: ListDocumentsQuery): Promise<unknown[]> => (await store.listDocuments(q)).map((d) => d.title);

    expect(await other.setTrashed(docId, true)).toBe(false);
    expect([await store.setTrashed(docId, true), await store.setTrashed(docId, true)]).toEqual([true, false]);
    expect(await store.hasDocument(docId)).toBe(false);
    expect([await titles(), await titles({ trashed: true })]).toEqual([["Minutes"], ["Quarterly Report"]]);
    // Somebody may still be connected when it goes there.
    await expect(store.appendChange(docId, change("late", "1"))).rejects.toThrow("not found");
    await expect(store.appendReviewOp(docId, { op: { type: "removeThread", id: "t" }, dependsOnSeq: 0 })).rejects.toThrow("not found");
    expect((await store.listDocuments({ trashed: true }))[0]!.trashedAt).toBeGreaterThan(Date.now() - 60_000);

    expect(await store.setTrashed(docId, false)).toBe(true);
    expect(await store.hasDocument(docId)).toBe(true);
    expect([await other.deleteDocument(docId), await store.deleteDocument(docId), await store.deleteDocument(docId)]).toEqual([false, true, false]);
    expect(await store.getHead(docId)).toBeNull();
  });

  it.runIf(enabled)("finds documents by title or id, a page at a time", async () => {
    const store = make().scoped(NS());
    const ids: string[] = [];
    for (const title of ["Alpha 100%", "beta", "Alphabet"]) ids.push((await store.createDocument(snapshot(), { title })).docId);
    const titles = async (q: ListDocumentsQuery): Promise<string[]> => (await store.listDocuments(q)).map((d) => d.title!).sort();
    expect(await titles({ search: "ALPHA" })).toEqual(["Alpha 100%", "Alphabet"]);
    expect(await titles({ search: "%" })).toEqual(["Alpha 100%"]);
    expect(await titles({ search: ids[1]!.toUpperCase() })).toEqual(["beta"]);
    expect(await store.countDocuments({ search: "alpha" })).toBe(2);
    const pages = [await titles({ limit: 2 }), await titles({ limit: 2, offset: 2 })];
    expect(pages.map((p) => p.length)).toEqual([2, 1]);
    expect(new Set(pages.flat()).size).toBe(3);
  });

  it.runIf(enabled)("adds up what a namespace holds", async () => {
    const [store, other] = [make().scoped(NS()), make().scoped(NS())];
    await store.createDocument(snapshot());
    const image = { hash: "h", mime: "image/png", bytes: new Uint8Array(1234) };
    expect([await store.putMedia(image), await store.putMedia(image), await other.putMedia(image)]).toEqual([true, false, true]);
    const used = await store.usage();
    expect(used).toMatchObject({ documents: 1, mediaBytes: 1234 });
    expect(used.contentBytes).toBeGreaterThan(0);
    expect(await other.usage()).toEqual({ documents: 0, mediaBytes: 1234, contentBytes: 0 });
  });

  it.runIf(enabled)("deletes a namespace and nothing else", async () => {
    const [store, other] = [make().scoped(NS()), make().scoped(NS())];
    const ids: string[] = [];
    for (const s of [store, other]) {
      ids.push((await s.createDocument(snapshot(), { media: ["h"] })).docId);
      await s.putMedia({ hash: "h", mime: "image/png", bytes: new Uint8Array(3) });
      await s.upsertUser({ id: "u", firstName: "U", lastName: "" });
      await s.createWebhook({ url: "https://a.example", secret: "s", events: ["x"] });
      await s.createApiToken({ name: "k", tokenHash: randomUUID(), prefix: "p" });
    }
    await store.deleteNamespace();
    const left = async (s: ChangeStore, id: string): Promise<unknown[]> =>
      [await s.hasDocument(id), (await s.getMedia("h")) !== null, (await s.listUsers()).length, (await s.listWebhooks()).length, (await s.listApiTokens()).length];
    expect(await left(store, ids[0]!)).toEqual([false, false, 0, 0, 0]);
    expect(await left(other, ids[1]!)).toEqual([true, true, 1, 1, 1]);
  });

  it.runIf(enabled)("keeps what a webhook was sent, for its own namespace", async () => {
    const [store, other] = [make().scoped(NS()), make().scoped(NS())];
    const { id: webhookId } = await store.createWebhook({ url: "https://a.example", secret: "s", events: ["x"] });
    const sent = { webhookId, docId: null, event: "x", status: "success", responseCode: 200, attempts: 1, lastError: null, body: "{}" } as const;
    const { id } = await store.recordDelivery(sent);
    expect(await store.getDelivery(id)).toMatchObject(sent);
    expect((await store.listDeliveries())[0]).not.toHaveProperty("body");
    expect(await other.getDelivery(id)).toBeNull();
    await expect(other.recordDelivery(sent)).rejects.toThrow("webhook was deleted");
  });
});

describe("purgeIdleDocuments", () => {
  // Memory only: it deletes across every namespace, so never point it at a shared database.
  it("goes by when the server heard of a document, not by the author's clock", async () => {
    vi.useFakeTimers({ now: 1_000_000 });
    try {
      const store = new MemoryChangeStore();
      const make = async (hash: string): Promise<string> => {
        const { docId } = await store.createDocument(snapshot(), { media: [hash] });
        await store.putMedia({ hash, mime: "image/png", bytes: new Uint8Array() });
        return docId;
      };
      const [idle, edited, commented] = [await make("idle"), await make("edited"), await make("commented")];
      vi.setSystemTime(2_000_000);
      // From a computer whose clock is far behind.
      await store.appendChange(edited, { ...change("c", "1"), ts: 5 });
      await store.appendReviewOp(commented, { op: { type: "removeThread", id: "t" }, dependsOnSeq: 0 });
      expect(await store.purgeIdleDocuments(1_500_000)).toEqual([{ namespace: "default", docId: idle }]);
      await store.purgeLeftovers(1_500_000);
      expect(await Promise.all([idle, edited, commented].map((d) => store.hasDocument(d)))).toEqual([false, true, true]);
      expect(await Promise.all(["idle", "edited"].map(async (h) => (await store.getMedia(h))?.hash))).toEqual([undefined, "edited"]);
    } finally {
      vi.useRealTimers();
    }
  });
});
