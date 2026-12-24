// Namespace isolation, run against both stores. Two namespaces deliberately use the
// same user id, image and content; nothing of one may show up in the other.
import { randomUUID } from "node:crypto";
import { mediaIdForBytes, serializeDocument, type Change, type Document } from "@cw/shared";
import { afterAll, describe, expect, it } from "vitest";
import { createPool } from "../db";
import { DocumentExistsError, PgChangeStore, type ChangeStore } from "./ChangeStore";
import { MemoryChangeStore } from "./memoryStore";

const pool = createPool();
const dbUp = !process.env.SKIP_DB_TESTS && (await pool.query("SELECT 1").then(() => true, () => false));
afterAll(() => pool.end());

const snapshot = () =>
  serializeDocument({ section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 0, right: 0, bottom: 0, left: 0 } }, blocks: [] } as Document);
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
    await a.recordDelivery({ webhookId: w.id, docId: null, event: "e", status: "success", responseCode: 200, attempts: 1, lastError: null });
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

describe("purgeIdleDocuments", () => {
  // Memory only: it deletes across every namespace, so never point it at a shared database.
  it("deletes documents nobody touched and images nothing uses", async () => {
    const store = new MemoryChangeStore();
    const [idle, edited] = [(await store.createDocument(snapshot())).docId, (await store.createDocument(snapshot())).docId];
    const cutoff = Date.now() + 1000;
    await store.appendChange(edited, { ...change("c", "1"), ts: cutoff + 1 });
    for (const [hash, doc] of [["old", idle], ["kept", edited]] as const) {
      await store.putMedia({ hash, mime: "image/png", bytes: new Uint8Array() });
      await store.linkMedia(doc, [hash]);
    }
    expect(await store.purgeIdleDocuments(cutoff)).toBe(1);
    expect([await store.hasDocument(idle), await store.hasDocument(edited)]).toEqual([false, true]);
    expect([await store.getMedia("old"), (await store.getMedia("kept"))?.hash]).toEqual([null, "kept"]);
  });
});
