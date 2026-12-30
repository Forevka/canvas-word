// Integration test — requires the Postgres from `docker compose up -d`.
// Skips automatically if the DB is unreachable so `npm test` stays green offline.

import { afterAll, describe, expect, it } from "vitest";
import {
  reconstruct,
  serializeDocument,
  textOfRuns,
  type Change,
  type Document,
  type Op,
  type Paragraph,
  type SectionProps,
} from "@cw/shared";
import { Pool } from "pg";
import { createPool, DATABASE_URL } from "../db";
import { PgChangeStore } from "./ChangeStore";

const pool = createPool();
const store = new PgChangeStore(pool);
const docIds: string[] = [];

// Honest skip: probe connectivity up-front. A reachable DB runs the suite (it is
// NOT optional then); an unreachable one is reported as skipped, never as a
// vacuous pass. Set the env to force-skip even when a DB is up.
let dbUp = false;
if (!process.env.SKIP_DB_TESTS) {
  try {
    await pool.query("SELECT 1");
    dbUp = true;
  } catch {
    await pool.end();
  }
}

afterAll(async () => {
  if (docIds.length) await pool.query("DELETE FROM documents WHERE id = ANY($1)", [docIds]);
  await pool.end();
});

const section = (): SectionProps => ({ pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } });
const CHAR = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const PARA = { align: "left" as const, lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const doc = (text: string): Document => ({ section: section(), blocks: [{ kind: "paragraph", id: "p1", revision: 0, runs: [{ text, style: CHAR }], style: PARA } as Paragraph] });
const insert = (offset: number, text: string, id: string): Change => ({
  id, docId: "", baseVersion: 0, siteId: "siteA", origin: "typing", ts: 1700000000000,
  ops: [{ type: "insertText", at: { blockId: "p1", offset }, text } as Op],
});
const bodyText = (d: Document): string => textOfRuns((d.blocks[0] as Paragraph).runs);

describe.runIf(dbUp)("PgChangeStore (integration)", () => {
  it("create → append → getChanges → reconstruct round-trips", async () => {
    const base = serializeDocument(doc("hello"));
    const created = await store.createDocument(base);
    docIds.push(created.docId);
    expect(created.version).toBe(0);

    const a0 = await store.appendChange(created.docId, insert(5, " world", "ch0"));
    const a1 = await store.appendChange(created.docId, insert(0, ">> ", "ch1"));
    expect(a0.seq).toBe(0);
    expect(a1.seq).toBe(1);
    expect(await store.getHead(created.docId)).toBe(2);

    const snap = await store.getSnapshot(created.docId);
    const changes = await store.getChanges(created.docId, snap!.version);
    expect(changes).toHaveLength(2);
    expect(changes[0]!.ops).toEqual(a0.ops); // jsonb round-trips ops faithfully
    expect(changes[0]!.origin).toBe("typing");

    expect(bodyText(reconstruct(snap!.snapshot, changes))).toBe(">> hello world");
  });

  it("creates a document along with its suggestions, or not at all", async () => {
    const at = { blockId: "p1", offset: 0 };
    const review = { docId: "local", baseVersion: 0, threads: [], suggestions: [{ id: "s1", kind: "insert" as const, anchor: { start: at, end: { blockId: "p1", offset: 5 } }, author: { id: "a", firstName: "A", lastName: "" }, createdAt: 1 }] };
    const { docId } = await store.createDocument(serializeDocument(doc("hello")), { review });
    docIds.push(docId);
    expect(await store.getReviewSnapshot(docId)).toEqual({ version: 0, lastOp: 0, layer: { ...review, docId } });

    // In a namespace of its own: other test files make and delete documents meanwhile.
    const namespace = `half-${docId}`;
    const loop: Record<string, unknown> = { ...review };
    loop.self = loop; // can't be written
    await expect(store.scoped(namespace).createDocument(serializeDocument(doc("half")), { review: loop as never })).rejects.toThrow();
    expect((await pool.query("SELECT 1 FROM documents WHERE namespace = $1", [namespace])).rowCount).toBe(0);
  });

  it("stores a change and what it does to suggestions together, and only on what the caller has seen", async () => {
    const { docId } = await store.createDocument(serializeDocument(doc("Hello")));
    docIds.push(docId);
    const op = (id: string) => ({ id, op: { type: "removeSuggestion" as const, id }, dependsOnSeq: 1, author: { id: "ann", firstName: "Ann", lastName: "" } });
    const keep = { name: "Before" };
    expect(await store.appendWithReview(docId, insert(0, "a", crypto.randomUUID()), [op("1"), op("2")], 0, keep)).toMatchObject({ change: { seq: 0 } });
    const [one, two] = await store.getReviewOps(docId);
    expect([one, two]).toMatchObject([{ id: "1", op: op("1").op, dependsOnSeq: 1, author: { id: "ann" } }, { id: "2" }]);

    const named = await store.createVersion(docId, { version: 1, name: "v" });
    await store.appendReviewOp(docId, op("3"));
    const next = { ...insert(0, "b", crypto.randomUUID()), baseVersion: 1 };
    expect(await store.appendWithReview(docId, next, [op("4")], two!.serial, keep)).toBeNull();
    const third = (await store.getReviewOps(docId))[2]!.serial;
    expect(await store.appendWithReview(docId, { ...next, baseVersion: 0 }, [op("4")], third, keep)).toBeNull();
    await expect(store.appendWithReview(docId, next, [op("3")], third, keep)).rejects.toThrow(); // an id that is taken
    expect([await store.getHead(docId), (await store.getReviewOps(docId)).length]).toEqual([1, 3]);
    expect((await store.listVersions(docId)).map((v) => [v.version, v.name])).toEqual([[1, "v"], [0, "Before"]]);

    expect(await store.getNamedVersion(docId, named.id, 1)).toEqual({ name: "v", lastOp: two!.serial });
    expect(await store.getNamedVersion(docId, named.id, 0)).toBeNull();
    expect(await store.scoped("other").getNamedVersion(docId, named.id, 1)).toBeNull();
  });

  it("keeps others from storing anything in a document that is held, but not its holder or a checkpoint", async () => {
    const { docId } = await store.createDocument(serializeDocument(doc("Hello")));
    docIds.push(docId);
    const op = (id: string) => ({ id, op: { type: "removeSuggestion" as const, id }, dependsOnSeq: 0 });
    let others: Promise<unknown>[] = [];
    const done = await store.held(docId, async (own) => {
      others = [store.appendChange(docId, insert(0, "b", crypto.randomUUID())), store.appendReviewOp(docId, op("other"))];
      await expect.poll(async () => (await pool.query("SELECT 1 FROM pg_stat_activity WHERE datname = current_database() AND wait_event_type = 'Lock' AND query LIKE '%documents%'")).rowCount).toBe(2);
      expect((await own.scoped("default").getHead(docId))).toBe(0);
      return own.appendWithReview(docId, insert(0, "a", crypto.randomUUID()), [op("own")], 0, { name: "Before" });
    });
    expect(done).toMatchObject({ change: { seq: 0 } });
    expect(await Promise.all(others)).toMatchObject([{ seq: 1 }, true]);
    expect((await store.getReviewOps(docId)).map((e) => e.id)).toEqual(["own", "other"]);

    await store.held(docId, () => store.putSnapshot(docId, 1, serializeDocument(doc("aHello"))));
    await expect(store.held(docId, () => Promise.reject(new Error("no")))).rejects.toThrow("no");
    expect((await store.appendChange(docId, insert(0, "c", crypto.randomUUID()))).seq).toBe(2);
  });

  it("needs no further connection while a document is held, which those who wait for it may all have", async () => {
    const { docId } = await store.createDocument(serializeDocument(doc("Hello")));
    docIds.push(docId);
    const small = new Pool({ connectionString: DATABASE_URL, max: 3, connectionTimeoutMillis: 2000, application_name: docId });
    try {
      const mine = new PgChangeStore(small);
      let titles: Promise<void>[] = [];
      const done = await mine.held(docId, async (own) => {
        titles = ["one", "two", "three"].map((t) => mine.setDocumentTitle(docId, t));
        await expect.poll(() => small.waitingCount).toBe(2);
        await own.upsertUser({ id: "ann", firstName: "Ann", lastName: "" });
        await own.openReviewBatch(docId, "ann");
        await own.putSnapshot(docId, 0, serializeDocument(doc("Hello")));
        return own.appendWithReview(docId, insert(0, "a", crypto.randomUUID()), [], 0, { name: "Before" });
      });
      expect(done).toMatchObject({ change: { seq: 0 } });
      await Promise.all(titles);

      // The database going away meanwhile ends this, and nothing else.
      await expect(mine.held(docId, async (own) => {
        await pool.query("SELECT pg_terminate_backend(pid) FROM pg_stat_activity WHERE application_name = $1 AND state = 'idle in transaction'", [docId]);
        return own.appendWithReview(docId, insert(1, "b", crypto.randomUUID()), [], 0, { name: "Before" });
      })).rejects.toThrow();
      expect(await mine.getHead(docId)).toBe(1);
    } finally {
      await small.end();
    }
  });

  it("knows what was stored when a version was named, whatever the clock says", async () => {
    const { docId } = await store.createDocument(serializeDocument(doc("Hello")));
    docIds.push(docId);
    const op = (id: string) => store.appendReviewOp(docId, { id, op: { type: "removeSuggestion", id }, dependsOnSeq: 0 });
    // One begins before the naming and is stored after it: its time is the earlier one.
    const client = await pool.connect();
    await client.query("BEGIN");
    await client.query("SELECT 1 FROM documents WHERE id = $1 FOR NO KEY UPDATE", [docId]);
    const waiting = op("waiting");
    await expect.poll(async () => (await pool.query("SELECT 1 FROM pg_stat_activity WHERE wait_event_type = 'Lock' AND query LIKE 'UPDATE documents SET updated_at%'")).rowCount).toBeGreaterThan(0);
    const first = await store.createVersion(docId, { version: 0, name: "first" });
    await client.query("COMMIT");
    client.release();
    await waiting;
    const second = await store.createVersion(docId, { version: 0, name: "second" });
    // A clock that was set back, and one time for both.
    await op("set back");
    await pool.query("UPDATE review_ops SET created_at = '2020-01-01' WHERE doc_id = $1", [docId]);
    const [one] = await store.getReviewOps(docId);
    const last = async (id: string) => (await store.getNamedVersion(docId, id, 0))!.lastOp;
    expect([await last(first.id), await last(second.id)]).toEqual([0, one!.serial]);
    // One that a 0.13 server named has only the times.
    const { rows } = await pool.query<{ id: string }>("INSERT INTO document_versions (doc_id, version, name) VALUES ($1, 0, 'old') RETURNING id", [docId]);
    await op("later");
    expect(await last(rows[0]!.id)).toBe((await store.getReviewOps(docId))[1]!.serial);
  });

  it("appendChange is idempotent on change.id", async () => {
    const base = serializeDocument(doc("x"));
    const { docId } = await store.createDocument(base);
    docIds.push(docId);
    const first = await store.appendChange(docId, insert(1, "y", "dup"));
    const again = await store.appendChange(docId, insert(1, "DIFFERENT", "dup")); // same id
    expect(again.seq).toBe(first.seq); // returned the stored one
    expect(await store.getHead(docId)).toBe(1); // not double-applied
    const changes = await store.getChanges(docId, 0);
    expect(changes).toHaveLength(1);
  });

  it("stores and retrieves content-addressed media", async () => {
    const bytes = new Uint8Array([1, 2, 3, 4, 250]);
    await store.putMedia({ hash: "testhash-abc", mime: "image/png", bytes });
    await store.putMedia({ hash: "testhash-abc", mime: "image/png", bytes }); // idempotent
    const got = await store.getMedia("testhash-abc");
    expect(got?.mime).toBe("image/png");
    expect([...(got?.bytes ?? [])]).toEqual([1, 2, 3, 4, 250]);
    await pool.query("DELETE FROM media WHERE hash = $1", ["testhash-abc"]);
  });

  it("getActivity returns the creator + attributed entries with names", async () => {
    await store.upsertUser({ id: "u-alice", firstName: "Alice", lastName: "Smith" });
    const base = serializeDocument(doc("hi"));
    const { docId } = await store.createDocument(base, { createdBy: "u-alice" });
    docIds.push(docId);
    await store.appendChange(docId, { ...insert(2, "!", "act0"), userId: "u-alice" });

    const activity = await store.getActivity(docId);
    expect(activity?.createdBy).toBe("u-alice");
    expect(activity?.creatorFirstName).toBe("Alice");
    expect(activity?.entries).toHaveLength(1);
    expect(activity?.entries[0]).toMatchObject({
      userId: "u-alice",
      firstName: "Alice",
      lastName: "Smith",
      origin: "typing",
      opCount: 1,
    });
    await pool.query("DELETE FROM users WHERE id = $1", ["u-alice"]);
  });
});
