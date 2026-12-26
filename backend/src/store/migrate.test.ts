// Each case gets a database of its own.
import { randomUUID } from "node:crypto";
import { readFile } from "node:fs/promises";
import { Pool } from "pg";
import { afterAll, afterEach, describe, expect, it } from "vitest";
import { emptyReview, serializeDocument, type Document, type Op } from "@cw/shared";
import { createPool, DATABASE_URL } from "../db";
import { PgChangeStore } from "./ChangeStore";
import { CHECKPOINT_EVERY, loadWithReview } from "./history";
import { listMigrations, migrate } from "./migrate";

const root = createPool();
const dbUp = !process.env.SKIP_DB_TESTS && (await root.query("SELECT 1").then(() => true, () => false));
const made: Array<{ name: string; pool: Pool }> = [];
const fresh = async (): Promise<Pool> => {
  const name = `cw_${randomUUID().replaceAll("-", "")}`;
  await root.query(`CREATE DATABASE ${name}`);
  const url = new URL(DATABASE_URL);
  url.pathname = `/${name}`;
  const pool = new Pool({ connectionString: url.href });
  made.push({ name, pool });
  return pool;
};
afterEach(async () => {
  for (const { name, pool } of made.splice(0)) {
    await pool.end();
    await root.query(`DROP DATABASE ${name}`);
  }
});
afterAll(() => root.end());

describe.runIf(dbUp)("migrate", () => {
  it("sets up an empty database once, however many processes start together", async () => {
    const pool = await fresh();
    const all = (await listMigrations()).map((m) => m.file);
    const runs = await Promise.all([migrate(pool), migrate(pool), migrate(pool)]);
    expect(runs.flat()).toEqual(all);
    expect(await migrate(pool)).toEqual([]);
  });

  it("continues where Flyway stopped", async () => {
    const pool = await fresh();
    const [first, ...rest] = await listMigrations();
    await pool.query(await readFile(new URL(`../../sql/migrations/${first!.file}`, import.meta.url), "utf8"));
    await pool.query("CREATE TABLE flyway_schema_history (version text, success boolean)");
    await pool.query("INSERT INTO flyway_schema_history VALUES ('1', true), ('2', false)");
    expect(await migrate(pool)).toEqual(rest.map((m) => m.file));
  });

  describe("snapshots by a server of the version before, on the same database", () => {
    const text = (words: string): Document => ({
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      blocks: [{ kind: "paragraph", id: "p", revision: 0, runs: [{ text: words, style: {} }], style: {} }],
    }) as unknown as Document;
    const docId = randomUUID();
    /** Migrated to V11, with a document in it, and then to now. */
    const upgraded = async () => {
      const pool = await fresh();
      const before = (await listMigrations()).filter((m) => m.version < 12);
      for (const m of before) await pool.query(await readFile(new URL(`../../sql/migrations/${m.file}`, import.meta.url), "utf8"));
      await pool.query("CREATE TABLE flyway_schema_history (version text, success boolean)");
      await pool.query("INSERT INTO flyway_schema_history SELECT unnest($1::text[]), true", [before.map((m) => String(m.version))]);
      await pool.query("INSERT INTO documents (id) VALUES ($1)", [docId]);
      const store = new PgChangeStore(pool);
      const old = async (version: number, words: string): Promise<void> => {
        await pool.query("INSERT INTO snapshots (doc_id, version, doc) VALUES ($1, $2, $3) ON CONFLICT DO NOTHING", [docId, version, JSON.stringify(serializeDocument(text(words)).doc)]);
        await pool.query("INSERT INTO review_snapshots (doc_id, version, last_op, layer) VALUES ($1, $2, 0, $3) ON CONFLICT DO NOTHING", [docId, version, JSON.stringify(emptyReview(docId))]);
      };
      let n = 0;
      const change = (op: Op) => store.appendChange(docId, { id: `${n}`, docId, baseVersion: n++, siteId: "s", origin: "typing", ts: 1, ops: [op] });
      const type = (words: string) => change({ type: "insertText", at: { blockId: "p", offset: 0 }, text: words });
      const from = async () => [(await store.getSnapshot(docId))?.version, (await store.getReviewSnapshot(docId))?.version];
      return { pool, store, old, change, type, from };
    };

    it("counts those from before the upgrade, and not those from after it", async () => {
      const { pool, store, old, change, type, from } = await upgraded();
      await old(0, "");
      await type("a");
      await old(1, "a");
      await migrate(pool);
      expect(await from()).toEqual([1, 1]);
      await change({ type: "setWordGoal", words: 500 });
      await old(2, "a"); // knows nothing of goals
      expect(await from()).toEqual([1, 1]);
      const now = (await loadWithReview(store, docId))!;
      expect(now.doc.wordGoal).toBe(500);

      // Ours takes the place of theirs, and theirs not that of ours.
      await store.putSnapshot(docId, 2, serializeDocument(now.doc));
      await store.putReviewSnapshot(docId, { version: 2, lastOp: 0, layer: now.review });
      await old(2, "a");
      expect(await from()).toEqual([2, 2]);
      expect((await store.getSnapshot(docId))!.snapshot.doc).toMatchObject({ wordGoal: 500 });
    });

    it("starts a document they created from what they stored", async () => {
      const { pool, store, old, type, from } = await upgraded();
      await migrate(pool);
      await old(0, "b");
      await type("a");
      expect(await from()).toEqual([0, 0]);
      expect((await loadWithReview(store, docId))!.doc).toMatchObject({ blocks: [{ runs: [{ text: "ab" }] }] });
    });

    it("writes one of its own when they left a long stretch without", async () => {
      const { pool, store, old, type, from } = await upgraded();
      await migrate(pool);
      await old(0, "");
      for (let i = 0; i <= CHECKPOINT_EVERY; i++) await type("x");
      await old(CHECKPOINT_EVERY, "nothing");
      expect(await from()).toEqual([0, 0]);
      await loadWithReview(store, docId, 3);
      expect(await from()).toEqual([0, 0]);
      await loadWithReview(store, docId);
      expect(await from()).toEqual([CHECKPOINT_EVERY + 1, CHECKPOINT_EVERY + 1]);
    }, 30_000);
  });
});
