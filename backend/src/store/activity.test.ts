// The pages of the history, the same from both stores. The part with Postgres runs if there is one.
import { randomUUID } from "node:crypto";
import type { AddressInfo } from "node:net";
import { amountsOf, sittingsOf, serializeDocument, type Change, type Document, type Op, type ReviewOpEnvelope, type Sitting } from "@cw/shared";
import { afterAll, describe, expect, it } from "vitest";
import { createApp } from "../app";
import { createPool } from "../db";
import { READ_MOST, readSittings, type SittingsPage } from "./activity";
import { PgChangeStore, type ActivityEntry, type ChangeStore } from "./ChangeStore";
import { MemoryChangeStore } from "./memoryStore";

const pool = createPool();
const dbUp = !process.env.SKIP_DB_TESTS && (await pool.query("SELECT 1").then(() => true, () => false));
const made: string[] = [];
const closing: (() => Promise<void>)[] = [];
afterAll(async () => {
  for (const close of closing) await close();
  if (dbUp) await pool.query("DELETE FROM documents WHERE id = ANY($1)", [made]);
  await pool.end();
});

const style = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const p = (id: string, text: string) => ({ kind: "paragraph" as const, id, revision: 0, runs: [{ text, style }], style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } });
const document = { section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks: [p("p1", "Hello")] } as unknown as Document;
const at = { blockId: "p1", offset: 0 };
const NOON = Date.UTC(2026, 11, 22, 12);
const MIN = 60_000;
const NAMES: Record<string, string> = { ada: "Ada", bob: "Bob" };

describe.each<[string, boolean, () => ChangeStore]>([
  ["memory", true, () => new MemoryChangeStore()],
  ["Postgres", dbUp, () => new PgChangeStore(pool)],
])("the history from %s", (name, up, make) => {
  const it_ = it.runIf(up);
  const setup = async () => {
    const store = make();
    const { docId } = await store.createDocument(serializeDocument(document), { createdBy: "ada" });
    made.push(docId);
    for (const [id, firstName] of Object.entries(NAMES)) await store.upsertUser({ id, firstName, lastName: "" });
    let version = 0;
    const edit = async (userId: string | undefined, minute: number, ...ops: unknown[]): Promise<number> => {
      const change: Change = { id: randomUUID(), docId, baseVersion: version, siteId: "s", ...(userId ? { userId } : {}), origin: "command", ts: NOON + minute * MIN, ops: (ops.length > 0 ? ops : [{ type: "insertText", at, text: "word " }]) as Op[] };
      await store.appendChange(docId, change);
      return version++;
    };
    /** Straight into the log, for a long one. */
    const many = async (n: number, of: (i: number) => { userId: string; ts: number }): Promise<void> => {
      if (name === "memory") {
        for (let i = 0; i < n; i++) await store.appendChange(docId, { id: randomUUID(), docId, baseVersion: version + i, siteId: "s", origin: "command", ops: [{ type: "insertText", at, text: "word " }], ...of(i) });
      } else {
        const rows = Array.from({ length: n }, (_, i) => of(i));
        await pool.query(
          `INSERT INTO changes (doc_id, seq, change_id, base_version, site_id, user_id, origin, ts, ops)
           SELECT $1, $2 + n - 1, gen_random_uuid(), $2 + n - 1, 's', u, 'command', t, '[{"type":"insertText","at":{"blockId":"p1","offset":0},"text":"word "}]'
             FROM unnest($3::text[], $4::bigint[]) WITH ORDINALITY AS r(u, t, n)`,
          [docId, version, rows.map((r) => r.userId), rows.map((r) => r.ts)],
        );
        await pool.query("UPDATE documents SET head_version = $2 WHERE id = $1", [docId, version + n]);
      }
      version += n;
    };
    const page = async (limit: number, before?: number): Promise<SittingsPage> => (await readSittings(store, docId, limit, before))!;
    const listen = async (): Promise<(path: string, body?: unknown) => Promise<Response>> => {
      const { app } = await createApp(store);
      await app.listen({ port: 0, host: "127.0.0.1" });
      closing.push(() => app.close());
      const url = `http://127.0.0.1:${(app.server.address() as AddressInfo).port}/docs/${docId}`;
      return (path, body) => fetch(url + path, body === undefined ? {} : { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify(body) });
    };
    return { store, docId, edit, many, page, listen };
  };

  it_("says who did how much from when to when", async () => {
    const { edit, page } = await setup();
    await edit("ada", 0);
    await edit("ada", 3, { type: "deleteRange", blockId: "p1", start: 0, end: 4 });
    await edit("bob", 60);
    await edit("ada", 61);
    await edit("bob", 62, { type: "insertText", at, text: "h\u{1f600}", suggestion: "s" });
    const { sittings, next, createdBy, creatorFirstName, now } = await page(9);
    expect({ next, createdBy, creatorFirstName }).toEqual({ next: null, createdBy: "ada", creatorFirstName: "Ada" });
    expect(Math.abs(now - Date.now())).toBeLessThan(10_000);
    const person = (id: string) => ({ userId: id, firstName: NAMES[id], lastName: "" });
    expect(sittings).toEqual([
      { from: 2, to: 4, start: NOON + 60 * MIN, end: NOON + 62 * MIN, edits: 3, people: [person("bob"), person("ada")], written: 12, suggested: 2, deleted: 0 },
      { from: 0, to: 1, start: NOON, end: NOON + 3 * MIN, edits: 2, people: [person("ada")], written: 5, suggested: 0, deleted: 4 },
    ]);
    expect(await page(1)).toMatchObject({ sittings: [{ from: 2 }], next: 2 });
    expect(await page(1, 2)).toMatchObject({ sittings: [{ from: 0, to: 1 }], next: null });
    expect(await page(9, 0)).toMatchObject({ sittings: [], next: null });
  });

  it_("counts what each kind of edit says, and nothing else", async () => {
    const { store, docId, edit } = await setup();
    const cell = (id: string, text: string) => ({ id, blocks: [p(`${id}p`, text)] });
    const table = { kind: "table", id: "t", revision: 0, colFractions: [0.5, 0.5], widthMode: "auto", rows: [{ cells: [cell("c1", "ab"), cell("c2", "c")] }] };
    const edits: unknown[][] = [
      [{ type: "insertText", at, text: "h\u{1f600}y" }],
      [{ type: "insertRuns", at, runs: [{ text: "ab", style }, { text: "c", style }], suggestion: "s" }, { type: "insertText", at, text: "d" }],
      [{ type: "insertBlock", index: 1, block: p("p2", "four") }],
      [{ type: "insertBlock", index: 1, block: table }],
      [{ type: "insertTableRow", tableId: "t", rowIndex: 1, row: { cells: [cell("c3", "ab"), cell("c4", "")] } }],
      [{ type: "deleteRange", blockId: "p1", start: 1, end: 3 }],
      [{ type: "deleteRange", blockId: "p1", start: 0, end: 1 }, { type: "removeBlock", blockId: "p2" }],
      [{ type: "removeTableRow", tableId: "t", rowIndex: 1 }],
      [{ type: "setRuns", blockId: "p1", runs: [{ text: "x", style }] }],
      [{ type: "insertBlock", index: 1, block: p("p3", "abc"), moved: false }], // as other programs may say it
      [{ type: "removeBlock", blockId: "p3", moved: false }],
      [{ type: "insertBlock", index: 1, block: p("p1", "abc"), moved: true }],
      [{ type: "removeBlock", blockId: "p1", moved: true }],
    ];
    for (const ops of edits) await edit("ada", 0, ...ops);
    const { entries } = (await store.getActivity(docId, { limit: 100 }))!;
    const log = await store.getChanges(docId, 0);
    expect(entries.map((e) => e.amounts).reverse()).toEqual(log.map((c) => amountsOf(c.ops)));
    expect(entries.map((e) => e.amounts?.written).reverse()).toEqual([3, 4, 4, 3, 2, 0, 0, 0, 0, 3, 0, 0, 0]);
    expect(entries.map((e) => e.amounts?.deleted).reverse()).toEqual([0, 0, 0, 0, 0, 2, null, null, 0, 0, null, 0, 0]);
  });

  it_("answers with all of the single edits as before, or with a page of them", async () => {
    const { store, docId, edit, listen } = await setup();
    for (let i = 0; i < 5; i++) await edit(i % 2 ? undefined : "ada", i);
    const get = await listen();
    const all = (await (await get("/activity")).json()) as { entries: ActivityEntry[] };
    expect(all).toEqual(JSON.parse(JSON.stringify(await store.getActivity(docId))));
    expect(Object.keys(all).sort()).toEqual(["createdAt", "createdBy", "creatorFirstName", "creatorLastName", "docId", "entries"]);
    expect(all.entries[0]).toEqual({ seq: 4, userId: "ada", firstName: "Ada", lastName: "", ts: NOON + 4 * MIN, origin: "command", opCount: 1 });
    const seqs = async (query: string): Promise<unknown> => {
      const { entries, next } = (await (await get(`/activity?${query}`)).json()) as { entries: ActivityEntry[]; next: number | null };
      return [entries.map((e) => e.seq), next];
    };
    expect(await seqs("entries=2")).toEqual([[4, 3], 3]);
    expect(await seqs("entries=2&from=1&before=4")).toEqual([[3, 2], 2]);
    expect(await seqs("entries=2&from=1&before=2")).toEqual([[1], null]);
    expect((await get("/activity?sittings=0")).status).toBe(400);
    expect((await get("/activity?sittings=101")).status).toBe(400);
    expect(await (await get("/activity?sittings=1")).json()).toMatchObject({ sittings: [{ from: 0, to: 4 }], next: null });
  });

  it_("says which version was restored, and what was a file", async () => {
    const { store, docId, edit, page, listen } = await setup();
    await edit("ada", 0);
    const get = await listen();
    const named = (await (await get("/versions", { name: "Sent to the client" })).json()) as { id: string };
    await edit("ada", 60);
    await get(`/versions/1/restore?named=${named.id}`, {});
    await get("/versions/0/restore", {});
    const replace = async (name: string): Promise<void> => {
      const head = (await store.getHead(docId))!;
      const seen = (await store.getReviewOps(docId)).at(-1)?.serial ?? 0;
      await store.appendWithReview(docId, { id: randomUUID(), docId, baseVersion: head, siteId: "server", origin: "command", ts: NOON, ops: [{ type: "setDocument", doc: document }] }, [], seen, { name });
    };
    await replace("Before replacing it with a Word file");
    await get("/versions", { name: "Mine" });
    await replace("not kept: there is a version of that text already");
    const { sittings } = await page(9);
    expect(sittings.map((s) => [s.from, s.whole, s.name])).toEqual([
      [5, "unknown", undefined], [4, "file", undefined], [3, "restored", undefined], [2, "restored", "Sent to the client"], [1, undefined, undefined], [0, undefined, undefined],
    ]);
  });

  it_("names an older version as it was then, with its suggestions", async () => {
    const { store, docId, edit, listen } = await setup();
    const get = await listen();
    const suggest = (id: string, dependsOnSeq: number): ReviewOpEnvelope => ({
      id: randomUUID(), dependsOnSeq, author: { id: "bob", firstName: "Bob", lastName: "" },
      op: { type: "addSuggestion", s: { id, kind: "delete", anchor: { start: at, end: { blockId: "p1", offset: 2 } }, author: { id: "bob", firstName: "Bob", lastName: "" }, createdAt: NOON } },
    });
    await edit("ada", 0);
    await store.appendReviewOp(docId, suggest("early", 1));
    await edit("ada", 1);
    await store.appendReviewOp(docId, suggest("late", 2));
    const res = await get("/versions", { name: "The first", version: 1 });
    expect(res.status).toBe(201);
    const { id, version } = (await res.json()) as { id: string; version: number };
    expect(version).toBe(1);
    const then = (await (await get(`/versions/1/document?named=${id}`)).json()) as { suggestions: { id: string }[] };
    expect(then.suggestions.map((s) => s.id)).toEqual(["early"]);
    expect(((await (await get("/versions", { name: "Now" })).json()) as { version: number }).version).toBe(2);
    expect(((await (await get("/versions", { name: "Now too", version: null })).json()) as { version: number }).version).toBe(2);
    expect((await get("/versions", { name: "Not yet", version: 3 })).status).toBe(404);
  });

  it_("reads no more than it needs, and a page is as if there were none", async () => {
    const { store, docId, many, page } = await setup();
    let t = NOON;
    await many(4_000, (i) => ({ userId: i % 7 ? "ada" : "bob", ts: (t += i % 40 ? 1_000 : 11 * MIN) }));
    let read = 0;
    const counting = new Proxy(store, { get: (s, k) => (k === "getActivity" ? async (id: string, q: { limit: number }) => ((read += q.limit), store.getActivity(id, q)) : Reflect.get(s, k, s)) });
    await readSittings(counting, docId, 10);
    expect(read).toBe(1_000);
    const got: Sitting[] = [];
    for (let before: number | null | undefined; before !== null; ) {
      const { sittings, next }: SittingsPage = await page(30, before);
      got.push(...sittings);
      before = next;
    }
    expect(got).toEqual(sittingsOf((await store.getActivity(docId, { limit: 10_000 }))!.entries, Infinity, true).sittings);
    expect(got).toHaveLength(100);
  }, 60_000);

  it_("gives fewer rows than asked for when people take turns all day, but whole ones, and reads on from there", async () => {
    const { many, page } = await setup();
    await many(23_000, (i) => ({ userId: i % 2 ? "ada" : "bob", ts: NOON + i * 3_000 }));
    // Nineteen hours without a pause: cut at every 5,000th edit, so the rows are the same whoever asks.
    const rows = async (before?: number): Promise<unknown> => {
      const { sittings, next } = await page(30, before);
      return [sittings.map((s) => [s.from, s.to]), next];
    };
    expect(READ_MOST).toBeLessThan(23_000);
    expect(await rows()).toEqual([[[15_000, 22_999], [10_000, 14_999]], 10_000]);
    expect(await rows(10_000)).toEqual([[[5_000, 9_999], [0, 4_999]], null]);
  }, 60_000);
});

it("has nothing to say about a document that isn't there", async () => {
  expect(await readSittings(new MemoryChangeStore(), randomUUID(), 5)).toBeNull();
});
