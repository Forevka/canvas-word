// What can never be stored is refused, and whatever may work later isn't.
import { randomBytes, randomUUID } from "node:crypto";
import type { AddressInfo } from "node:net";
import { serializeDocument, WS_MSG, type Change, type Document, type Op, type ReviewOpEnvelope } from "@cw/shared";
import { afterAll, afterEach, describe, expect, it } from "vitest";
import { WebSocket } from "ws";
import { createApp, type AppOptions } from "../app";
import type { Role } from "../auth/access";
import { createPool } from "../db";
import { PgChangeStore, type ChangeStore } from "./ChangeStore";
import { MemoryChangeStore } from "./memoryStore";
import { StoreFailures, withStored } from "./refused";

const pool = createPool();
const dbUp = !process.env.SKIP_DB_TESTS && (await pool.query("SELECT 1").then(() => true, () => false));
afterAll(() => pool.end());
const cleanUp: Array<() => unknown> = [];
afterEach(async () => {
  for (const c of cleanUp.splice(0).reverse()) await c();
});

const ann = { id: "ann", firstName: "Ann", lastName: "" };
const style = { fontFamily: "Arial", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const at = { blockId: "a", offset: 0 };
const newBlock = (): Op => ({ type: "insertBlock", index: 1, after: "a", before: null, block: { kind: "paragraph", id: randomUUID(), revision: 0, runs: [{ text: "new", style }], style: {} } }) as unknown as Op;
const type = (text: string): Op => ({ type: "insertText", at, text });
/** It says no place. */
const broken = { type: "insertText", text: "x" } as unknown as Op;

async function world(store: ChangeStore, opts: AppOptions = {}) {
  const reports: unknown[] = [];
  const { app } = await createApp(store, { authorize: null, onError: (e) => void reports.push(e), ...opts });
  const { docId } = await store.createDocument(serializeDocument({
    section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
    blocks: [{ kind: "paragraph", id: "a", revision: 0, runs: [{ text: "Hello", style }], style: {} }],
  } as unknown as Document));
  cleanUp.push(() => store.deleteDocument(docId), () => app.close());
  const change = (baseVersion: number, ops: Op[], over: object = {}): Change => ({ id: randomUUID(), docId, baseVersion, siteId: "s", origin: "typing", ts: 1, ops, ...over });
  const comment = (over: object = {}): ReviewOpEnvelope => ({ id: randomUUID(), dependsOnSeq: 0, op: { type: "addThread", t: { id: randomUUID(), status: "open", anchor: { start: at, end: { ...at, offset: 2 } }, comments: [{ id: randomUUID(), author: ann, body: [{ text: "why", style }], createdAt: 1 }] } }, ...over });
  const post = async (path: string, payload: object | string) => {
    const res = await app.inject({ method: "POST", url: `/docs/${docId}/${path}`, payload, headers: { "content-type": "application/json" } });
    return [res.statusCode, (res.json() as { error?: string }).error];
  };
  /** One message over a socket, and the answer about it. */
  const send = async (msg: { change: Change } | { review: ReviewOpEnvelope }): Promise<object> => {
    if (!app.server.listening) await app.listen({ port: 0, host: "127.0.0.1" });
    const ws = new WebSocket(`ws://127.0.0.1:${(app.server.address() as AddressInfo).port}/ws?doc=${docId}`);
    try {
      return await new Promise((done) => {
        ws.on("open", () => {
          ws.send(JSON.stringify({ type: WS_MSG.Hello, siteId: "s", token: "t" }));
          ws.send(JSON.stringify({ type: "change" in msg ? WS_MSG.Submit : WS_MSG.Review, ...msg }));
        });
        ws.on("message", (m) => {
          const got = JSON.parse(String(m)) as { type: string };
          if ([WS_MSG.Error, WS_MSG.Change, WS_MSG.ReviewAck].includes(got.type as never)) done(got);
        });
      });
    } finally {
      ws.terminate();
    }
  };
  return { docId, reports, change, comment, post, send };
}

const refused = [400, "it can't be stored"];

it.runIf(dbUp)("content that Postgres refuses is refused, with nothing of it stored", async () => {
  const store = new PgChangeStore(pool);
  const { docId, reports, change, comment, post, send } = await world(store);
  const edits = [
    change(0, [type("a")], { ts: "soon" }),
    change(0, [type("a")], { ts: 1e30 }),
    change(0, [type("a")], { origin: undefined }),
  ];
  for (const edit of edits) {
    expect((await post("changes", edit))[0]).toBe(400);
    expect(await send({ change: edit })).toEqual({ type: WS_MSG.Error, code: 400, message: refused[1], changeId: edit.id });
  }
  const remark = comment({ id: randomBytes(9000).toString("hex") }); // too long for the index
  expect(await post("review/ops", remark)).toEqual(refused);
  expect(await send({ review: remark })).toEqual({ type: WS_MSG.Error, code: 400, message: refused[1], reviewId: remark.id });
  expect(reports).toHaveLength(6); // over HTTP, the schema already refuses two of the edits
  expect([await store.getHead(docId), await store.getReviewOps(docId)]).toEqual([0, []]);
  expect(await post("changes", change(0, [type("fine")]))).toEqual([200, undefined]);
});

it.runIf(dbUp)("an edit with a picture that can't exist is stored all the same", async () => {
  const store = new PgChangeStore(pool);
  const { docId, change, post } = await world(store);
  const picture = (mediaId: string): Op => ({ type: "insertBlock", index: 0, block: { kind: "image", id: randomUUID(), revision: 0, src: "", mediaId, widthPx: 1, heightPx: 1, align: "left" } }) as Op;
  expect(await post("changes", change(0, [picture("a\0b")]))).toEqual([200, undefined]);
  expect(await post("changes", change(1, [picture(randomBytes(9000).toString("hex"))]))).toEqual([200, undefined]);
  expect(await store.getHead(docId)).toBe(2);
});

const kinds: Array<[string, boolean, () => ChangeStore]> = [
  ["MemoryChangeStore", true, () => new MemoryChangeStore()],
  ["PgChangeStore", dbUp, () => new PgChangeStore(pool)],
];
describe.each(kinds)("%s", (_name, enabled, make) => {
  it.runIf(enabled)("an edit or a comment that is malformed, or that our own code fails on, is refused", async () => {
    const store = make();
    const { docId, reports, change, comment, post, send } = await world(store);
    await post("changes", change(0, [type("one")]));
    expect(await post("changes", change(0, [type("two"), broken]))).toEqual([400, "malformed change"]);
    expect(await send({ change: change(0, [broken]) })).toMatchObject({ code: 400 });
    expect(await post("review/ops", { id: "r", dependsOnSeq: 0 })).toEqual([400, "malformed comment or suggestion"]);
    const deep = (what: object): string => JSON.stringify(what).replace('"deep"', "[".repeat(20_000) + "]".repeat(20_000));
    expect(await post("changes", deep(change(0, [{ ...type("x"), style: "deep" } as never])))).toEqual(refused);
    expect(await post("review/ops", deep(comment({ more: "deep" })))).toEqual(refused);
    expect(reports).toHaveLength(2);
    expect([await store.getHead(docId), await store.getReviewOps(docId)]).toEqual([1, []]);
  });

  it.runIf(enabled)("who sends something isn't to blame for what is stored", async () => {
    const store = make();
    const { docId, reports, change, comment, post, send } = await world(store);
    await store.appendChange(docId, change(0, [broken])); // nothing to move it past, so it went in
    const failed = [500, "internal error"];
    expect(await post("changes", change(0, [type("fine")]))).toEqual(failed);
    expect(await send({ change: change(0, [type("fine")]) })).toMatchObject({ code: 500, message: "internal error" });
    expect(await post("changes", change(0, [newBlock()]))).toEqual(failed);
    expect(await store.getHead(docId)).toBe(1);
    const getHead = store.getHead;
    store.getHead = () => Promise.resolve(500); // so old that a comment on version 0 is moved to now
    expect(await post("review/ops", comment())).toEqual(failed);
    expect(await post("review/ops", comment({ op: { type: "addThread", t: { id: "t", status: "open", comments: [] } } }))).toEqual(refused);
    store.getHead = getHead;
    expect(reports).toHaveLength(5);
    expect(await post("changes", change(1, [type("fine")]))).toEqual([200, undefined]);
  });

  it.runIf(enabled)("what was stored is confirmed when it comes again, whatever has changed", async () => {
    const store = make();
    let role: Role = "write";
    const { docId, change, comment, send } = await world(store, { authorize: () => ({ namespace: "default", role, docId: "*", user: ann }) });
    const [edit, remark] = [change(0, [type("a")]), comment()];
    expect(await send({ change: edit })).toMatchObject({ type: WS_MSG.Change, change: { id: edit.id, seq: 0 } });
    expect(await send({ review: remark })).toMatchObject({ type: WS_MSG.ReviewAck });
    role = "read";
    expect(await send({ change: edit })).toMatchObject({ type: WS_MSG.Change, change: { id: edit.id, seq: 0 } });
    expect(await send({ review: remark })).toEqual({ type: WS_MSG.ReviewAck, reviewId: remark.id });
    expect(await send({ change: change(1, [type("b")]) })).toMatchObject({ type: WS_MSG.Error, code: 403 });
    expect(await send({ review: comment() })).toMatchObject({ type: WS_MSG.Error, code: 403 });
    expect([await store.getHead(docId), (await store.getReviewOps(docId)).length]).toEqual([1, 1]);
  });

  it.runIf(enabled)("in the trash there is nothing to edit", async () => {
    const store = make();
    const { docId, change, comment, post } = await world(store);
    await store.setTrashed(docId, true);
    expect((await post("changes", change(0, [type("a")])))[0]).toBe(404);
    expect((await post("review/ops", comment()))[0]).toBe(404);
  });
});

it("a document that can't be read, or too little memory, is not the edit's fault", async () => {
  const store = new MemoryChangeStore();
  const { change, comment, post } = await world(store, { authorize: () => ({ namespace: "default", role: "write", docId: "*", user: ann, history: false }) });
  const snapshot = store.getSnapshot;
  store.getSnapshot = () => Promise.resolve({ version: 0, snapshot: { version: 1, doc: null } } as never);
  expect((await post("changes", change(0, [{ type: "setField", id: "f" } as unknown as Op])))[0]).toBe(500);
  store.getSnapshot = snapshot;
  // Something malformed in it is in nobody's way: people see it put right.
  store.getSnapshot = () => Promise.resolve({ version: 0, snapshot: { version: 1, doc: { section: {}, blocks: [null] } } } as never);
  expect((await post("changes", change(0, [type("a")])))[0]).toBe(200);
  expect((await post("changes", change(0, [newBlock()])))[0]).toBe(200);
  store.getSnapshot = snapshot;
  // One comment that can't be read is left out, for everybody. This is a log that can't be.
  store.getReviewOps = () => Promise.resolve([null as never]);
  expect((await post("review/ops", comment({ op: { type: "addComment", threadId: "t", c: { id: "c", author: ann, body: [], createdAt: 1 } } })))[0]).toBe(500);
  const fails = (): never => { throw new TypeError("no"); };
  expect(() => withStored(fails)).toThrow(expect.objectContaining({ statusCode: 500 }));
  expect(() => withStored(fails, () => "fine")).toThrow(expect.objectContaining({ statusCode: 500 }));
  expect(() => withStored(fails, fails)).toThrow(expect.objectContaining({ statusCode: 400 }));
  const failures = new StoreFailures();
  for (const m of ["Array buffer allocation failed", "Invalid string length"]) expect(failures.refusal(new RangeError(m))).toBeNull();
  expect(failures.refusal(new RangeError("Maximum call stack size exceeded"))).toMatchObject({ statusCode: 400 });
});

it("a store that fails is not the edit's fault", async () => {
  const store = new MemoryChangeStore();
  const { reports, change, comment, post, send } = await world(store);
  const pg = (code: string) => Object.assign(new Error("no"), { code });
  // Read-only, disk full, too many connections, out of time, restarting, away, deadlock, lock, two at once.
  const errors = [...["25006", "53100", "53300", "57014", "57P01", "08006", "40P01", "55P03", "23505"].map(pg), pg("ECONNREFUSED"), new TypeError("fetch failed")];
  for (const e of errors) {
    store.appendChange = () => Promise.reject(e);
    store.appendReviewOp = () => Promise.reject(e);
    expect(await post("changes", change(0, [type("a")])), String((e as { code?: string }).code)).toEqual([500, "internal error"]);
    expect((await post("review/ops", comment()))[0]).toBe(500);
  }
  expect(await send({ change: change(0, [type("a")]) })).toMatchObject({ code: 500, message: "internal error" });
  expect(reports).toHaveLength(2 * errors.length + 1);
  store.appendChange = () => Promise.reject(pg("54000"));
  expect(await post("changes", change(0, [type("a")]))).toEqual(refused);
  // Whether it is stored can't be found out, so it is no refusal yet.
  store.getChanges = () => Promise.reject(pg("08006"));
  expect((await post("changes", change(0, [type("a")])))[0]).toBe(500);
});
