// What webhooks hear about comments and suggestions, over HTTP and sockets, with both
// stores. With Postgres, two servers share the database.
import { randomUUID } from "node:crypto";
import type { AddressInfo } from "node:net";
import { serializeDocument, WS_MSG, type Comment, type Document, type Paragraph, type ReviewLayer, type ReviewOp, type Suggestion, type UserInfo } from "@cw/shared";
import { afterAll, afterEach, describe, expect, it, vi } from "vitest";
import { WebSocket } from "ws";
import { createApp, type CreatedApp } from "../app";
import { signDocToken, tokenAuthorizer } from "../auth/docToken";
import { createPool } from "../db";
import { PgChangeStore, type ChangeStore, type ReviewBatch } from "../store/ChangeStore";
import { MemoryChangeStore } from "../store/memoryStore";
import { suggestionEvents } from "./reviewEvents";

const pool = createPool();
const dbUp = !process.env.SKIP_DB_TESTS && (await pool.query("SELECT 1").then(() => true, () => false));
const servers: CreatedApp[] = [];
afterEach(async () => void (await Promise.all(servers.splice(0).map((s) => s.app.close()))));
afterAll(() => pool.end());

const KEY = { kid: "k", secret: "s".repeat(32) };
const QUIET = 150;
const style = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const para = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style }], style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } });
const doc = (): Document => ({ section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 0, right: 0, bottom: 0, left: 0 } }, blocks: [para("p1", "The fee is due in May."), para("p2", "Late payment costs extra.")] });
const at = (blockId: string, start: number, end: number) => ({ start: { blockId, offset: start }, end: { blockId, offset: end } });
const NAMES: Record<string, string> = { ada: "Ada", bob: "Bob", eve: "Eve" };
const person = (id: string): UserInfo => ({ id, firstName: NAMES[id]!, lastName: "" });

const comment = (id: string, text: string, mentions?: UserInfo[]): Comment => ({ id, author: person("eve"), body: [{ text, style }], createdAt: 1, ...(mentions ? { mentions } : {}) });
const thread = (id: string, text: string, mentions?: UserInfo[]): ReviewOp => ({ type: "addThread", t: { id, status: "open", anchor: at("p1", 4, 7), comments: [comment(`${id}-1`, text, mentions)] } });
const suggestion = (id: string, by = "ada", anchor = at("p1", 0, 3)): Suggestion => ({ id, kind: "delete", anchor, author: person(by), createdAt: 1 });
const suggest = (id: string): ReviewOp => ({ type: "addSuggestion", s: suggestion(id) });

/** How events name them. */
const by = (id: string) => ({ id, name: NAMES[id]! });

interface Sent { id: string; event: string; by: { id: string; name: string }; [key: string]: unknown }

const kinds: Array<[string, boolean, () => ChangeStore, number]> = [
  ["MemoryChangeStore", true, () => new MemoryChangeStore(), 1],
  ["PgChangeStore", dbUp, () => new PgChangeStore(pool), 2],
];
describe.each(kinds)("review events with %s", (_name, enabled, make, instances) => {
  const setup = async (opts: { events?: string[]; review?: Omit<ReviewLayer, "docId">; quiet?: number } = {}) => {
    const root = make();
    const ns = `ns-${randomUUID()}`;
    const store = root.scoped(ns);
    const { docId } = await store.createDocument(serializeDocument(doc()), { title: "Contract", createdBy: "ada", ...(opts.review ? { review: { ...opts.review, docId: "" } } : {}) });
    await store.createWebhook({ url: "http://hook.test/", secret: "s", events: opts.events ?? ["*"] });
    const sent: Sent[] = [];
    const fetch = (async (_url: string, init: RequestInit) => {
      const body = JSON.parse(String(init.body)) as Sent;
      expect((init.headers as Record<string, string>)["x-cw-event"]).toBe(body.event);
      sent.push(body);
      return new Response(null, { status: 204 });
    }) as unknown as typeof globalThis.fetch;
    const apps: CreatedApp[] = [];
    for (let i = 0; i < instances; i++) {
      apps.push(await createApp(root, { authorize: tokenAuthorizer([KEY]), fetch, sessionEndMs: 30, suggestionQuietMs: opts.quiet ?? QUIET }));
    }
    servers.push(...apps);
    const token = (sub: string, role = "write"): string =>
      signDocToken(KEY, { sub, name: NAMES[sub], ns, doc: docId, role, exp: Math.floor(Date.now() / 1000) + 300 });
    const post = async (sub: string, op: ReviewOp, id: string = randomUUID(), server = 0): Promise<string> => {
      const res = await apps[server % instances]!.app.inject({
        method: "POST", url: `/docs/${docId}/review/ops`, headers: { authorization: `Bearer ${token(sub)}` }, payload: { id, op, dependsOnSeq: 0 },
      });
      expect(res.statusCode).toBe(200);
      return id;
    };
    /** The events so far, once at least `n` have come and no more follow. */
    const events = async (n: number, wait = 80): Promise<Sent[]> => {
      await expect.poll(() => sent.length, { timeout: 5000 }).toBeGreaterThanOrEqual(n);
      await new Promise((r) => setTimeout(r, wait));
      return sent.splice(0);
    };
    return { store, docId, sent, apps, token, post, events };
  };

  it.runIf(enabled)("tells of a thread, replies, and its end, with whom that concerns", async () => {
    const { docId, post, events } = await setup();
    await post("ada", thread("t", "Is this right? @Bob", [person("bob")]));
    const [created, mention] = (await events(2)).sort((a, b) => a.event.localeCompare(b.event));
    expect(created).toEqual({
      id: expect.stringMatching(/^[0-9a-f]{32}$/), event: "comment.created", docId, title: "Contract", createdBy: "ada", threadId: "t", commentId: "t-1",
      by: by("ada"), text: "Is this right? @Bob", quote: "fee", participants: [], mentions: ["bob"], ts: expect.any(Number),
    });
    expect(mention).toMatchObject({ event: "comment.mention", author: person("ada"), body: "Is this right? @Bob", mentions: [person("bob")], commentId: "t-1" });
    expect(mention!.id).not.toBe(created!.id);

    await post("bob", { type: "addComment", threadId: "t", c: comment("c2", "It is.") });
    await post("eve", { type: "addComment", threadId: "t", c: comment("c3", "x".repeat(3000)) });
    await post("ada", { type: "addComment", threadId: "t", c: comment("c4", "Thanks") });
    const replies = await events(3);
    expect(replies.map((e) => [e.event, e.by.id]).sort()).toEqual([["comment.replied", "ada"], ["comment.replied", "bob"], ["comment.replied", "eve"]]);
    const from = (id: string): Sent => replies.find((e) => e.by.id === id)!;
    expect(from("bob").participants).toEqual(["ada"]);
    expect(from("ada").participants).toEqual(["ada", "bob", "eve"]);
    expect(from("eve").text).toBe(`${"x".repeat(2000)}…`);

    await post("bob", { type: "setThreadStatus", threadId: "t", status: "resolved" });
    await post("eve", { type: "setThreadStatus", threadId: "t", status: "resolved" }); // it is already
    await post("ada", { type: "setThreadStatus", threadId: "t", status: "open" });
    const ends = (await events(2)).sort((a, b) => a.event.localeCompare(b.event));
    expect(ends.map((e) => [e.event, e.by.id, e.commentId, (e.participants as string[]).length])).toEqual([
      ["comment.reopened", "ada", "t-1", 3], ["comment.resolved", "bob", "t-1", 3],
    ]);
  });

  it.runIf(enabled)("tells of each only once, whatever arrives again and wherever", async () => {
    const { docId, apps, token, post, events } = await setup();
    const op = thread("t", "Hello");
    const id = randomUUID();
    await Promise.all([0, 1, 0, 1].map((server) => post("ada", op, id, server)));
    expect(await events(1)).toHaveLength(1);

    // The same by socket, and a new one.
    await apps[0]!.app.listen({ port: 0, host: "127.0.0.1" });
    const ws = new WebSocket(`ws://127.0.0.1:${(apps[0]!.server.address() as AddressInfo).port}/ws?doc=${docId}`);
    const acks: string[] = [];
    ws.on("message", (d) => {
      const m = JSON.parse(String(d)) as { type: string; reviewId: string };
      if (m.type === WS_MSG.ReviewAck) acks.push(m.reviewId);
    });
    await new Promise((r) => ws.once("open", r));
    ws.send(JSON.stringify({ type: WS_MSG.Hello, siteId: "s", token: token("ada", "comment") }));
    ws.send(JSON.stringify({ type: WS_MSG.Review, review: { id, op, dependsOnSeq: 0 } }));
    ws.send(JSON.stringify({ type: WS_MSG.Review, review: { id: "second", op: { type: "addComment", threadId: "t", c: comment("c2", "By socket") }, dependsOnSeq: 0 } }));
    expect(await events(1)).toMatchObject([{ event: "comment.replied", text: "By socket", by: by("ada") }]);
    expect(acks).toEqual([id, "second"]);
    ws.close();

    // Deleting and undoing that brings back what everybody knows.
    await post("ada", { type: "removeComment", threadId: "t", commentId: "c2" });
    await post("ada", { type: "addComment", threadId: "t", c: comment("c2", "By socket") });
    await post("ada", { type: "removeThread", id: "t" });
    await post("ada", op);
    await post("ada", thread("t2", "New"));
    expect((await events(1)).map((e) => e.threadId)).toEqual(["t2"]);

    // Nor is anybody told of a copy, pasted with its text, or mentioned again.
    await post("ada", thread("m", "@Bob", [person("bob")]));
    expect((await events(2)).map((e) => e.event).sort()).toEqual(["comment.created", "comment.mention"]);
    const { t } = thread("m2", "@Bob", [person("bob")]) as Extract<ReviewOp, { type: "addThread" }>;
    for (const who of ["ada", "eve"]) await post(who, { type: "addThread", t: { ...t, id: `m-${who}`, comments: [{ ...t.comments[0]!, id: `m-${who}-1`, copyOf: "m-1" }] } });
    await post("ada", thread("t3", "New"));
    expect((await events(1)).map((e) => e.threadId)).toEqual(["t3"]);
  });

  it.runIf(enabled)("sends nobody what they didn't ask for", async () => {
    const { post, events, sent } = await setup({ events: ["comment.mention", "document.session_ended"] });
    await post("ada", thread("t", "Hello"));
    await post("ada", suggest("s"));
    await post("ada", { type: "addComment", threadId: "t", c: comment("c2", "@Bob", [person("bob")]) });
    expect((await events(1, QUIET + 100)).map((e) => e.event)).toEqual(["comment.mention"]);
    expect(sent).toEqual([]);
  });

  it.runIf(enabled)("counts a person's suggestions when they have stopped", async () => {
    const { store, docId, apps, token, post, events, sent } = await setup({ quiet: 1200 });
    const grow = (id: string, offset: number): ReviewOp => ({ type: "growSuggestion", id, end: { blockId: "p1", offset } });
    await post("ada", suggest("s1"), undefined, 0);
    await post("ada", grow("s1", 5), undefined, 1);
    await post("ada", suggest("s2"), undefined, 1);
    await post("ada", suggest("oops"), undefined, 1);
    await post("ada", { type: "removeSuggestion", id: "oops" }, undefined, 0);
    // Still typing, for longer than that. On a busy machine a pause can take a lot more than it should.
    for (let i = 0; i < 4; i++) {
      await new Promise((r) => setTimeout(r, 350));
      for (const { app } of apps) {
        await app.inject({
          method: "POST", url: `/docs/${docId}/changes`, headers: { authorization: `Bearer ${token("ada")}` },
          payload: { id: randomUUID(), docId, baseVersion: (await store.getHead(docId))!, siteId: "s", origin: "typing", ts: 1, ops: [{ type: "insertText", at: { blockId: "p2", offset: 0 }, text: "x" }] },
        });
      }
    }
    expect(sent).toEqual([]);
    expect(await events(1, 500)).toEqual([
      { id: expect.any(String), event: "suggestion.created", docId, title: "Contract", createdBy: "ada", by: by("ada"), count: 2, authors: ["ada"], ts: expect.any(Number) },
    ]);

    await post("bob", { type: "removeSuggestion", id: "s1" });
    await post("bob", { type: "removeSuggestion", id: "s2" });
    await post("bob", { type: "addSuggestion", s: suggestion("s2") }); // undone
    await post("eve", suggest("s3"));
    const both = (await events(2, 500)).sort((a, b) => a.event.localeCompare(b.event));
    expect(both).toMatchObject([
      { event: "suggestion.created", by: by("eve"), count: 1, authors: ["eve"] },
      { event: "suggestion.resolved", by: by("bob"), count: 1, authors: ["ada"] },
    ]);
  }, 20_000);

  it.runIf(enabled)("counts them when the session ends, if that comes first", async () => {
    const { store, docId, apps, token, events } = await setup({ quiet: 60_000, review: { baseVersion: 0, threads: [], suggestions: [suggestion("old", "word:Zoe")] } });
    await apps[0]!.app.listen({ port: 0, host: "127.0.0.1" });
    const work = async (sub: string, ops: ReviewOp[]): Promise<void> => {
      const ws = new WebSocket(`ws://127.0.0.1:${(apps[0]!.server.address() as AddressInfo).port}/ws?doc=${docId}`);
      await new Promise((r) => ws.once("open", r));
      ws.send(JSON.stringify({ type: WS_MSG.Hello, siteId: sub, token: token(sub) }));
      for (const op of ops) ws.send(JSON.stringify({ type: WS_MSG.Review, review: { id: `${sub}-${JSON.stringify(op)}`, op, dependsOnSeq: 0 } }));
      const count = (await store.getReviewOps(docId)).length + ops.length;
      await expect.poll(async () => (await store.getReviewOps(docId)).length).toBe(count);
      ws.close();
    };
    await work("ada", [suggest("s1"), suggest("s2")]);
    expect(await events(1)).toMatchObject([{ event: "suggestion.created", by: by("ada"), count: 2 }]);
    await work("bob", [{ type: "removeSuggestion", id: "old" }, { type: "removeSuggestion", id: "s1" }]);
    expect(await events(1)).toMatchObject([
      { event: "suggestion.resolved", by: by("bob"), count: 2, authors: ["word:Zoe", "ada"] },
    ]);
    await work("eve", []);
    expect(await events(0, 200)).toEqual([]);
  });

  it.runIf(enabled)("gives each op out once, and starts from now", async () => {
    const { store, docId } = await setup();
    await store.appendReviewOp(docId, { id: "before", op: suggest("s0"), dependsOnSeq: 0 });
    await store.openReviewBatch(docId, "ada");
    expect(await store.claimReviewBatches(docId)).toEqual([]);
    await store.appendReviewOp(docId, { id: "after", op: suggest("s1"), dependsOnSeq: 0 });
    await store.openReviewBatch(docId, "ada");
    await store.openReviewBatch(docId, "bob");
    const claims = (await Promise.all([1, 2, 3, 4].map(() => store.claimReviewBatches(docId)))).flat();
    expect(claims.map((b) => b.user.id)).toEqual(["ada"]);
    expect((await store.getReviewOps(docId, claims[0]!.after)).map((o) => o.id)).toEqual(["after"]);
    expect(await store.scoped("elsewhere").claimReviewBatches(docId)).toEqual([]);
  });
});

describe("many comments at once", () => {
  it("need one look at the document for the first, and one for all that came meanwhile", async () => {
    const store = new MemoryChangeStore();
    const { docId } = await store.createDocument(serializeDocument(doc()), { title: "Contract" });
    await store.createWebhook({ url: "http://hook.test/", secret: "s", events: ["*"] });
    const sent: Sent[] = [];
    let [answer, read] = [(): void => undefined, (): void => undefined];
    const answered = new Promise<void>((r) => (answer = r)); // an endpoint that takes its time holds up nobody
    const fetch = (async (_url: string, init: RequestInit) => {
      sent.push(JSON.parse(String(init.body)) as Sent);
      await answered;
      return new Response(null, { status: 204 });
    }) as unknown as typeof globalThis.fetch;
    const created = await createApp(store, { fetch });
    servers.push(created);
    const looks = vi.spyOn(MemoryChangeStore.prototype, "getSnapshot").mockImplementationOnce(async () => {
      await new Promise<void>((r) => (read = r));
      return store.getSnapshot(docId);
    });
    const told: Promise<void>[] = [];
    const say = async (op: ReviewOp, id: string): Promise<void> => {
      const env = { id, op, dependsOnSeq: 0, author: person("ada") };
      await store.appendReviewOp(docId, env);
      told.push(created.dispatcher.onReviewOp(docId, "default", env));
    };
    await say(thread("t", "First"), "0");
    await expect.poll(() => looks.mock.calls.length).toBe(1);
    for (let i = 1; i < 20; i++) await say({ type: "addComment", threadId: "t", c: comment(`c${i}`, `Reply ${i}`) }, String(i));
    read();
    await expect.poll(() => sent.length).toBe(20);
    expect(looks).toHaveBeenCalledTimes(3); // twice for the first look, which was held up, and once for the second
    looks.mockRestore();
    answer();
    await Promise.all(told);
    expect(sent.map((e) => e.text).sort()).toEqual(["First", ...Array.from({ length: 19 }, (_, i) => `Reply ${i + 1}`)].sort());
    expect(new Set(sent.map((e) => e.id)).size).toBe(20);
    expect(sent.find((e) => e.text === "Reply 7")).toMatchObject({ event: "comment.replied", quote: "fee", participants: ["eve"] });
  });
});

describe("choosing events", () => {
  it("is possible later, and only from those there are", async () => {
    const store = new MemoryChangeStore();
    const created = await createApp(store);
    servers.push(created);
    const login = await created.app.inject({ method: "POST", url: "/admin/login", payload: { username: "admin", password: "admin" } });
    const headers = { authorization: `Bearer ${(login.json() as { token: string }).token}` };
    const make = (events?: string[]) => created.app.inject({ method: "POST", url: "/admin/webhooks", headers, payload: { url: "http://hook.test/", ...(events ? { events } : {}) } });
    expect((await make(["comment.craeted"])).statusCode).toBe(400);
    expect((await make(["*"])).statusCode).toBe(201);
    const hook = (await make()).json() as { id: string; events: string[] };
    expect(hook.events).toEqual(["document.session_ended"]);
    const patch = (payload: object) => created.app.inject({ method: "PATCH", url: `/admin/webhooks/${hook.id}`, headers, payload });
    expect((await patch({ events: [] })).statusCode).toBe(400);
    expect((await patch({ events: ["comment.created", "comment.replied"] })).statusCode).toBe(200);
    expect((await store.listWebhooks()).find((w) => w.id === hook.id)).toMatchObject({ events: ["comment.created", "comment.replied"], active: true });
  });
});

it("a suggestion that somebody settled stays that, though another's editor says afterwards where it is", () => {
  const first: ReviewLayer = { docId: "d", baseVersion: 0, threads: [], suggestions: [suggestion("s1", "eve"), suggestion("s2", "eve")] };
  const ops: Array<[string, ReviewOp]> = [["ada", { type: "removeSuggestion", id: "s1" }], ["bob", { type: "removeSuggestion", id: "s2" }], ["bob", { type: "addSuggestion", s: suggestion("s1", "eve"), moved: true }]];
  const log = ops.map(([who, op], i) => ({ serial: i + 1, id: `${i}`, op, dependsOnSeq: 0, author: person(who) }));
  const resolved = (who: string): string[] => suggestionEvents(first, log, { after: 0, upTo: 3, user: person(who) } as ReviewBatch, new Set()).resolved.map((s) => s.id);
  expect([resolved("ada"), resolved("bob")]).toEqual([["s1"], ["s2"]]);
});
