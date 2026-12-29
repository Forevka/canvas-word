// What a reader without a right to the history or the comments can get at, over HTTP and
// WebSocket. The document once said more than it does now, and people talked about it.
import { randomUUID } from "node:crypto";
import type { AddressInfo } from "node:net";
import { applyOps, definitionOps, serializeDocument, WS_MSG, type Change, type CommentThread, type Document, type Op, type Paragraph, type ReviewOp } from "@cw/shared";
import { strFromU8, unzipSync } from "fflate";
import { afterEach, describe, expect, it } from "vitest";
import { WebSocket } from "ws";
import { createApp, type AppOptions } from "../app";
import { loadDocument } from "../store/history";
import { MemoryChangeStore } from "../store/memoryStore";
import type { Principal } from "./access";
import { newApiToken } from "./apiToken";
import { Cursors } from "./cursor";
import { signDocToken, tokenAuthorizer } from "./docToken";

const KEY = { kid: "k", secret: "s".repeat(32) };
const LINKS = "l".repeat(32);
const style = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const para = (id: string, runs: [string, object?][]): Paragraph => ({
  kind: "paragraph", id, revision: 0, runs: runs.map(([text, more]) => ({ text, style: { ...style, ...more } })),
  style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 },
});
const at = { start: { blockId: "p", offset: 0 }, end: { blockId: "p", offset: 4 } };
const bea = { id: "bea", firstName: "Bea", lastName: "" };
const thread: CommentThread = { id: "t", status: "open", anchor: at, comments: [{ id: "t1", author: bea, body: [{ text: "INTERNAL", style }], createdAt: 1 }] };
const suggestion = { id: "s", kind: "insert" as const, anchor: at, author: bea, createdAt: 1 };
const change = (ops: Op[]): Change => ({ id: randomUUID(), docId: "", baseVersion: 0, siteId: "s", userId: "bea", origin: "typing", ts: 1, ops });
const typed = (text: string): Change => change([{ type: "insertText", at: { blockId: "p", offset: 0 }, text }]);

const closing: Array<() => unknown> = [];
afterEach(async () => {
  for (const c of closing.splice(0).reverse()) await c();
});

const setup = async (opts: AppOptions = {}) => {
  const root = new MemoryChangeStore();
  const store = root.scoped("ns");
  const { app } = await createApp(root, { authorize: tokenAuthorizer([KEY]), linkSecret: LINKS, ...opts });
  await app.listen({ port: 0, host: "127.0.0.1" });
  closing.push(() => app.close());
  const url = `http://127.0.0.1:${(app.server.address() as AddressInfo).port}`;
  const { docId } = await store.createDocument(
    serializeDocument({
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      blocks: [para("p", [["Kept text. "], ["1", { footnoteRef: "f1" }], ["SECRET"], ["2", { footnoteRef: "f2" }]])],
      footnotes: { f1: [para("n1", [["A kept note"]])], f2: [para("n2", [["REMOVED NOTE"]])] },
    } as unknown as Document),
    { review: { docId: "", baseVersion: 0, threads: [thread], suggestions: [suggestion] } },
  );
  const token = (claims: object = {}): string => signDocToken(KEY, { sub: "vi", name: "Vi", ns: "ns", doc: docId, role: "read", exp: Math.floor(Date.now() / 1000) + 300, ...claims });
  const call = (method: string, path: string, credential: string, body?: object): Promise<Response> =>
    fetch(`${url}/docs/${docId}${path}`, { method, headers: { authorization: `Bearer ${credential}`, ...(body ? { "content-type": "application/json" } : {}) }, ...(body ? { body: JSON.stringify(body) } : {}) });
  const writer = token({ sub: "bea", role: "write" });
  expect((await call("POST", "/changes", writer, change([{ type: "deleteRange", blockId: "p", start: 12, end: 19 }]))).status).toBe(200);
  const connect = async (credential: string) => {
    const ws = new WebSocket(`${url.replace("http", "ws")}/ws?doc=${docId}`);
    closing.push(() => ws.terminate());
    const msgs: Array<Record<string, any> & { type: string }> = [];
    ws.on("message", (d) => msgs.push(JSON.parse(String(d))));
    await new Promise((r) => ws.on("open", r));
    ws.send(JSON.stringify({ type: WS_MSG.Hello, siteId: randomUUID(), token: credential }));
    const of = (type: string) => msgs.filter((m) => m.type === type);
    await expect.poll(() => of(WS_MSG.Ready).length).toBe(1);
    return { of, send: (m: object) => ws.send(JSON.stringify(m)), reviews: () => of(WS_MSG.Review).map((m) => m.review.op.type as string) };
  };
  return { root, store, docId, token, call, writer, connect };
};

const docxText = async (res: Response): Promise<string> =>
  Object.entries(unzipSync(new Uint8Array(await res.arrayBuffer()))).filter(([n]) => n.endsWith(".xml")).map(([, b]) => strFromU8(b)).join("");

describe("`history: false`", () => {
  const past: Array<[string, string, object?]> = [
    ["GET", ""],
    ["GET", "/changes"],
    ["GET", "/changes?since=1"],
    ["GET", "/activity"],
    ["GET", "/activity?sittings=5"],
    ["GET", "/activity?entries=5"],
    ["GET", "/versions"],
    ["GET", "/versions/0/document"],
    ["POST", "/versions", { name: "v" }],
    ["POST", "/versions", { name: "v", version: 0 }],
    ["POST", "/versions/0/restore"],
  ];
  it.each(past)("closes %s /docs/:id%s", async (method, path, body) => {
    const { call, token } = await setup();
    const role = method === "GET" ? "read" : "write";
    for (const open of [{}, { history: true }, { comments: true }]) expect((await call(method, path, token({ role, ...open }), body)).ok).toBe(true);
    const res = await call(method, path, token({ role, history: false }), body);
    expect(res.status).toBe(403);
    expect(await res.json()).toEqual({ error: "the history of this document is not open to you" });
  });

  it("leaves the document as it is now, without notes that went with their text", async () => {
    const { call, token } = await setup();
    const tok = token({ history: false });
    for (const path of ["/document", "/text", "/review"]) {
      const body = await (await call("GET", path, tok)).text();
      expect(body, path).not.toMatch(/SECRET|REMOVED/);
    }
    const res = (await (await call("GET", "/document", tok)).json()) as Record<string, unknown>;
    expect(res).toMatchObject({ version: 1, role: "read", history: false, doc: { footnotes: { f1: [{}] } } });
    expect(res).not.toHaveProperty("comments");
    const docx = await docxText(await call("GET", "/export.docx", tok));
    expect(docx).toContain("A kept note");
    expect(docx).not.toMatch(/SECRET|REMOVED/);
    // Others get the document untouched.
    const all = await (await call("GET", "/document", token())).json();
    expect(all).toMatchObject({ doc: { footnotes: { f2: [{}] } } });
    expect(all).not.toHaveProperty("history");
  });

  it("leaves out what deleted fields, content controls and lists said", async () => {
    const { call, token, store } = await setup();
    const field = (id: string, says: string) => ({ id, name: "IF", kind: "builtin", instruction: ` IF 1 = 1 "${says}" `, spec: { type: "IF", operandA: "1", op: "=", operandB: "1", trueRuns: [{ text: says, style }], falseRuns: [] } });
    const { docId } = await store.createDocument(serializeDocument({
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      blocks: [para("p", [["Kept", { fieldId: "f1", sdtPath: ["c1"] }], [" offer", { fieldId: "f2", sdtPath: ["c2"] }]])],
      fields: { f1: field("f1", "Kept"), f2: field("f2", "SECRET offer") },
      sdts: { c1: { type: "richText", tag: "Kept" }, c2: { type: "richText", tag: "SECRET tag" } },
      tocs: { l: { instruction: " TOC \\\\c SECRET " } },
    } as unknown as Document));
    await store.appendChange(docId, change([{ type: "deleteRange", blockId: "p", start: 4, end: 10 }]));
    const get = async (claims: object): Promise<{ doc: Document }> => (await call("GET", `/../${docId}/document`, token({ doc: docId, ...claims }))).json() as never;
    const { doc } = await get({ history: false });
    expect(JSON.stringify(doc)).not.toContain("SECRET");
    expect([Object.keys(doc.fields!), Object.keys(doc.sdts!), doc.tocs]).toEqual([["f1"], ["c1"], undefined]);
    expect(JSON.stringify(await get({}))).toContain("SECRET offer");
  });

  it("leaves out sources that came with a citation since deleted, unless they are listed", async () => {
    const { call, token, store } = await setup();
    const cite = (id: string, tag: string) => ({ id, name: "CITATION", kind: "builtin", instruction: ` CITATION ${tag} `, spec: { type: "CITATION", items: [{ tag }] } });
    const source = (tag: string) => ({ tag, type: "book", title: `${tag} title`, author: [{ family: tag }], year: "2020" });
    const { docId } = await store.createDocument(serializeDocument({
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      blocks: [para("p", [["(K)", { fieldId: "f1" }], ["(S)", { fieldId: "f2" }]]), { kind: "custom", id: "list", revision: 0, customType: "wordcanvas:bibliography", data: {} }],
      fields: { f1: cite("f1", "Kept"), f2: cite("f2", "SECRET") },
      sources: { Kept: source("Kept"), SECRET: { ...source("SECRET"), withCitation: true }, Collected: source("Collected") },
    } as unknown as Document));
    await store.appendChange(docId, change([{ type: "deleteRange", blockId: "p", start: 3, end: 6 }]));
    const without = token({ doc: docId, history: false });
    const read = async (path: string, credential: string): Promise<string> => {
      const res = await call("GET", `/../${docId}${path}`, credential);
      expect(res.status).toBe(200);
      return path.endsWith("x") ? docxText(res) : res.text();
    };
    for (const path of ["/document", "/text", "/export.docx"]) {
      const says = await read(path, without);
      expect(says, path).toContain("Kept");
      expect(says, path).not.toContain("SECRET");
    }
    expect(await read("/document", token({ doc: docId }))).toContain("SECRET title");

    // Nobody loses what was collected and is not cited yet: not here, nor in a copy or a restored version.
    // Whoever may see the history loses nothing at all.
    const [left, all] = [[["Kept", "Collected"], ["f1"]], [["Kept", "SECRET", "Collected"], ["f1"]]];
    const has = ({ sources, fields }: Document) => [Object.keys(sources!), Object.keys(fields!)];
    expect(has((JSON.parse(await read("/document", without)) as { doc: Document }).doc)).toEqual(left);
    for (const [claims, expected] of [[{}, all], [{ history: false }, left]] as const) {
      const copied = await call("POST", `/../${docId}/copy`, token({ doc: "*", role: "write", ...claims }), {});
      expect(copied.status).toBe(201);
      expect(has((await loadDocument(store, ((await copied.json()) as { docId: string }).docId))!.doc)).toEqual(expected);
    }
    expect((await call("POST", `/../${docId}/versions/1/restore`, token({ doc: docId, role: "write" }))).status).toBe(200);
    expect(has((await loadDocument(store, docId))!.doc)).toEqual(all);
    expect(await read("/document", without)).not.toContain("SECRET");

    await store.appendChange(docId, { ...change([{ type: "setCustomBlockData", blockId: "list", data: { all: true } }]), baseVersion: 2 });
    for (const path of ["/document", "/text", "/export.docx"]) expect(await read(path, without), path).toContain("SECRET title");
  });

  it("sends everybody a source that somebody without the history lists or cites", async () => {
    const source = { tag: "SECRET", type: "book", title: "SECRET title", withCitation: true };
    const cite = { id: "g", name: "CITATION", kind: "builtin", instruction: " CITATION SECRET ", spec: { type: "CITATION", items: [{ tag: "SECRET" }] } };
    for (const op of [{ type: "setCustomBlockData", blockId: "list", data: { all: true } }, { type: "setField", id: "g", def: cite }] as unknown as Op[]) {
      const { call, token, store } = await setup();
      const { docId } = await store.createDocument(serializeDocument({
        section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
        blocks: [para("p", [["(?)", { fieldId: "g" }]]), { kind: "custom", id: "list", revision: 0, customType: "wordcanvas:bibliography", data: {} }], sources: { SECRET: source },
      } as unknown as Document));
      const open = async (): Promise<{ doc: Document; cursor: string; version: number }> => (await call("GET", `/../${docId}/document`, token({ doc: docId, history: false }))).json() as never;
      const vi = await open();
      expect(vi.doc).not.toHaveProperty("sources");
      expect((await call("POST", `/../${docId}/changes`, token({ doc: docId, role: "write", history: false }), { ...change([op]), baseVersion: 0 })).status).toBe(200);
      const { changes } = (await (await call("GET", `/../${docId}/changes?since=0&cursor=${vi.cursor}`, token({ doc: docId, history: false }))).json()) as { changes: Change[] };
      const now = (await open()).doc;
      expect(now.sources).toEqual({ SECRET: source });
      expect(applyOps(vi.doc, changes.flatMap((c) => c.ops))).toEqual(now);
    }
  });

  it("brings a note along with the text that somebody else's undo brings back", async () => {
    const { call, token, writer, store, docId } = await setup();
    const open = async (claims: object): Promise<{ doc: Document; cursor: string }> => (await call("GET", "/document", token(claims))).json() as never;
    const [vi, bea] = [await open({ history: false }), await open({})];
    expect(vi.doc.footnotes).not.toHaveProperty("f2");
    const back: Op[] = [{ type: "insertRuns", at: { blockId: "p", offset: 12 }, runs: [{ text: "SECRET", style }, { text: "2", style: { ...style, footnoteRef: "f2" } }] }];
    // What the editor sends for it.
    const sent = await call("POST", "/changes", writer, { ...change([...definitionOps(bea.doc, back), ...back]), baseVersion: 1 });
    expect(sent.status).toBe(200);
    const { changes } = (await (await call("GET", `/changes?since=1&cursor=${vi.cursor}`, token({ history: false }))).json()) as { changes: Change[] };
    const now = (await loadDocument(store, docId))!.doc;
    expect(applyOps(vi.doc, changes.flatMap((c) => c.ops)).footnotes).toEqual(now.footnotes);
    expect((await open({ history: false })).doc.footnotes).toEqual(now.footnotes);
  });

  it("restores an earlier version without what had been deleted before it", async () => {
    const { call, token, writer, connect } = await setup();
    const vi = await connect(token({ history: false }));
    expect((await call("POST", "/versions/1/restore", writer)).status).toBe(200);
    await expect.poll(() => vi.of(WS_MSG.Change).length).toBe(1);
    expect(JSON.stringify(vi.of(WS_MSG.Change))).not.toMatch(/SECRET|REMOVED/);
    expect(JSON.stringify(vi.of(WS_MSG.Change))).toContain("A kept note");
  });

  it("shows the suggestions of a version, but never what was said, and tells no more when it is restored", async () => {
    const { call, token, writer, connect } = await setup();
    const named = ((await (await call("POST", "/versions", writer, { name: "v" })).json()) as { id: string }).id;
    const path = `/versions/1/document?named=${named}`;
    for (const claims of [{}, { role: "comment" }, { comments: false }]) {
      const body = await (await call("GET", path, token(claims))).text();
      expect((JSON.parse(body) as { suggestions: unknown[] }).suggestions).toMatchObject([{ id: "s", author: { id: "bea" } }]);
      expect(body).not.toContain("INTERNAL");
      expect((await call("POST", `/versions/1/restore?named=${named}`, token(claims))).status).toBe(403);
    }
    expect((await call("GET", path, token({ history: false }))).status).toBe(403);

    // A letter before the words moves the comment, so that restoring has to put it back.
    await call("POST", "/changes", writer, { ...typed("x"), baseVersion: 1 });
    await call("POST", "/review/ops", writer, { id: "settled", op: { type: "removeSuggestion", id: "s" }, dependsOnSeq: 2 });
    const [all, guest] = [await connect(token()), await connect(token({ comments: false }))];
    expect((await call("POST", `/versions/1/restore?named=${named}`, writer)).status).toBe(200);
    await expect.poll(() => all.reviews()).toEqual(["addSuggestion", "addThread"]);
    await expect.poll(() => guest.reviews()).toEqual(["addSuggestion"]);
    expect(JSON.stringify([guest.of(WS_MSG.Change), guest.of(WS_MSG.Review)])).not.toContain("INTERNAL");
  });

  it("lets somebody catch up from the version they were given, and no earlier one", async () => {
    const { call, token, writer, docId, store } = await setup();
    const tok = token({ history: false });
    const { version, cursor } = (await (await call("GET", "/document", tok)).json()) as { version: number; cursor: string };
    await call("POST", "/changes", writer, typed("a"));
    await call("POST", "/changes", writer, typed("b"));
    const since = async (n: number | string, c: string | undefined, credential = tok): Promise<number | number[]> => {
      const res = await call("GET", `/changes?since=${n}${c === undefined ? "" : `&cursor=${encodeURIComponent(c)}`}`, credential);
      return res.ok ? ((await res.json()) as { changes: Change[] }).changes.map((x) => x.seq!) : res.status;
    };
    expect(version).toBe(1);
    expect(await since(1, cursor)).toEqual([1, 2]);
    expect(await since(2, cursor)).toEqual([2]);
    expect(await since(0, cursor)).toBe(403);
    expect(await since(-1, cursor)).toBe(403);

    const cursors = new Cursors(LINKS); // what another instance has
    const { created } = (await store.getBrief(docId))!;
    expect(cursors.sign("ns", docId, created, 1)).toBe(cursor);
    expect(await since(1, cursors.sign("ns", docId.toUpperCase(), created, 1))).toEqual([1, 2]);
    const forged = [
      cursors.sign("ns", randomUUID(), created, 1), // another document
      cursors.sign("ns", docId, "1", 1), // one that had its id
      cursors.sign("other", docId, created, 1), // another namespace
      new Cursors("x".repeat(32)).sign("ns", docId, created, 1), // another server
      cursors.sign("ns", docId, created, 2), // a later version
      cursor.replace(/^1/, "0"), `0${cursor}`.slice(0, -1), "1.", "1", "", "nonsense",
    ];
    for (const c of forged) expect(await since(1, c), c).toBe(403);
    // It isn't a credential, nor needed by those who may see everything.
    expect(await since(1, cursor, "nonsense")).toBe(401);
    expect(await since(0, undefined, token())).toEqual([0, 1, 2]);
  });

  it("gives out no cursor, and takes none, if the store doesn't say when a document was created", async () => {
    const { call, token, docId, root, store } = await setup();
    const cursors = new Cursors(LINKS);
    const good = cursors.sign("ns", docId, (await store.getBrief(docId))!.created, 1);
    const scoped = root.scoped.bind(root);
    root.scoped = (ns) => {
      const store = scoped(ns);
      const brief = store.getBrief.bind(store);
      store.getBrief = async (id) => {
        const { created: _, ...rest } = (await brief(id))!;
        return rest;
      };
      return store;
    };
    const tok = token({ history: false });
    const opened = (await (await call("GET", "/document", tok)).json()) as { version: number; cursor?: string };
    expect(opened).toMatchObject({ version: 1, history: false });
    expect(opened).not.toHaveProperty("cursor");
    // Signed all the same, one would be good for the next document of that id too.
    expect(cursors.sign("ns", docId, undefined, 1)).toBeUndefined();
    expect((await call("GET", `/changes?since=1&cursor=${good}`, tok)).status).toBe(403);
    expect((await call("GET", "/changes?since=1", tok)).status).toBe(403);
    expect((await call("GET", "/changes?since=1", token())).status).toBe(200);
  });

  it("gives whoever creates a document a cursor too", async () => {
    const { root, token } = await setup();
    const { app } = await createApp(root, { authorize: tokenAuthorizer([KEY]), linkSecret: LINKS });
    closing.push(() => app.close());
    const id = randomUUID();
    const headers = { authorization: `Bearer ${token({ doc: id, role: "write", history: false })}` };
    const made = await app.inject({ method: "POST", url: "/docs", headers, payload: { docId: id } });
    expect(made.statusCode).toBe(201);
    const { cursor } = made.json() as { cursor: string };
    expect((await app.inject({ url: `/docs/${id}/changes?since=0&cursor=${cursor}`, headers })).statusCode).toBe(200);
  });
});

describe("`comments: false`", () => {
  it("leaves the suggestions, and nothing of what people said", async () => {
    const { call, token } = await setup();
    const tok = token({ comments: false });
    const { layer } = (await (await call("GET", "/review", tok)).json()) as { layer: { threads: unknown[]; suggestions: unknown[] } };
    expect(layer).toMatchObject({ threads: [], suggestions: [{ id: "s" }] });
    expect(await (await call("GET", "/review", token())).text()).toContain("INTERNAL");
    expect(await (await call("GET", "/document", tok)).json()).toMatchObject({ comments: false });

    const [without, withThem] = await Promise.all([tok, token()].map(async (t) => docxText(await call("GET", "/export.docx?tracked=keep", t))));
    expect(withThem).toContain("INTERNAL");
    expect(without).not.toContain("INTERNAL");
    expect(without).toContain("w:ins ");
  });

  it("goes with the role `read` only", async () => {
    const { call, token } = await setup();
    for (const role of ["comment", "write"]) expect((await call("GET", "/document", token({ role, comments: false }))).status, role).toBe(401);
  });

  it("holds for live messages, in both directions of a change of mind", async () => {
    const { connect, token, writer } = await setup();
    const [vi, all, bea] = [await connect(token({ comments: false, history: false })), await connect(token({ sub: "bob" })), await connect(writer)];
    expect(vi.of(WS_MSG.Ready)[0]).toMatchObject({ role: "read", history: false, comments: false });
    expect(all.of(WS_MSG.Ready)[0]).not.toHaveProperty("comments");
    const say = (op: ReviewOp): void => bea.send({ type: WS_MSG.Review, review: { author: bea, dependsOnSeq: 0, op } });
    const renew = async (who: typeof vi, claims: object, count: number): Promise<void> => {
      who.send({ type: WS_MSG.Auth, token: token(claims) });
      await expect.poll(() => who.of(WS_MSG.Ready).length).toBe(count);
    };
    const ops: ReviewOp[] = [
      { type: "addThread", t: { ...thread, id: "t2" } },
      { type: "addComment", threadId: "t2", c: { ...thread.comments[0]!, id: "c2" } },
      { type: "setThreadStatus", threadId: "t2", status: "resolved" },
      { type: "removeThread", id: "t2" },
      { type: "addSuggestion", s: { ...suggestion, id: "s2" } },
    ];
    ops.forEach(say);
    await expect.poll(() => all.reviews().length).toBe(ops.length);
    await expect.poll(vi.reviews).toEqual(["addSuggestion"]);
    bea.send({ type: WS_MSG.Submit, change: typed("live") });
    await expect.poll(() => vi.of(WS_MSG.Change).length).toBe(1);

    await renew(vi, {}, 2);
    expect(vi.of(WS_MSG.Ready)[1]).not.toHaveProperty("comments");
    say(ops[0]!);
    await expect.poll(vi.reviews).toEqual(["addSuggestion", "addThread"]);
    await renew(vi, { comments: false }, 3);
    expect(vi.of(WS_MSG.Ready)[2]).toMatchObject({ comments: false });
    say(ops[3]!);
    say({ type: "removeSuggestion", id: "s2" });
    await expect.poll(vi.reviews).toEqual(["addSuggestion", "addThread", "removeSuggestion"]);
  });
});

it("a claim that is neither true nor false makes the token invalid", async () => {
  const { call, token } = await setup();
  for (const claim of ["history", "comments"]) {
    for (const v of ["false", 0, 1, null, "", {}]) expect((await call("GET", "/document", token({ [claim]: v }))).status, `${claim}: ${JSON.stringify(v)}`).toBe(401);
  }
});

describe("a host's own functions", () => {
  it("can withhold either, and `restrict` can't give back what a token withholds", async () => {
    let rebuild = false;
    const lessen: Partial<Principal> = {};
    const { call, token, store, docId } = await setup({
      restrict: (p) => (rebuild ? { namespace: p.namespace, docId: p.docId, role: "write" } : { ...p, ...lessen }),
    });
    const { token: key, tokenHash, prefix } = newApiToken();
    await store.createApiToken({ name: "k", tokenHash, prefix });
    const status = async (method: string, path: string, credential: string, body?: object): Promise<number> => (await call(method, path, credential, body)).status;

    rebuild = true;
    expect(await status("GET", "/versions", token({ history: false }))).toBe(403);
    expect(await status("GET", "/versions", token())).toBe(200);
    const res = await call("GET", "/document", token({ history: false, comments: false }));
    expect(await res.json()).toMatchObject({ role: "read", history: false, comments: false });

    rebuild = false;
    expect(await status("GET", "/versions", key)).toBe(200);
    lessen.history = false;
    expect(await status("GET", "/versions", key)).toBe(403);
    expect(await status("POST", "/copy", key, { version: 0 })).toBe(403);
    const copy = (await (await call("POST", "/copy", key, {})).json()) as { docId: string };
    expect(JSON.stringify(await loadDocument(store, copy.docId))).not.toMatch(/SECRET|REMOVED/);
    lessen.history = "no" as never; // plain JavaScript
    expect(await status("GET", "/versions", key)).toBe(403);
    delete lessen.history;
    expect(await status("POST", "/copy", key, { comments: true })).toBe(201);
    lessen.comments = false;
    expect(await status("POST", "/copy", key, { comments: true })).toBe(403);
    expect(await status("POST", "/versions", token({ role: "write" }), { name: "v" })).toBe(403); // counts as "read"
    expect(await store.listVersions(docId)).toEqual([]);
  });

  it("reach those who are connected already", async () => {
    const lessen: Partial<Principal> = {};
    const { connect, token } = await setup({ recheckMs: 20, restrict: (p) => ({ ...p, ...lessen }) });
    const vi = await connect(token());
    lessen.history = false;
    await expect.poll(() => vi.of(WS_MSG.Ready).at(-1)).toMatchObject({ role: "read", history: false });
    lessen.comments = false;
    await expect.poll(() => vi.of(WS_MSG.Ready).at(-1)).toMatchObject({ history: false, comments: false });
    expect(vi.of(WS_MSG.Ready)).toHaveLength(3);
  });
});
