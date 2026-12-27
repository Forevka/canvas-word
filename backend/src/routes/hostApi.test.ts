// What a host's backend asks for: the text of a document, a copy of one, and how big it is.
// With both stores.
import { randomUUID } from "node:crypto";
import { mediaIdForBytes, serializeDocument, type Block, type Change, type CommentThread, type Document, type Op, type Paragraph, type ReviewLayer, type Suggestion } from "@cw/shared";
import { afterAll, afterEach, describe, expect, it } from "vitest";
import { createApp, type AppOptions, type CreatedApp } from "../app";
import { newApiToken } from "../auth/apiToken";
import { signDocToken, tokenAuthorizer } from "../auth/docToken";
import { createPool } from "../db";
import type { ServerEvent } from "../events";
import { MemoryRooms } from "../realtime/Rooms";
import { PgChangeStore, type ChangeStore } from "../store/ChangeStore";
import { MemoryChangeStore } from "../store/memoryStore";

const pool = createPool();
const dbUp = !process.env.SKIP_DB_TESTS && (await pool.query("SELECT 1").then(() => true, () => false));
const servers: CreatedApp[] = [];
afterEach(async () => void (await Promise.all(servers.splice(0).map((s) => s.app.close()))));
afterAll(() => pool.end());

const KEY = { kid: "k", secret: "s".repeat(32) };
const style = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
type RunSpec = string | [string, object];
const para = (id: string, ...runs: RunSpec[]): Paragraph => ({
  kind: "paragraph", id, revision: 0,
  runs: runs.map((r) => (typeof r === "string" ? { text: r, style } : { text: r[0], style: { ...style, ...r[1] } })),
  style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 },
});
const section = { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 0, right: 0, bottom: 0, left: 0 } };
const document = (blocks: Block[], more: object = {}): Document => ({ section, blocks, ...more }) as Document;
const image = (id: string, mediaId: string): Block => ({ kind: "image", id, revision: 0, src: "", mediaId, widthPx: 10, heightPx: 10, align: "left" }) as unknown as Block;
const anchor = (blockId: string, start: number, end: number) => ({ start: { blockId, offset: start }, end: { blockId, offset: end } });
const ada = { id: "ada", firstName: "Ada", lastName: "" };
const mark = (id: string, kind: "insert" | "delete", at: ReturnType<typeof anchor>): Suggestion => ({ id, kind, anchor: at, author: ada, createdAt: 1 });
const talk = (id: string, at: ReturnType<typeof anchor>): CommentThread => ({ id, status: "open", anchor: at, comments: [{ id: `${id}-1`, author: ada, body: [{ text: "Hm", style }], createdAt: 1 }] });
const change = (id: string, baseVersion: number, ops: Op[], userId = "ada"): Change => ({ id, docId: "", baseVersion, siteId: "s", userId, origin: "typing", ts: 1000 + baseVersion, ops });
const textOf = (d: Document): string[] => d.blocks.map((b) => (b.kind === "paragraph" ? b.runs.map((r) => r.text).join("") : b.kind));

const kinds: Array<[string, boolean, () => ChangeStore]> = [
  ["MemoryChangeStore", true, () => new MemoryChangeStore()],
  ["PgChangeStore", dbUp, () => new PgChangeStore(pool)],
];
describe.each(kinds)("the API for hosts with %s", (_name, enabled, make) => {
  const setup = async (opts: AppOptions = {}) => {
    const root = make();
    const ns = `ns-${randomUUID()}`;
    const store = root.scoped(ns);
    const events: ServerEvent[] = [];
    const created = await createApp(root, { authorize: tokenAuthorizer([KEY]), onEvent: (e) => void events.push(e), ...opts });
    servers.push(created);
    const { token: key, tokenHash, prefix } = newApiToken();
    await store.createApiToken({ name: "host", tokenHash, prefix });
    const token = (doc: string, role: string): string => signDocToken(KEY, { sub: "ada", name: "Ada", ns, doc, role, exp: Math.floor(Date.now() / 1000) + 300 });
    const call = async (method: "GET" | "POST" | "DELETE", url: string, payload?: object, credential: string = key) => {
      const res = await created.app.inject({ method, url, headers: { authorization: `Bearer ${credential}` }, ...(payload ? { payload } : {}) });
      return { status: res.statusCode, body: res.json() as Record<string, never> & { [k: string]: unknown } };
    };
    return { root, ns, store, events, token, call };
  };
  const review = (over: Partial<ReviewLayer>): ReviewLayer => ({ docId: "", baseVersion: 0, suggestions: [], threads: [], ...over });

  it.runIf(enabled)("gives the text as a reader sees it", async () => {
    const { store, call } = await setup();
    const cell = (id: string, ...blocks: Block[]) => ({ id, blocks });
    const table = (id: string, rows: object[][]): Block => ({ kind: "table", id, revision: 0, colWidthsPx: [1, 1], rows: rows.map((cells, i) => ({ id: `${id}r${i}`, cells })) }) as unknown as Block;
    const { docId } = await store.createDocument(serializeDocument(document(
      [
        para("p1", "Stress", ["1", { footnoteRef: "a" }], " and", [" secret", { hidden: true }], " sleep", ["i", { endnoteRef: "z" }], "\nmore ", ["\uFFFC", { equation: {} }]),
        para("p2", ["invisible", { hidden: true }]),
        para("p3"),
        table("t", [[cell("c1", para("c1p", "Year"), para("c1q", "(AD)")), cell("c2", para("c2p", "Hours"))], [cell("c3", para("c3p", "2020")), cell("c4", table("n", [[cell("n1", para("n1p", "in"))], [cell("n2", para("n2p", "side"))]]))]]),
        { kind: "shape", id: "s", revision: 0, geometry: { preset: "rect" }, widthPx: 1, heightPx: 1, text: { blocks: [para("sp", "In a box")] } } as unknown as Block,
      ],
      { section: { ...section, header: [para("h", "Header")] }, footnotes: { b: [para("fb", "Nobody points here")], a: [para("fa", "A footnote")] }, endnotes: { z: [para("ez", "An endnote")] } },
    )));
    const { status, body } = await call("GET", `/docs/${docId}/text`);
    expect(status).toBe(200);
    expect(body).toEqual({
      docId, version: 0, truncated: false, words: 17,
      text: "Stress and sleep more \n\nYear (AD)\tHours\n2020\tin side\nIn a box\nA footnote\nAn endnote",
    });
    expect((await call("GET", `/docs/${docId}/text?max=8`)).body).toMatchObject({ text: "Stress a", truncated: true, words: 17 });
    expect((await call("GET", `/docs/${docId}/text?max=-1`)).status).toBe(400);
  });

  it.runIf(enabled)("follows edits and suggestions, though it remembers the text", async () => {
    const { store, call, token } = await setup();
    // "new " is suggested, "old " is to go.
    const { docId } = await store.createDocument(serializeDocument(document([para("p", "a new old word \u{1F600}")])), {
      review: review({ suggestions: [mark("i", "insert", anchor("p", 2, 6)), mark("d", "delete", anchor("p", 6, 10))] }),
    });
    const text = async (query = ""): Promise<unknown> => (await call("GET", `/docs/${docId}/text${query}`, undefined, token(docId, "read"))).body.text;
    expect(await text()).toBe("a new word \u{1F600}");
    expect(await text("?tracked=reject")).toBe("a old word \u{1F600}");
    expect(await text("?max=12")).toBe("a new word "); // not half of the emoji
    // Rejecting the deletion leaves the version as it is.
    await store.appendReviewOp(docId, { id: "r", op: { type: "removeSuggestion", id: "d" }, dependsOnSeq: 0 });
    expect(await text()).toBe("a new old word \u{1F600}");
    await store.appendChange(docId, change("c", 0, [{ type: "insertText", at: { blockId: "p", offset: 0 }, text: "Not " }]));
    expect((await call("GET", `/docs/${docId}/text`)).body).toMatchObject({ text: "Not a new old word \u{1F600}", version: 1, words: 6 });
    // Another document that gets the id of a deleted one.
    await call("DELETE", `/docs/${docId}?permanent=true`);
    expect((await call("GET", `/docs/${docId}/text`)).status).toBe(404);
    await store.createDocument(serializeDocument(document([para("p", "Afresh")])), { docId });
    expect(await text()).toBe("Afresh");
  });

  it.runIf(enabled)("copies a document whole, and keeps its images when the original is gone", async () => {
    const { store, call, events } = await setup();
    const bytes = new TextEncoder().encode(randomUUID());
    const hash = await mediaIdForBytes(bytes);
    await store.putMedia({ hash, mime: "image/png", bytes });
    const foreign = "f".repeat(64);
    const fontsConfig = { families: [{ name: "Corporate" }] } as never;
    const source = document([para("p1", "Hello world"), image("i1", hash), image("i2", foreign)], { section: { ...section, header: [para("h", "Head")] }, stylesheet: { styles: { x: { id: "x" } } } });
    const { docId } = await store.createDocument(serializeDocument(source), { title: "Template", createdBy: "ada", fontsConfig, media: [hash], review: review({ threads: [talk("t", anchor("p1", 6, 11))] }) });
    await store.appendChange(docId, change("c1", 0, [{ type: "insertText", at: { blockId: "p1", offset: 0 }, text: "Oh. " }]));
    await store.createVersion(docId, { version: 1, name: "v" });

    const target = randomUUID();
    const res = await call("POST", `/docs/${docId}/copy`, { docId: target, title: " For Bob ", createdBy: "bob", user: { id: "bob", firstName: "Bob", lastName: "B" } });
    expect(res).toEqual({ status: 201, body: { docId: target, version: 0 } });
    await expect.poll(() => events.filter((e) => e.type === "document.created")).toMatchObject([{ docId: target, userId: "bob" }]);
    const copy = (await call("GET", `/docs/${target}/document`)).body.doc as unknown as Document;
    expect(textOf(copy)).toEqual(["Oh. Hello world", "image", "image"]);
    expect(copy.section.header).toEqual(serializeDocument(source).doc.section.header);
    expect((copy as unknown as { stylesheet: unknown }).stylesheet).toEqual({ styles: { x: { id: "x" } } });
    expect(await store.getFontsConfig(target)).toEqual(fontsConfig);
    expect((await call("GET", `/docs/${target}/activity`)).body).toMatchObject({ createdBy: "bob", creatorFirstName: "Bob", entries: [] });
    expect((await call("GET", `/docs/${target}/versions`)).body.versions).toEqual([]);
    expect((await call("GET", `/docs/${target}/review`)).body.layer).toMatchObject({ threads: [], suggestions: [] });
    expect(await store.getDocumentTitle(target)).toBe("For Bob");
    expect(await store.documentHasMedia(target, foreign)).toBe(false); // the original couldn't show it either

    expect((await call("POST", `/docs/${docId}/copy`, { docId: target })).status).toBe(409);
    await call("DELETE", `/docs/${docId}?permanent=true`);
    await store.purgeLeftovers(Date.now() + 60_000);
    expect((await store.getMedia(hash))?.bytes).toEqual(bytes);
    expect(await store.documentHasMedia(target, hash)).toBe(true);
    // Without a word about it, everything is as in the original.
    const again = (await call("POST", `/docs/${target}/copy`)).body.docId as unknown as string;
    expect(await store.getDocumentTitle(again)).toBe("For Bob");
  });

  it.runIf(enabled)("copies suggestions and comments as asked, and an earlier version as it was then", async () => {
    const { store, call } = await setup();
    const { docId } = await store.createDocument(serializeDocument(document([para("p", "one two three")])));
    // Version 1: "NEW " is suggested. Version 2: a comment on "three", "two " is to go.
    await store.appendChange(docId, change("c1", 0, [{ type: "insertText", at: { blockId: "p", offset: 0 }, text: "NEW " }]));
    await store.appendReviewOp(docId, { id: "r1", op: { type: "addSuggestion", s: mark("i", "insert", anchor("p", 0, 4)) }, dependsOnSeq: 1 });
    await store.appendChange(docId, change("c2", 1, [{ type: "insertText", at: { blockId: "p", offset: 17 }, text: "!" }]));
    await store.appendReviewOp(docId, { id: "r2", op: { type: "addThread", t: talk("t", anchor("p", 12, 17)) }, dependsOnSeq: 2 });
    await store.appendReviewOp(docId, { id: "r3", op: { type: "addSuggestion", s: mark("d", "delete", anchor("p", 8, 12)) }, dependsOnSeq: 2 });

    const copy = async (body: object): Promise<{ text: string; suggestions: string[]; on: string[] }> => {
      const { docId: id } = (await call("POST", `/docs/${docId}/copy`, body)).body as unknown as { docId: string };
      const text = textOf((await call("GET", `/docs/${id}/document`)).body.doc as unknown as Document)[0]!;
      const { layer } = (await call("GET", `/docs/${id}/review`)).body as unknown as { layer: ReviewLayer };
      return { text, suggestions: layer.suggestions.map((s) => s.id), on: layer.threads.map((t) => text.slice(t.anchor.start.offset, t.anchor.end.offset)) };
    };
    expect(await copy({})).toEqual({ text: "NEW one two three!", suggestions: ["i", "d"], on: [] });
    expect(await copy({ comments: true })).toEqual({ text: "NEW one two three!", suggestions: ["i", "d"], on: ["three"] });
    expect(await copy({ tracked: "accept", comments: true })).toEqual({ text: "NEW one three!", suggestions: [], on: ["three"] });
    expect(await copy({ tracked: "reject", comments: true })).toEqual({ text: "one two three!", suggestions: [], on: ["three"] });
    expect(await copy({ version: 1, comments: true })).toEqual({ text: "NEW one two three", suggestions: ["i"], on: [] });
    expect(await copy({ version: 1, tracked: "reject" })).toEqual({ text: "one two three", suggestions: [], on: [] });
    expect(await copy({ version: 0 })).toEqual({ text: "one two three", suggestions: [], on: [] });
    expect((await call("POST", `/docs/${docId}/copy`, { version: 3 })).status).toBe(404);
  });

  it.runIf(enabled)("takes nothing else from the request for a copy", async () => {
    const { store, call } = await setup();
    const { docId } = await store.createDocument(serializeDocument(document([para("p", "Hello")])), { title: "T" });
    const ceo = { id: "ceo", firstName: "The", lastName: "CEO" };
    const forged = talk("t", anchor("p", 0, 5));
    const res = await call("POST", `/docs/${docId}/copy`, {
      review: review({ threads: [{ ...forged, comments: [{ ...forged.comments[0]!, author: ceo }] }] }),
      fontsConfig: { nonsense: true }, media: ["f".repeat(64)], user: { id: "bob", firstName: "Bob", lastName: "", role: "admin" },
    });
    expect(res.status).toBe(201);
    const copy = res.body.docId as unknown as string;
    expect((await call("GET", `/docs/${copy}/review`)).body.layer).toMatchObject({ threads: [], suggestions: [] });
    expect(await store.getFontsConfig(copy)).toBeNull();
    expect(await store.documentHasMedia(copy, "f".repeat(64))).toBe(false);
    expect((await store.getBrief(copy))!.createdBy).toBe("bob");
  });

  it.runIf(enabled)("stores titles and names without control characters", async () => {
    const { store, call } = await setup();
    const title = " a\u0000b\n\u0085c\u007f ";
    const made = await call("POST", "/docs", { title });
    expect(made.status).toBe(201);
    const docId = made.body.docId as unknown as string;
    expect(await store.getDocumentTitle(docId)).toBe("a b c");
    const copy = await call("POST", `/docs/${docId}/copy`, { title });
    expect(await store.getDocumentTitle(copy.body.docId as unknown as string)).toBe("a b c");
    expect(await call("POST", `/docs/${docId}/versions`, { name: title })).toMatchObject({ status: 201, body: { name: "a b c" } });
    expect((await call("POST", `/docs/${docId}/versions`, { name: "\u0000" })).status).toBe(400);
    // Nothing but such characters is no title.
    expect(await store.getDocumentTitle((await call("POST", "/docs", { title: "\u0000" })).body.docId as unknown as string)).toBeNull();
    expect(await store.getDocumentTitle((await call("POST", `/docs/${docId}/copy`, { title: "\u0000" })).body.docId as unknown as string)).toBe("a b c");
  });

  it.runIf(enabled)("gives a cursor for one document, not for the next one with its id", async () => {
    const { store, call, token } = await setup({ restrict: (p) => (p.user ? { ...p, history: false } : p) });
    const make = (text: string) => store.createDocument(serializeDocument(document([para("p", text)])), { docId });
    const docId = randomUUID();
    await make("First");
    const reader = token(docId, "read");
    const { cursor } = (await call("GET", `/docs/${docId}/document`, undefined, reader)).body;
    const catchUp = async (): Promise<number> => (await call("GET", `/docs/${docId}/changes?since=0&cursor=${encodeURIComponent(cursor as unknown as string)}`, undefined, reader)).status;
    expect(await catchUp()).toBe(200);
    await store.deleteDocument(docId);
    expect(await catchUp()).toBe(404);
    await make("Second");
    expect(await catchUp()).toBe(403);
  });

  it.runIf(enabled)("lets only those copy who may read the one and create the other", async () => {
    const { root, ns, store, call, token } = await setup();
    const { docId } = await store.createDocument(serializeDocument(document([para("p", "x")])));
    const target = randomUUID();
    const copy = async (credential: string, body: object = { docId: target }): Promise<number> => (await call("POST", `/docs/${docId}/copy`, body, credential)).status;
    expect(await copy(token(docId, "write"))).toBe(403);
    expect(await copy(token(docId, "write"), {})).toBe(403);
    expect(await copy(token(docId, "write"), { docId })).toBe(409);
    expect(await copy(token(target, "write"))).toBe(403);
    expect(await copy(token("*", "read"))).toBe(403);
    expect(await copy("nonsense")).toBe(401);
    expect(await store.hasDocument(target)).toBe(false);
    // A person can't make it somebody else's.
    expect(await copy(token("*", "write"), { docId: target, createdBy: "bob" })).toBe(201);
    expect((await store.getBrief(target))!.createdBy).toBe("ada");

    const elsewhere = root.scoped(`ns-${randomUUID()}`);
    const { token: other, tokenHash, prefix } = newApiToken();
    await elsewhere.createApiToken({ name: "other", tokenHash, prefix });
    expect(await copy(other, {})).toBe(404);

    // An app that decides for each document by itself.
    const own = await createApp(root, { authorize: ({ docId: id, token: t }) => ({ namespace: ns, docId: id!, role: id === docId ? "read" : t === "may" ? "write" : "read", user: ada }) });
    servers.push(own);
    const ask = async (credential: string): Promise<number> =>
      (await own.app.inject({ method: "POST", url: `/docs/${docId}/copy`, headers: { authorization: `Bearer ${credential}` }, payload: { docId: randomUUID() } })).statusCode;
    expect([await ask("may"), await ask("may not")]).toEqual([201, 403]);
  });

  it.runIf(enabled)("doesn't say who edited last where the history is withheld", async () => {
    const { store, call } = await setup({ restrict: (p) => ({ ...p, history: false }) });
    const { docId } = await store.createDocument(serializeDocument(document([para("p", "x")])), { title: "One" });
    await store.appendChange(docId, change("c1", 0, [{ type: "insertText", at: { blockId: "p", offset: 0 }, text: "y" }]));
    const { body } = await call("GET", `/docs/${docId}/info`);
    expect(body).toMatchObject({ title: "One", version: 1, connections: 0 });
    expect(body).not.toHaveProperty("lastChange");
    expect(body).not.toHaveProperty("namedVersions");
    expect((await call("POST", "/docs/info", { ids: [docId] })).body.documents).toEqual([body]);
  });

  it.runIf(enabled)("says how big documents are and who was there last, to backends only", async () => {
    const rooms = new MemoryRooms();
    const { ns, store, call, token } = await setup({ rooms });
    const bytes = new Uint8Array(1000).map((_, i) => i % 7);
    const hash = await mediaIdForBytes(bytes);
    await store.putMedia({ hash, mime: "image/png", bytes });
    await store.upsertUser({ id: "bob", firstName: "Bob", lastName: "B" });
    const { docId } = await store.createDocument(serializeDocument(document([para("p", "x")])), { title: "One", createdBy: "ada", media: [hash] });
    await store.appendChange(docId, change("c1", 0, [{ type: "insertText", at: { blockId: "p", offset: 0 }, text: "y" }]));
    await store.appendChange(docId, change("c2", 1, [{ type: "insertText", at: { blockId: "p", offset: 0 }, text: "z" }], "bob"));
    await store.createVersion(docId, { version: 1, name: "v" });
    const { docId: empty } = await store.createDocument(serializeDocument(document([para("p", "x")])));
    const room = JSON.stringify([ns, docId]);
    for (const c of ["a", "b"]) {
      await rooms.enter(room, c);
      await rooms.describe(room, c, { siteId: c, selection: null });
    }

    const { status, body } = await call("GET", `/docs/${docId}/info`);
    expect(status).toBe(200);
    expect(body).toEqual({
      docId, title: "One", createdBy: "ada", createdAt: expect.any(Number), trashedAt: null, version: 2, namedVersions: 1,
      bytes: { snapshots: expect.any(Number), changes: expect.any(Number), images: 1000 },
      lastChange: { at: 1001, by: { id: "bob", firstName: "Bob", lastName: "B" } }, connections: 2,
    });
    const { snapshots, changes } = body.bytes as unknown as Record<string, number>;
    expect(Math.min(snapshots!, changes!)).toBeGreaterThan(0);

    await call("DELETE", `/docs/${empty}`);
    const bulk = await call("POST", "/docs/info", { ids: [empty, randomUUID(), docId.toUpperCase(), docId] });
    expect(bulk.body.documents).toMatchObject([{ docId: empty, trashedAt: expect.any(Number), lastChange: null, connections: 0 }, body]);
    expect((await call("GET", `/docs/${randomUUID()}/info`)).status).toBe(404);
    expect((await call("POST", "/docs/info", { ids: Array.from({ length: 201 }, () => docId) })).status).toBe(400);
    expect((await call("POST", "/docs/info", { ids: ["1"] })).status).toBe(400);
    for (const t of [token(docId, "write"), token("*", "write")]) {
      expect((await call("GET", `/docs/${docId}/info`, undefined, t)).status).toBe(401);
      expect((await call("POST", "/docs/info", { ids: [docId] }, t)).status).toBe(401);
    }
  });
});
