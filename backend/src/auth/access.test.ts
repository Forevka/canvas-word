// Who gets in, over real HTTP and WebSocket. Every document route and socket message
// is tried with: no token, an expired token, a token for another document, one for
// another namespace, and one whose role is too weak.
import { randomUUID } from "node:crypto";
import type { AddressInfo } from "node:net";
import { blankDocument, mediaIdForBytes, serializeDocument, WS_CLOSE, WS_MSG, type Change, type Document, type Op, type Paragraph, type ReviewOpEnvelope } from "@cw/shared";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { WebSocket } from "ws";
import { createApp } from "../app";
import type { ServerEvent } from "../events";
import { AdminAuth, adminFromEnv } from "../admin/auth";
import { files } from "../isolate/pool";
import { MemoryChangeStore } from "../store/memoryStore";
import type { Principal } from "./access";
import { newApiToken } from "./apiToken";
import { authorizerFromEnv, signDocToken, tokenAuthorizer } from "./docToken";
import { ExportLinks } from "./exportLink";

const KEY = { kid: "k1", secret: "s".repeat(32) };
const PINNED = { kid: "k2", secret: "p".repeat(32), namespace: "pinned" };
const now = (): number => Math.floor(Date.now() / 1000);
const text = (t: string): Document =>
  ({
    section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
    blocks: [
      {
        kind: "paragraph", id: "p1", revision: 0,
        runs: [{ text: t, style: { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" } }],
        style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 },
      } as Paragraph,
    ],
  }) as Document;
const edit = (id: string = randomUUID(), userId = "mallory"): Change => ({
  id, docId: "", baseVersion: 0, siteId: "s", userId, origin: "typing", ts: Date.now(),
  ops: [{ type: "insertText", at: { blockId: "p1", offset: 0 }, text: "x" } as Op],
});
const thread = (id: string = randomUUID(), author = "mallory"): ReviewOpEnvelope => ({
  dependsOnSeq: 0,
  author: { id: author, firstName: "", lastName: "" },
  op: {
    type: "addThread",
    t: {
      id, status: "open",
      anchor: { start: { blockId: "p1", offset: 0 }, end: { blockId: "p1", offset: 1 } },
      comments: [{ id: `${id}-c`, author: { id: author, firstName: "", lastName: "" }, body: [], createdAt: 1 }],
    },
  },
});

const store = new MemoryChangeStore();
const events: ServerEvent[] = [];
const image = new TextEncoder().encode("image bytes");
let imageHash = "";
let docId = "";
let otherDoc = "";
let base = "";
let stop: () => Promise<void>;

const token = (over: Record<string, unknown> = {}, key: typeof KEY = KEY): string =>
  signDocToken(key, { sub: "ada", name: "Ada", doc: docId, role: "write", exp: now() + 300, ...over });
const call = (method: string, path: string, tok: string | null, body?: unknown): Promise<Response> =>
  fetch(base + path, {
    method,
    headers: { ...(tok ? { authorization: `Bearer ${tok}` } : {}), ...(body instanceof Uint8Array ? { "content-type": "image/png" } : body ? { "content-type": "application/json" } : {}) },
    ...(body ? { body: body instanceof Uint8Array ? new Uint8Array(body) : JSON.stringify(body) } : {}),
  });

beforeAll(async () => {
  imageHash = await mediaIdForBytes(image);
  docId = (await store.createDocument(serializeDocument(text("hello")))).docId;
  otherDoc = (await store.createDocument(serializeDocument(text("other")))).docId;
  await store.putMedia({ hash: imageHash, mime: "image/png", bytes: image });
  await store.linkMedia(docId, [imageHash]);
  const { app } = await createApp(store, { authorize: tokenAuthorizer([KEY, PINNED]), onEvent: (e) => void events.push(e) });
  await app.listen({ port: 0, host: "127.0.0.1" });
  base = `http://127.0.0.1:${(app.server.address() as AddressInfo).port}`;
  stop = () => app.close();
});
afterAll(() => stop());

/** [method, path, weakest role that may, body] */
const ROUTES: Array<[string, () => string, "read" | "comment" | "write", (() => unknown)?]> = [
  ["GET", () => `/docs/${docId}`, "read"],
  ["GET", () => `/docs/${docId}/changes`, "read"],
  ["GET", () => `/docs/${docId}/document`, "read"],
  ["GET", () => `/docs/${docId}/review`, "read"],
  ["GET", () => `/docs/${docId}/text`, "read"],
  ["GET", () => `/docs/${docId}/activity`, "read"],
  ["GET", () => `/docs/${docId}/export.docx`, "read"],
  ["GET", () => `/docs/${docId}/export.pdf`, "read"],
  ["GET", () => `/docs/${docId}/pages/1/image`, "read"],
  ["GET", () => `/docs/${docId}/media/${imageHash}`, "read"],
  ["POST", () => `/docs/${docId}/review/ops`, "comment", () => thread()],
  ["POST", () => `/docs/${docId}/changes`, "write", () => edit()],
  ["PUT", () => `/docs/${docId}/media/${imageHash}`, "write", () => image],
  ["GET", () => `/docs/${docId}/versions`, "read"],
  ["POST", () => `/docs/${docId}/versions`, "write", () => ({ name: "v" })],
  ["GET", () => `/docs/${docId}/versions/0/document`, "read"],
  ["POST", () => `/docs/${docId}/versions/0/restore`, "write"],
];

describe.each(ROUTES)("%s %s", (method, path, role, body) => {
  const status = async (tok: string | null): Promise<number> => (await call(method, path(), tok, body?.())).status;
  it("admits exactly the right tokens", async () => {
    expect(await status(null)).toBe(401);
    expect(await status("nonsense")).toBe(401);
    expect(await status(token({ exp: now() - 1 }))).toBe(401);
    expect(await status(token({}, { kid: "k1", secret: "wrong".repeat(8) }))).toBe(401);
    expect(await status(token({ doc: otherDoc }))).toBe(403);
    expect(await status(token({ ns: "elsewhere" }))).toBe(404);
    const roles = ["read", "comment", "write"] as const;
    for (const r of roles) {
      const ok = roles.indexOf(r) >= roles.indexOf(role);
      expect(await status(token({ role: r })), r).toBe(ok ? (path().endsWith("/versions") && method === "POST" ? 201 : 200) : 403);
    }
  }, 20_000);
});

describe("routes that must have a guard", () => {
  it("every /docs and /media route refuses an anonymous caller", async () => {
    const spec = (await (await fetch(`${base}/openapi.json`)).json()) as { paths: Record<string, Record<string, unknown>> };
    const seen: string[] = [];
    for (const [path, methods] of Object.entries(spec.paths)) {
      if (!/^\/(docs|media)/.test(path)) continue;
      for (const m of Object.keys(methods)) {
        const url = path.replace("{id}", docId).replace("{hash}", imageHash).replace("{version}", "0");
        const res = await call(m.toUpperCase(), url, null, m === "post" ? { version: 1, doc: {}, ...edit(), op: {}, name: "v" } : m === "put" ? image : undefined);
        expect(res.status, `${m} ${path}`).toBe(401);
        seen.push(path);
      }
    }
    expect(seen.length).toBe(ROUTES.length + 7); // + creating and copying, and the five for the backend only
    // The hash-only image routes exist on an open server only.
    expect((await call("GET", `/media/${imageHash}`, token())).status).toBe(404);
  });
});

describe("creating a document", () => {
  const body = (id?: string) => ({ snapshot: serializeDocument(text("new")), ...(id ? { docId: id } : {}), createdBy: "mallory", title: " Plan " });
  it("needs a write token for the id being created", async () => {
    const id = randomUUID();
    expect((await call("POST", "/docs", token(), body(id))).status).toBe(403);
    expect((await call("POST", "/docs", token({ doc: id, role: "comment" }), body(id))).status).toBe(403);
    expect((await call("POST", "/docs", token({ doc: id }), body())).status).toBe(403); // id not stated
    const res = await call("POST", "/docs", token({ doc: id }), body(id));
    expect(res.status).toBe(201);
    expect(await res.json()).toMatchObject({ docId: id });
    expect((await store.getActivity(id))!.createdBy).toBe("ada");
    expect(await store.getDocumentTitle(id)).toBe("Plan");
    expect((await call("POST", "/docs", token({ doc: id }), body(id))).status).toBe(409);
  });
});

describe("images", () => {
  it("rejects bytes that do not match the hash", async () => {
    const res = await call("PUT", `/docs/${docId}/media/${imageHash}`, token(), new TextEncoder().encode("something else"));
    expect(res.status).toBe(400);
  });
  it("is not readable through a document it was not stored for", async () => {
    expect((await call("GET", `/docs/${otherDoc}/media/${imageHash}`, token({ doc: otherDoc }))).status).toBe(404);
  });
  it("is served so that it cannot run as a page", async () => {
    const res = await call("GET", `/docs/${docId}/media/${imageHash}`, token());
    expect(res.headers.get("content-security-policy")).toContain("sandbox");
    expect(res.headers.get("x-content-type-options")).toBe("nosniff");
  });
});

describe("server-side credentials", () => {
  it("an API key opens its own namespace only", async () => {
    const key = async (ns: string): Promise<string> => {
      const { token: t, tokenHash, prefix } = newApiToken();
      await store.scoped(ns).createApiToken({ name: "n", tokenHash, prefix });
      return t;
    };
    expect((await call("GET", `/docs/${docId}`, await key("default"))).status).toBe(200);
    expect((await call("GET", `/docs/${docId}`, await key("elsewhere"))).status).toBe(404);
  });
  it("a dashboard admin token works", async () => {
    expect((await call("GET", `/docs/${docId}`, new AdminAuth(adminFromEnv(process.env)).issueToken("admin").token)).status).toBe(200);
  });
});

describe("an export", () => {
  it("can have any title", async () => {
    const title = 'Łódź "Їжак"\n山 🎓';
    const { docId: id } = await store.createDocument(serializeDocument(text("x")), { title });
    for (const format of ["docx", "pdf"]) {
      const res = await call("GET", `/docs/${id}/export.${format}`, token({ doc: id }));
      expect(res.status).toBe(200);
      expect(decodeURIComponent(res.headers.get("content-disposition")!.split("filename*=UTF-8''")[1]!)).toBe(`Łódź _Їжак_山 🎓.${format}`);
    }
  });
  it("says what could not be written, by code", async () => {
    const image = { kind: "image", id: "i", revision: 0, src: "", mediaId: "f".repeat(64), widthPx: 10, heightPx: 10, align: "left" } as const;
    const doc = text("x");
    const { docId: id } = await store.createDocument(serializeDocument({ ...doc, blocks: [...doc.blocks, image] }));
    const warned = async (d: string): Promise<string | null> => (await call("GET", `/docs/${d}/export.docx`, token({ doc: d }))).headers.get("x-export-warnings");
    expect(await warned(id)).toContain("image");
    expect(await warned(docId)).toBeNull();
  });
});

describe("export links", () => {
  it("work without a credential until altered, for that document and format only", async () => {
    const link = new ExportLinks(adminFromEnv(process.env).tokenSecret, base).sign("default", docId, "docx");
    expect((await fetch(link)).status).toBe(200);
    // Whoever has the link gets the document, not what was said about it.
    expect((await fetch(`${link}&tracked=accept`)).status).toBe(200);
    expect((await fetch(`${link}&tracked=keep`)).status).toBe(403);
    expect((await call("GET", `/docs/${docId}/export.docx?tracked=keep`, token({ role: "read" }))).status).toBe(200);
    // Both together: a credential for this document counts, any other leaves it at the link.
    const { token: key, tokenHash, prefix } = newApiToken();
    await store.createApiToken({ name: "k", tokenHash, prefix });
    const both = (tok: string): Promise<Response> => fetch(`${link}&tracked=keep`, { headers: { authorization: `Bearer ${tok}` } });
    for (const good of [token({ role: "read" }), key]) expect((await both(good)).status).toBe(200);
    for (const other of [token({ doc: otherDoc }), "nonsense"]) {
      expect((await both(other)).status).toBe(403);
      expect((await fetch(link, { headers: { authorization: `Bearer ${other}` } })).status).toBe(200);
    }
    for (const bad of [
      link.replace(docId, otherDoc),
      link.replace("export.docx", "export.pdf"),
      link.replace("ns=default", "ns=elsewhere"),
      link.replace(/expires=\d+/, `expires=${Date.now() + 1e9}`),
      link.replace("/export.docx", "/document"),
      link.replace("/export.docx", "/pages/1/image"),
    ]) {
      expect((await fetch(bad)).status, bad).toBe(401);
    }
  });
});

describe("tokens", () => {
  const status = async (t: string): Promise<number> => (await call("GET", `/docs/${docId}`, t)).status;
  it("pins a key to its namespace", async () => {
    expect(await status(token({ ns: "default" }, PINNED))).toBe(401); // claims another namespace
    expect(await status(token({}, PINNED))).toBe(404); // valid, but in "pinned"
  });
  it("refuses other algorithms, far-off expiries and incomplete claims", async () => {
    const [, payload] = token().split(".");
    const none = `${Buffer.from('{"alg":"none"}').toString("base64url")}.${payload}.`;
    expect(await status(none)).toBe(401);
    expect(await status(`${none}AAAA`)).toBe(401);
    expect(await status(token({ exp: now() + 48 * 3600 }))).toBe(401);
    for (const missing of ["sub", "doc", "role", "exp"]) expect(await status(token({ [missing]: undefined })), missing).toBe(401);
    expect(await status(token({ role: "admin" }))).toBe(401);
    expect(await status(token({ role: "constructor" }))).toBe(401);
  });
});

describe("AUTH_MODE", () => {
  it("must be chosen in production, and token mode needs a strong secret", () => {
    expect(() => authorizerFromEnv({ NODE_ENV: "production" })).toThrow("must be set in production");
    expect(() => authorizerFromEnv({ AUTH_MODE: "opne" })).toThrow("must be");
    expect(() => authorizerFromEnv({ AUTH_MODE: "token" })).toThrow("AUTH_SECRET");
    expect(() => authorizerFromEnv({ AUTH_MODE: "token", AUTH_SECRET: "short" })).toThrow("32");
    expect(authorizerFromEnv({ NODE_ENV: "production", AUTH_MODE: "open" })).toBeNull();
    const authorize = authorizerFromEnv({ AUTH_MODE: "token", AUTH_SECRET: KEY.secret })!;
    // Some libraries put their own kid in the header; with a single secret it means nothing.
    expect(authorize({ token: token(), docId, headers: {}, method: "GET", route: "/docs/:id", url: "/" })).toMatchObject({ role: "write", user: { id: "ada" } });
  });
});

// ---- the socket -------------------------------------------------------------

type Msg = Record<string, unknown> & { type: string };
const opened: WebSocket[] = [];
afterAll(() => opened.forEach((w) => w.terminate()));
const connect = async (doc: string, url = base) => {
  const ws = new WebSocket(`${url.replace("http", "ws")}/ws?doc=${doc}`);
  opened.push(ws);
  const msgs: Msg[] = [];
  const waiters: Array<() => void> = [];
  let closed: number | null = null;
  ws.on("message", (d) => (msgs.push(JSON.parse(String(d)) as Msg), waiters.splice(0).forEach((w) => w())));
  ws.on("close", (code) => ((closed = code), waiters.splice(0).forEach((w) => w())));
  await new Promise((r) => ws.on("open", r));
  const until = async <T>(get: () => T | undefined | null | false): Promise<T> => {
    for (;;) {
      const v = get();
      if (v) return v;
      await new Promise<void>((r, reject) => {
        const t = setTimeout(() => reject(new Error(`timed out; got ${JSON.stringify(msgs)}, closed ${closed}`)), 4000); // the shortest token lives for up to 2 s
        waiters.push(() => (clearTimeout(t), r()));
      });
    }
  };
  return {
    ws, msgs,
    send: (m: object) => ws.send(JSON.stringify(m)),
    hello: (tok?: string) => ws.send(JSON.stringify({ type: WS_MSG.Hello, siteId: randomUUID(), user: { id: "mallory", firstName: "M", lastName: "" }, token: tok })),
    next: (type: string) => until(() => msgs.find((m) => m.type === type)),
    closeCode: () => until(() => closed),
  };
};

describe("/ws", () => {
  it("closes a connection whose first token is not good enough", async () => {
    const cases: Array<[string | undefined, number]> = [
      [undefined, WS_CLOSE.Unauthorized],
      [token({ exp: now() - 1 }), WS_CLOSE.Unauthorized],
      [token({ doc: otherDoc }), WS_CLOSE.Forbidden],
      [token({ ns: "elsewhere" }), WS_CLOSE.NotFound],
    ];
    for (const [tok, code] of cases) {
      const c = await connect(docId);
      c.hello(tok);
      expect(await c.closeCode()).toBe(code);
      expect(c.msgs).toEqual([]);
    }
  });

  it("sends nothing to, and accepts nothing from, a connection that has not said hello", async () => {
    const [stranger, writer] = [await connect(docId), await connect(docId)];
    writer.hello(token());
    await writer.next(WS_MSG.Ready);
    const change = edit();
    writer.send({ type: WS_MSG.Submit, change });
    await writer.next(WS_MSG.Change);
    const head = await store.getHead(docId);
    stranger.send({ type: WS_MSG.Submit, change: edit() });
    expect(await stranger.closeCode()).toBe(WS_CLOSE.Unauthorized);
    expect(stranger.msgs).toEqual([]);
    expect(await store.getHead(docId)).toBe(head);
  });

  it("enforces the role on each message", async () => {
    const reader = await connect(docId);
    reader.hello(token({ role: "read" }));
    expect(await reader.next(WS_MSG.Ready)).toMatchObject({ role: "read", seen: true });
    const [head, reviews] = [await store.getHead(docId), (await store.getReviewOps(docId)).length];
    const change = edit();
    reader.send({ type: WS_MSG.Submit, change });
    expect(await reader.next(WS_MSG.Error)).toMatchObject({ code: 403, changeId: change.id });
    reader.send({ type: WS_MSG.Review, review: thread() });

    const commenter = await connect(docId);
    commenter.hello(token({ role: "comment", sub: "carl" }));
    await commenter.next(WS_MSG.Ready);
    commenter.send({ type: WS_MSG.Submit, change: edit() });
    expect(await commenter.next(WS_MSG.Error)).toMatchObject({ code: 403 });
    commenter.send({ type: WS_MSG.Review, review: thread("by-carl") });
    await reader.next(WS_MSG.Review);
    expect(await store.getHead(docId)).toBe(head);
    expect(await store.getReviewOps(docId)).toHaveLength(reviews + 1); // only the commenter's
  });

  it("attributes edits, comments and presence to the token, whatever the client claims", async () => {
    const [a, b] = [await connect(docId), await connect(docId)];
    b.hello(token({ sub: "bea", given_name: "Bea", family_name: "Ng" }));
    await b.next(WS_MSG.Ready);
    a.hello(token());
    expect(await b.next(WS_MSG.Presence)).toMatchObject({ user: { id: "ada", firstName: "Ada" } });
    a.send({ type: WS_MSG.Submit, change: edit() });
    expect(await b.next(WS_MSG.Change)).toMatchObject({ change: { userId: "ada" } });
    a.send({ type: WS_MSG.Review, review: thread() });
    expect(await b.next(WS_MSG.Review)).toMatchObject({
      review: { author: { id: "ada" }, op: { t: { comments: [{ author: { id: "ada" } }] } } },
    });
  });

  it("closes when the token expires, unless it is refreshed for the same user", async () => {
    // exp has whole-second resolution, so this one lives between 1 and 2 seconds.
    const brief = (): string => token({ exp: now() + 2 });
    const [lapsed, renewed, swapped] = [await connect(docId), await connect(docId), await connect(docId)];
    for (const c of [lapsed, renewed, swapped]) {
      c.hello(brief());
      const ready = await c.next(WS_MSG.Ready);
      expect(ready.expiresAt).toBeTypeOf("number");
      expect(Math.abs(Number(ready.expiresAt) - Date.now() - Number(ready.expiresIn))).toBeLessThan(5000);
    }
    renewed.send({ type: WS_MSG.Auth, token: token() });
    swapped.send({ type: WS_MSG.Auth, token: token({ sub: "someone-else" }) });
    expect(await swapped.closeCode()).toBe(WS_CLOSE.Forbidden);
    expect(await lapsed.closeCode()).toBe(WS_CLOSE.Unauthorized);
    expect(renewed.ws.readyState).toBe(WebSocket.OPEN);
  });

  it("survives malformed messages and keeps serving", async () => {
    const c = await connect(docId);
    c.hello(token());
    await c.next(WS_MSG.Ready);
    c.ws.send("not json");
    c.ws.send("null");
    const broken = { ...edit(), ops: null };
    c.send({ type: WS_MSG.Submit, change: { ...broken, baseVersion: 0 } });
    expect(await c.next(WS_MSG.Error)).toMatchObject({ changeId: broken.id });
    c.send({ type: WS_MSG.Submit, change: edit() });
    await c.next(WS_MSG.Change);
  });
});

describe("comment authorship", () => {
  it("lets a commenter change only their own comments, and keeps a restored comment's author", async () => {
    const post = (sub: string, role: string, env: ReviewOpEnvelope) => call("POST", `/docs/${docId}/review/ops`, token({ sub, role }), env);
    expect((await post("ada", "write", thread("t-ada", "ada"))).status).toBe(200);
    const by = (op: ReviewOpEnvelope["op"]): ReviewOpEnvelope => ({ dependsOnSeq: 0, op });
    const changes: ReviewOpEnvelope[] = [
      by({ type: "removeThread", id: "t-ada" }),
      by({ type: "removeComment", threadId: "t-ada", commentId: "t-ada-c" }),
      by({ type: "editComment", threadId: "t-ada", commentId: "t-ada-c", body: [] }),
      thread("t-ada", "carl"), // overwrite by reusing the id
    ];
    for (const env of changes) expect((await post("carl", "comment", env)).status, env.op.type).toBe(403);
    expect((await post("carl", "comment", by({ type: "removeSuggestion", id: "s" }))).status).toBe(403);
    expect((await post("carl", "comment", by({ type: "setThreadStatus", threadId: "t-ada", status: "resolved" }))).status).toBe(200);

    // Bea, a writer, deletes Ada's thread and then undoes that.
    expect((await post("bea", "write", by({ type: "removeThread", id: "t-ada" }))).status).toBe(200);
    expect((await post("bea", "write", thread("t-ada", "ada"))).status).toBe(200);
    const last = (await store.getReviewOps(docId)).at(-1)!;
    expect(last).toMatchObject({ author: { id: "bea" }, op: { t: { comments: [{ author: { id: "ada" } }] } } });
    // Claiming someone else wrote a brand new comment does not work.
    expect((await post("bea", "write", thread("t-new", "ada"))).status).toBe(200);
    expect((await store.getReviewOps(docId)).at(-1)).toMatchObject({ op: { t: { comments: [{ author: { id: "bea" } }] } } });
  });

  it("leaves a pasted copy of a comment to who wrote it, with what they wrote", async () => {
    const post = (sub: string, role: string, op: ReviewOpEnvelope["op"]) => call("POST", `/docs/${docId}/review/ops`, token({ sub, role }), { dependsOnSeq: 0, op });
    const last = async () => (await store.getReviewOps(docId)).at(-1)!.op;
    const user = (id: string) => ({ id, firstName: "", lastName: "" });
    const { t } = thread("t-first", "ada").op as Extract<ReviewOpEnvelope["op"], { type: "addThread" }>;
    const said = (words: string) => [{ text: words, style: {} as never }];
    await post("ada", "write", { type: "addThread", t: { ...t, comments: [{ ...t.comments[0]!, body: said("Ada's words") }] } });
    const copy = (id: string, copyOf: string): ReviewOpEnvelope["op"] => ({ type: "addThread", t: { ...t, id, comments: [{ id: `${id}-c`, copyOf, author: user("ada"), body: said("other words"), createdAt: 9 }] } });
    expect((await post("bea", "write", copy("t-copy", "t-first-c"))).status).toBe(200);
    expect(await last()).toMatchObject({ t: { comments: [{ id: "t-copy-c", author: { id: "ada" }, body: [{ text: "Ada's words" }], createdAt: 1 }] } });
    await post("bea", "write", copy("t-copy2", "t-copy-c")); // a copy of the copy
    expect(await last()).toMatchObject({ t: { comments: [{ id: "t-copy2-c", author: { id: "ada" }, body: [{ text: "Ada's words" }] }] } });
    await post("bea", "write", copy("t-lie", "nothing"));
    expect(await last()).toMatchObject({ t: { comments: [{ author: { id: "bea" } }] } });
    await post("carl", "comment", copy("t-carl", "t-first-c")); // who can't write can't paste
    expect(await last()).toMatchObject({ t: { comments: [{ author: { id: "carl" } }] } });

    // Also one's own, which nobody is told of: it can't say something new.
    await post("ada", "write", copy("t-own", "t-first-c"));
    expect(await last()).toMatchObject({ t: { comments: [{ copyOf: "t-first-c", body: [{ text: "Ada's words" }] }] } });
    await post("bea", "write", copy("t-lie2", "nothing"));
    expect(JSON.stringify(await last())).not.toContain("copyOf");
  });

  it("takes nobody's word for who suggested something", async () => {
    const head = (await store.getHead(docId))!; // a version was restored since the first
    const post = async (sub: string, op: ReviewOpEnvelope["op"]) => expect((await call("POST", `/docs/${docId}/review/ops`, token({ sub, role: "write" }), { dependsOnSeq: head, op })).status).toBe(200);
    const by = async () => ((await store.getReviewOps(docId)).at(-1)!.op as Extract<ReviewOpEnvelope["op"], { type: "addSuggestion" }>).s.author.id;
    const at = { blockId: "b", offset: 0 };
    const suggestion = (id: string, more: object = {}): ReviewOpEnvelope["op"] => ({ type: "addSuggestion", s: { id, kind: "delete", anchor: { start: at, end: { ...at, offset: 2 } }, author: { id: "ada", firstName: "", lastName: "" }, createdAt: 1, ...more } as never });
    await post("ada", suggestion("s-first"));
    await post("bea", suggestion("s-copy", { copyOf: "s-first" }));
    expect(await by()).toBe("bea");
    // It comes back where text that was cut is pasted, or by an undo, but as nothing else.
    await post("bea", { type: "removeSuggestion", id: "s-first" });
    await post("bea", suggestion("s-first", { anchor: { start: { blockId: "c", offset: 0 }, end: { blockId: "c", offset: 2 } } }));
    expect(await by()).toBe("ada");
    await post("bea", suggestion("s-first", { kind: "insert" }));
    expect(await by()).toBe("bea");
  });
});

describe("guests", () => {
  const guest = (n: string, over: object = {}): string => token({ sub: `guest:${n}`, name: "", role: "comment", ...over });
  const post = (tok: string, op: ReviewOpEnvelope["op"], id = docId) => call("POST", `/docs/${id}/review/ops`, tok, { dependsOnSeq: 0, op });

  it("are told apart by their id, not by their name", async () => {
    expect((await post(guest("1"), thread("t-g", "ada").op)).status).toBe(200);
    expect((await store.getReviewOps(docId)).at(-1)).toMatchObject({ author: { id: "guest:1", firstName: "" }, op: { t: { comments: [{ author: { id: "guest:1", firstName: "" } }] } } });
    const reword: ReviewOpEnvelope["op"] = { type: "editComment", threadId: "t-g", commentId: "t-g-c", body: [] };
    expect((await post(guest("2"), reword)).status).toBe(403);
    expect((await post(guest("1"), reword)).status).toBe(200);
  });

  it("can't touch the comments a document was created with", async () => {
    const { t } = thread("t-file", "word:Zoe").op as Extract<ReviewOpEnvelope["op"], { type: "addThread" }>;
    const { docId: id } = await store.createDocument(serializeDocument(text("hello")), { review: { docId: "", baseVersion: 0, suggestions: [], threads: [t] } });
    const tok = guest("1", { doc: id });
    const ops: ReviewOpEnvelope["op"][] = [
      { type: "editComment", threadId: "t-file", commentId: "t-file-c", body: [] },
      { type: "removeComment", threadId: "t-file", commentId: "t-file-c" },
      { type: "removeThread", id: "t-file" },
      { type: "addThread", t },
    ];
    for (const op of ops) expect((await post(tok, op, id)).status, op.type).toBe(403);
    // Somebody who may delete it, and then undoes that, doesn't become its author.
    const writer = token({ doc: id, sub: "bea" });
    expect((await post(writer, ops[2]!, id)).status).toBe(200);
    expect((await post(writer, ops[3]!, id)).status).toBe(200);
    expect((await store.getReviewOps(id)).at(-1)).toMatchObject({ op: { t: { comments: [{ author: { id: "word:Zoe" } }] } } });
  });

  it("don't fill the list of users, unless they get to write", async () => {
    const known: string[] = [];
    const upsert = store.upsertUser.bind(store);
    store.upsertUser = async (u) => (known.push(u.id), upsert(u));
    try {
      const visit = async (tok: string) => {
        const c = await connect(docId);
        c.hello(tok);
        await c.next(WS_MSG.Ready);
        return c;
      };
      const promoted = await visit(guest("3"));
      const reader = await visit(guest("4", { role: "read" }));
      const writer = await visit(token({ sub: "bea" }));
      await expect.poll(() => known).toEqual(["bea"]);
      promoted.send({ type: WS_MSG.Auth, token: guest("3", { role: "write" }) });
      await expect.poll(() => known).toEqual(["bea", "guest:3"]);
      for (const c of [promoted, reader, writer]) c.ws.close();
    } finally {
      store.upsertUser = upsert;
    }
  });
});

describe("other people's words", () => {
  const op = (o: ReviewOpEnvelope["op"]): ReviewOpEnvelope => ({ dependsOnSeq: 0, op: o });
  const reply = (id: string, text: string): ReviewOpEnvelope["op"] => ({
    type: "addComment", threadId: "t-mix",
    c: { id, author: { id: "x", firstName: "", lastName: "" }, body: [{ text, style: {} as never }], createdAt: 1 },
  });
  const post = async (sub: string, role: string, o: ReviewOpEnvelope["op"]): Promise<number> =>
    (await call("POST", `/docs/${docId}/review/ops`, token({ sub, role }), op(o))).status;

  it("a commenter can't take replies away with their own thread", async () => {
    const mine = thread("t-mix", "carl").op as Extract<ReviewOpEnvelope["op"], { type: "addThread" }>;
    expect(await post("carl", "comment", mine)).toBe(200);
    expect(await post("carl", "comment", mine)).toBe(200); // still only theirs
    expect(await post("bea", "comment", reply("by-bea", "Bea's view"))).toBe(200);
    expect(await post("carl", "comment", { type: "removeThread", id: "t-mix" })).toBe(403);
    expect(await post("carl", "comment", mine)).toBe(403); // would leave out the reply
    expect(await post("carl", "comment", { type: "removeComment", threadId: "t-mix", commentId: "by-bea" })).toBe(403);
    expect(await post("bea", "comment", { type: "removeComment", threadId: "t-mix", commentId: "by-bea" })).toBe(200);
    expect(await post("carl", "comment", { type: "removeThread", id: "t-mix" })).toBe(200);
  });

  it("a writer can restore somebody's comment but not reword it", async () => {
    expect(await post("ada", "write", { type: "editComment", threadId: "t-mix", commentId: "by-bea", body: [] })).toBe(403);
    // Not into a thread that is gone, but once that is back.
    expect(await post("ada", "write", reply("by-bea", "Bea's view"))).toBe(409);
    expect(await post("carl", "comment", thread("t-mix", "carl").op)).toBe(200);
    const forged = { ...reply("by-bea", "I agree with Ada"), c: { ...(reply("by-bea", "I agree with Ada") as never as { c: object }).c, author: { id: "bea", firstName: "", lastName: "" } } };
    expect(await post("ada", "write", forged as ReviewOpEnvelope["op"])).toBe(200);
    expect((await store.getReviewOps(docId)).at(-1)).toMatchObject({ op: { c: { author: { id: "bea" }, body: [{ text: "Bea's view" }] } } });
  });

  it("an anchor can't refer to a version that doesn't exist yet", async () => {
    await call("POST", `/docs/${docId}/review/ops`, token(), { ...thread(), dependsOnSeq: 10_000 });
    expect((await store.getReviewOps(docId)).at(-1)!.dependsOnSeq).toBe(await store.getHead(docId));
  });
});

describe("sending something twice", () => {
  it("a review op resent after a lost confirmation is confirmed, not announced again", async () => {
    const [sender, other] = [await connect(docId), await connect(docId)];
    for (const c of [sender, other]) {
      c.hello(token());
      await c.next(WS_MSG.Ready);
    }
    const review = { ...thread(), id: "resent" };
    sender.send({ type: WS_MSG.Review, review });
    sender.send({ type: WS_MSG.Review, review });
    const change = edit();
    sender.send({ type: WS_MSG.Submit, change });
    sender.send({ type: WS_MSG.Submit, change });
    sender.send({ type: WS_MSG.Submit, change: edit("last") });
    for (const c of [sender, other]) while (!c.msgs.some((m) => (m.change as Change | undefined)?.id === "last")) await new Promise((r) => setTimeout(r, 5));
    const count = (c: typeof other, type: string, id?: string): number => c.msgs.filter((m) => m.type === type && (!id || (m.change as Change).id === id)).length;
    expect(count(sender, WS_MSG.ReviewAck)).toBe(2);
    expect(count(other, WS_MSG.Review)).toBe(1);
    expect([count(sender, WS_MSG.Change, change.id), count(other, WS_MSG.Change, change.id)]).toEqual([2, 1]);
  });
});

describe("a comment that was deleted", () => {
  type Op = ReviewOpEnvelope["op"];
  const said = { id: "late", author: { id: "bea", firstName: "", lastName: "" }, body: [{ text: "My view", style: {} as never }], createdAt: 1 };
  const reply: Op = { type: "addComment", threadId: "t-del", c: said };
  const onIt: [string, Op][] = [
    ["a reply", reply],
    ["another text", { type: "editComment", threadId: "t-del", commentId: "t-del-c", body: said.body }],
    ["resolving it", { type: "setThreadStatus", threadId: "t-del", status: "resolved" }],
    ["reopening it", { type: "setThreadStatus", threadId: "t-del", status: "open" }],
  ];
  const as = (role: string | null, doc: string) => async (op: Op, id?: string) => {
    const res = await call("POST", `/docs/${doc}/review/ops`, role ? token({ doc, sub: "bea", role }) : key.token, { dependsOnSeq: 0, op, ...(id ? { id } : {}) });
    return [res.status, ((await res.json()) as { error?: string }).error];
  };
  const key = newApiToken();
  beforeAll(async () => void (await store.createApiToken({ name: "k", tokenHash: key.tokenHash, prefix: key.prefix })));
  const gone = [409, "This comment was deleted."];
  const fresh = async (): Promise<string> => (await store.createDocument(serializeDocument(text("hello")))).docId;

  it.each([["writer", "write"], ["commenter", "comment"], ["backend", null]])("refuses what a %s adds to it, and confirms that it is deleted", async (_who, role) => {
    const doc = await fresh();
    const post = as(role, doc);
    const { op } = thread("t-del", "bea");
    for (const [what, op] of onIt) expect(await post(op), what).toEqual(gone);
    expect((await post(op))[0]).toBe(200);
    for (const [what, op] of onIt) expect((await post(op))[0], what).toBe(200);
    const remove: Op = { type: "removeThread", id: "t-del" };
    const writer = as("write", doc);
    expect((await writer({ type: "removeComment", threadId: "t-del", commentId: "t-del-c" }))[0]).toBe(200);
    expect(await writer(onIt[1]![1])).toEqual(gone); // that one comment
    expect((await writer(remove))[0]).toBe(200);
    const stored = (await store.getReviewOps(doc)).length;
    for (const [what, op] of onIt) expect(await post(op), what).toEqual(gone);
    expect((await store.getReviewOps(doc)).length).toBe(stored);
    for (const op of [remove, { type: "removeComment", threadId: "t-del", commentId: "late" }, { type: "removeSuggestion", id: "none" }] as Op[]) expect((await writer(op))[0], op.type).toBe(200);
  });

  it("confirms what was stored before it was deleted, when that comes again", async () => {
    const doc = await fresh();
    const post = as("comment", doc);
    expect((await post(thread("t-del", "bea").op, "first"))[0]).toBe(200);
    for (const [i, [, op]] of onIt.entries()) expect((await post(op, `op${i}`))[0]).toBe(200);
    expect((await as("write", doc)({ type: "removeThread", id: "t-del" }))[0]).toBe(200);
    const stored = (await store.getReviewOps(doc)).length;
    for (const [i, [what, op]] of onIt.entries()) expect((await post(op, `op${i}`))[0], what).toBe(200);
    expect((await store.getReviewOps(doc)).length).toBe(stored);
    expect(await post(reply, "another")).toEqual(gone);
  });

  it("doesn't get a reply that arrives while it is being deleted", async () => {
    const doc = await fresh();
    const post = as("write", doc);
    await post(thread("t-del", "bea").op);
    const [removed, replied] = await Promise.all([post({ type: "removeThread", id: "t-del" }), post(reply)]);
    const log = (await store.getReviewOps(doc)).map((o) => o.op.type);
    expect(removed[0]).toBe(200);
    // Whichever came first.
    if (replied[0] === 200) expect(log).toEqual(["addThread", "addComment", "removeThread"]);
    else expect([replied, log]).toEqual([gone, ["addThread", "removeThread"]]);
  });
});

describe("the trash", () => {
  it("is for the host's backend only, and disconnects whoever is in the document", async () => {
    const id = (await store.createDocument(serializeDocument(text("doomed")))).docId;
    const { token: key, tokenHash, prefix } = newApiToken();
    await store.createApiToken({ name: "k", tokenHash, prefix });
    const other = newApiToken();
    await store.scoped("elsewhere").createApiToken({ name: "k", tokenHash: other.tokenHash, prefix: other.prefix });

    const c = await connect(id);
    c.hello(token({ doc: id }));
    await c.next(WS_MSG.Ready);
    expect((await call("DELETE", `/docs/${id}`, token({ doc: id }))).status).toBe(401); // a writer is not the owner
    expect((await call("DELETE", `/docs/${id}`, null)).status).toBe(401);
    expect((await call("DELETE", `/docs/${id}`, other.token)).status).toBe(404);

    expect((await call("DELETE", `/docs/${id}`, key)).status).toBe(200);
    expect(await c.closeCode()).toBe(WS_CLOSE.NotFound);
    expect((await call("GET", `/docs/${id}`, token({ doc: id }))).status).toBe(404);
    expect((await call("GET", `/docs/${id}/export.docx`, key)).status).toBe(404);
    expect((await call("POST", `/docs/${id}/restore`, token({ doc: id }))).status).toBe(401);
    expect((await call("POST", `/docs/${id}/restore`, key)).status).toBe(200);
    expect((await call("GET", `/docs/${id}`, token({ doc: id }))).status).toBe(200);
    expect((await call("DELETE", `/docs/${id}?permanent=true`, key)).status).toBe(200);
    expect((await call("POST", `/docs/${id}/restore`, key)).status).toBe(404);
    const about = events.filter((e) => e.docId === id).map((e) => e.type);
    expect(about).toEqual(["session.opened", "document.trashed", "session.closed", "document.restored", "document.deleted"]);
  });
});

describe("an empty document", () => {
  it("needs nothing but an id and a title, and can be edited and exported", async () => {
    const id = randomUUID();
    const tok = token({ doc: id });
    expect((await call("POST", "/docs", tok, { docId: id, title: "Offer", page: "a4" })).status).toBe(201);
    const { doc } = (await (await call("GET", `/docs/${id}/document`, tok)).json()) as { doc: Document };
    expect(doc.section.pageWidthPx).toBe(794);
    const p = doc.blocks[0] as Paragraph;
    await call("POST", `/docs/${id}/changes`, tok, { ...edit(), ops: [{ type: "insertText", at: { blockId: p.id, offset: 0 }, text: "Dear Ada" }] });
    const now = (await (await call("GET", `/docs/${id}/document`, tok)).json()) as { doc: Document };
    expect((now.doc.blocks[0] as Paragraph).runs.map((r) => r.text).join("")).toBe("Dear Ada");
    for (const format of ["docx", "pdf"]) expect((await call("GET", `/docs/${id}/export.${format}`, tok)).status).toBe(200);
  });
  it("is not what broken input turns into", async () => {
    const id = randomUUID();
    for (const snapshot of [{}, { doc: {} }, { version: 1, doc: { blocks: "x" } }]) {
      expect((await call("POST", "/docs", token({ doc: id }), { docId: id, snapshot })).status).toBe(400);
    }
    expect((await call("GET", `/docs/${id}`, token({ doc: id }))).status).toBe(404);
  });
});

describe("events", () => {
  it("tell who had what open, for how long, and what was made", async () => {
    const id = randomUUID();
    expect((await call("POST", "/docs", token({ doc: id }), { docId: id, snapshot: serializeDocument(text("m")) })).status).toBe(201);
    for (let i = 0; i < 2; i++) await call("PUT", `/docs/${id}/media/${imageHash}`, token({ doc: id, ns: "metered" }), image);
    await call("PUT", `/docs/${id}/media/${await mediaIdForBytes(new Uint8Array([1, 2]))}`, token({ doc: id }), new Uint8Array([1, 2]));
    const c = await connect(id);
    c.hello(token({ doc: id }));
    await c.next(WS_MSG.Ready);
    const change = edit();
    for (const e of [change, change, edit()]) c.send({ type: WS_MSG.Submit, change: e });
    while (c.msgs.filter((m) => m.type === WS_MSG.Change).length < 3) await new Promise((r) => setTimeout(r, 5));
    const docx = await (await call("GET", `/docs/${id}/export.docx`, token({ doc: id }))).arrayBuffer();
    c.ws.close();
    const about = (): ServerEvent[] => events.filter((e) => e.docId === id);
    while (!about().some((e) => e.type === "session.closed")) await new Promise((r) => setTimeout(r, 5));

    expect(about()).toMatchObject([
      { type: "document.created", namespace: "default", userId: "ada" },
      { type: "media.stored", bytes: 2 },
      { type: "session.opened", userId: "ada", role: "write" },
      { type: "export.completed", format: "docx", bytes: docx.byteLength },
      { type: "session.closed", userId: "ada", changes: 2 }, // the resend does not count
    ]);
    const [opened, closed] = about().filter((e) => e.type.startsWith("session.")) as Array<ServerEvent & { sessionId: string }>;
    expect(opened!.sessionId).toBe(closed!.sessionId);
    expect(new Set(events.map((e) => e.id)).size).toBe(events.length);
  });
});

describe("restrict", () => {
  it("has the last word on tokens, API keys and download links, over HTTP and sockets", async () => {
    const mem = new MemoryChangeStore();
    const { docId: id } = await mem.scoped("ns").createDocument(serializeDocument(text("x")));
    const { token: key, tokenHash, prefix } = newApiToken();
    await mem.scoped("ns").createApiToken({ name: "k", tokenHash, prefix });
    let verdict: "pass" | "read" | "refuse" | "limit" = "pass";
    const asked: string[] = [];
    const { app } = await createApp(mem, {
      authorize: tokenAuthorizer([KEY]), linkSecret: "l".repeat(32),
      restrict: (p, c) => {
        asked.push(`${c.method} ${c.url.split("?")[0]}`);
        expect(p.namespace).toBe("ns");
        if (verdict === "limit") throw Object.assign(new Error("slow down"), { statusCode: 429 });
        return verdict === "refuse" ? null : verdict === "read" ? { ...p, role: "read" } : p;
      },
    });
    await app.listen({ port: 0, host: "127.0.0.1" });
    const url = `http://127.0.0.1:${(app.server.address() as AddressInfo).port}`;
    const tok = token({ doc: id, ns: "ns" });
    const link = new URL(new ExportLinks("l".repeat(32), url).sign("ns", id, "docx"));
    const outcome = async (): Promise<unknown[]> => {
      const http = async (path: string, t?: string, method = "GET"): Promise<number> =>
        (await fetch(url + path, { method, headers: { ...(t ? { authorization: `Bearer ${t}` } : {}), "content-type": "application/json" }, ...(method === "POST" ? { body: JSON.stringify({ name: "v" }) } : {}) })).status;
      const c = await connect(id, url);
      c.hello(tok);
      const got = await Promise.race([c.next(WS_MSG.Ready).then((m) => (m as unknown as { role: string }).role), c.closeCode()]);
      c.ws.close();
      return [await http(`/docs/${id}`, tok), await http(`/docs/${id}/versions`, key, "POST"), await http(link.pathname + link.search), got];
    };
    expect(await outcome()).toEqual([200, 201, 200, "write"]);
    expect(asked).toContain("GET /ws");
    verdict = "read";
    expect(await outcome()).toEqual([200, 403, 200, "read"]);
    verdict = "refuse";
    expect(await outcome()).toEqual([401, 401, 401, WS_CLOSE.Unauthorized]);
    verdict = "limit";
    expect(await outcome()).toEqual([429, 429, 429, 1013]);
    await app.close();
  });

  it("reaches those who are connected already, but a failing check doesn't", async () => {
    const mem = new MemoryChangeStore();
    const { docId: id } = await mem.scoped("ns").createDocument(serializeDocument(text("x")));
    const { token: key, tokenHash, prefix } = newApiToken();
    const { id: keyId } = await mem.scoped("ns").createApiToken({ name: "k", tokenHash, prefix });
    const told: ServerEvent[] = [];
    let verdict: "pass" | "read" | "fail" = "pass";
    const seen: { route: string; recheck?: true | undefined }[] = [];
    const { app } = await createApp(mem, {
      authorize: tokenAuthorizer([KEY]), linkSecret: "l".repeat(32), recheckMs: 20,
      onEvent: (e) => void told.push(e),
      restrict: (p, { route, recheck }) => {
        seen.push({ route, recheck });
        if (verdict === "fail") throw new Error("the database is away");
        return verdict === "read" ? { ...p, role: "read" } : p;
      },
    });
    await app.listen({ port: 0, host: "127.0.0.1" });
    const url = `http://127.0.0.1:${(app.server.address() as AddressInfo).port}`;
    const [byKey, byToken] = [await connect(id, url), await connect(id, url)];
    byKey.hello(key);
    byToken.hello(token({ doc: id, ns: "ns" }));
    for (const c of [byKey, byToken]) await c.next(WS_MSG.Ready);
    expect(seen[0]).toEqual({ route: "/ws", recheck: undefined });

    verdict = "fail";
    await new Promise((r) => setTimeout(r, 80));
    expect(byToken.ws.readyState).toBe(1);

    verdict = "read";
    while (byToken.msgs.filter((m) => m.type === WS_MSG.Ready).length < 2) await new Promise((r) => setTimeout(r, 5));
    expect(byToken.msgs.filter((m) => m.type === WS_MSG.Ready).at(-1)).toMatchObject({ role: "read" });
    byToken.send({ type: WS_MSG.Submit, change: edit() });
    expect(await byToken.next(WS_MSG.Error)).toMatchObject({ code: 403 });
    expect(told).toContainEqual(expect.objectContaining({ type: "session.role", role: "read", docId: id, userId: "ada" }));
    expect(seen.at(-1)!.recheck).toBe(true);

    verdict = "pass";
    await mem.scoped("ns").revokeApiToken(keyId);
    expect(await byKey.closeCode()).toBe(WS_CLOSE.Unauthorized);
    expect(byToken.ws.readyState).toBe(1);
    // However the URL is written.
    await app.inject({ url: `/%64ocs/${id}/`, headers: { authorization: `Bearer ${token({ doc: id, ns: "ns" })}` } });
    expect(seen.at(-1)!.route).toBe("/docs/:id");
    await app.close();
  });

  it("holds for what only a backend or an admin may do", async () => {
    const mem = new MemoryChangeStore();
    const { docId: id } = await mem.createDocument(serializeDocument(text("x")));
    const { token: key, tokenHash, prefix } = newApiToken();
    await mem.createApiToken({ name: "k", tokenHash, prefix });
    let change: (p: Principal) => Principal | null = (p) => p;
    const { app } = await createApp(mem, { admin: { username: "root", password: "pw", tokenSecret: "z".repeat(32) }, restrict: (p) => change(p) });
    const admin = new AdminAuth({ username: "root", password: "pw", tokenSecret: "z".repeat(32) }).issueToken("root").token;
    const status = async (method: "GET" | "POST" | "DELETE", url: string, as: string): Promise<number> =>
      (await app.inject({ method, url, headers: { authorization: `Bearer ${as}` }, ...(method === "POST" ? { payload: { name: "n" } } : {}) })).statusCode;
    const all = async (): Promise<number[]> => [
      await status("DELETE", `/docs/${id}?permanent=true`, key), await status("POST", `/docs/${id}/restore`, key), await status("POST", "/upload", key),
      await status("GET", "/admin/docs", admin), await status("POST", "/admin/tokens", admin), await status("POST", `/docs/${id}/replace`, key),
    ];
    change = () => null;
    expect(await all()).toEqual([401, 401, 401, 401, 401, 401]);
    change = (p) => ({ ...p, role: "read" });
    expect(await all()).toEqual([403, 403, 403, 200, 403, 403]);
    change = (p) => ({ ...p, docId: randomUUID() });
    expect(await all()).toEqual([403, 403, 403, 403, 403, 403]);
    expect(await mem.hasDocument(id)).toBe(true);
    change = (p) => p;
    expect(await status("GET", "/admin/docs", key)).toBe(401);
    expect(await status("DELETE", `/docs/${id}?permanent=true`, key)).toBe(200);
    await app.close();
  });

  it("can change what an open server gave one request without changing the next", async () => {
    const mem = new MemoryChangeStore();
    const { docId: id } = await mem.createDocument(serializeDocument(text("x")));
    let readOnly = true;
    const { app } = await createApp(mem, { restrict: (p) => (readOnly && (p.role = "read"), p) });
    const name = async (): Promise<number> => (await app.inject({ method: "POST", url: `/docs/${id}/versions`, payload: { name: "v" } })).statusCode;
    expect(await name()).toBe(403);
    readOnly = false;
    expect(await name()).toBe(201);
    await app.close();
  });
});

describe("an internal failure", () => {
  it("is not explained to the client", async () => {
    const mem = new MemoryChangeStore();
    mem.hasDocument = async () => { throw new Error("relation \"secret_table\" does not exist"); };
    const told: string[] = [];
    const { app } = await createApp(mem, { authorize: null, onError: (e, where) => (told.push(`${where}: ${(e as Error).message}`), undefined) });
    const res = await app.inject({ url: `/docs/${randomUUID()}` });
    expect([res.statusCode, res.json()]).toEqual([500, { error: "internal error" }]);
    expect(told).toEqual(['GET /docs/:id failed: relation "secret_table" does not exist']);
    await app.close();
  });

  it("while a file is stored is ours, not the file's, and a host whose error tracking fails doesn't make it worse", async () => {
    const mem = new MemoryChangeStore();
    mem.scoped = () => mem;
    mem.createDocument = async () => { throw new Error("disk full"); };
    const { token, tokenHash, prefix } = newApiToken();
    await mem.createApiToken({ name: "k", tokenHash, prefix });
    const told: string[] = [];
    const { app } = await createApp(mem, { authorize: null, onError: async (e) => { told.push((e as Error).message); throw new Error("tracker offline"); } });
    const upload = async (payload: Buffer) => app.inject({ method: "POST", url: "/upload", headers: { "content-type": "application/octet-stream", "x-api-key": token }, payload });
    expect((await upload(Buffer.from("no document"))).statusCode).toBe(400);
    expect(told).toEqual([]);
    const docx = Buffer.from((await files.export({ doc: blankDocument(), format: "docx", images: {}, fonts: undefined })).bytes);
    const res = await upload(docx);
    expect([res.statusCode, res.json(), told]).toEqual([500, { error: "internal error" }, ["disk full"]]);
    await new Promise((r) => setTimeout(r, 20)); // an unhandled rejection would fail the test
    await app.close();
  });
});

describe("a server set up in code", () => {
  it("needs no environment, and leaves out what it is told to", async () => {
    await expect(createApp(new MemoryChangeStore(), { authorize: null, admin: false })).rejects.toThrow("linkSecret");
    const seen: string[] = [];
    const { app } = await createApp(new MemoryChangeStore(), {
      authorize: null, admin: false, docs: false, linkSecret: "l".repeat(32),
      onEvent: () => { throw new Error("a broken listener"); },
      configure: (a) => {
        a.addHook("onRequest", async (req) => void seen.push(req.url));
        a.get("/mine", async () => ({ hello: "host" }));
      },
    });
    const status = async (method: "GET" | "POST", url: string, payload?: object): Promise<number> =>
      (await app.inject({ method, url, ...(payload ? { payload } : {}) })).statusCode;
    expect(await status("GET", "/mine")).toBe(200);
    expect(await status("POST", "/admin/login", { username: "admin", password: "admin" })).toBe(404);
    expect(await status("GET", "/swagger")).toBe(404);
    expect(await status("GET", "/openapi.json")).toBe(200);
    expect(await status("POST", "/docs", serializeDocument(text("x")))).toBe(201);
    expect(seen).toContain("/docs"); // hooks added here also run for the server's own routes
    await app.close();
  });
});

describe("exports", () => {
  it("contain an image only if it was stored for that document", async () => {
    const withImage = (): Document => {
      const d = text("pic");
      d.blocks.push({ kind: "image", id: "i", revision: 0, src: "", mediaId: imageHash, widthPx: 10, heightPx: 10, align: "left" } as never);
      return d;
    };
    const id = randomUUID();
    const tok = token({ doc: id });
    expect((await call("POST", "/docs", tok, { snapshot: serializeDocument(withImage()), docId: id })).status).toBe(201);
    const zip = async (): Promise<string> => Buffer.from(await (await call("GET", `/docs/${id}/export.docx`, tok)).arrayBuffer()).toString("latin1");
    expect(await zip()).not.toContain("word/media/"); // naming the hash is not enough
    expect((await call("PUT", `/docs/${id}/media/${imageHash}`, tok, image)).status).toBe(200);
    expect(await zip()).toContain("word/media/");
  });
});

describe("an open server", () => {
  it("serves clients that know nothing about tokens", async () => {
    const mem = new MemoryChangeStore();
    const { app } = await createApp(mem, { authorize: null });
    await app.listen({ port: 0, host: "127.0.0.1" });
    const url = `http://127.0.0.1:${(app.server.address() as AddressInfo).port}`;
    try {
      const withImage = text("hi");
      withImage.blocks.push({ kind: "image", id: "i", revision: 0, src: "", mediaId: imageHash, widthPx: 1, heightPx: 1 } as unknown as Paragraph);
      const res = await fetch(`${url}/docs`, { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify(serializeDocument(withImage)) });
      const { docId: id } = (await res.json()) as { docId: string };
      expect((await fetch(`${url}/media/${imageHash}`, { method: "PUT", headers: { "content-type": "image/png" }, body: new Uint8Array(image) })).status).toBe(200);
      expect((await fetch(`${url}/media/${imageHash}`)).status).toBe(200);
      // Linked from the content, so the images survive a later switch to tokens.
      expect((await fetch(`${url}/docs/${id}/media/${imageHash}`)).status).toBe(200);

      const [watcher, writer] = [await connect(id, url), await connect(id, url)];
      await watcher.next(WS_MSG.Ready); // in the room without a hello, as before
      writer.hello();
      writer.send({ type: WS_MSG.Submit, change: edit("c1", "u1") });
      expect(await watcher.next(WS_MSG.Change)).toMatchObject({ change: { id: "c1", userId: "u1" } });
    } finally {
      opened.forEach((w) => w.terminate());
      await app.close();
    }
  });
});
