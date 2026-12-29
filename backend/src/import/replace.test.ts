// A Word file in the place of a document: exported here, changed as Word would, and put back.
// With both stores.
import { randomUUID } from "node:crypto";
import { readFileSync } from "node:fs";
import {
  mediaIdForBytes, serializeDocument, textOfRuns,
  type Block, type Change, type CommentThread, type Document, type Op, type Paragraph, type ReviewLayer, type ReviewOp, type Suggestion, type TableBlock,
} from "@cw/shared";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { afterAll, afterEach, describe, expect, it, vi } from "vitest";
import { AdminAuth } from "../admin/auth";
import { createApp, type AppOptions, type CreatedApp } from "../app";
import { newApiToken } from "../auth/apiToken";
import { signDocToken, tokenAuthorizer } from "../auth/docToken";
import { createPool } from "../db";
import type { ServerEvent } from "../events";
import { exportDoc } from "../export/serverExport";
import { FileRefusedError, files, JobError } from "../isolate/pool";
import { PgChangeStore, type ChangeStore } from "../store/ChangeStore";
import { checkpoint, loadWithReview } from "../store/history";
import { MemoryChangeStore } from "../store/memoryStore";

const pool = createPool();
const dbUp = !process.env.SKIP_DB_TESTS && (await pool.query("SELECT 1").then(() => true, () => false));
const servers: CreatedApp[] = [];
afterEach(async () => void (await Promise.all(servers.splice(0).map((s) => s.app.close()))));
afterAll(() => pool.end());

const KEY = { kid: "k", secret: "s".repeat(32) };
const DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const style = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
type RunSpec = string | [string, object];
const para = (id: string, ...runs: RunSpec[]): Paragraph => ({
  kind: "paragraph", id, revision: 0,
  runs: runs.map((r) => (typeof r === "string" ? { text: r, style } : { text: r[0], style: { ...style, ...r[1] } })),
  style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 },
});
const cell = (id: string, ...blocks: Block[]) => ({ id, blocks });
const table = (id: string, ...rows: ReturnType<typeof cell>[][]): TableBlock => ({ kind: "table", id, revision: 0, rows: rows.map((cells) => ({ cells })) });
const image = (id: string, mediaId: string): Block => ({ kind: "image", id, revision: 0, src: "", mediaId, widthPx: 120, heightPx: 60, align: "center" });
const section = { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } };
const document = (blocks: Block[], more: object = {}): Document => ({ section, blocks, ...more }) as Document;
const anchor = (blockId: string, start: number, end: number) => ({ start: { blockId, offset: start }, end: { blockId, offset: end } });
const ada = { id: "ada", firstName: "Ada", lastName: "King" };
const bob = { id: "bob", firstName: "Bob", lastName: "" };
const T = 1_700_000_000_123;
const mark = (id: string, kind: "insert" | "delete", at: ReturnType<typeof anchor>): Suggestion => ({ id, kind, anchor: at, exact: true, author: ada, createdAt: T });
const comment = (id: string, text: string, author = ada, createdAt = T) => ({ id, author, body: [{ text, style }], createdAt });
const talk = (id: string, at: ReturnType<typeof anchor>, text: string, ...more: ReturnType<typeof comment>[]): CommentThread => ({ id, status: "open", anchor: at, comments: [comment(`${id}-1`, text), ...more] });
const png = (n: number): Uint8Array => new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, n, 2, 3]);

/** Change a part of a .docx. */
function edit(docx: Uint8Array, change: (xml: string) => string, part = "word/document.xml"): Uint8Array {
  const files = unzipSync(docx);
  const [before, after] = [strFromU8(files[part]!), change(strFromU8(files[part]!))];
  expect(after).not.toBe(before);
  return zipSync({ ...files, [part]: strToU8(after) });
}
const swap = (from: string, to: string) => (xml: string): string => xml.replace(from, () => to);
/** The XML of the paragraph that has this text. */
const paragraphWith = (xml: string, text: string): string => [...xml.matchAll(/<w:p[ >](?:(?!<w:p[ >])[^])*?<\/w:p>/g)].map((m) => m[0]).find((p) => p.includes(text))!;

const texts = (blocks: readonly Block[] = []): string[] => blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind));
const ids = (blocks: readonly Block[] = []): string[] => blocks.map((b) => b.id);
const everyId = (doc: Document): string[] => {
  const found: string[] = [];
  const look = (v: unknown): void => {
    if (typeof v !== "object" || v === null) return;
    const it = v as { id?: unknown; kind?: unknown; revision?: unknown; blocks?: unknown };
    if (typeof it.id === "string" && ((typeof it.kind === "string" && it.revision !== undefined) || Array.isArray(it.blocks))) found.push(it.id);
    Object.values(v).forEach(look);
  };
  look(doc);
  return found;
};

const kinds: Array<[string, boolean, () => ChangeStore]> = [
  ["MemoryChangeStore", true, () => new MemoryChangeStore()],
  ["PgChangeStore", dbUp, () => new PgChangeStore(pool)],
];
describe.each(kinds)("a Word file in the place of a document, with %s", (_name, enabled, make) => {
  const setup = async (doc: Document, review: Partial<ReviewLayer> = {}, opts: AppOptions = {}) => {
    const root = make();
    const ns = `ns-${randomUUID()}`;
    const store = root.scoped(ns);
    const events: ServerEvent[] = [];
    const { app } = await createApp(root, { authorize: tokenAuthorizer([KEY]), onEvent: (e) => void events.push(e), ...opts }).then((s) => (servers.push(s), s));
    const { token: key, tokenHash, prefix } = newApiToken();
    await store.createApiToken({ name: "host", tokenHash, prefix });
    const { docId } = await store.createDocument(serializeDocument(doc), { review: { docId: "", baseVersion: 0, suggestions: [], threads: [], ...review } });
    const token = (role: string, more: object = {}): string => signDocToken(KEY, { sub: "ada", name: "Ada King", ns, doc: docId, role, exp: Math.floor(Date.now() / 1000) + 300, ...more } as never);
    const headers = (credential: string) => ({ authorization: `Bearer ${credential}` });
    const exported = async () => {
      const res = await app.inject({ method: "GET", url: `/docs/${docId}/export.docx?tracked=keep`, headers: headers(key) });
      expect(res.statusCode).toBe(200);
      return { docx: new Uint8Array(res.rawPayload), tag: String(res.headers["x-document-tag"]) };
    };
    const save = async (): Promise<Uint8Array> => (await exported()).docx;
    const replace = async (docx: Uint8Array, query = "", credential = key, more: Record<string, string> = {}) => {
      const res = await app.inject({ method: "POST", url: `/docs/${docId}/replace${query}`, headers: { ...headers(credential), "content-type": DOCX, ...more }, payload: Buffer.from(docx) });
      return { status: res.statusCode, body: res.json() as { version: number; tag?: string; changed: boolean; before?: string; error?: string; docId: string; warnings: unknown[] } };
    };
    const now = async () => (await loadWithReview(store, docId))!;
    const change = async (ops: Op[], baseVersion?: number): Promise<void> => {
      const payload: Change = { id: randomUUID(), docId, baseVersion: baseVersion ?? (await store.getHead(docId))!, siteId: "s", origin: "typing", ts: 1, ops };
      expect((await app.inject({ method: "POST", url: `/docs/${docId}/changes`, headers: headers(token("write")), payload })).statusCode).toBe(200);
    };
    const reviewed = async (op: ReviewOp, role = "write"): Promise<number> =>
      (await app.inject({ method: "POST", url: `/docs/${docId}/review/ops`, headers: headers(token(role)), payload: { id: randomUUID(), op, dependsOnSeq: (await store.getHead(docId))! } })).statusCode;
    const restore = async (version: number, named: string) => (await app.inject({ method: "POST", url: `/docs/${docId}/versions/${version}/restore?named=${named}`, headers: headers(key) })).statusCode;
    return { app, root, ns, store, docId, events, key, token, save, exported, replace, now, change, reviewed, restore };
  };

  /** Does something while the file is being read. */
  const meanwhile = (root: ChangeStore, work: () => Promise<unknown>): void => {
    const scoped = root.scoped.bind(root);
    let done = false;
    root.scoped = (ns) => {
      const s = scoped(ns);
      const linkMedia = s.linkMedia.bind(s);
      s.linkMedia = async (...args) => {
        if (!done) {
          done = true;
          await work();
        }
        return linkMedia(...args);
      };
      return s;
    };
  };

  const three = () => document([para("a", "The first paragraph stays as it is"), para("b", "The second one was changed in Word"), para("c", "And here is the end of it")]);

  it.runIf(enabled)("says how many tracked changes couldn't be kept, and where", async () => {
    const s = await setup(three());
    const docx = await s.save();
    const accepted = { code: "changes-accepted", message: "3 tracked changes", count: 3, places: [{ place: "text-box", count: 3 }] };
    const read = await files.import(docx, true);
    const spy = vi.spyOn(files, "import").mockResolvedValue({ ...read, warnings: [accepted] });
    try {
      expect((await s.replace(docx)).body.warnings).toEqual([accepted]);
      const res = await s.app.inject({ method: "POST", url: "/upload", headers: { authorization: `Bearer ${s.key}`, "content-type": DOCX }, payload: Buffer.from(docx) });
      expect(res.json().warnings).toEqual([accepted]);
      const spec = (await s.app.inject({ method: "GET", url: "/openapi.json" })).json();
      const named = [spec.paths["/upload"].post.responses["201"], spec.paths["/docs/{id}/replace"].post.responses["200"]].map((answer) => {
        const { items } = answer.content["application/json"].schema.properties.warnings;
        return Object.keys((items.$ref ? spec.components.schemas[items.$ref.split("/").at(-1)] : items).properties);
      });
      expect(named).toEqual([Object.keys(accepted), Object.keys(accepted)]);
    } finally {
      spy.mockRestore();
    }
  });

  it.runIf(enabled)("keeps the ids of what is the same or a later form of it, and says who did it", async () => {
    const { replace, save, now, events, store, docId } = await setup(three());
    const docx = edit(edit(await save(), swap("was changed in Word", "was really changed in Word")), (xml) => {
      const last = paragraphWith(xml, "the end of it");
      return xml.replace(last, () => paragraphWith(xml, "The first paragraph").replace("The first paragraph stays as it is", "Something entirely new").replace(/ w14:paraId="[^"]*"/, "") + last);
    });
    const { status, body } = await replace(docx, "", undefined, { "x-user": JSON.stringify(bob) });
    expect(status).toBe(200);
    expect(body).toEqual({ docId, version: 1, tag: expect.any(String), changed: true, before: expect.any(String), warnings: [] });
    const { doc } = await now();
    expect(texts(doc.blocks)).toEqual(["The first paragraph stays as it is", "The second one was really changed in Word", "Something entirely new", "And here is the end of it"]);
    expect([ids(doc.blocks)[0], ids(doc.blocks)[1], ids(doc.blocks)[3]]).toEqual(["a", "b", "c"]);
    expect(new Set(everyId(doc)).size).toBe(everyId(doc).length);
    expect((await store.getChanges(docId, 0)).map((c) => [c.siteId, c.userId, c.ops.map((o) => o.type)])).toEqual([["server", "bob", ["setDocument"]]]);
    expect(events.filter((e) => e.type === "document.replaced")).toMatchObject([{ docId, version: 1, before: body.before, userId: "bob" }]);
  });

  it.runIf(enabled)("stores nothing if the file says nothing new", async () => {
    const rich = document(
      [
        para("a", "Some ", ["bold", { bold: true }], " text", ["1", { footnoteRef: "n" }]),
        table("t", [cell("c1", para("c1p", "One")), cell("c2", para("c2p", "Two"))], [cell("c3", para("c3p", "Three")), cell("c4", para("c4p", "Four"))]),
        para("z", "The old end"),
      ],
      { section: { ...section, header: [para("h", "A header")], footer: [para("f", "A footer")] }, footnotes: { n: [para("np", "A note")] } },
    );
    const { replace, save, store, docId, events, now } = await setup(rich, { suggestions: [mark("s", "delete", anchor("z", 4, 8))], threads: [talk("t1", anchor("a", 0, 4), "Which?", comment("r", "All of it", bob, T + 5000))] });
    const before = await now();
    expect((await replace(await save())).body).toEqual({ docId, version: 0, tag: expect.any(String), changed: false, warnings: [] });
    expect(await store.getChanges(docId, 0)).toEqual([]);
    expect(await store.listVersions(docId)).toEqual([]);
    expect(await store.getReviewOps(docId)).toEqual([]);
    expect(await now()).toEqual(before);
    expect(events.filter((e) => e.type === "document.replaced")).toEqual([]);
  });

  it.runIf(enabled)("keeps what somebody types meanwhile, in a paragraph that stays and in one that was changed", async () => {
    const { root, replace, save, now, change } = await setup(three());
    const docx = edit(await save(), swap("was changed in Word", "was really changed in Word"));
    meanwhile(root, async () => {
      await change([{ type: "insertText", at: { blockId: "a", offset: 10 }, text: "long " }]);
      await change([{ type: "insertText", at: { blockId: "b", offset: 10 }, text: " (mine)" }]);
    });
    expect((await replace(docx)).body).toMatchObject({ version: 3, changed: true });
    expect(texts((await now()).doc.blocks)).toEqual(["The first long paragraph stays as it is", "The second (mine) one was really changed in Word", "And here is the end of it"]);
    // Somebody whose edits from before arrive late.
    await change([{ type: "insertText", at: { blockId: "a", offset: 0 }, text: "Late: " }, { type: "insertText", at: { blockId: "b", offset: 34 }, text: "!" }], 0);
    expect(texts((await now()).doc.blocks)).toEqual(["Late: The first long paragraph stays as it is", "The second (mine) one was really changed in Word!", "And here is the end of it"]);
  });

  it.runIf(enabled)("is refused if somebody wrote since the export with `ifTag`, also while the file is being read", async () => {
    const { root, store, docId, replace, exported, now, change } = await setup(three());
    const { docx: saved, tag } = await exported();
    const docx = edit(saved, swap("was changed in Word", "was really changed in Word"));
    await change([{ type: "insertText", at: { blockId: "a", offset: 0 }, text: "x" }]);
    const first = await replace(docx, `?ifTag=${tag}`);
    expect(first).toMatchObject({ status: 409, body: { version: 1, tag: (await exported()).tag, error: expect.any(String) } });
    expect(first.body.tag).not.toBe(tag);
    expect((await replace(docx, "?ifTag=")).status).toBe(409);
    meanwhile(root, () => change([{ type: "insertText", at: { blockId: "a", offset: 0 }, text: "y" }]));
    const second = await replace(docx, `?ifTag=${first.body.tag}`);
    expect(second).toMatchObject({ status: 409, body: { version: 2 } });
    expect(texts((await now()).doc.blocks)[0]).toBe("yxThe first paragraph stays as it is");
    expect(await store.listVersions(docId)).toEqual([]);
    expect(await replace(docx, `?ifTag=${second.body.tag}`)).toMatchObject({ status: 200, body: { version: 3 } });
  });

  it.runIf(enabled)("is refused with `ifTag` if somebody suggested or decided something, but not for a comment", async () => {
    const s = await setup(three(), { suggestions: [mark("d", "delete", anchor("a", 4, 9))] });
    const { docx: saved, tag } = await s.exported();
    const docx = edit(saved, swap("was changed in Word", "was really changed in Word"));
    // Decided before it is sent.
    expect(await s.reviewed({ type: "removeSuggestion", id: "d" })).toBe(200);
    const decided = await s.replace(docx, `?ifTag=${tag}`);
    expect(decided).toMatchObject({ status: 409, body: { version: 0 } });
    expect((await s.now()).review.suggestions).toEqual([]);
    // Suggested while it is read.
    meanwhile(s.root, () => s.reviewed({ type: "addSuggestion", s: mark("later", "delete", anchor("a", 4, 9)) }));
    const suggested = await s.replace(docx, `?ifTag=${decided.body.tag}`);
    expect(suggested).toMatchObject({ status: 409, body: { version: 0 } });
    expect((await s.now()).review.suggestions.map((x) => x.id)).toEqual(["later"]);
    expect(await s.store.listVersions(s.docId)).toEqual([]);
    // A comment is kept either way.
    const again = await s.exported();
    expect(again.tag).toBe(suggested.body.tag);
    expect(await s.reviewed({ type: "addThread", t: talk("t", anchor("c", 0, 3), "And?") })).toBe(200);
    expect((await s.exported()).tag).toBe(again.tag);
    expect(await s.replace(edit(again.docx, swap("was changed in Word", "was really changed in Word")), `?ifTag=${again.tag}`)).toMatchObject({ status: 200, body: { version: 1 } });
    expect((await s.now()).review.threads.map((t) => t.id)).toEqual(["t"]);
  });

  it.runIf(enabled)("gives the same tag for the same, also from a snapshot", async () => {
    const s = await setup(three(), { suggestions: [mark("d", "delete", anchor("a", 4, 9))] });
    await s.reviewed({ type: "addSuggestion", s: mark("e", "delete", anchor("b", 4, 9)) });
    await s.change([{ type: "insertText", at: { blockId: "a", offset: 0 }, text: "x" }]);
    const { tag } = await s.exported();
    expect(tag).toMatch(/^[\w-]{22}$/);
    expect(await checkpoint(s.store, s.docId)).toBe(1);
    expect((await s.exported()).tag).toBe(tag);
  });

  it.runIf(enabled)("gives another tag to a document that is made again with the same id", async () => {
    const s = await setup(three());
    const { docx, tag } = await s.exported();
    expect(await s.store.deleteDocument(s.docId)).toBe(true);
    await s.store.createDocument(serializeDocument(three()), { docId: s.docId });
    const again = await s.exported();
    expect(again.tag).not.toBe(tag);
    expect(await s.replace(docx, `?ifTag=${tag}`)).toMatchObject({ status: 409, body: { version: 0, tag: again.tag } });
  });

  it.runIf(enabled)("leaves a document alone that is made again right before the file is stored", async () => {
    const s = await setup(three());
    const { docx: saved, tag } = await s.exported();
    const docx = edit(saved, swap("was changed in Word", "was really changed in Word"));
    const scoped = s.root.scoped.bind(s.root);
    let times = 0;
    s.root.scoped = (ns) => {
      const store = scoped(ns);
      const append = store.appendWithReview.bind(store);
      store.appendWithReview = async (...args) => {
        if (times++ === 0) {
          await scoped(ns).deleteDocument(s.docId);
          await scoped(ns).createDocument(serializeDocument(document([para("n", "Another document")])), { docId: s.docId });
        }
        return append(...args);
      };
      return store;
    };
    const refused = await s.replace(docx, `?ifTag=${tag}`);
    expect(refused).toMatchObject({ status: 409, body: { version: 0 } });
    expect(texts((await s.now()).doc.blocks)).toEqual(["Another document"]);
    expect(refused.body.tag).toBe((await s.exported()).tag);
    // Without it, the file takes the place of the new one, which can be brought back.
    times = 0;
    const { status, body } = await s.replace(docx);
    expect({ status, body }).toMatchObject({ status: 200, body: { version: 1, tag: (await s.exported()).tag } });
    expect(await s.restore(0, body.before!)).toBe(200);
    expect(texts((await s.now()).doc.blocks)).toEqual(["Another document"]);
  });

  it.runIf(enabled)("exports a text with its own suggestions, and with the tag of both", async () => {
    const s = await setup(three());
    const ask = s.store.getReviewOps.bind(s.store);
    let times = 0;
    /** Something is stored each time between reading the suggestions and the text, `most` times. */
    const busy = (most: number): void => {
      times = 0;
      s.store.getReviewOps = async (...args) => {
        const ops = await ask(...args);
        if (times++ < most) {
          const [version, seen] = [(await s.store.getHead(s.docId))!, (await ask(s.docId)).at(-1)?.serial ?? 0];
          const change: Change = { id: randomUUID(), docId: s.docId, baseVersion: version, siteId: "other", origin: "typing", ts: 1, ops: [{ type: "insertText", at: { blockId: "a", offset: 0 }, text: "New " }] };
          await s.store.appendWithReview(s.docId, change, [{ id: randomUUID(), op: { type: "addSuggestion", s: mark(`s${version}`, "insert", anchor("a", 0, 4)) }, dependsOnSeq: version + 1 }], seen, { name: "Before" });
        }
        return ops;
      };
    };
    busy(1);
    const first = (await exportDoc(s.docId, "docx", s.store, "keep"))!;
    expect(strFromU8(unzipSync(first.bytes)["word/document.xml"]!)).toMatch(/<w:ins /);
    expect(first).toMatchObject({ version: 1, tag: (await exportDoc(s.docId, "docx", s.store, "keep"))!.tag });
    // It doesn't go on forever.
    busy(Infinity);
    expect((await exportDoc(s.docId, "docx", s.store, "keep"))!.version).toBeGreaterThan(1);
    expect(times).toBeLessThan(6);
  });

  it.runIf(enabled)("never exports with the tag of a document that is made again meanwhile", async () => {
    const { store, docId } = await setup(three());
    const asked = new Set<string>();
    /** Makes it again between the two things that an export asks for, whichever comes first. */
    const between = <K extends "getBrief" | "getReviewSnapshot">(name: K): void => {
      const ask = store[name].bind(store) as (...args: unknown[]) => Promise<unknown>;
      store[name] = (async (...args: unknown[]) => {
        if (asked.size === 1 && !asked.has(name)) {
          asked.add(name);
          await store.deleteDocument(docId);
          await store.createDocument(serializeDocument(document([para("n", "Another document")])), { docId });
        }
        asked.add(name);
        return ask(...args);
      }) as ChangeStore[K];
    };
    between("getBrief");
    between("getReviewSnapshot");
    const { tag, bytes } = (await exportDoc(docId, "docx", store, "keep"))!;
    expect(asked.size).toBe(2);
    expect(strFromU8(unzipSync(bytes)["word/document.xml"]!)).toContain("Another document");
    expect((await exportDoc(docId, "docx", store, "keep"))!.tag).toBe(tag);
  });

  it.runIf(enabled)("answers with the tag of what was stored, for the next form of the file", async () => {
    const s = await setup(three(), { suggestions: [mark("d", "delete", anchor("a", 4, 9)), mark("e", "insert", anchor("b", 4, 10))], threads: [talk("t", anchor("c", 0, 3), "And?")] });
    const { docx: saved, tag } = await s.exported();
    const same = await s.replace(saved, `?ifTag=${tag}`);
    expect(same).toMatchObject({ status: 200, body: { changed: false, tag } });
    // One suggestion is settled in Word, and there is a new one.
    const docx = edit(edit(saved, swap("was changed in Word", "was really changed in Word")), (xml) => xml.replace(/<w:del [^]*?<\/w:del>/, "").replace(paragraphWith(xml, "the end of it"), (p) =>
      p.replace("</w:p>", `<w:ins w:id="77" w:author="Eve Word" w:date="2026-12-01T10:00:00Z"><w:r><w:t> and more</w:t></w:r></w:ins></w:p>`)));
    const first = await s.replace(docx, `?ifTag=${same.body.tag}`);
    expect(first).toMatchObject({ status: 200, body: { changed: true, tag: (await s.exported()).tag } });
    expect(first.body.tag).not.toBe(tag);
    expect((await s.now()).review.suggestions).toHaveLength(2);
    // The next form of that file, with nothing exported in between.
    const next = edit(docx, swap("stays as it is", "stays as it was"));
    const second = await s.replace(next, `?ifTag=${first.body.tag}`);
    expect(second).toMatchObject({ status: 200, body: { changed: true, tag: (await s.exported()).tag } });
    // What somebody writes after that is safe, also if the file said nothing new.
    const nothing = await s.replace(next, `?ifTag=${second.body.tag}`);
    expect(nothing).toMatchObject({ status: 200, body: { changed: false, tag: second.body.tag } });
    await s.change([{ type: "insertText", at: { blockId: "a", offset: 0 }, text: "x" }]);
    expect((await s.replace(edit(next, swap("stays as it was", "stays")), `?ifTag=${nothing.body.tag}`)).status).toBe(409);
  });

  it.runIf(enabled)("is refused if another server stores something at the very last moment", async () => {
    const { root, docId, replace, exported, now } = await setup(three());
    const { docx: saved, tag } = await exported();
    const docx = edit(saved, swap("was changed in Word", "was really changed in Word"));
    const scoped = root.scoped.bind(root);
    let others = 0;
    root.scoped = (ns) => {
      const s = scoped(ns);
      const append = s.appendWithReview.bind(s);
      s.appendWithReview = async (...args) => {
        if (others++ === 0) await scoped(ns).appendChange(docId, { id: randomUUID(), docId, baseVersion: 0, siteId: "other", origin: "typing", ts: 1, ops: [{ type: "insertText", at: { blockId: "c", offset: 0 }, text: "x" }] });
        return append(...args);
      };
      return s;
    };
    expect(await replace(docx, `?ifTag=${tag}`)).toMatchObject({ status: 409, body: { version: 1 } });
    expect(texts((await now()).doc.blocks)[1]).toBe("The second one was changed in Word");
    // Without it, what the other writes is kept. The first "x" is older than this reading of the file, which doesn't have it.
    others = 0;
    expect(await replace(docx)).toMatchObject({ status: 200, body: { version: 3 } });
    expect(texts((await now()).doc.blocks)).toEqual(["The first paragraph stays as it is", "The second one was really changed in Word", "xAnd here is the end of it"]);
  });

  it.runIf(enabled)("keeps comments where their words are, and takes each one only once", async () => {
    const s = await setup(three(), { threads: [talk("t", anchor("b", 4, 10), "Second to what?", comment("t-2", "To the first", bob, T + 60_000)), talk("gone", anchor("c", 4, 8), "Where?"), talk("deleted", anchor("a", 0, 3), "Never mind")] });
    const first = await s.save();
    expect(await s.reviewed({ type: "removeThread", id: "deleted" })).toBe(200);
    // A new comment and a reply, as Word writes them; the third paragraph goes.
    const withComments = edit(first, (xml) => {
      const third = paragraphWith(xml, "the end of it");
      return xml.replace(third, "").replace(/>The (?=<\/w:t>)/, ">Now the ");
    });
    const files = unzipSync(withComments);
    const known = strFromU8(files["word/comments.xml"]!);
    const own = `<w:comment w:id="90" w:author="Eve Word" w:date="2026-12-01T10:00:00Z" w:initials="E"><w:p><w:r><w:t>From Word</w:t></w:r></w:p></w:comment>`;
    const docx = edit(zipSync({ ...files, "word/comments.xml": strToU8(known.replace("</w:comments>", `${own}</w:comments>`)) }), (xml) => {
      const p = paragraphWith(xml, " first paragraph");
      return xml.replace(p, () => p.replace(/<w:r>|<w:r /, (m) => `<w:commentRangeStart w:id="90"/>${m}`).replace("</w:p>", `<w:commentRangeEnd w:id="90"/><w:r><w:commentReference w:id="90"/></w:r></w:p>`));
    });
    expect((await s.replace(docx)).status).toBe(200);
    const check = async () => {
      const { review, doc } = await s.now();
      expect(review.threads.map((t) => t.comments.map((c) => textOfRuns(c.body))).sort()).toEqual([["From Word"], ["Second to what?", "To the first"], ["Where?"]]);
      const byText = (text: string): CommentThread => review.threads.find((t) => textOfRuns(t.comments[0]!.body) === text)!;
      expect(byText("Second to what?")).toMatchObject({ id: "t", comments: [{ id: "t-1", author: ada, createdAt: T }, { id: "t-2", author: bob }] });
      const { start, end } = byText("Second to what?").anchor;
      expect(textOfRuns((doc.blocks.find((b) => b.id === "b") as Paragraph).runs).slice(start.offset, end.offset)).toBe("second");
      expect(byText("Where?").lost).toBeTruthy();
      expect(byText("From Word")).toMatchObject({ anchor: { start: { blockId: "a" } }, comments: [{ author: { firstName: "Eve", lastName: "Word" } }] });
      return review.threads;
    };
    const after = await check();
    // Again, saved here and changed there.
    expect((await s.replace(edit(await s.save(), swap("stays as it is", "stays as it was")))).body).toMatchObject({ changed: true });
    expect((await check()).map((t) => t.id).sort()).toEqual(after.map((t) => t.id).sort());
    expect((await s.replace(await s.save())).body.changed).toBe(false);
  });

  it.runIf(enabled)("sends no webhooks for what comes with a file, and still does for what people do", async () => {
    const heard: { event: string; count?: number }[] = [];
    const fetch = (async (_url: string, init: RequestInit) => { heard.push(JSON.parse(String(init.body))); return new Response(null, { status: 204 }); }) as unknown as typeof globalThis.fetch;
    const s = await setup(three(), { suggestions: [mark("d", "delete", anchor("a", 4, 9))] }, { fetch, suggestionQuietMs: 100, sessionEndMs: 30 });
    const sentBy = { "x-user": JSON.stringify(ada) };
    await s.store.createWebhook({ url: "http://hook.test/", secret: "s", events: ["comment.created", "suggestion.created", "suggestion.resolved"] });
    // Who sends the file has suggested something here before.
    expect(await s.reviewed({ type: "addSuggestion", s: mark("first", "delete", anchor("c", 0, 3)) })).toBe(200);
    await expect.poll(() => heard).toMatchObject([{ event: "suggestion.created", count: 1 }]);
    heard.length = 0;
    const { docx } = await s.exported();
    // One is new, and one that was there is settled.
    const file = edit(docx, (xml) => xml.replace(/<w:del [^]*?<\/w:del>/, "").replace("</w:p>", `<w:ins w:id="77" w:author="Eve" w:date="2026-12-01T10:00:00Z"><w:r><w:t> and more</w:t></w:r></w:ins></w:p>`));
    expect((await s.replace(file, "", undefined, sentBy)).body.changed).toBe(true);
    expect((await s.now()).review.suggestions.map((x) => x.author.firstName).sort()).toEqual(["Ada King", "Eve"]);
    await new Promise((r) => setTimeout(r, 400));
    expect(heard).toEqual([]);
    expect(await s.reviewed({ type: "addSuggestion", s: mark("e", "delete", anchor("b", 0, 3)) })).toBe(200);
    // Only that one: what the file brought and settled isn't counted as theirs now either.
    await expect.poll(() => heard).toMatchObject([{ event: "suggestion.created", count: 1 }]);
    await new Promise((r) => setTimeout(r, 200));
    expect(heard).toHaveLength(1);
  });

  it.runIf(enabled)("makes the suggestions those of the file", async () => {
    const s = await setup(document([para("a", "One new word here"), para("b", "An old word there"), para("c", "The last line")]), { suggestions: [mark("i", "insert", anchor("a", 4, 8)), mark("d", "delete", anchor("b", 3, 7))] });
    // Accepted in Word: the deletion. Changed elsewhere.
    const docx = edit(await s.save(), (xml) => xml.replace(/<w:del [^]*?<\/w:del>/, "").replace("The last line", "The very last line"));
    expect((await s.replace(docx)).body.changed).toBe(true);
    const { doc, review } = await s.now();
    expect(texts(doc.blocks)).toEqual(["One new word here", "An word there", "The very last line"]);
    expect(review.suggestions).toEqual([mark("i", "insert", anchor("a", 4, 8))]);
    // A new one, made in Word.
    const more = edit(await s.save(), (xml) => xml.replace("</w:p><w:sectPr", "</w:p><w:sectPr").replace(paragraphWith(xml, "very last line"), (p) => p.replace("</w:p>", `<w:ins w:id="77" w:author="Eve" w:date="2026-12-01T10:00:00Z"><w:r><w:t>, really</w:t></w:r></w:ins></w:p>`)));
    expect((await s.replace(more)).body.changed).toBe(true);
    const then = await s.now();
    expect(texts(then.doc.blocks)[2]).toBe("The very last line, really");
    expect(then.review.suggestions).toHaveLength(2);
    expect(then.review.suggestions).toContainEqual(mark("i", "insert", anchor("a", 4, 8)));
    expect(then.review.suggestions.find((x) => x.id !== "i")).toMatchObject({ kind: "insert", anchor: anchor("c", 18, 26), author: { firstName: "Eve" } });
    // With the changes made, none are left.
    expect((await s.replace(await s.save(), "?tracked=accept")).body.changed).toBe(true);
    expect((await s.now()).review.suggestions).toEqual([]);
    expect(texts((await s.now()).doc.blocks)).toEqual(["One new word here", "An word there", "The very last line, really"]);
    expect((await s.replace(await s.save(), "?tracked=accept")).body.changed).toBe(false);
  });

  it.runIf(enabled)("follows tables, headers, footers and notes", async () => {
    const s = await setup(document(
      [
        para("a", "A sentence with a note", ["1", { footnoteRef: "n" }], " and another", ["2", { footnoteRef: "m" }]),
        table("t", [cell("c1", para("p1", "Name")), cell("c2", para("p2", "Amount"))], [cell("c3", para("p3", "Apples")), cell("c4", para("p4", "Twelve"))], [cell("c5", para("p5", "Pears")), cell("c6", para("p6", "Seven"))]),
        para("z", "Behind the table"),
      ],
      { section: { ...section, header: [para("h", "Draft of the report")], footer: [para("f", "Page footer")] }, footnotes: { n: [para("np", "The first note")], m: [para("mp", "The other note")] } },
    ));
    let docx = edit(await s.save(), (xml) => {
      const rows = xml.match(/<w:tr[ >][^]*?<\/w:tr>/g)!;
      const added = rows[1]!.replace("Apples", "Plums").replace("Twelve", "Forty").replace(/ w14:paraId="[^"]*"/g, "");
      return xml.replace("Twelve", "Thirteen").replace(rows[2]!, () => added + rows[2]!);
    });
    const part = (text: string): string => Object.entries(unzipSync(docx)).find(([name, data]) => name.endsWith(".xml") && strFromU8(data).includes(text))![0];
    docx = edit(docx, swap("Draft of the report", "Final report"), part("Draft of the report"));
    docx = edit(docx, swap("The other note", "The other, longer note"), part("The other note"));
    expect((await s.replace(docx)).body.changed).toBe(true);
    const { doc } = await s.now();
    const t = doc.blocks[1] as TableBlock;
    expect(ids(doc.blocks)).toEqual(["a", "t", "z"]);
    expect(t.rows.map((r) => r.cells.map((c) => texts(c.blocks)[0]))).toEqual([["Name", "Amount"], ["Apples", "Thirteen"], ["Plums", "Forty"], ["Pears", "Seven"]]);
    expect([0, 1, 3].map((i) => t.rows[i]!.cells.map((c) => [c.id, c.blocks[0]!.id]))).toEqual([[["c1", "p1"], ["c2", "p2"]], [["c3", "p3"], ["c4", "p4"]], [["c5", "p5"], ["c6", "p6"]]]);
    expect([doc.section.header, doc.section.footer].map((b) => [ids(b), texts(b)])).toEqual([[["h"], ["Final report"]], [["f"], ["Page footer"]]]);
    expect(Object.fromEntries(Object.entries(doc.footnotes!).map(([id, ps]) => [id, [ids(ps), texts(ps)]]))).toEqual({ n: [["np"], ["The first note"]], m: [["mp"], ["The other, longer note"]] });
    expect(new Set(everyId(doc)).size).toBe(everyId(doc).length);
  });

  it.runIf(enabled)("takes new pictures, and keeps those it has", async () => {
    const [one, two] = [png(1), png(2)];
    const [hash1, hash2] = [await mediaIdForBytes(one), await mediaIdForBytes(two)];
    const s = await setup(document([para("a", "A picture"), image("i", hash1), para("b", "Below it")]));
    await s.store.putMedia({ hash: hash1, mime: "image/png", bytes: one });
    await s.store.linkMedia(s.docId, [hash1]);
    const docx = edit(await s.save(), swap("Below it", "Under it"));
    expect((await s.replace(docx)).body.changed).toBe(true);
    expect((await s.now()).doc.blocks[1]).toMatchObject({ id: "i", mediaId: hash1 });
    expect(s.events.filter((e) => e.type === "media.stored")).toEqual([]);
    const files = unzipSync(await s.save());
    const name = Object.keys(files).find((f) => f.startsWith("word/media/"))!;
    expect((await s.replace(zipSync({ ...files, [name]: two }))).body.changed).toBe(true);
    expect((await s.now()).doc.blocks[1]).toMatchObject({ kind: "image", mediaId: hash2 });
    expect(await s.store.documentHasMedia(s.docId, hash2)).toBe(true);
    expect(s.events.filter((e) => e.type === "media.stored")).toMatchObject([{ hash: hash2, bytes: two.byteLength, docId: s.docId }]);
  });

  it.runIf(enabled)("keeps what a Word file can't hold", async () => {
    const custom = { kind: "custom", id: "x", revision: 0, customType: "chart", data: { of: [1, 2] } } as unknown as Block;
    const s = await setup(document([para("a", "Before the chart"), custom, para("b", "Behind the chart")], { sources: { book: { id: "book", type: "book", title: "Never cited" } } }));
    const start = await s.now();
    expect((await s.replace(await s.save())).body.changed).toBe(false);
    expect((await s.replace(edit(await s.save(), swap("Behind the chart", "After the chart")))).body.changed).toBe(true);
    const { doc } = await s.now();
    expect(doc.blocks[1]).toEqual(custom);
    expect(texts(doc.blocks)).toEqual(["Before the chart", "custom", "After the chart"]);
    expect({ ...doc, blocks: [] }).toEqual({ ...start.doc, blocks: [] });
  });

  // The fixture is this document, exported here and saved again by Word, which did nothing else to it.
  it.runIf(enabled)("keeps everything of a document that Word only opened and saved", async () => {
    const chart: Block = { kind: "custom", id: "chart", revision: 0, customType: "chart", data: { bars: [1, 2] } };
    const dots = { id: "dots", levels: [{ format: "bullet", text: "", bulletChar: "\u2022", indentLeftPx: 24, hangingPx: 24, start: 1 }] };
    const s = await setup(document([para("a", "The first line."), chart, para("b", "A line with ", ["some new", { bold: true }], " words in it."), para("c", "The last line.")], { lists: { dots } }), {
      suggestions: [mark("new", "insert", anchor("b", 12, 21))], threads: [talk("why", anchor("c", 4, 8), "Is it?", comment("why-2", "It is.", bob, T + 90_000))],
    });
    const before = (await loadWithReview(s.store, s.docId))!;
    const word = new Uint8Array(readFileSync(new URL("../../../frontend/src/import/docx/__fixtures__/real-word-resaved.docx", import.meta.url)));
    await s.replace(word);
    const { doc, review } = (await loadWithReview(s.store, s.docId))!;
    const look = (d: Document) => d.blocks.map((b) => (b.kind === "paragraph" ? [b.id, b.runs.map((r) => [r.text, r.style.fontFamily, r.style.bold])] : b));
    expect(look(doc)).toEqual(look(before.doc));
    expect(Object.keys(doc.lists ?? {})).toEqual(["dots"]);
    expect(review.suggestions).toEqual(before.review.suggestions);
    expect(review.threads).toEqual(before.review.threads);
    expect((await s.replace(word)).body).toMatchObject({ version: 1, changed: false });
  });

  // Saved by Word itself, and changed in the way Word wrote them.
  it.runIf(enabled).each([
    ["real-word-basic", [["A2", "A2 and more", "word/document.xml"], ["Centered paragraph", "Centred paragraph", "word/document.xml"]]],
    ["real-word-chapter-headers", [["Where they end.", "Where they all end.", "word/document.xml"], ["More about rivers.", "Even more about rivers.", "word/document.xml"]]],
  ] as const)("changes only what was changed in a file that Word saved: %s", async (name, edits) => {
    const s = await setup(three());
    const word = new Uint8Array(readFileSync(new URL(`../../../frontend/src/import/docx/__fixtures__/${name}.docx`, import.meta.url)));
    const send = async (url: string, docx: Uint8Array) => {
      const res = await s.app.inject({ method: "POST", url, headers: { authorization: `Bearer ${s.key}`, "content-type": DOCX }, payload: Buffer.from(docx) });
      expect(res.statusCode, res.body).toBe(url === "/upload" ? 201 : 200);
      return res.json() as { docId: string; version: number; changed: boolean };
    };
    const { docId } = await send("/upload", word);
    const now = async () => (await loadWithReview(s.store, docId))!;
    const first = await now();
    expect(await send(`/docs/${docId}/replace`, word)).toMatchObject({ version: 0, changed: false });
    const ours = await s.app.inject({ method: "GET", url: `/docs/${docId}/export.docx?tracked=keep`, headers: { authorization: `Bearer ${s.key}` } });
    expect(await send(`/docs/${docId}/replace`, new Uint8Array(ours.rawPayload))).toMatchObject({ version: 0, changed: false });

    const content = (doc: Document): string => JSON.stringify(doc, (k, v: unknown) => (k === "revision" ? undefined : v));
    let docx: Uint8Array = word;
    let expected = content(first.doc);
    for (const [i, [from, to, part]] of edits.entries()) {
      docx = edit(docx, swap(`>${from}<`, `>${to}<`), part);
      expect(expected.split(`"text":"${from}"`)).toHaveLength(2);
      expected = expected.replace(`"text":"${from}"`, `"text":"${to}"`);
      expect(await send(`/docs/${docId}/replace`, docx)).toMatchObject({ version: i + 1, changed: true });
      expect(JSON.parse(content((await now()).doc))).toEqual(JSON.parse(expected));
    }
  });

  it.runIf(enabled)("leaves everything as it is if the file is damaged or there is no such document", async () => {
    const s = await setup(three());
    const docx = await s.save();
    for (const damaged of [docx.slice(0, docx.length / 2), new Uint8Array(), strToU8("not a file")]) {
      const upload = await s.app.inject({ method: "POST", url: "/upload", headers: { "x-api-key": s.key, "content-type": DOCX }, payload: Buffer.from(damaged) });
      const { status, body } = await s.replace(damaged);
      expect([status, body.error]).toEqual([upload.statusCode, (upload.json() as { error: string }).error]);
      expect([400, 422]).toContain(status);
    }
    expect((await s.now()).version).toBe(0);
    expect(await s.store.listVersions(s.docId)).toEqual([]);
    const elsewhere = await s.app.inject({ method: "POST", url: `/docs/${randomUUID()}/replace`, headers: { authorization: `Bearer ${s.key}`, "content-type": DOCX }, payload: Buffer.from(docx) });
    expect(elsewhere.statusCode).toBe(404);
  });

  it.runIf(enabled)("is only for a backend and an admin, also on an open server", async () => {
    const admin = { username: "root", password: "pw", tokenSecret: "z".repeat(32) };
    for (const opts of [{ admin }, { admin, authorize: null }]) {
      const s = await setup(three(), {}, opts);
      const docx = edit(await s.save(), swap("The first", "My first"));
      for (const role of ["read", "comment", "write"]) expect(await s.replace(docx, "", s.token(role))).toMatchObject({ status: "authorize" in opts ? 401 : 403, body: { error: "needs an API key" } });
      expect((await s.replace(docx, "", "nonsense")).status).toBe(401);
      expect((await s.now()).version).toBe(0);
      const by = new AdminAuth(admin).issueToken("root").token;
      expect((await s.replace(docx, "", by, { "x-cw-namespace": s.ns })).status).toBe(200);
      expect((await s.replace(await s.save())).body).toMatchObject({ version: 1, changed: false });
    }
  });

  it.runIf(enabled)("doesn't take JSON for a file, whatever length it claims", async () => {
    const s = await setup(three());
    for (const url of [`/docs/${s.docId}/replace`, "/upload", "/render.pdf"]) {
      const began = performance.now();
      const res = await s.app.inject({ method: "POST", url, headers: { "x-api-key": s.key, "content-type": "application/json" }, payload: '{"length":4000000000}' });
      expect([res.statusCode, res.json()], url).toEqual([415, { error: "send the file itself, not JSON" }]);
      expect(performance.now() - began).toBeLessThan(2000);
    }
    const media = await s.app.inject({ method: "PUT", url: `/docs/${s.docId}/media/${"a".repeat(64)}`, headers: { "x-api-key": s.key, "content-type": "application/json" }, payload: "[1]" });
    expect(media.statusCode).toBe(415);
  });

  it.runIf(enabled)("replaces nothing if it can't tell what a file leaves out", async () => {
    const custom = { kind: "custom", id: "x", revision: 0, customType: "chart", data: {} } as unknown as Block;
    const hash = await mediaIdForBytes(png(1));
    const told: string[] = [];
    const s = await setup(document([para("a", "Before the chart"), custom, image("i", hash), para("b", "Behind the chart")]), {}, { onError: (e, where) => void told.push(`${where}: ${(e as Error).message}`) });
    await s.store.putMedia({ hash, mime: "image/png", bytes: png(1) });
    await s.store.linkMedia(s.docId, [hash]);
    const docx = edit(await s.save(), swap("Behind the chart", "After the chart"));
    const before = await s.now();
    const scoped = s.root.scoped.bind(s.root);
    s.root.scoped = (ns) => Object.assign(scoped(ns), { getMedia: () => Promise.reject(new Error("S3 timeout")) });
    expect(await s.replace(docx)).toMatchObject({ status: 503, body: { error: expect.stringContaining("nothing was replaced") } });
    s.root.scoped = scoped;
    expect(told[0]).toContain("S3 timeout");
    const failing = async (e: Error) => {
      const spy = vi.spyOn(files, "export").mockRejectedValueOnce(e);
      const { status, body } = await s.replace(docx);
      expect(spy).toHaveBeenCalledTimes(1);
      spy.mockRestore();
      expect(body.error).toContain("nothing was replaced");
      return status;
    };
    expect(await failing(new FileRefusedError("this file takes too long to process"))).toBe(503);
    expect(await failing(new Error("a file worker ended with SIGTERM"))).toBe(503);
    expect(await failing(new JobError("no such style"))).toBe(422);
    expect(await s.now()).toEqual(before);
    expect(await s.store.listVersions(s.docId)).toEqual([]);
    expect((await s.replace(docx)).body.changed).toBe(true);
    expect((await s.now()).doc.blocks.map((b) => b.id)).toEqual(["a", "x", "i", "b"]);
  });

  it.runIf(enabled)("keeps what somebody types meanwhile in a paragraph that the file doesn't have", async () => {
    const s = await setup(three(), { threads: [talk("t", anchor("c", 4, 8), "Here?")] });
    const docx = edit(await s.save(), (xml) => xml.replace(paragraphWith(xml, "the end of it"), ""));
    meanwhile(s.root, async () => {
      await s.change([{ type: "insertText", at: { blockId: "c", offset: 25 }, text: " TYPED" }]);
      await s.change([{ type: "splitParagraph", at: { blockId: "c", offset: 31 }, newBlockId: "n" }]);
      await s.change([{ type: "insertText", at: { blockId: "n", offset: 0 }, text: "A whole new paragraph" }]);
    });
    expect((await s.replace(docx)).status).toBe(200);
    const { doc, review } = await s.now();
    expect(texts(doc.blocks).slice(2)).toEqual(["And here is the end of it TYPED", "A whole new paragraph"]);
    expect(ids(doc.blocks)).toEqual(["a", "b", "c", "n"]);
    expect(review.threads).toMatchObject([{ id: "t", anchor: anchor("c", 4, 8) }]);
    // Untouched, it is deleted.
    expect((await s.replace(docx)).status).toBe(200);
    expect(ids((await s.now()).doc.blocks)).toEqual(["a", "b"]);
  });

  it.runIf(enabled)("keeps the record of what somebody suggests meanwhile, also of a division", async () => {
    const s = await setup(three());
    const docx = edit(await s.save(), swap("was changed in Word", "was really changed in Word"));
    const split: Op = { type: "splitParagraph", at: { blockId: "c", offset: 8 }, newBlockId: "c2" };
    meanwhile(s.root, async () => {
      await s.change([split]);
      await s.reviewed({ type: "addSuggestion", s: { id: "st", kind: "structural", anchor: anchor("c2", 0, 0), author: ada, createdAt: T, structural: { op: split, inverse: { type: "mergeParagraphs", firstBlockId: "c" }, blockId: "c2" } } });
      await s.reviewed({ type: "addSuggestion", s: mark("txt", "delete", anchor("a", 4, 9)) });
    });
    expect((await s.replace(docx)).status).toBe(200);
    const { doc, review } = await s.now();
    expect(ids(doc.blocks)).toEqual(["a", "b", "c", "c2"]);
    expect(review.suggestions.map((x) => x.id).sort()).toEqual(["st", "txt"]);
  });

  it.runIf(enabled)("goes on serving others while it takes in thousands of fields or comments", async () => {
    const n = 2000;
    /** The longest that nobody else had their turn. */
    const blocked = async (work: () => Promise<{ status: number }>): Promise<number> => {
      let [longest, last] = [0, performance.now()];
      const timer = setInterval(() => ([longest, last] = [Math.max(longest, performance.now() - last), performance.now()]), 2);
      expect((await work()).status).toBe(200);
      await new Promise((r) => setTimeout(r, 5));
      clearInterval(timer);
      return longest;
    };
    const s = await setup(three());
    const saved = await s.save();
    const fields = (kind: string) => edit(saved, (xml) => xml.replace(paragraphWith(xml, "the end of it"), `<w:p>${Array.from({ length: n }, (_, i) => `<w:fldSimple w:instr=" ${kind}${i} x "><w:r><w:t>1</w:t></w:r></w:fldSimple>`).join("")}</w:p>`));
    expect((await s.replace(fields("AA"))).status).toBe(200);
    expect(await blocked(() => s.replace(fields("BB")))).toBeLessThan(1500);
    const many = await setup(document(Array.from({ length: n }, (_, i) => para(`p${i}`, `word${i} and some more ${i}`))), { threads: Array.from({ length: n }, (_, i) => talk(`t${i}`, anchor(`p${i}`, 1, 9), `c${i}`)) });
    const docx = edit(await many.save(), (xml) => xml.replace(/nd some more/g, "nd any more"));
    expect(await blocked(() => many.replace(docx))).toBeLessThan(3000);
    expect((await many.now()).review.threads).toHaveLength(n);
  }, 120_000);

  it.runIf(enabled)("can be taken back by restoring `before`", async () => {
    const s = await setup(three(), { suggestions: [mark("d", "delete", anchor("a", 0, 4))], threads: [talk("t", anchor("c", 0, 3), "And?")] });
    const was = await s.now();
    const docx = edit(await s.save(), (xml) => xml.replace(paragraphWith(xml, "the end of it"), "").replace(/<w:del [^]*?<\/w:del>/, ""));
    const { body } = await s.replace(docx);
    expect(texts((await s.now()).doc.blocks)).toEqual(["first paragraph stays as it is", "The second one was changed in Word"]);
    const [named] = await s.store.listVersions(s.docId);
    expect(named).toMatchObject({ id: body.before, version: 0 });
    expect(await s.restore(0, body.before!)).toBe(200);
    const back = await s.now();
    expect(back.doc.blocks.map((b) => ({ ...b, revision: 0 }))).toEqual(was.doc.blocks);
    expect(back.review.suggestions).toEqual(was.review.suggestions);
    expect(back.review.threads).toEqual(was.review.threads);
  });

  it.runIf(enabled)("says which version a file is of, also to other sites", async () => {
    const s = await setup(three());
    await s.change([{ type: "insertText", at: { blockId: "a", offset: 0 }, text: "x" }]);
    for (const format of ["docx", "pdf"]) {
      const res = await s.app.inject({ method: "GET", url: `/docs/${s.docId}/export.${format}`, headers: { authorization: `Bearer ${s.key}`, origin: "https://example.com" } });
      expect(res.statusCode).toBe(200);
      expect(res.headers["x-document-version"]).toBe("1");
      expect(res.headers["x-document-tag"]).toBe((await s.exported()).tag);
      expect(String(res.headers["access-control-expose-headers"])).toContain("x-document-version, x-document-tag");
    }
  });
});
