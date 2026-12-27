// Documents and changes with something in them that no editor makes.
import { randomUUID } from "node:crypto";
import { blankDocument, serializeDocument, soundDocument, type Document, type SerializedDocument } from "@cw/shared";
import { afterEach, describe, expect, it } from "vitest";
import { createApp, type CreatedApp } from "../app";
import { exportDoc } from "../export/serverExport";
import { copyDocument } from "../store/copyDocument";
import { MemoryChangeStore } from "../store/memoryStore";

const servers: CreatedApp[] = [];
afterEach(async () => void (await Promise.all(servers.splice(0).map((s) => s.app.close()))));

const blank = serializeDocument(blankDocument());
const malformed = { ...blank, doc: { ...blank.doc, blocks: [null, ...blank.doc.blocks], bookmarks: { a: null } } } as unknown as SerializedDocument;
const last = blank.doc.blocks[0]!.id;

async function setup() {
  const store = new MemoryChangeStore();
  const created = await createApp(store, { authorize: null });
  servers.push(created);
  const call = async (method: "GET" | "POST", url: string, payload?: object) => {
    const res = await created.app.inject({ method, url, ...(payload ? { payload } : {}) });
    return { status: res.statusCode, body: res.json() as { docId: string; doc: Document } };
  };
  const send = async (docId: string, op: unknown) =>
    (await call("POST", `/docs/${docId}/changes`, { id: randomUUID(), docId, baseVersion: (await store.getHead(docId))!, siteId: "s", origin: "typing", ts: 1, ops: [op] })).status;
  return { store, call, send };
}

describe("something malformed", () => {
  it("in a new document is put right before it is stored", async () => {
    const { call } = await setup();
    const { status, body } = await call("POST", "/docs", { snapshot: malformed });
    expect(status).toBe(201);
    const { doc } = (await call("GET", `/docs/${body.docId}/document`)).body;
    expect(soundDocument(doc)).toBe(doc);
    expect(doc.blocks).toHaveLength(2);
  });

  it("in a stored one stays, and the document can still be edited, copied and exported", async () => {
    const { store, call, send } = await setup();
    const { docId } = await store.createDocument(malformed);
    expect((await call("GET", `/docs/${docId}/document`)).body.doc.blocks[0]).toBe(null);
    expect(await send(docId, { type: "insertText", at: { blockId: last, offset: 0 }, text: "Hello" })).toBe(200);
    expect(JSON.stringify((await call("GET", `/docs/${docId}/document`)).body.doc)).toContain("Hello");
    expect((await exportDoc(docId, "docx", store))!.bytes.length).toBeGreaterThan(1000);
    expect(await copyDocument(store, docId)).not.toBe(null);
  });

  it("in a change is refused where the change makes no sense without it", async () => {
    const { store, send } = await setup();
    const { docId } = await store.createDocument(blank);
    for (const op of [{ type: "insertText", at: null, text: "x" }, { type: "insertBlock", index: 0, block: null }, { type: "setDocument", doc: { blocks: [] } }]) expect(await send(docId, op)).toBe(400);
    // Older versions could make no edit any more.
    const cell = (blocks: unknown) => ({ type: "insertBlock", index: 0, block: { kind: "table", id: "t", revision: 0, rows: [{ cells: [{ id: "c", blocks }] }] } });
    for (const op of [cell(null), cell([null]), { type: "setFootnote", noteId: "n", paras: [null] }, { type: "setSectionBand", band: "header", blocks: 5 }]) expect(await send(docId, op)).toBe(400);
    expect(await send(docId, cell([]))).toBe(200);
    // An editor copies styles out of the document, whatever they are there.
    expect(await send(docId, { type: "insertRuns", at: { blockId: last, offset: 0 }, runs: [{ text: "x", style: {} }] })).toBe(200);
    expect(await send(docId, { type: "ofALaterVersion" })).toBe(200);
  });

  it("about what a restored version left of the text isn't taken from an editor", async () => {
    const { store, send } = await setup();
    const { docId } = await store.createDocument(blank);
    for (const more of [{ replaced: ["p"], kept: 5 }, { replaced: ["p"], kept: [null] }, { replaced: 5 }]) {
      expect(await send(docId, { type: "setDocument", doc: blank.doc, ...more })).toBe(200);
    }
    for (const { ops } of await store.getChanges(docId, 0)) expect(ops).toEqual([{ type: "setDocument", doc: blank.doc }]);
    expect(await send(docId, { type: "insertText", at: { blockId: last, offset: 0 }, text: "x" })).toBe(200);
  });

  it("in a comment is refused", async () => {
    const { store, call } = await setup();
    const { docId } = await store.createDocument(blank);
    expect((await call("POST", `/docs/${docId}/review/ops`, { dependsOnSeq: 0, op: { type: "addThread", t: null } })).status).toBe(400);
  });
});
