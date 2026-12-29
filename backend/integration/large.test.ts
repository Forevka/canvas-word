// Edits that are too large for a socket, and people with the released editor 0.13.0 beside
// today's: real clients of both versions and the real server.
import type { AddressInfo } from "node:net";
import {
  applyEdit, completeOp, defaultStylesheet, emptyReview, freshId, serializeDocument, shareStyles, textOfRuns,
  type Change, type CharStyle, type Document, type NamedStyle, type Op, type Paragraph, type ReviewLayer, type ReviewOp, type TableBlock,
} from "@cw/shared";
import { afterAll, afterEach, beforeAll, expect, it, vi } from "vitest";
import { WebSocket as NodeWebSocket } from "ws";
import * as Released from "../../test-fixtures/released/editor-0.13.0.mjs";
import { Backend } from "../../frontend/src/sync/backend";
import { fetchChanges, postLarge } from "../../frontend/src/sync/collab";
import { SyncClient, type SyncEditor } from "../../frontend/src/sync/SyncClient";

vi.hoisted(() => Object.assign(process.env, { WS_MAX_PAYLOAD: "60000", BACKEND_BODY_LIMIT: "400000" }));
const { createApp } = await import("../src/app");
const { newApiToken } = await import("../src/auth/apiToken");
const { MemoryChangeStore } = await import("../src/store/memoryStore");
const { loadDocument } = await import("../src/store/history");

const S: CharStyle = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const P = { align: "left" as const, lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const para = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: S }], style: P });
const table = (rows: number, columns: number): TableBlock =>
  ({
    kind: "table", id: "t", revision: 0, colFractions: Array<number>(columns).fill(1 / columns),
    rows: Array.from({ length: rows }, (_, r) => ({ cells: Array.from({ length: columns }, (_, c) => ({ id: `c${r}-${c}`, blocks: [para(`p${r}-${c}`, `Customer ${r}`)] })) })),
  }) as unknown as TableBlock;
/** Text that doesn't get smaller by compressing. */
const noise = (length: number): string => Array.from({ length }, () => String.fromCharCode(97 + Math.floor(Math.random() * 26))).join("");

/** An editor without a screen. */
class Editor implements SyncEditor {
  sync!: SyncClient;
  readonly refused: string[] = [];
  review: ReviewLayer = emptyReview("d");
  constructor(public doc: Document, readonly released: boolean) {}
  getDocument(): Document { return this.doc; }
  applyRemote(next: Document): void { this.doc = next; }
  getReview(): ReviewLayer { return this.review; }
  seedReview(layer: ReviewLayer): void { this.review = layer; }
  applyRemoteReviewOp(): void {}
  setPeerPresence(): void {}
  removePeer(): void {}
  /** Does it, and gives what undoes it. */
  edit(...ops: Op[]): Op[] {
    const [done, back]: [Op[], Op[]] = [[], []];
    const own = this.released ? Released : { applyEdit, completeOp };
    for (const raw of ops) for (const one of this.released ? [raw] : shareStyles(this.doc, raw, true)) {
      const op = own.completeOp(this.doc, one);
      const { doc, inverse } = own.applyEdit(this.doc, op);
      this.doc = doc;
      done.push(op);
      back.unshift(inverse);
    }
    this.sync.localEdit(done);
    return back;
  }
  type(text: string): void { this.edit({ type: "insertText", at: { blockId: "a", offset: 0 }, text }); }
  get text(): string { return textOfRuns((this.doc.blocks.find((b) => b.id === "a") as Paragraph).runs); }
}

const realWebSocket = globalThis.WebSocket;
beforeAll(() => void ((globalThis as { WebSocket: unknown }).WebSocket = NodeWebSocket));
afterAll(() => void (globalThis.WebSocket = realWebSocket));
const stops: (() => unknown)[] = [];
afterEach(async () => {
  for (const stop of stops.splice(0).reverse()) await stop();
});

async function start(rows = 2, columns = 2) {
  const store = new MemoryChangeStore();
  const { app } = await createApp(store, { authorize: null });
  await app.listen({ port: 0, host: "127.0.0.1" });
  stops.push(() => app.close());
  const doc = { section: { pageWidthPx: 800, pageHeightPx: 1000, marginPx: { top: 1, right: 1, bottom: 1, left: 1 } }, blocks: [para("a", "First."), table(rows, columns), para("z", "Last.")], stylesheet: defaultStylesheet() } as unknown as Document;
  const { docId } = await store.createDocument(serializeDocument(doc));
  const url = `http://127.0.0.1:${(app.server.address() as AddressInfo).port}`;
  const backend = new Backend(url);
  const people: Editor[] = [];
  const join = async (released = false): Promise<Editor> => {
    const now = (await (await fetch(`${url}/docs/${docId}/document`)).json()) as { doc: Document; version: number };
    const e = new Editor(now.doc, released);
    e.sync = new (released ? Released.SyncClient : SyncClient)({
      wsUrl: backend.wsUrl, docId, editor: e, startVersion: now.version,
      // 0.13.0 asks for them without a version of the protocol.
      fetchChanges: released ? async (since) => ((await (await fetch(`${url}/docs/${docId}/changes?since=${since}`)).json()) as { changes: Change[] }).changes : (since) => fetchChanges(backend, docId, since),
      ...(released ? {} : { post: (what) => postLarge(backend, docId, what) }),
      onRefused: (code, message) => e.refused.push(`${code} ${message}`),
    });
    e.sync.connect();
    stops.push(() => e.sync.destroy());
    people.push(e);
    await vi.waitFor(() => expect(e.sync.status().state).toBe("online"));
    return e;
  };
  const served = async (): Promise<Document> => (await loadDocument(store, docId))!.doc;
  const settled = (): Promise<void> =>
    vi.waitFor(async () => {
      const head = await store.getHead(docId);
      for (const e of people) expect([e.sync.status(), e.sync.getVersion()]).toEqual([{ state: "online", pending: 0 }, head]);
    }, { timeout: 15_000 });
  return { store, docId, url, join, served, settled };
}
/** Revisions are each editor's own. */
const content = (d: Document): unknown => JSON.parse(JSON.stringify(d, (k, v: unknown) => (k === "revision" ? undefined : v)));
const style = (id: string): NamedStyle => ({ id, name: id, type: "paragraph", char: { bold: true }, para: {} }) as NamedStyle;
const sheetWith = (d: Document, id: string): Op => ({ type: "setStylesheet", stylesheet: { ...d.stylesheet!, styles: [...d.stylesheet!.styles, style(id)] } });

it("saves an edit that is too large for a socket, and what is typed after it", async () => {
  const { join, served, settled } = await start(120, 5);
  const [ann, ben] = [await join(), await join()];
  const back = ann.edit({ type: "removeTableColumn", tableId: "t", colIndex: 3 });
  await settled();
  expect(JSON.stringify(back).length).toBeGreaterThan(60_000);
  ann.edit(...back);
  ann.type("after ");
  ben.type("ben ");
  await settled();
  expect(content(ann.doc)).toEqual(content(await served()));
  expect(content(ben.doc)).toEqual(content(ann.doc));
  expect(ann.text).toContain("after ");
  expect(ann.text).toContain("ben ");
  expect((ann.doc.blocks[1] as TableBlock).rows[7]!.cells).toHaveLength(5);
});

it("saves a comment that is too large for a socket", async () => {
  const { store, docId, join, settled } = await start();
  const ann = await join();
  const about = { start: { blockId: "a", offset: 0 }, end: { blockId: "a", offset: 5 } };
  const comment = { id: "c", author: { id: "ann", firstName: "Ann", lastName: "" }, createdAt: 1, body: [{ text: noise(80_000), style: S }] };
  ann.sync.localReviewOp({ type: "addThread", t: { id: "t1", anchor: about, comments: [comment], resolved: false } } as unknown as ReviewOp);
  await settled();
  expect(await store.getReviewOps(docId)).toHaveLength(1);
});

it("goes on without an edit that is too large for the server, once that is undone", async () => {
  const { join, served, settled } = await start();
  const [ann, ben] = [await join(), await join()];
  ann.edit({ type: "insertBlock", index: 0, block: para("huge", noise(900_000)) });
  ann.type("after ");
  await vi.waitFor(() => expect(ann.refused).toHaveLength(1), { timeout: 10_000 });
  expect(ann.refused[0]).toMatch(/^413 it is too large/);
  expect(ann.sync.status()).toEqual({ state: "failed", pending: 2 });
  ben.type("ben ");
  await vi.waitFor(() => expect(ben.sync.status().pending).toBe(0));
  await ann.sync.leaveOutRefused();
  await settled();
  expect(ann.text).toContain("after ");
  expect(ann.text).toContain("ben ");
  expect(ann.doc.blocks.map((b) => b.id)).toEqual(["a", "t", "z"]);
  expect(content(ann.doc)).toEqual(content(await served()));
  expect(ann.refused).toHaveLength(1);
});

it("refuses a Word file that is too large, and leaves the document as it is", async () => {
  const { store, docId, url, served } = await start();
  const { token, tokenHash, prefix } = newApiToken();
  await store.createApiToken({ name: "host", tokenHash, prefix });
  const before = content(await served());
  const res = await fetch(`${url}/docs/${docId}/replace`, { method: "POST", headers: { "x-api-key": token, "content-type": "application/octet-stream" }, body: noise(400_001) });
  expect([res.status, await res.json()]).toEqual([413, { error: "Request body is too large" }]);
  expect(await store.getHead(docId)).toBe(0);
  expect(await store.listVersions(docId)).toEqual([]);
  expect(content(await served())).toEqual(before);
});

it("tells a tab with 0.13.0 that an edit is too large, where it would send it for ever", async () => {
  const { join } = await start();
  const old = await join(true);
  old.type("before ");
  await vi.waitFor(() => expect(old.sync.status().pending).toBe(0));
  old.edit({ type: "insertBlock", index: 0, block: para("large", noise(80_000)) });
  await vi.waitFor(() => expect(old.refused).toHaveLength(1), { timeout: 10_000 });
  expect(old.refused[0]).toBe("4426 your last change is too large to be saved, and this tab has an old version of the editor");
  expect(old.sync.status().state).toBe("failed");
  old.sync.destroy();
  const reloaded = await join(true);
  expect(reloaded.text).toBe("before First.");
}, 20_000);

it("gives a tab with 0.13.0 the styles that others change, and keeps what it types meanwhile", async () => {
  const { join, served, settled } = await start();
  const [old, ann] = [await join(true), await join()];
  for (let i = 0; i < 4; i++) {
    old.type(`old${i} `);
    ann.edit(sheetWith(ann.doc, `Style ${i}`), { type: "setParaStyle", blockId: "z", patch: { namedStyle: `Style ${i}` } });
    old.type(`more${i} `);
    ann.type(`ann${i} `);
    if (i % 2) await settled();
  }
  old.edit(sheetWith(old.doc, "Of the old one"));
  await settled();
  const now = await served();
  expect(content(old.doc)).toEqual(content(now));
  expect(content(ann.doc)).toEqual(content(now));
  expect(now.stylesheet!.styles.map((s) => s.id)).toEqual(expect.arrayContaining(["Style 0", "Style 1", "Style 2", "Style 3", "Of the old one"]));
  for (const word of [0, 1, 2, 3].flatMap((i) => [`old${i} `, `more${i} `, `ann${i} `])) expect(old.text.split(word)).toHaveLength(2);
  expect(old.refused).toEqual([]);
});

it("leaves everybody the same table when the last two columns are deleted at the same time", async () => {
  const { join, served, settled } = await start();
  const [old, ann] = [await join(true), await join()];
  old.edit({ type: "removeTableColumn", tableId: "t", colIndex: 0 });
  ann.edit({ type: "removeTableColumn", tableId: "t", colIndex: 1 });
  await settled();
  const now = await served();
  expect((now.blocks[1] as TableBlock).rows.map((r) => r.cells.length)).toEqual([1, 1]);
  expect(content(old.doc)).toEqual(content(now));
  expect(content(ann.doc)).toEqual(content(now));
});
