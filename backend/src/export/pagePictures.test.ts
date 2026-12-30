// The picture of a page over HTTP: when it is another one, who may see it, and what happens when
// more are asked for than can be drawn, or one can't be.
import { blankDocument, mediaIdForBytes, serializeDocument, type Block, type Change, type Document, type Paragraph, type ReviewLayer } from "@cw/shared";
import { afterAll, describe, expect, it, vi } from "vitest";
import { createApp } from "../app";
import { newApiToken } from "../auth/apiToken";
import { signDocToken, tokenAuthorizer } from "../auth/docToken";
import type { ServerEvent } from "../events";
import { files, FileRefusedError, JobError, JobRefused, type WorkerPool } from "../isolate/pool";
import { pngOf } from "../isolate/picture";
import type { MediaRecord } from "../store/ChangeStore";
import { MemoryChangeStore } from "../store/memoryStore";
import { PagePictures, TryLater } from "./pagePictures";

vi.setConfig({ testTimeout: 60_000 });
const store = new MemoryChangeStore();
const { app } = await createApp(store, { linkSecret: "l".repeat(32), admin: false });
afterAll(async () => {
  await app.close();
  await files.close();
});

const style = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
const para = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style }], style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } });
const section = { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } };
const create = async (blocks: Block[]): Promise<string> => (await store.createDocument(serializeDocument({ section, blocks } as Document))).docId;
const get = (path: string, headers: Record<string, string> = {}) => app.inject({ url: `/docs/${path}`, headers });
const sizeOf = (png: Buffer): number[] => [png.readUInt32BE(16), png.readUInt32BE(20)];

describe("GET /docs/:id/pages/:page/image", () => {
  it("gives a PNG as wide as asked for, with the version and the number of pages", async () => {
    const id = await create([para("a", "Hello")]);
    const res = await get(`${id}/pages/1/image`);
    expect(res.statusCode).toBe(200);
    expect(res.headers).toMatchObject({ "content-type": "image/png", "x-document-version": "0", "x-page-count": "1", "cache-control": "private, no-cache" });
    expect(res.rawPayload.subarray(0, 8).toString("latin1")).toBe("\x89PNG\r\n\x1a\n");
    expect(sizeOf(res.rawPayload)).toEqual([480, 621]);
    expect(sizeOf((await get(`${id}/pages/1/image?width=64`)).rawPayload)).toEqual([64, 83]);
    for (const bad of ["pages/1/image?width=63", "pages/1/image?width=1601", "pages/0/image", "pages/x/image"]) expect((await get(`${id}/${bad}`)).statusCode, bad).toBe(400);
  });

  it("doesn't say how many pages there are if it doesn't know", async () => {
    const id = await create(Array.from({ length: 2000 }, (_, i) => para(`p${i}`, `line ${i}`)));
    const res = await get(`${id}/pages/2/image`);
    expect([res.statusCode, res.headers["x-page-count"]]).toEqual([200, undefined]);
  });

  it("answers 304 until the document changes, without drawing", async () => {
    const id = await create([para("a", "Hello")]);
    const first = await get(`${id}/pages/1/image`);
    const etag = first.headers.etag as string;
    expect(etag).toMatch(/^"[\w-]+"$/);
    const drawing = vi.spyOn(files, "picture");
    for (const said of [etag, `W/${etag}`, `"other", ${etag}`]) {
      const again = await get(`${id}/pages/1/image`, { "if-none-match": said });
      expect([again.statusCode, again.body, again.headers.etag]).toEqual([304, "", etag]);
    }
    expect(drawing).not.toHaveBeenCalled();
    drawing.mockRestore();
    expect((await get(`${id}/pages/1/image?width=300`, { "if-none-match": etag })).statusCode).toBe(200);
    await store.appendChange(id, { id: "c", docId: id, baseVersion: 0, siteId: "s", userId: "u", origin: "typing", ts: 1, ops: [{ type: "insertText", at: { blockId: "a", offset: 5 }, text: " there", style }] } as unknown as Change);
    const changed = await get(`${id}/pages/1/image`, { "if-none-match": etag });
    expect([changed.statusCode, changed.headers["x-document-version"]]).toEqual([200, "1"]);
    expect(changed.headers.etag).not.toBe(etag);
    expect(changed.rawPayload.equals(first.rawPayload)).toBe(false);
  });

  it("tells a page that isn't there from a document that isn't", async () => {
    const id = await create([para("a", "Hello")]);
    const page = await get(`${id}/pages/2/image`);
    expect([page.statusCode, page.json()]).toEqual([404, { error: "the document has fewer pages", code: "no-such-page" }]);
    const none = await get("00000000-0000-4000-8000-000000000000/pages/1/image");
    expect([none.statusCode, none.json()]).toEqual([404, { error: "document not found" }]);
  });

  it("doesn't draw what a browser has stopped asking for", async () => {
    const base = await app.listen({ port: 0, host: "127.0.0.1" });
    const [one, two, three] = [await create([para("one", "x")]), await create([para("two", "x")]), await create([para("three", "x")])];
    const asked: string[] = [];
    let go = (): void => undefined;
    const held = new Promise<void>((resolve) => (go = resolve));
    const drawing = vi.spyOn(files, "picture").mockImplementation(async ({ doc }) => {
      asked.push(doc.blocks[0]!.id);
      if (asked.length === 1) await held;
      return { png: new Uint8Array(1), width: 1, height: 1, empty: false };
    });
    const first = fetch(`${base}/docs/${one}/pages/1/image`);
    await vi.waitFor(() => expect(asked).toEqual(["one"]));
    const tab = new AbortController();
    const second = fetch(`${base}/docs/${two}/pages/1/image`, { signal: tab.signal }).catch(() => "stopped");
    await new Promise((r) => setTimeout(r, 200));
    const third = fetch(`${base}/docs/${three}/pages/1/image`);
    await new Promise((r) => setTimeout(r, 200));
    tab.abort();
    expect(await second).toBe("stopped");
    await new Promise((r) => setTimeout(r, 200));
    go();
    expect([(await first).status, (await third).status]).toEqual([200, 200]);
    expect(asked).toEqual(["one", "three"]);
    drawing.mockRestore();
  });

  it("draws the images that were stored for the document, and no others", async () => {
    const red = pngOf(new Uint8Array(40 * 40 * 4).map((_, i) => (i % 4 === 0 ? 255 : 0)), 40, 40);
    const image = await mediaIdForBytes(red);
    const block = { kind: "image", id: "i", revision: 0, src: "", mediaId: image, widthPx: 300, heightPx: 300, align: "left" } as unknown as Block;
    const [mine, other] = [await create([block]), await create([block])];
    const before = await get(`${mine}/pages/1/image`);
    // It has to be asked for again: the image changes nothing in the document.
    expect([before.headers.etag, before.headers["cache-control"]]).toEqual([undefined, "no-store"]);
    await store.putMedia({ hash: image, bytes: red, mime: "image/png" } as MediaRecord);
    await store.linkMedia(mine, [image]);
    const after = await get(`${mine}/pages/1/image`);
    expect(after.headers.etag).toBeDefined();
    expect(after.rawPayload.equals(before.rawPayload)).toBe(false);
    expect((await get(`${other}/pages/1/image`)).rawPayload.equals(before.rawPayload)).toBe(true);
  });
});

describe("what the picture of a page may show", () => {
  it("is the same for everybody who may read, with one ETag: no comments, and the text without suggestions", async () => {
    const KEY = { kid: "k", secret: "s".repeat(32) };
    const own = new MemoryChangeStore();
    const events: ServerEvent[] = [];
    const other = await createApp(own, { authorize: tokenAuthorizer([KEY]), linkSecret: "l".repeat(32), admin: false, onEvent: (e) => void events.push(e) });
    try {
      const ada = { id: "ada", firstName: "Ada", lastName: "" };
      const at = (start: number, end: number) => ({ start: { blockId: "a", offset: start }, end: { blockId: "a", offset: end } });
      const ns = own.scoped("ns");
      const make = async (text: string, review?: ReviewLayer): Promise<string> =>
        (await ns.createDocument(serializeDocument({ section, blocks: [para("a", text)] } as Document), review ? { review } : {})).docId;
      const discussed = await make("Hello new world", {
        docId: "", baseVersion: 0,
        suggestions: [{ id: "i", kind: "insert", anchor: at(6, 10), author: ada, createdAt: 1 }, { id: "d", kind: "delete", anchor: at(0, 6), author: ada, createdAt: 1 }],
        threads: [{ id: "t", status: "open", anchor: at(0, 5), comments: [{ id: "c", author: ada, body: [{ text: "Secret", style }], createdAt: 1 }] }],
      } as ReviewLayer);
      const plain = await make("Hello world");
      const { token: apiKey, tokenHash, prefix } = newApiToken();
      await ns.createApiToken({ name: "host", tokenHash, prefix });
      const draw = async (doc: string, credential: string, seen = ""): Promise<{ png: Buffer; etag: string; status: number }> => {
        const res = await other.app.inject({ url: `/docs/${doc}/pages/1/image`, headers: { "x-api-key": credential, ...(seen ? { "if-none-match": seen } : {}) } });
        return { png: res.rawPayload, etag: res.headers.etag as string, status: res.statusCode };
      };
      const expected = (await draw(plain, apiKey)).png;
      const { png, etag } = await draw(discussed, apiKey);
      expect(png.equals(expected)).toBe(true);
      for (const more of [{ role: "write" }, { role: "read" }, { role: "read", history: false, comments: false }]) {
        const token = signDocToken(KEY, { sub: "ada", name: "Ada", ns: "ns", doc: discussed, exp: Math.floor(Date.now() / 1000) + 300, ...more });
        const drawn = await draw(discussed, token);
        expect([drawn.status, drawn.etag, drawn.png.equals(expected)], JSON.stringify(more)).toEqual([200, etag, true]);
        expect((await draw(discussed, token, etag)).status).toBe(304);
      }
      // Nobody has opened the document by that.
      expect(events).toEqual([]);
    } finally {
      await other.app.close();
    }
  });

  it("is a white page for a new document, never a 404", async () => {
    const { docId } = await store.createDocument(serializeDocument(blankDocument()));
    const res = await get(`${docId}/pages/1/image`);
    expect([res.statusCode, res.headers["x-page-empty"], res.headers["x-page-count"]]).toEqual([200, "true", "1"]);
    const none = await get(`${await create([])}/pages/1/image`);
    expect([none.statusCode, none.headers["x-page-empty"]]).toEqual([200, "true"]);
    expect((await get(`${await create([para("a", "x")])}/pages/1/image`)).headers["x-page-empty"]).toBeUndefined();
  });
});

describe("the queue for pictures", () => {
  const picture = { png: new Uint8Array(1), width: 1, height: 1, empty: false, pages: 1 };
  /** A pool in which each picture waits to be let go, or fails. */
  const make = (answer: () => Promise<typeof picture> = async () => picture, fetcher?: typeof fetch) => {
    const asked: string[] = [];
    let let_ = (): void => undefined;
    let held = false;
    const pool = {
      picture: async (input: { doc: Document }) => {
        asked.push(input.doc.blocks[0]!.id);
        if (held) await new Promise<void>((go) => (let_ = go));
        return answer();
      },
    } as unknown as Pick<WorkerPool, "picture">;
    const report = vi.fn();
    return { asked, report, pictures: new PagePictures(report, pool, fetcher), hold: () => void (held = true), release: () => ((held = false), let_()) };
  };
  const here = (): boolean => false;
  const ask = async (p: PagePictures, docId: string, gone = here, page = 1, width = 480) =>
    p.get(store, { docId, page, width }, (await p.version(store, docId))!, {}, gone);
  const settled = (): Promise<void> => new Promise((r) => setTimeout(r, 20));

  it("draws one at a time in the order asked for, without those that nobody waits for", async () => {
    const { pictures, asked, hold, release } = make();
    const ids = await Promise.all(["one", "two", "three"].map((id) => create([para(id, "x")])));
    hold();
    const first = ask(pictures, ids[0]!);
    await settled();
    let gone = false;
    const second = ask(pictures, ids[1]!, () => gone);
    const third = ask(pictures, ids[2]!);
    await settled();
    expect(asked).toEqual(["one"]);
    gone = true;
    release();
    expect(await first).toEqual({ picture, version: 0, lacking: false });
    expect(await second).toBeUndefined();
    expect(await third).toEqual({ picture, version: 0, lacking: false });
    expect(asked).toEqual(["one", "three"]);
  });

  it("sends away whoever comes when 40 are waiting, and takes the place of those who left", async () => {
    const { pictures, hold, release } = make();
    const id = await create([para("a", "x")]);
    hold();
    const drawing = ask(pictures, id);
    await settled();
    let gone = false;
    const waiting = Array.from({ length: 40 }, (_, i) => ask(pictures, id, () => gone && i < 5));
    await settled();
    await expect(ask(pictures, id)).rejects.toMatchObject({ statusCode: 503, seconds: 5 });
    gone = true;
    const late = ask(pictures, id);
    await settled();
    release();
    const all = await Promise.all([drawing, ...waiting, late]);
    expect(all.filter((a) => a === undefined)).toHaveLength(5);
    expect(await ask(pictures, id)).toEqual({ picture, version: 0, lacking: false });
  });

  it("doesn't let anybody wait for half a minute", async () => {
    const { pictures, hold, release } = make();
    const id = await create([para("a", "x")]);
    hold();
    const drawing = ask(pictures, id);
    await settled();
    const waiting = ask(pictures, id);
    await settled();
    const now = Date.now();
    const clock = vi.spyOn(Date, "now").mockReturnValue(now + 31_000);
    release();
    await expect(waiting).rejects.toBeInstanceOf(TryLater);
    clock.mockRestore();
    await drawing;
    expect(await ask(pictures, id)).toEqual({ picture, version: 0, lacking: false });
  });

  it("lets nobody wait for the fonts of another document, and draws that one without them", async () => {
    const real = AbortSignal.timeout.bind(AbortSignal);
    const limits: number[] = [];
    const limit = vi.spyOn(AbortSignal, "timeout").mockImplementation((ms) => (limits.push(ms), real(300)));
    const warned = vi.spyOn(console, "warn").mockReturnValue(undefined);
    try {
      let fetched = 0;
      const { pictures, asked } = make(undefined, (async () => (fetched++, new Promise(() => undefined))) as unknown as typeof fetch); // nobody answers
      const withFonts = async (name: string): Promise<string> => {
        const face = (i: number, style: string): string => `https://fonts.invalid/${name}/${i}/${style}`;
        const fontsConfig = { disableBuiltin: [], fonts: Array.from({ length: 20 }, (_, i) => ({ family: `F${i}`, faces: { regular: face(i, "r"), bold: face(i, "b"), italic: face(i, "i"), boldItalic: face(i, "bi") }, sizing: { ascent: 0.9, descent: 0.2 } })) };
        return (await store.createDocument(serializeDocument({ section, blocks: [para(name, "x")] } as Document), { fontsConfig })).docId;
      };
      const slow = await Promise.all(["one", "two", "three"].map(withFonts));
      const plain = await create([para("plain", "x")]);
      const all = slow.map((id) => ask(pictures, id));
      await settled();
      expect(await ask(pictures, plain)).toEqual({ picture, version: 0, lacking: false });
      expect(asked).toEqual(["plain"]);
      const start = Date.now();
      expect(await Promise.all(all)).toEqual(slow.map(() => ({ picture, version: 0, lacking: true })));
      expect(Date.now() - start).toBeLessThan(2_000);
      expect([limits[0], fetched]).toEqual([5_000, 8]); // the rest had no turn
    } finally {
      limit.mockRestore();
      warned.mockRestore();
    }
  });

  it("holds few documents at a time", async () => {
    const { pictures, hold, release } = make();
    const id = await create([para("a", "x")]);
    const loading = vi.spyOn(store, "getFontsConfig");
    hold();
    const all = Array.from({ length: 10 }, () => ask(pictures, id));
    await settled();
    expect(loading).toHaveBeenCalledTimes(4);
    release();
    expect((await Promise.all(all)).every((a) => a?.picture === picture)).toBe(true);
    loading.mockRestore();
  });

  it("tries a page that took too long once more, and then not until the document changes", async () => {
    let fails = true;
    const { pictures, asked } = make(async () => {
      if (fails) throw new FileRefusedError("this file takes too long to process");
      return picture;
    });
    const id = await create([para("a", "Hello")]);
    await expect(ask(pictures, id)).rejects.toMatchObject({ statusCode: 503, seconds: 60 });
    await expect(ask(pictures, id)).rejects.toMatchObject({ statusCode: 422 });
    await expect(ask(pictures, id)).rejects.toMatchObject({ statusCode: 422 });
    expect(asked).toHaveLength(2);
    fails = false;
    await store.appendChange(id, { id: "c", docId: id, baseVersion: 0, siteId: "s", userId: "u", origin: "typing", ts: 1, ops: [{ type: "insertText", at: { blockId: "a", offset: 5 }, text: "!", style }] } as unknown as Change);
    expect(await ask(pictures, id)).toEqual({ picture, version: 1, lacking: false });
  });

  it("knows of a document that can't be laid out in every width, and for the pages after that one", async () => {
    const { pictures, asked, hold, release } = make(async () => { throw new FileRefusedError("this file takes too long to process"); });
    const id = await create([para("a", "x")]);
    await expect(ask(pictures, id, here, 3, 480)).rejects.toMatchObject({ statusCode: 503 });
    hold();
    // Asked for before it was known.
    const both = [ask(pictures, id, here, 3, 240), ask(pictures, id, here, 4, 300)].map((p) => p.catch((e: Error) => e));
    await settled();
    release();
    expect(await Promise.all(both)).toMatchObject([{ statusCode: 422 }, { statusCode: 422 }]);
    for (const [page, width] of [[3, 64], [3, 1600], [9, 480]] as const) await expect(ask(pictures, id, here, page, width)).rejects.toMatchObject({ statusCode: 422 });
    expect(asked).toHaveLength(2);
    await expect(ask(pictures, id, here, 1)).rejects.toMatchObject({ statusCode: 503 }); // may be easier
    expect(asked).toHaveLength(3);
  });

  it("doesn't try again what the worker refused, and reports what is a fault of ours", async () => {
    const id = await create([para("a", "x")]);
    const refused = make(async () => { throw new JobRefused("this page needs too much memory to draw"); });
    for (let i = 0; i < 2; i++) await expect(ask(refused.pictures, id)).rejects.toMatchObject({ statusCode: 422, message: expect.stringContaining("too much memory") });
    await expect(ask(refused.pictures, id, here, 1, 240)).rejects.toMatchObject({ statusCode: 422 });
    expect([refused.asked.length, refused.report.mock.calls.length]).toEqual([1, 0]);
    // What is on that page says nothing about the others.
    await expect(ask(refused.pictures, id, here, 2)).rejects.toMatchObject({ statusCode: 422 });
    expect(refused.asked).toHaveLength(2);
    const broken = make(async () => { throw new JobError("x is not a function"); });
    for (let i = 0; i < 2; i++) await expect(ask(broken.pictures, id)).rejects.toMatchObject({ statusCode: 422, message: expect.not.stringContaining("not a function") });
    expect([broken.asked.length, broken.report.mock.calls.length]).toEqual([1, 1]);
  });

  it("doesn't put it down to a document when large files are being worked on", async () => {
    const id = await create([para("a", "x")]);
    const { asked, report, pictures } = make(async () => { throw new FileRefusedError("large files are being worked on", 503); });
    for (let i = 0; i < 3; i++) await expect(ask(pictures, id)).rejects.toMatchObject({ statusCode: 503, seconds: 5 });
    expect([asked.length, report.mock.calls.length]).toEqual([3, 0]);
  });
});
