// A document that takes long to work out must not hold up anybody else, nor be worked on
// again and again for an index that keeps asking.
import { randomUUID } from "node:crypto";
import type { Document, Suggestion } from "@cw/shared";
import { afterAll, describe, expect, it } from "vitest";
import type { WorkerPool } from "../isolate/pool";
import { MemoryChangeStore } from "../store/memoryStore";

process.env.FILE_JOB_TIMEOUT_MS = "2500"; // read when the pool is made
const { DocumentTexts } = await import("./plainText");
const { files, FileRefusedError, JobError } = await import("../isolate/pool");
const store = new MemoryChangeStore();
const { app } = await (await import("../app")).createApp(store, { linkSecret: "l".repeat(32), admin: false });
afterAll(async () => {
  await app.close();
  await files.close();
});

const style = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const lines = (n: number): Document =>
  ({
    section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 0, right: 0, bottom: 0, left: 0 } },
    blocks: Array.from({ length: n }, (_, i) => ({ kind: "paragraph", id: `p${i}`, revision: 0, runs: [{ text: "Some words of it", style }], style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } })),
  }) as Document;
/** Accepting or rejecting them one after the other takes far longer than the limit. */
const suggestions = (n: number): Suggestion[] =>
  Array.from({ length: n * 2 }, (_, i) => {
    const [blockId, offset] = [`p${i % n}`, i < n ? 0 : 2];
    return { id: `s${i}`, kind: i % 2 ? "insert" : "delete", author: { id: "ada", firstName: "Ada", lastName: "" }, createdAt: 1, anchor: { start: { blockId, offset }, end: { blockId, offset: offset + 1 } } };
  });
const slow = (): Promise<{ docId: string }> => store.createDocument({ version: 1, doc: lines(5000) }, { review: { docId: "", baseVersion: 0, threads: [], suggestions: suggestions(5000) } });

/** Runs `work` and says for how long at most nothing else could happen here. */
async function longestPause<T>(work: () => Promise<T>): Promise<[T, number]> {
  let [last, longest] = [performance.now(), 0];
  const beat = (): void => {
    longest = Math.max(longest, performance.now() - last);
    last = performance.now();
  };
  const timer = setInterval(beat, 5);
  const out = await work();
  beat();
  clearInterval(timer);
  return [out, longest];
}

describe("a document that takes too long", () => {
  it("costs two tries, in a process of its own, until it changes", { timeout: 60_000 }, async () => {
    const { docId } = await slow();
    const text = async () => {
      const at = performance.now();
      const res = await app.inject({ url: `/docs/${docId}/text` });
      return { status: res.statusCode, error: (res.json() as { error?: string }).error, ms: performance.now() - at };
    };
    const [first, pause] = await longestPause(() => Promise.all([text(), text()]));
    expect(first.map((r) => r.status)).toEqual([503, 503]);
    expect(first[0]!.error).toContain("Ask again in a minute");
    expect(Math.max(...first.map((r) => r.ms)), "both waited for the same").toBeLessThan(4500);
    expect(pause).toBeLessThan(1500);
    const second = await text();
    expect(second.status).toBe(422);
    expect(second.error).toContain("Ask again when it has changed");
    const again = await text();
    expect(again).toMatchObject({ status: 422, error: second.error });
    expect(again.ms).toBeLessThan(500);

    // Only what is asked for differently, or has changed, is worked on.
    const ops = suggestions(5000).map(({ id }) => ({ type: "removeSuggestion" as const, id }));
    for (const op of ops) await store.appendReviewOp(docId, { id: op.id, op, dependsOnSeq: 0 });
    expect((await text()).status).toBe(200);
  });

  it.each<["GET" | "POST", string, object?]>([
    ["POST", "copy", { tracked: "accept" }],
    ["GET", "export.docx?tracked=accept"],
  ])("doesn't hold up others with %s /docs/:id/%s either", { timeout: 60_000 }, async (method, path, payload) => {
    const { docId } = await slow();
    const [res, pause] = await longestPause(async () => app.inject({ method, url: `/docs/${docId}/${path}`, ...(payload ? { payload } : {}) }));
    expect(res.statusCode).toBe(422);
    expect(pause).toBeLessThan(1500);
  });
});

describe("the texts of documents", () => {
  const ask = async (answers: Array<() => Promise<{ text: string; words: number }>>) => {
    const { docId } = await store.createDocument({ version: 1, doc: lines(1) });
    const reported: unknown[] = [];
    let asked = 0;
    const pool = { text: () => answers[asked++]!() } as unknown as WorkerPool;
    const texts = new DocumentTexts((_where, e) => reported.push(e), pool);
    const get = () => texts.get(store, "default", docId, "accept").then((t) => t!.text, (e: Error & { statusCode?: number }) => e.statusCode ?? e.message);
    return { docId, reported, get, asked: () => asked };
  };
  const fine = async () => ({ text: "fine", words: 1 });
  const fails = (e: Error) => () => Promise.reject(e);

  it("are asked for again after a moment of trouble", async () => {
    const { get, asked } = await ask([fails(new FileRefusedError("busy", 503)), fails(new Error("the worker is gone")), fine]);
    expect([await get(), await get(), await get(), await get()]).toEqual([503, "the worker is gone", "fine", "fine"]);
    expect(asked()).toBe(3);
  });

  it("are worked out again when a worker was stopped, which need not be the document's fault", async () => {
    const stopped = fails(new FileRefusedError("this file needs too much memory to process"));
    const once = await ask([stopped, fine]);
    expect([await once.get(), await once.get()]).toEqual([503, "fine"]);
    const twice = await ask([stopped, stopped, fine]);
    expect([await twice.get(), await twice.get(), await twice.get()]).toEqual([503, 422, 422]);
    expect(twice.asked()).toBe(2);
    // Another version starts anew.
    await store.appendChange(twice.docId, { id: randomUUID(), docId: twice.docId, baseVersion: 0, siteId: "s", origin: "typing", ts: 1, ops: [{ type: "insertText", at: { blockId: "p0", offset: 0 }, text: "x" }] });
    expect(await twice.get()).toBe("fine");
  });

  it("aren't when the document is at fault, and what is our fault is reported once", async () => {
    const { docId, get, asked, reported } = await ask([fails(new JobError("x is undefined")), fine]);
    expect([await get(), await get()]).toEqual([422, 422]);
    expect([asked(), reported.length]).toEqual([1, 1]);
    await store.appendChange(docId, { id: randomUUID(), docId, baseVersion: 0, siteId: "s", origin: "typing", ts: 1, ops: [{ type: "insertText", at: { blockId: "p0", offset: 0 }, text: "x" }] });
    expect(await get()).toBe("fine");
  });
});
