import { applyChanges, mapThread, serializeDocument, tryApplyEdit, type Change, type CommentThread, type Document, type Op, type Paragraph } from "@cw/shared";
import { paragraphsOf, textOfRuns } from "@cw/shared";
import { describe, expect, it } from "vitest";
import type { Principal } from "../auth/access";
import type { Broadcaster } from "../realtime/Broadcaster";
import { Documents } from "../realtime/documents";
import type { WebhookDispatcher } from "../webhooks/dispatcher";
import { threadsBefore } from "./earlierPlaces";
import { loadWithReview } from "./history";
import { MemoryChangeStore } from "./memoryStore";

const style = { fontFamily: "Arial", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const para = (id: string, text: string): Paragraph => ({
  kind: "paragraph", id, revision: 0, runs: [{ text, style }],
  style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 },
});
const document = (n: number, text: string): Document => ({
  section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks: Array.from({ length: n }, (_, i) => para(`p${i}`, text)),
});
const thread = (id: string, blockId: string, from: number, to: number): CommentThread => ({
  id, status: "open", anchor: { start: { blockId, offset: from }, end: { blockId, offset: to } },
  comments: [{ id: `${id}-1`, author: { id: "ann", firstName: "Ann", lastName: "" }, body: [{ text: "Really?", style }], createdAt: 1 }],
});
const change = (seq: number, ops: Op[]): Change => ({ id: `c${seq}`, docId: "d", baseVersion: seq, siteId: "s", origin: "typing", ts: 1, ops });
const random = (seed: number) => (n: number): number => ((seed = (seed * 48271) % 2147483647) % n);

/** Every edit kept, and gone back over at once. */
function atOnce(then: Document, changes: readonly Change[], threads: readonly CommentThread[]): CommentThread[] {
  const inverses: Op[] = [];
  let doc = then;
  for (const op of changes.flatMap((c) => c.ops)) {
    const res = tryApplyEdit(doc, op);
    if (!res) continue;
    doc = res.doc;
    inverses.push(res.inverse);
  }
  let there = [...threads];
  for (const inverse of inverses.reverse()) {
    const res = tryApplyEdit(doc, inverse)!;
    doc = res.doc;
    there = there.map((t) => mapThread(t, res.mapPosition));
  }
  return there;
}

describe("where comments were at an earlier version", () => {
  it.each([1, 2, 3, 4, 5, 6])("is where going back over every edit leads (%i)", async (seed) => {
    const int = random(seed * 1000 + 7);
    const first = document(12, "Some words to write about.");
    const store = new MemoryChangeStore();
    const { docId } = await store.createDocument(serializeDocument(first));
    let doc = first;
    const changes: Change[] = [];
    const removed: Paragraph[] = [];
    for (let v = 0; v < 1300; v++) {
      const all = paragraphsOf(doc);
      const at = int(all.length);
      const { id: blockId, runs } = all[at]!;
      const { length } = textOfRuns(runs);
      const offset = int(length + 1);
      const next = all[at + 1];
      const pick = int(40);
      const op: Op = pick === 0 ? { type: "splitParagraph", at: { blockId, offset }, newBlockId: `n${v}` }
        : pick <= 2 && next ? { type: "mergeParagraphs", firstBlockId: blockId, second: { blockId: next.id, offset: length, length: textOfRuns(next.runs).length, style: next.style } }
        : pick === 3 && all.length > 4 ? (removed.push(all[at]!), { type: "removeBlock", blockId })
        : pick <= 5 ? { type: "insertBlock", index: at, block: removed.pop() ?? para(`b${v}`, "A new paragraph.") }
        : pick < 20 ? { type: "deleteRange", blockId, start: offset, end: Math.min(length, offset + int(6)) }
        : { type: "insertText", at: { blockId, offset }, text: "word ".slice(0, 1 + int(5)) };
      changes.push(await store.appendChange(docId, change(v, [op])));
      doc = tryApplyEdit(doc, op)?.doc ?? doc;
      if (seed % 2 && v % 500 === 499) await store.putSnapshot(docId, v + 1, serializeDocument(doc));
    }
    const threads = paragraphsOf(doc).flatMap((p) => {
      const { length } = textOfRuns(p.runs);
      return length > 3 ? [thread(`${p.id} in`, p.id, 1, 3), thread(`${p.id} all`, p.id, 0, length)] : [];
    });
    expect(threads.length).toBeGreaterThan(4);
    for (const version of [1, 340, 500, 1200]) {
      const then = { doc: applyChanges(first, changes.slice(0, version)), version };
      expect(await threadsBefore(store, docId, threads, 1300, then, Infinity), `version ${version}`).toEqual(atOnce(then.doc, changes.slice(version), threads));
    }
  });

  it("is given up after a while, with nothing changed", async () => {
    const first = document(3, "Some words.");
    const store = new MemoryChangeStore();
    const { docId } = await store.createDocument(serializeDocument(first));
    for (let v = 0; v < 20; v++) await store.appendChange(docId, change(v, [{ type: "insertText", at: { blockId: "p0", offset: 0 }, text: "x" }]));
    const late = threadsBefore(store, docId, [thread("t", "p0", 1, 3)], 20, { doc: first, version: 0 }, Date.now() - 1);
    await expect(late).rejects.toMatchObject({ statusCode: 503, message: expect.stringContaining("Nothing was changed") });
  });
});

describe("a document with 40,000 edits", () => {
  const EDITS = 40_000;
  const who = { namespace: "default", role: "write", docId: "*", open: false } as unknown as Principal;

  /** How much more memory was in use meanwhile, and how long nobody else had a turn, at most. */
  async function meanwhile(work: () => Promise<unknown>): Promise<{ mb: number; ms: number }> {
    global.gc?.();
    const before = process.memoryUsage().heapUsed;
    let [mb, ms, last] = [0, 0, performance.now()];
    const watch = setInterval(() => {
      mb = Math.max(mb, (process.memoryUsage().heapUsed - before) / 1e6);
      ms = Math.max(ms, performance.now() - last);
      last = performance.now();
    }, 2);
    try {
      await work();
      return { mb, ms: Math.max(ms, performance.now() - last) };
    } finally {
      clearInterval(watch);
    }
  }

  it("can be opened and an early version restored, without much memory or others having to wait", async () => {
    const store = new MemoryChangeStore();
    const { docId } = await store.createDocument(serializeDocument(document(300, "Some words that somebody wrote, and others changed. ".repeat(4))));
    for (let v = 0; v < EDITS; v++) {
      const blockId = `p${(v * 13) % 300}`;
      const op: Op = v % 100 ? { type: "insertText", at: { blockId, offset: v % 25 }, text: "y" } : { type: "splitParagraph", at: { blockId, offset: 100 }, newBlockId: `n${v}` };
      await store.appendChange(docId, change(v, [op]));
    }
    for (let i = 0; i < 20; i++) await store.appendReviewOp(docId, { id: `t${i}`, op: { type: "addThread", t: thread(`t${i}`, `p${i * 7}`, 1, 9) }, dependsOnSeq: EDITS });
    const documents = new Documents(
      store, { publish() {}, publishReview() {} } as unknown as Broadcaster,
      { onReviewOp: async () => {}, onChange() {}, onSuggestion() {}, beforeSuggestion: async () => {} } as unknown as WebhookDispatcher,
    );
    // As after an update: no checkpoint but the first can be used.
    const opened = await meanwhile(() => loadWithReview(store, docId));
    const restored = await meanwhile(() => documents.restore(docId, who, 1));
    expect(await store.getHead(docId)).toBe(EDITS + 1);
    // Far from what it takes with every step kept: gigabytes, and all of the time in one go.
    for (const { mb, ms } of [opened, restored]) {
      expect(mb).toBeLessThan(300);
      expect(ms).toBeLessThan(400);
    }
    await documents.idle();
  }, 180_000);
});
