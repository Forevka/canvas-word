import { afterEach, describe, expect, it } from "vitest";
import { serializeDocument, textOfRuns, type CommentThread, type Document, type Op, type Paragraph, type ReviewOp, type ReviewOpEnvelope } from "@cw/shared";
import { createApp } from "../app";
import type { Principal } from "../auth/access";
import type { ChangeStore } from "../store/ChangeStore";
import { CHECKPOINT_OPS, loadWithReview } from "../store/history";
import { MemoryChangeStore } from "../store/memoryStore";
import type { WebhookDispatcher } from "../webhooks/dispatcher";
import type { Broadcaster } from "./Broadcaster";
import { Documents } from "./documents";

const style = { fontFamily: "Arial", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const para = (id: string, text: string): Paragraph => ({
  kind: "paragraph", id, revision: 0, runs: [{ text, style }],
  style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 },
});
const typed: Op = { type: "insertText", at: { blockId: "a", offset: 0 }, text: "x" };
const thread = (id: string, blockId: string, from: number, to: number): CommentThread => ({
  id, status: "open", anchor: { start: { blockId, offset: from }, end: { blockId, offset: to } },
  comments: [{ id: `${id}-1`, author: { id: "ann", firstName: "Ann", lastName: "" }, body: [{ text: "Really?", style }], createdAt: 1 }],
});

const closing: Array<() => unknown> = [];
afterEach(async () => {
  for (const c of closing.splice(0)) await c();
});

const setup = async () => {
  const store = new MemoryChangeStore();
  const { docId } = await store.createDocument(serializeDocument({
    section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
    blocks: [para("a", "The first paragraph"), para("b", "The second one")],
  } as Document));
  const { app } = await createApp(store, { authorize: null });
  closing.push(() => app.close());
  let n = 0;
  const change = async (ops: Op[]): Promise<void> => {
    const res = await app.inject({ method: "POST", url: `/docs/${docId}/changes`, payload: { id: `c${n}`, docId, baseVersion: n++, siteId: "s", origin: "typing", ts: 1, ops } });
    expect(res.statusCode).toBe(200);
  };
  const review = (id: string, op: ReviewOp, dependsOnSeq: number) => app.inject({ method: "POST", url: `/docs/${docId}/review/ops`, payload: { id, op, dependsOnSeq } });
  const checkpointed = async (): Promise<number | undefined> => (await store.getReviewSnapshot(docId))?.version;
  return { store, docId, change, review, checkpointed };
};

describe("two servers on one database", () => {
  const who = { namespace: "default", role: "write", docId: "*", open: false } as unknown as Principal;
  const server = (store: ChangeStore, told: string[]) =>
    new Documents(store, { publish() {}, publishReview: (_n: string, _d: string, e: ReviewOpEnvelope) => void told.push(e.id!) } as unknown as Broadcaster, { onReviewOp: async () => {} } as unknown as WebhookDispatcher);

  it("don't take a reply to a thread that the other is just deleting", async () => {
    const { store, docId } = await setup();
    const told: string[] = [];
    const [one, other] = [server(store, told), server(store, told)];
    await one.review(docId, who, { id: "1", op: { type: "addThread", t: thread("t", "a", 0, 3) }, dependsOnSeq: 0 });
    // Deleted after the other server has looked.
    const getReviewOps = store.getReviewOps.bind(store);
    store.getReviewOps = async (...args) => {
      const seen = await getReviewOps(...args);
      store.getReviewOps = getReviewOps;
      await one.review(docId, who, { id: "2", op: { type: "removeThread", id: "t" }, dependsOnSeq: 0 });
      return seen;
    };
    const reply = other.review(docId, who, { id: "3", op: { type: "addComment", threadId: "t", c: thread("r", "a", 0, 3).comments[0]! }, dependsOnSeq: 0 });
    await expect(reply).rejects.toMatchObject({ statusCode: 409, message: "This comment was deleted." });
    expect(told).toEqual(["1", "2"]);
    expect((await store.getReviewOps(docId)).map((e) => e.id)).toEqual(["1", "2"]);
  });
});

describe("a new block", () => {
  it("is stored with the index that its neighbours have by now, which is all that older editors go by", async () => {
    const { store, docId, change } = await setup();
    const { app } = await createApp(store, { authorize: null });
    closing.push(() => app.close());
    await change([{ type: "splitParagraph", at: { blockId: "a", offset: 4 }, newBlockId: "a2" }]);
    const op: Op = { type: "insertBlock", index: 2, block: para("new", "New"), after: "b", before: null };
    const res = await app.inject({ method: "POST", url: `/docs/${docId}/changes`, payload: { id: "late", docId, baseVersion: 0, siteId: "t", origin: "command", ts: 1, ops: [op] } });
    expect(res.statusCode).toBe(200);
    expect((await store.getChanges(docId, 1))[0]!.ops).toEqual([{ ...op, index: 3 }]);
    expect((await loadWithReview(store, docId))!.doc.blocks.map((b) => b.id)).toEqual(["a", "a2", "b", "new"]);
  });
});

describe("checkpoints", () => {
  it("come sooner when changes are large", async () => {
    const { store, docId, change, checkpointed } = await setup();
    const part = Array.from({ length: CHECKPOINT_OPS / 2 - 1 }, () => typed);
    await change(part);
    await change(part);
    await change([typed]);
    expect(await checkpointed()).toBeUndefined();
    await change([typed]);
    await expect.poll(checkpointed).toBe(4);
    await change([typed]); // counting starts again
    await change([...part, ...part, typed, typed]);
    await expect.poll(checkpointed).toBe(6);
    expect(textOfRuns(((await loadWithReview(store, docId))!.doc.blocks[0] as Paragraph).runs)).toHaveLength(2 * CHECKPOINT_OPS + 1 + "The first paragraph".length);
  });
});

describe("a comment made on a version from before the last checkpoint", () => {
  const behind = async () => {
    const s = await setup();
    await s.change([{ type: "removeBlock", blockId: "b" }]);
    await s.change(Array.from({ length: CHECKPOINT_OPS }, () => typed));
    await expect.poll(s.checkpointed).toBe(2);
    await s.change([typed]);
    return s;
  };

  it("is stored where its words are now, so that nobody has to replay what came between", async () => {
    const { store, docId, review } = await behind();
    expect((await review("r1", { type: "addThread", t: thread("t", "a", 4, 9) }, 0)).statusCode).toBe(200);
    expect((await review("r2", { type: "setThreadStatus", threadId: "t", status: "resolved" }, 0)).statusCode).toBe(200);
    expect((await store.getReviewOps(docId)).map((e) => e.dependsOnSeq)).toEqual([3, 2]);
    const getChanges = store.getChanges.bind(store);
    let read = 0;
    store.getChanges = async (...args) => {
      const changes = await getChanges(...args);
      read += changes.length;
      return changes;
    };
    const now = (await loadWithReview(store, docId))!;
    expect(read).toBe(1);
    const { status, anchor } = now.review.threads[0]!;
    expect(status).toBe("resolved");
    expect(textOfRuns((now.doc.blocks[0] as Paragraph).runs).slice(anchor.start.offset, anchor.end.offset)).toBe("first");
  });

  it("comes back to its author if the text was deleted, unless it was stored before that", async () => {
    const { store, docId, review } = await behind();
    const op: ReviewOp = { type: "addThread", t: thread("t", "b", 4, 10) };
    const res = await review("r1", op, 0);
    expect([res.statusCode, res.json()]).toEqual([409, { error: "The text this belongs to was deleted." }]);
    expect(await store.getReviewOps(docId)).toEqual([]);
    await store.appendReviewOp(docId, { id: "r1", op, dependsOnSeq: 0 });
    expect((await review("r1", op, 0)).statusCode).toBe(200);
    expect(await store.getReviewOps(docId)).toHaveLength(1);
  });

  it("keeps nobody waiting who comments on the document as it is, and is moved a stretch at a time", async () => {
    const s = await setup();
    for (let i = 0; i < 230; i++) await s.change([typed]);
    await s.change(Array.from({ length: CHECKPOINT_OPS }, () => typed));
    await expect.poll(s.checkpointed).toBe(231);
    let go = (): void => {};
    const gate = new Promise<void>((resolve) => (go = resolve));
    const getChanges = s.store.getChanges.bind(s.store);
    let most = 0;
    s.store.getChanges = async (docId, from, to) => {
      if (from < 231) await gate;
      const changes = await getChanges(docId, from, to);
      most = Math.max(most, changes.length);
      return changes;
    };
    const late = s.review("late", { type: "addThread", t: thread("t", "a", 4, 9) }, 0);
    expect((await s.review("now", { type: "addThread", t: thread("u", "a", 0, 3) }, 231)).statusCode).toBe(200);
    go();
    expect((await late).statusCode).toBe(200);
    expect(most).toBe(100);
    const stored = await s.store.getReviewOps(s.docId);
    expect(stored.map((e) => [e.id, e.dependsOnSeq])).toEqual([["now", 231], ["late", 231]]);
    expect(stored[1]!.op).toMatchObject({ t: { anchor: { start: { offset: 4 + 230 + CHECKPOINT_OPS } } } });
  });

  it("is left as it is after the checkpoint", async () => {
    const { store, docId, review } = await behind();
    expect((await review("r1", { type: "addThread", t: thread("t", "a", 0, 3) }, 2)).statusCode).toBe(200);
    expect((await store.getReviewOps(docId))[0]).toMatchObject({ dependsOnSeq: 2, op: { t: { anchor: { start: { offset: 0 } } } } });
  });
});
