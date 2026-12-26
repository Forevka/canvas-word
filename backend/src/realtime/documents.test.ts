import { afterEach, describe, expect, it } from "vitest";
import { serializeDocument, textOfRuns, type CommentThread, type Document, type Op, type Paragraph, type ReviewOp } from "@cw/shared";
import { createApp } from "../app";
import { CHECKPOINT_OPS, loadWithReview } from "../store/history";
import { MemoryChangeStore } from "../store/memoryStore";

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

  it("is left as it is after the checkpoint", async () => {
    const { store, docId, review } = await behind();
    expect((await review("r1", { type: "addThread", t: thread("t", "a", 0, 3) }, 2)).statusCode).toBe(200);
    expect((await store.getReviewOps(docId))[0]).toMatchObject({ dependsOnSeq: 2, op: { t: { anchor: { start: { offset: 0 } } } } });
  });
});
