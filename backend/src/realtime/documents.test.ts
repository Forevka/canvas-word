import { afterEach, describe, expect, it } from "vitest";
import { applyOp, applyOps, rejectSuggestion, serializeDocument, textOfRuns, type Block, type CommentThread, type Document, type Op, type Paragraph, type ReviewOp, type ReviewOpEnvelope, type Suggestion, type TableBlock } from "@cw/shared";
import { createApp } from "../app";
import type { Principal } from "../auth/access";
import type { ChangeStore } from "../store/ChangeStore";
import { checkpoint, CHECKPOINT_OPS, loadWithReview } from "../store/history";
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

  it.each(["before", "while"])("leave a thread open that somebody answered %s it was being resolved by one who hadn't seen that", async (when) => {
    const { store, docId } = await setup();
    const told: string[] = [];
    const [one, other] = [server(store, told), server(store, told)];
    const status = async () => (await loadWithReview(store, docId))!.review.threads[0]!.status;
    const answer = (id: string) => one.review(docId, who, { id, op: { type: "addComment", threadId: "t", c: { ...thread("t", "a", 0, 3).comments[0]!, id } }, dependsOnSeq: 0 });
    const resolve = (id: string, seen?: string[]) => other.review(docId, who, { id, op: { type: "setThreadStatus", threadId: "t", status: "resolved" }, dependsOnSeq: 0, ...(seen ? { seen } : {}) });
    await one.review(docId, who, { id: "1", op: { type: "addThread", t: thread("t", "a", 0, 3) }, dependsOnSeq: 0 });
    if (when === "before") await answer("r");
    else {
      const getReviewOps = store.getReviewOps.bind(store);
      store.getReviewOps = async (...args) => {
        const seen = await getReviewOps(...args);
        store.getReviewOps = getReviewOps;
        await answer("r");
        return seen;
      };
    }
    await resolve("2", ["t-1"]);
    expect(await status()).toBe("open");
    expect((await store.getReviewOps(docId)).map((e) => e.id)).toEqual(["1", "r", "2"]);

    await resolve("3", ["t-1", "r"]);
    expect(await status()).toBe("resolved");
    await answer("r2");
    expect(await status()).toBe("open");
    await resolve("4"); // an older editor doesn't say what it had seen
    expect(await status()).toBe("resolved");
  });

  it("leave a thread resolved that somebody resolved who had read the answer, when one who hadn't does so later", async () => {
    const { store, docId } = await setup();
    const documents = server(store, []);
    const say = (id: string, op: ReviewOp, seen?: string[]) => documents.review(docId, who, { id, op, dependsOnSeq: 0, ...(seen ? { seen } : {}) });
    const [resolved, open] = (["resolved", "open"] as const).map((status): ReviewOp => ({ type: "setThreadStatus", threadId: "t", status }));
    const status = async () => (await loadWithReview(store, docId))!.review.threads[0]!.status;
    await say("1", { type: "addThread", t: thread("t", "a", 0, 3) });
    await say("r", { type: "addComment", threadId: "t", c: { ...thread("t", "a", 0, 3).comments[0]!, id: "r" } });
    await say("2", resolved!, ["t-1", "r"]);
    await say("3", resolved!, ["t-1"]);
    expect(await status()).toBe("resolved");
    await say("4", open!);
    await say("5", resolved!, ["t-1"]);
    expect(await status()).toBe("open");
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

describe("restoring a version", () => {
  const anchor = (blockId: string, from: number, to: number) => ({ start: { blockId, offset: from }, end: { blockId, offset: to } });
  const mark = (id: string, kind: "insert" | "delete", at: CommentThread["anchor"]): Suggestion => ({ id, kind, anchor: at, exact: true, author: { id: "ann", firstName: "Ann", lastName: "" }, createdAt: 1 });
  const first = (doc: Document): string => textOfRuns((doc.blocks[0] as Paragraph).runs);

  /** "first" is to become "third", as a suggestion. */
  const suggested = async () => {
    const s = await setup();
    const { app } = await createApp(s.store, { authorize: null });
    closing.push(() => app.close());
    await s.change([{ type: "insertText", at: { blockId: "a", offset: 9 }, text: "third" }]);
    await s.review("i", { type: "addSuggestion", s: mark("in", "insert", anchor("a", 9, 14)) }, 1);
    await s.review("d", { type: "addSuggestion", s: mark("out", "delete", anchor("a", 4, 9)) }, 1);
    const call = async (method: "GET" | "POST", path: string, payload?: object) => app.inject({ method, url: `/docs/${s.docId}/versions${path}`, ...(payload ? { payload } : {}) });
    const name = async (): Promise<string> => ((await call("POST", "", { name: "v" })).json() as { id: string }).id;
    const now = async () => {
      const { doc, review } = (await loadWithReview(s.store, s.docId))!;
      return { text: first(doc), open: review.suggestions.map((x) => [x.id, x.anchor.start.offset, x.anchor.end.offset]).sort(), threads: review.threads.map((t) => [t.id, t.anchor.start.offset, t.anchor.end.offset]) };
    };
    /** What "Accept all" sends: the edit, and then the suggestions that are settled. */
    const accept = async (version: number): Promise<void> => {
      await s.change([{ type: "deleteRange", blockId: "a", start: 4, end: 9 }]);
      for (const id of ["in", "out"]) await s.review(`${id} accepted`, { type: "removeSuggestion", id }, version + 1);
    };
    return { ...s, call, name, now, accept };
  };
  const both = { text: "The firstthird paragraph", open: [["in", 9, 14], ["out", 4, 9]] };

  it("brings its suggestions back, open, and can be taken back the same way", async () => {
    const { call, name, now, accept } = await suggested();
    const id = await name();
    await accept(1);
    expect(await now()).toEqual({ text: "The third paragraph", open: [], threads: [] });
    const shown = (await call("GET", `/1/document?named=${id}`)).json() as { doc: Document; suggestions: Suggestion[] };
    expect([first(shown.doc), shown.suggestions.map((s) => s.id).sort()]).toEqual([both.text, ["in", "out"]]);

    expect((await call("POST", `/1/restore?named=${id}`)).json()).toMatchObject({ restored: 1, version: 3 });
    expect(await now()).toEqual({ ...both, threads: [] });
    await call("POST", "/2/restore");
    expect(await now()).toEqual({ text: "The third paragraph", open: [], threads: [] });
  });

  it("does so for a version nobody named, and for an editor that doesn't say which one it means", async () => {
    const { call, now, accept } = await suggested();
    await accept(1);
    await call("POST", "/1/restore");
    expect(await now()).toEqual({ ...both, threads: [] });
  });

  it("knows what was open when it was named, though accepting an insertion changes no text", async () => {
    const { call, name, now, review } = await suggested();
    const before = await name();
    await review("accepted", { type: "removeSuggestion", id: "in" }, 1);
    await review("another", { type: "addSuggestion", s: mark("more", "delete", anchor("a", 0, 3)) }, 1);
    const after = await name();
    await call("POST", `/1/restore?named=${before}`);
    expect(await now()).toEqual({ ...both, threads: [] });
    await call("POST", `/1/restore?named=${after}`);
    expect((await now()).open).toEqual([["more", 0, 3], ["out", 4, 9]]);
    expect((await call("POST", `/0/restore?named=${after}`)).statusCode).toBe(404);
  });

  it("counts what was accepted when it was named as accepted, though somebody took that back afterwards", async () => {
    const { call, name, now, review } = await suggested();
    await review("accepted", { type: "removeSuggestion", id: "in" }, 1);
    const id = await name();
    await review("undone", { type: "addSuggestion", s: mark("in", "insert", anchor("a", 9, 14)) }, 1);
    await call("POST", `/1/restore?named=${id}`);
    expect((await now()).open).toEqual([["out", 4, 9]]);
  });

  it("counts text as suggested if it was named before its suggestion arrived", async () => {
    const { call, name, now, change, review } = await suggested();
    await change([{ type: "insertText", at: { blockId: "a", offset: 0 }, text: "Now " }]);
    const id = await name();
    await review("late", { type: "addSuggestion", s: mark("now", "insert", anchor("a", 0, 4)) }, 2);
    await change([typed]);
    await call("POST", `/2/restore?named=${id}`);
    expect((await now()).open).toEqual([["in", 13, 18], ["now", 0, 4], ["out", 8, 13]]);
  });

  it("removes later suggestions, and keeps every comment, on the words it is about", async () => {
    const { call, now, change, review, accept } = await suggested();
    await review("t1", { type: "addThread", t: thread("old", "a", 15, 24) }, 1); // "paragraph"
    await accept(1);
    await review("t2", { type: "addThread", t: thread("new", "a", 10, 19) }, 2); // the same, by now
    await review("t3", { type: "addComment", threadId: "old", c: { ...thread("reply", "a", 0, 0).comments[0]! } }, 2);
    await change([{ type: "insertText", at: { blockId: "a", offset: 0 }, text: "So " }]);
    await review("later", { type: "addSuggestion", s: mark("later", "insert", anchor("a", 0, 3)) }, 3);
    await call("POST", "/1/restore");
    expect(await now()).toEqual({ ...both, threads: [["old", 15, 24], ["new", 15, 24]] });
  });

  it("keeps what there was before as a version, with its suggestions, unless it is one already", async () => {
    const { call, name, now, change, review, accept } = await suggested();
    const id = await name();
    await accept(1);
    await change([{ type: "insertText", at: { blockId: "a", offset: 0 }, text: "So " }]);
    await review("later", { type: "addSuggestion", s: mark("later", "insert", anchor("a", 0, 3)) }, 3);
    await review("strike", { type: "addSuggestion", s: mark("strike", "delete", anchor("a", 3, 6)) }, 3);
    const names = async () => ((await call("GET", "")).json() as { versions: { id: string; version: number; name: string }[] }).versions;
    const last = await now();
    const { before } = (await call("POST", `/1/restore?named=${id}`)).json() as { before: string };
    expect((await names()).map((v) => [v.version, v.name])).toEqual([[3, "Before restoring \u201cv\u201d"], [1, "v"]]);
    expect((await names())[0]!.id).toBe(before);
    expect((await now()).open).toEqual(both.open);
    await call("POST", `/3/restore?named=${before}`);
    expect(await now()).toEqual(last);
    expect(last.open).toEqual([["later", 0, 3], ["strike", 3, 6]]);

    const own = await name();
    expect((await call("POST", `/1/restore?named=${id}`)).json()).toMatchObject({ before: own });
    expect((await names()).map((v) => [v.version, v.name])).toEqual([[5, "v"], [4, "Before restoring an earlier version"], [3, "Before restoring \u201cv\u201d"], [1, "v"]]);
  });

  it.each(["at once", "by its text and then its break"])("brings a paragraph that was deleted %s back with its suggestions, and its comments on their words", async (how) => {
    const { store, docId, call, name, change, review } = await suggested();
    await change([{ type: "insertText", at: { blockId: "b", offset: 10 }, text: " new" }]); // "The second new one"
    await review("bi", { type: "addSuggestion", s: mark("b in", "insert", anchor("b", 10, 14)) }, 2);
    await review("bo", { type: "addSuggestion", s: mark("b out", "delete", anchor("b", 15, 18)) }, 2);
    await review("bt", { type: "addThread", t: thread("open", "b", 4, 10) }, 2);
    await review("br", { type: "addThread", t: thread("resolved", "b", 15, 18) }, 2);
    await review("bs", { type: "setThreadStatus", threadId: "resolved", status: "resolved" }, 2);
    const id = await name();
    const layer = async () => {
      const { doc, review: r } = (await loadWithReview(store, docId))!;
      return { blocks: doc.blocks, suggestions: [...r.suggestions].sort((x, y) => (x.id < y.id ? -1 : 1)), threads: r.threads };
    };
    const then = await layer();
    if (how === "at once") await change([{ type: "removeBlock", blockId: "b" }]);
    else {
      await change([{ type: "deleteRange", blockId: "b", start: 0, end: 18 }]);
      await change([{ type: "mergeParagraphs", firstBlockId: "a" } as Op]);
      expect((await layer()).suggestions.map((s) => s.id)).toEqual(["in", "out"]);
    }
    expect((await layer()).blocks).toHaveLength(1);
    await call("POST", `/2/restore?named=${id}`);
    expect(await layer()).toEqual(then);
  });

  it("brings a table row back that was only suggested to go", async () => {
    const { store, docId, call, name, change, review } = await suggested();
    const row = (id: string) => ({ cells: [{ id, blocks: [para(`${id} text`, id)] }] });
    await change([{ type: "insertBlock", index: 2, block: { kind: "table", id: "t", revision: 0, colFractions: [1], rows: [row("one"), row("two")] } as unknown as Block }]);
    const op: Op = { type: "removeTableRow", tableId: "t", rowIndex: 1 };
    const { inverse } = applyOp((await loadWithReview(store, docId))!.doc, op);
    await change([op]);
    await review("row", { type: "addSuggestion", s: { ...mark("row", "delete", anchor("one text", 0, 0)), kind: "structural", structural: { blockId: "t", op, inverse } } }, 3);
    const rows = async (rejected: boolean): Promise<string[]> => {
      const { doc, review: layer } = (await loadWithReview(store, docId))!;
      const ops = rejected ? rejectSuggestion(doc, layer, "row")!.ops : [];
      const table = applyOps(doc, ops).blocks.find((b) => b.id === "t") as TableBlock;
      return table.rows.map((r) => r.cells[0]!.id);
    };
    expect(await rows(true)).toEqual(["one", "two"]);
    const id = await name();
    await review("row accepted", { type: "removeSuggestion", id: "row" }, 3);
    await change([typed]);
    await call("POST", `/3/restore?named=${id}`);
    expect([await rows(false), await rows(true)]).toEqual([["one"], ["one", "two"]]);
  });

  it("isn't undone by somebody's \"Accept all\" from before it that arrives late", async () => {
    const { call, now, change, review } = await suggested();
    await change([{ type: "deleteRange", blockId: "a", start: 4, end: 9 }]);
    await call("POST", "/1/restore");
    for (const id of ["in", "out"]) expect((await review(`${id} accepted`, { type: "removeSuggestion", id }, 2)).statusCode).toBe(409);
    expect((await review("on what is gone", { type: "addSuggestion", s: mark("x", "delete", anchor("a", 0, 3)) }, 2)).statusCode).toBe(409);
    expect(await now()).toEqual({ ...both, threads: [] });
    await review("now", { type: "removeSuggestion", id: "in" }, 3);
    expect((await now()).open).toEqual([["out", 4, 9]]);
  });

  it("starts over if another server stores something meanwhile", async () => {
    const { store, docId, call, now, accept } = await suggested();
    await accept(1);
    const append = store.appendWithReview.bind(store);
    store.appendWithReview = async (...args) => {
      store.appendWithReview = append;
      await store.appendReviewOp(docId, { id: "other", op: { type: "addThread", t: thread("t", "a", 0, 3) }, dependsOnSeq: 2 });
      return append(...args);
    };
    expect((await call("POST", "/1/restore")).json()).toMatchObject({ version: 3 });
    expect(await now()).toEqual({ ...both, threads: [["t", 0, 3]] });
  });

  it("lets other servers wait if they keep being faster, and says so if even that is no use", async () => {
    const { store, docId, call, now, accept } = await suggested();
    await accept(1);
    const append = store.appendWithReview.bind(store);
    let [tries, held] = [0, false];
    store.held = async (_id, work) => {
      held = true;
      return work(store).finally(() => (held = false));
    };
    store.appendWithReview = async () => (tries++, null);
    const before = await now();
    const busy = await call("POST", "/1/restore");
    expect([busy.statusCode, busy.json()]).toEqual([503, { error: "Others are changing this document right now. Nothing was restored, try again in a moment." }]);
    expect(tries).toBe(4);
    expect([await now(), await store.getHead(docId)]).toEqual([before, 2]);

    store.appendWithReview = async (...args) => (held ? append(...args) : null);
    expect((await call("POST", "/1/restore")).json()).toMatchObject({ version: 3 });
    expect(await now()).toEqual({ ...both, threads: [] });
  });

  it("works across a checkpoint made at that version", async () => {
    const { store, docId, call, name, now, review, accept } = await suggested();
    const id = await name();
    await review("accepted", { type: "removeSuggestion", id: "in" }, 1);
    await checkpoint(store, docId);
    await accept(1);
    await call("POST", `/1/restore?named=${id}`);
    expect(await now()).toEqual({ ...both, threads: [] });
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
