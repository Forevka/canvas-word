import { serializeDocument, type Document, type Op, type Paragraph, type ReviewOp } from "@cw/shared";
import { afterAll, describe, expect, it } from "vitest";
import { createApp } from "../app";
import { createPool } from "../db";
import { PgChangeStore } from "./ChangeStore";
import { checkpoint, loadWithReview } from "./history";
import { MemoryChangeStore } from "./memoryStore";
import { storable, toJson } from "./storable";

describe("storable", () => {
  it("replaces what Postgres refuses, and nothing else", () => {
    const fine = { "a\\u0000": ["\\ud83d", "\u0001\n\"\\", "\u{1f600}", null, 1] };
    expect(storable(fine)).toBe(fine);
    expect(storable({ "a\0": ["\0b\ud83d", "\ude00\ud83d", "\\\0", "\u{1f600}\ud83d"] })).toEqual({ "a\ufffd": ["\ufffdb\ufffd", "\ufffd\ufffd", "\\\ufffd", "\u{1f600}\ufffd"] });
    expect(toJson("\\\\ud83d")).toBe(JSON.stringify("\\\\ud83d"));
  });
});

const pool = createPool();
const dbUp = !process.env.SKIP_DB_TESTS && (await pool.query("SELECT 1").then(() => true, () => false));
afterAll(() => pool.end());

describe.each([["MemoryChangeStore", true, () => new MemoryChangeStore()], ["PgChangeStore", dbUp, () => new PgChangeStore(pool)]] as const)("%s", (_name, enabled, make) => {
  it.runIf(enabled)("takes text with half a character or a NUL in it, and everybody sees the same", async () => {
    const store = make();
    const { app } = await createApp(store, { authorize: null });
    const style = { fontFamily: "Arial", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
    const { docId } = await store.createDocument(serializeDocument({
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      blocks: [{ kind: "paragraph", id: "a", revision: 0, runs: [{ text: "\u{1f600}\0", style }], style: {} }],
    } as unknown as Document));
    try {
      const post = async (path: string, payload: object) => {
        const res = await app.inject({ method: "POST", url: `/docs/${docId}/${path}`, payload });
        expect(res.statusCode, `${path}: ${res.body}`).toBeLessThan(300);
        return res.json() as Record<string, unknown>;
      };
      const at = { blockId: "a", offset: 0 };
      const edit = (n: number, op: Op) => post("changes", { id: `c${n}`, docId, baseVersion: n, siteId: "s", origin: "typing", ts: 1, ops: [op] });
      expect(await edit(0, { type: "insertText", at, text: "x\0\ud83d" })).toMatchObject({ ops: [{ text: "x\ufffd\ufffd" }] });
      // Half of the emoji goes. No edit says so, only the document.
      await edit(1, { type: "deleteRange", blockId: "a", start: 3, end: 4 });
      const op: ReviewOp = { type: "addThread", t: { id: "t", status: "open", anchor: { start: at, end: { ...at, offset: 1 } }, comments: [{ id: "c", author: { id: "ann", firstName: "Ann", lastName: "" }, body: [{ text: "why\0", style }], createdAt: 1 }] } };
      await post("review/ops", { id: "r", op, dependsOnSeq: 2 });
      await post("versions", { name: "a\0b\ud83d" });
      const copy = await post("copy", { title: "a\0b\ud83d", comments: true });
      expect(await store.deleteDocument(copy.docId as string)).toBe(true);
      expect(await checkpoint(store, docId)).toBe(2);
      const now = (await loadWithReview(store, docId))!;
      expect((now.doc.blocks[0] as Paragraph).runs.map((r) => r.text).join("")).toHaveLength(5);
      expect(now.review.threads[0]!.comments[0]!.body[0]!.text).toBe("why\ufffd");
      expect((await store.getSnapshot(docId))!.version).toBe(2);
    } finally {
      await app.close();
      await store.deleteDocument(docId);
    }
  });
});
