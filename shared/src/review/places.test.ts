import { describe, expect, it } from "vitest";
import type { Block, Document, Paragraph } from "../model/document";
import type { Op } from "../model/ops";
import { textOfRuns } from "../model/text";
import { applyEdit, mappersOn } from "../replay";
import { mappersOf, transformOps } from "../transform";
import { soundReview } from "../sound";
import { emptyReview, type CommentThread } from "./model";
import { mapThread } from "./places";

const p = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: {} }], style: {} }) as unknown as Paragraph;
const start = (): Document => ({ section: {}, blocks: [p("a", "abcdef"), p("b", "ghijkl"), p("c", "mnopqr")] }) as unknown as Document;
const thread = (from: [string, number], to: [string, number]): CommentThread =>
  ({ id: "t", status: "open", comments: [], anchor: { start: { blockId: from[0], offset: from[1] }, end: { blockId: to[0], offset: to[1] } } });
const cut = (blockId: string, from: number, to: number): Op => ({ type: "deleteRange", blockId, start: from, end: to });
const type = (blockId: string, offset: number, text: string): Op => ({ type: "insertText", at: { blockId, offset }, text });
/** From the middle of the first to the middle of the last, as the editor deletes it. */
const across: Op[] = [cut("a", 3, 6), cut("c", 0, 3), { type: "removeBlock", blockId: "b" }, { type: "mergeParagraphs", firstBlockId: "a", second: { blockId: "c", offset: 3, length: 3, style: p("c", "").style } }];

/** Applies them, and gives what undoes them. */
function run(doc: Document, ops: readonly Op[], t: CommentThread): { doc: Document; undo: Op[]; t: CommentThread } {
  const undo: Op[] = [];
  for (const op of ops) {
    const res = applyEdit(doc, op);
    doc = res.doc;
    undo.unshift(res.inverse);
    t = mapThread(t, res.mapPosition);
  }
  return { doc, undo, t };
}
function covered(doc: Document, { anchor }: Pick<CommentThread, "anchor">): string {
  const at = (id: string): number => doc.blocks.findIndex((b) => b.id === id);
  return (doc.blocks as Block[]).slice(at(anchor.start.blockId), at(anchor.end.blockId) + 1).map((b) => textOfRuns((b as Paragraph).runs)
    .slice(b.id === anchor.start.blockId ? anchor.start.offset : 0, b.id === anchor.end.blockId ? anchor.end.offset : undefined)).join("/");
}
const RANGES: [CommentThread, string][] = [
  [thread(["b", 1], ["b", 4]), "hij"], [thread(["a", 4], ["b", 2]), "ef/gh"], [thread(["a", 1], ["c", 5]), "bcdef/ghijkl/mnopq"], [thread(["b", 5], ["c", 1]), "l/m"],
  [thread(["a", 0], ["a", 6]), "abcdef"], [thread(["c", 3], ["c", 6]), "pqr"], [thread(["a", 6], ["c", 0]), "/ghijkl/"],
];

describe("a comment on text that is deleted", () => {
  it.each(RANGES)("is on it again when that is undone, again and again (%#)", (t, words) => {
    const gone = run(start(), across, t);
    const back = run(gone.doc, gone.undo, gone.t);
    expect(covered(back.doc, back.t)).toBe(words);
    expect(back.t.lost).toBeUndefined();
    const again = run(back.doc, back.undo, back.t);
    expect(again.t).toEqual(gone.t);
    const last = run(again.doc, again.undo, again.t);
    expect(covered(last.doc, last.t)).toBe(words);
  });

  it.each(RANGES)("and when somebody types meanwhile (%#)", (t, words) => {
    const gone = run(start(), across, t);
    const typed = [type("a", 0, "12"), type("a", 7, "34")];
    const now = run(gone.doc, typed, gone.t);
    const back = run(now.doc, transformOps(gone.undo, typed, "right"), now.t);
    expect(covered(back.doc, back.t).replace(/[1-4]/g, "")).toBe(words);
  });

  it("is on what is still there meanwhile, and at its place when nothing is", () => {
    expect(covered(run(start(), across, thread(["a", 1], ["c", 5])).doc, run(start(), across, thread(["a", 1], ["c", 5])).t)).toBe("bcpq");
    expect(run(start(), [cut("b", 0, 6)], thread(["b", 1], ["b", 4])).t.anchor).toEqual(thread(["b", 0], ["b", 0]).anchor);
  });

  it("doesn't take the same text for its own when somebody types it, or another deletion is undone", () => {
    const gone = run(start(), [cut("b", 1, 4), cut("b", 0, 1)], thread(["b", 1], ["b", 4]));
    const typed = run(gone.doc, [type("b", 0, "hij")], gone.t);
    expect(covered(typed.doc, typed.t)).toBe("");
    const other = run(gone.doc, gone.undo.slice(0, 1), gone.t);
    expect(covered(other.doc, other.t)).toBe("");
    const back = run(other.doc, gone.undo.slice(1), other.t);
    expect(covered(back.doc, back.t)).toBe("hij");
  });

  it("is known by the text on one side when somebody has changed the other", () => {
    const t = thread(["b", 2], ["b", 4]);
    const gone = run(start(), [{ type: "removeBlock", blockId: "b" }], t);
    const back = run(gone.doc, [{ type: "insertBlock", index: 1, block: p("b", "hijkl") }], gone.t);
    expect(covered(back.doc, back.t)).toBe("ij");
    const end = run(start(), [{ type: "removeBlock", blockId: "b" }], thread(["b", 2], ["b", 6]));
    const longer = run(end.doc, [{ type: "insertBlock", index: 1, block: p("b", "ghi12jkl") }], end.t);
    expect(covered(longer.doc, longer.t)).toBe("i12jkl");
    const deleted = run(start(), [cut("b", 0, 6)], thread(["b", 0], ["b", 3]));
    const text = run(deleted.doc, [{ type: "insertRuns", at: { blockId: "b", offset: 0 }, runs: p("", "ghi12jkl").runs, back: true }], deleted.t);
    expect(covered(text.doc, text.t)).toBe("ghi");
  });

  it("comes back also where only the operations are known, not the text", () => {
    const { undo } = run(start(), across, RANGES[0]![0]);
    for (const [t, words] of RANGES) {
      const after = [...mappersOf(across), ...mappersOf(undo)].reduce(mapThread, t);
      expect(covered(start(), after)).toBe(words);
    }
  });

  it("comes back with a table that holds one end of it", () => {
    const table = { kind: "table", id: "T", revision: 0, rows: [{ cells: [{ id: "c1", blocks: [p("x", "xyz")] }] }] } as unknown as Block;
    const doc = { ...start(), blocks: [p("a", "abcdef"), table, p("c", "mnopqr")] };
    const t = thread(["x", 1], ["c", 2]);
    const gone = run(doc, [{ type: "removeBlock", blockId: "T" }], t);
    expect(covered(gone.doc, gone.t)).toBe("mn");
    expect(run(gone.doc, gone.undo, gone.t).t).toEqual(t);
  });

  it("keeps no text of what was deleted", () => {
    expect(JSON.stringify(run(start(), across, thread(["b", 1], ["b", 4])).t)).not.toMatch(/hij|gh/);
  });
});

describe("a bookmark on text that is deleted", () => {
  const range = { start: { blockId: "b", offset: 1 }, end: { blockId: "b", offset: 4 } };
  it("is on it again for everybody when that is put back", () => {
    const doc = { ...start(), bookmarks: { mark: range } };
    for (const ops of [across, [cut("b", 0, 6)]]) {
      const gone = run(doc, ops, RANGES[0]![0]);
      expect(gone.doc.bookmarks!.mark).not.toEqual(range);
      expect(mappersOn(gone.doc, gone.undo).doc.bookmarks!.mark).toEqual(range);
    }
  });

  it("also if it was made while somebody else deleted that text", () => {
    const { doc, undo } = run(start(), [cut("b", 0, 6)], RANGES[0]![0]);
    const [made] = transformOps([{ type: "setBookmark", name: "mark", range }], [cut("b", 0, 6)], "right");
    expect(mappersOn(doc, [made!, ...undo]).doc.bookmarks!.mark).toEqual(range);
  });
});

describe("a thread from outside", () => {
  it.each([null, 7, [], { start: 7 }, { start: [null, {}, { block: "b" }] }, { start: [{ block: "b", offset: -5, near: "x" }] },
    { end: [{ block: "b", cut: {}, offset: 1e300, near: [1e9, 0, -1, 0] }] }, { start: [{ block: "b", offset: 1e300, near: [2, 1, 2, 1] }] }])("may say anything of its lost places: %j", (lost) => {
    const layer = soundReview({ ...emptyReview("d"), threads: [{ ...thread(["b", 0], ["b", 0]), lost } as unknown as CommentThread] });
    const { t } = run(start(), [{ type: "removeBlock", blockId: "b" }, { type: "insertBlock", index: 1, block: p("b", "ghijkl") }], layer.threads[0]!);
    for (const { blockId, offset } of [t.anchor.start, t.anchor.end]) {
      expect(["a", "b", "c"]).toContain(blockId);
      expect(offset >= 0 && offset <= 6).toBe(true);
    }
  });
});
