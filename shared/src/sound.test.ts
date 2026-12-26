import { describe, expect, it } from "vitest";
import { blankDocument } from "./model/blank";
import type { Block, Document, Paragraph } from "./model/document";
import type { Op } from "./model/ops";
import { applyOps } from "./replay";
import { emptyReview } from "./review/model";
import type { ReviewOp } from "./review/ops";
import { isPossibleOp, soundDocument, soundReview, soundReviewOp } from "./sound";

const blank = blankDocument();
const p = (id: string, text: string): Paragraph => ({ ...(blank.blocks[0] as Paragraph), id, runs: [{ text, style: (blank.blocks[0] as Paragraph).runs[0]!.style }] });
const doc = (blocks: unknown, more: object = {}): Document => ({ ...blank, blocks, ...more }) as Document;

describe("what is put right in a document", () => {
  it("is only what is malformed", () => {
    const [a, b] = [p("a", "A"), p("b", "B")];
    const good = soundDocument(doc([a, null, b, { kind: "video", id: "v" }], { bookmarks: { x: null }, later: { version: 9 } }));
    expect(good.blocks.map((x) => [x.kind, x.id])).toEqual([["paragraph", "a"], ["paragraph", "~1"], ["paragraph", "b"], ["paragraph", "~2"]]);
    expect(good.blocks[0]).toBe(a);
    expect(good.bookmarks).toEqual({});
    expect(good).toHaveProperty("later", { version: 9 });
  });

  it("comes out the same for everybody", () => {
    const stored = (): Document => doc([null, p("a", "A"), { kind: "table", id: 5, rows: [null, { cells: [null] }] }]);
    expect(soundDocument(stored())).toEqual(soundDocument(stored()));
  });

  it("is a document whatever it was", () => {
    for (const v of [{}, { blocks: 5 }, { section: [], blocks: [{}] }]) expect(soundDocument(v as unknown as Document).section.pageWidthPx).toBeGreaterThan(0);
  });

  it("ends, however deep tables are in tables", () => {
    let inner: Block = p("in", "In");
    for (let i = 0; i < 3000; i++) inner = { kind: "table", id: `t${i}`, revision: 0, rows: [{ cells: [{ id: `c${i}`, blocks: [inner] }] }], colFractions: [1] } as Block;
    expect(soundDocument(doc([inner, p("a", "A")])).blocks[1]!.id).toBe("a");
  });

  it("is not put right in what the log gives, unless it is in the way of an edit", () => {
    const edits: Op[] = [{ type: "setParaStyle", blockId: "a", patch: { align: "center" } }];
    const odd = { ...p("b", "B"), style: null };
    expect(applyOps(doc([p("a", "A"), odd]), edits).blocks[1]).toBe(odd);
    const after = applyOps(doc([p("a", "A"), null]), edits);
    expect(after.blocks[0]).toHaveProperty("style.align", "center");
    expect(after.blocks[1]).toHaveProperty("id", "~1");
  });

  it("leaves a suggestion of a later version", () => {
    const op = { type: "setHologram", blockId: "a" } as unknown as Op;
    const s = { id: "s", kind: "structural", anchor: { start: { blockId: "a", offset: 0 }, end: { blockId: "a", offset: 0 } }, author: { id: "u", firstName: "", lastName: "" }, createdAt: 1, structural: { op, inverse: op, blockId: "a" } } as const;
    expect(soundReview({ ...emptyReview("d", 0), suggestions: [s] }).suggestions).toEqual([s]);
  });
});

describe("an operation", () => {
  const at = { blockId: "a", offset: 0 };
  it.each<[string, unknown, boolean]>([
    ["text", { type: "insertText", at, text: "x" }, true],
    ["no text", { type: "insertText", at }, false],
    ["no place", { type: "insertText", at: null, text: "x" }, false],
    ["a number that was none", { type: "deleteRange", blockId: "a", start: 0, end: null }, true],
    ["a style without a font, copied from the document", { type: "insertRuns", at, runs: [{ text: "x", style: {} }] }, true],
    ["runs that are none", { type: "insertRuns", at, runs: "x" }, false],
    ["no block", { type: "insertBlock", index: 0, block: null }, false],
    ["a row that is none", { type: "insertTableRow", tableId: "t", rowIndex: 0, row: 5 }, false],
    ["a kind of a later version", { type: "setHologram" }, true],
    ["the name of what every object has", { type: "constructor" }, true],
    ["a comment", { type: "addComment", threadId: "t", c: { id: "c", author: { id: "u", firstName: "", lastName: "" }, body: [], createdAt: 1 } }, true],
    ["no comment", { type: "addComment", threadId: "t", c: null }, false],
    ["no suggestion", { type: "addSuggestion", s: 1 }, false],
  ])("with %s", (_, op, possible) => {
    expect(isPossibleOp(op as Op)).toBe(possible);
  });

  it("on comments is left out when it has nothing to go by", () => {
    expect(soundReviewOp({ type: "addSuggestion" } as ReviewOp)).toBe(null);
    const fine: ReviewOp = { type: "removeThread", id: "t" };
    expect(soundReviewOp(fine)).toBe(fine);
  });
});
