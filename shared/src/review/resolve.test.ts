import { describe, expect, it } from "vitest";
import type { Block, Document, Paragraph, SectionProps, TableBlock, TableCell } from "../model/document";
import { applyOp, type Op } from "../model/ops";
import { textOfRuns } from "../model/text";
import type { UserInfo } from "../change";
import type { ReviewLayer, StructuralChange, Suggestion } from "./model";
import { emptyReview } from "./model";
import { acceptSuggestion, rejectSuggestion, rejectAllSuggestions, shownSuggestions } from "./resolve";

const section = (): SectionProps => ({ pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } });
const CHAR = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const PARA = { align: "left" as const, lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const para = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: CHAR }], style: PARA });
const docOf = (...ps: Block[]): Document => ({ section: section(), blocks: ps });
const alice: UserInfo = { id: "u", firstName: "A", lastName: "A" };

const bodyText = (d: Document): string[] =>
  d.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : `<${b.kind}>`));

/** Mirror intercept: apply the forward op to the live doc, capture its inverse,
 *  and record a structural suggestion. Returns the live (already-applied) doc +
 *  the layer the reviewer acts on. */
function trackStructural(doc: Document, op: Op, blockId: string, id = "s1", createdAt = 1): { doc: Document; review: ReviewLayer } {
  const res = applyOp(doc, op);
  const structural: StructuralChange = { op, inverse: res.inverse, blockId };
  const s: Suggestion = { id, kind: "structural", anchor: { start: { blockId, offset: 0 }, end: { blockId, offset: 0 } }, author: alice, createdAt, structural };
  return { doc: res.doc, review: { ...emptyReview("d"), suggestions: [s] } };
}

const applyAll = (doc: Document, ops: Op[]): Document => ops.reduce((d, op) => applyOp(d, op).doc, doc);

describe("resolve — text in a block that comes back as it was", () => {
  it("doesn't take the old letters at the place of new ones", () => {
    const away = trackStructural(docOf(para("p", "cell11 text")), { type: "removeBlock", blockId: "p" }, "p");
    const back = trackStructural(away.doc, { type: "insertBlock", index: 0, block: para("p", "another text") }, "p", "s2", 2);
    const doc = applyAll(back.doc, [{ type: "insertText", at: { blockId: "p", offset: 2 }, text: "XX " }]);
    const typed: Suggestion = { id: "s3", kind: "insert", anchor: { start: { blockId: "p", offset: 2 }, end: { blockId: "p", offset: 5 } }, author: alice, createdAt: 3 };
    const review = { ...emptyReview("d"), suggestions: [...away.review.suggestions, ...back.review.suggestions, typed] };
    const { ops, reviewOps } = rejectAllSuggestions(doc, review);
    expect(bodyText(applyAll(doc, ops))).toEqual(["cell11 text"]);
    expect(reviewOps).toHaveLength(3);
  });
});

describe("the suggestions to show", () => {
  it("are found by going through the document once, however many there are", () => {
    let read = 0;
    const counted = Object.defineProperty(para("p", "text"), "id", { enumerable: true, get: () => (read++, "p") });
    const names = Array.from({ length: 50 }, (_, i) => `n${i}`);
    const doc = docOf(counted, ...names.slice(1).map((id) => para(id, id)));
    const suggestions = names.flatMap((id) => trackStructural(docOf(para("p", "text")), { type: "splitParagraph", at: { blockId: "p", offset: 2 }, newBlockId: id }, id, id).review.suggestions);
    // The first one's paragraph is gone.
    expect(shownSuggestions(doc, { ...emptyReview("d"), suggestions }).map((s) => s.id)).toEqual(names.slice(1));
    expect(read).toBe(1);
  });
});

describe("resolve — structural suggestions", () => {
  it("reject a split re-merges the paragraph (restores original structure)", () => {
    const original = docOf(para("p", "hello world"));
    const { doc, review } = trackStructural(
      original,
      { type: "splitParagraph", at: { blockId: "p", offset: 5 }, newBlockId: "p2" },
      "p2",
    );
    expect(bodyText(doc)).toEqual(["hello", " world"]); // split applied to live doc

    const r = rejectSuggestion(doc, review, "s1")!;
    expect(r.ops).toHaveLength(1);
    expect(r.ops[0]!.type).toBe("mergeParagraphs");
    const restored = applyAll(doc, r.ops);
    expect(bodyText(restored)).toEqual(["hello world"]); // back to one paragraph
    expect(r.reviewOps).toEqual([{ type: "removeSuggestion", id: "s1" }]);
  });

  it("accept a split is a pure record drop (text already split)", () => {
    const original = docOf(para("p", "hello world"));
    const { doc, review } = trackStructural(
      original,
      { type: "splitParagraph", at: { blockId: "p", offset: 5 }, newBlockId: "p2" },
      "p2",
    );
    const r = acceptSuggestion(doc, review, "s1")!;
    expect(r.ops).toHaveLength(0); // nothing to do — already applied
    expect(r.reviewOps).toEqual([{ type: "removeSuggestion", id: "s1" }]);
  });

  it("reject a removeBlock re-inserts the block at its original index", () => {
    const original = docOf(para("p", "keep"), para("q", "gone"), para("r", "tail"));
    const { doc, review } = trackStructural(original, { type: "removeBlock", blockId: "q" }, "q");
    expect(bodyText(doc)).toEqual(["keep", "tail"]); // q removed in live doc

    const r = rejectSuggestion(doc, review, "s1")!;
    const restored = applyAll(doc, r.ops);
    expect(bodyText(restored)).toEqual(["keep", "gone", "tail"]); // q is back, in place
  });

  it("reject an insertBlock removes the inserted block", () => {
    const original = docOf(para("p", "a"), para("q", "b"));
    const fresh = para("new", "inserted");
    const { doc, review } = trackStructural(original, { type: "insertBlock", index: 1, block: fresh }, "new");
    expect(bodyText(doc)).toEqual(["a", "inserted", "b"]);

    const r = rejectSuggestion(doc, review, "s1")!;
    const restored = applyAll(doc, r.ops);
    expect(bodyText(restored)).toEqual(["a", "b"]);
  });

  it("rejectAll reverses a split+insert paste newest-first, restoring the baseline", () => {
    // Simulate a 2-block paste decomposed into: split at the caret, then insert a
    // block between the halves. rejectAll must undo the insert THEN the split.
    const original = docOf(para("p", "hello world"));
    const splitOp: Op = { type: "splitParagraph", at: { blockId: "p", offset: 5 }, newBlockId: "p2" };
    const r1 = applyOp(original, splitOp);
    const fresh = para("pasted", "PASTED");
    const insertOp: Op = { type: "insertBlock", index: 1, block: fresh };
    const r2 = applyOp(r1.doc, insertOp);
    const live = r2.doc;
    expect(bodyText(live)).toEqual(["hello", "PASTED", " world"]);

    const review: ReviewLayer = {
      ...emptyReview("d"),
      suggestions: [
        { id: "split", kind: "structural", anchor: { start: { blockId: "p2", offset: 0 }, end: { blockId: "p2", offset: 0 } }, author: alice, createdAt: 1, groupId: "g", structural: { op: splitOp, inverse: r1.inverse, blockId: "p2" } },
        { id: "ins", kind: "structural", anchor: { start: { blockId: "pasted", offset: 0 }, end: { blockId: "pasted", offset: 0 } }, author: alice, createdAt: 2, groupId: "g", structural: { op: insertOp, inverse: r2.inverse, blockId: "pasted" } },
      ],
    };

    const res = rejectAllSuggestions(live, review);
    const restored = applyAll(live, res.ops);
    expect(bodyText(restored)).toEqual(["hello world"]); // fully back to baseline
  });

  it("puts deleted paragraphs back in their order when all have the same time", () => {
    let live = docOf(para("a", "A"), para("b", "B"), para("c", "C"), para("d", "D"));
    const suggestions = ["b", "c"].map((blockId): Suggestion => {
      const one = trackStructural(live, { type: "removeBlock", blockId }, "d", blockId);
      live = one.doc;
      return one.review.suggestions[0]!;
    });
    const res = rejectAllSuggestions(live, { ...emptyReview("d"), suggestions });
    expect(bodyText(applyAll(live, res.ops))).toEqual(["A", "B", "C", "D"]);
  });
});

describe("resolve: text whose paragraph was divided since", () => {
  const live = docOf(para("p", "keep gone"), para("q", "gone"), para("r", "gone keep"));
  const over = (more: Partial<Suggestion> & Pick<Suggestion, "kind">): ReviewLayer => ({
    ...emptyReview("d"),
    suggestions: [{ id: "s1", anchor: { start: { blockId: "p", offset: 5 }, end: { blockId: "r", offset: 4 } }, author: alice, createdAt: 1, ...more }],
  });

  it("goes from all of them when its deletion is accepted or its insertion rejected", () => {
    for (const { ops } of [acceptSuggestion(live, over({ kind: "delete" }), "s1")!, rejectSuggestion(live, over({ kind: "insert" }), "s1")!]) {
      expect(bodyText(applyAll(live, ops))).toEqual(["keep ", "", " keep"]);
    }
  });

  it("gets its look back in all of them", () => {
    const back = applyAll(live, rejectSuggestion(live, over({ kind: "format", patch: { bold: false }, inverse: { bold: true } }), "s1")!.ops);
    expect(back.blocks.map((b) => (b as Paragraph).runs.map((r) => [r.text, r.style.bold]))).toEqual([[["keep ", false], ["gone", true]], [["gone", true]], [["gone", true], [" keep", false]]]);
  });
});

describe("a suggested column in a table that others go on working in", () => {
  const cell = (id: string, text: string): TableCell => ({ id, blocks: [para(`${id}p`, text)] });
  const start = (): Document => docOf({ kind: "table", id: "t", revision: 0, colFractions: [0.5, 0.3, 0.2], rows: ["a", "b"].map((r) => ({ cells: [0, 1, 2].map((c) => cell(`${r}${c}`, `${r}${c}`)) })) } as TableBlock);
  const tableIn = (doc: Document): TableBlock => doc.blocks[0] as TableBlock;
  const texts = (doc: Document): string[] => tableIn(doc).rows.map((r) => r.cells.map((c) => c.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : "")).join("/") + ((c.colSpan ?? 1) > 1 ? `x${c.colSpan}` : "")).join(" "));
  const type = (id: string, text: string): Op => ({ type: "insertText", at: { blockId: `${id}p`, offset: 0 }, text });
  const row = (id: string, n: number): Op => ({ type: "insertTableRow", tableId: "t", rowIndex: 1, row: { cells: Array.from({ length: n }, (_, c) => cell(`${id}${c}`, `${id}${c}`)) } });
  const reject = (doc: Document, review: ReviewLayer): Document => applyAll(doc, rejectSuggestion(doc, review, "s1")!.ops);
  const adding: Op = { type: "insertTableColumn", tableId: "t", colIndex: 1, cells: [cell("n0", "new"), cell("n1", "new")] };
  const deleting: Op = { type: "removeTableColumn", tableId: "t", colIndex: 1 };

  it("goes without what was typed and added since", () => {
    const { doc, review } = trackStructural(start(), adding, "n0p");
    const later = applyAll(doc, [type("a2", "typed "), row("c", 4)]);
    expect(texts(reject(later, review))).toEqual(["a0 a1 typed a2", "c0 c2 c3", "b0 b1 b2"]);
    expect(tableIn(reject(doc, review)).colFractions!.map((f) => Math.round(f * 1000) / 1000)).toEqual([0.5, 0.3, 0.2]);
  });

  it("comes back with what it had, to its neighbours, and leaves the rest", () => {
    const { doc, review } = trackStructural(start(), deleting, "a0p");
    expect(tableIn(reject(doc, review))).toMatchObject({ rows: tableIn(start()).rows });
    expect(tableIn(reject(doc, review)).colFractions!.map((f) => Math.round(f * 1000) / 1000)).toEqual([0.5, 0.3, 0.2]);
    const later = applyAll(doc, [type("b2", "typed "), row("c", 2), { type: "insertTableColumn", tableId: "t", colIndex: 0, cells: [cell("k0", "k"), cell("k1", "k"), cell("k2", "k")] }]);
    expect(texts(reject(later, review))).toEqual(["k a0 a1 a2", "k c0  c1", "k b0 b1 typed b2"]);
  });

  it("only widens a merged cell that it went through", () => {
    const wide = start();
    tableIn(wide).rows[0]!.cells.splice(1, 2, { ...cell("a1", "merged"), colSpan: 2 });
    const { doc, review } = trackStructural(wide, deleting, "a0p");
    expect(texts(doc)).toEqual(["a0 merged", "b0 b2"]);
    expect(texts(reject(applyAll(doc, [type("a1", "still ")]), review))).toEqual(["a0 still mergedx2", "b0 b1 b2"]);
  });

  it("is left alone if somebody has done that already", () => {
    const added = trackStructural(start(), adding, "n0p");
    const without = applyAll(added.doc, [{ type: "removeTableColumn", tableId: "t", colIndex: 1 }]);
    expect(reject(without, added.review)).toBe(without);
    const { doc, review } = trackStructural(start(), deleting, "a0p");
    const back = reject(doc, review);
    expect(reject(back, review)).toBe(back);
  });
});
