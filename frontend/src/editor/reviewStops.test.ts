import { describe, expect, it } from "vitest";
import { blankDocument, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type Document, type Paragraph, type ReviewLayer, type Suggestion } from "@cw/shared";
import { nextReviewStop, reviewStops, wordAt } from "./reviewStops";

const p = (id: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text: "0123456789", style: DEFAULT_CHAR_STYLE }], style: DEFAULT_PARA_STYLE });
const doc: Document = { ...blankDocument(), blocks: [p("a"), p("b")] };
const anchor = (blockId: string, start: number, end: number) => ({ start: { blockId, offset: start }, end: { blockId, offset: end } });
const author = { id: "u", firstName: "Ada", lastName: "L" };
const review: ReviewLayer = {
  docId: "d",
  baseVersion: 0,
  suggestions: [
    { id: "s3", kind: "insert", anchor: anchor("b", 2, 4), author, createdAt: 3 },
    { id: "s1", kind: "delete", anchor: anchor("a", 1, 3), author, createdAt: 1 },
    { id: "s2", kind: "insert", anchor: anchor("a", 1, 5), author, createdAt: 2 },
    { id: "gone", kind: "insert", anchor: anchor("x", 0, 1), author, createdAt: 2 },
  ],
  threads: [
    { id: "t1", anchor: anchor("a", 0, 2), status: "resolved", comments: [] },
    { id: "t2", anchor: anchor("b", 0, 2), status: "open", comments: [] },
  ],
};

describe("going through comments and suggestions", () => {
  const stops = reviewStops(doc, review, "suggestion");
  const next = (from: Parameters<typeof nextReviewStop>[2], direction: 1 | -1 = 1): string | undefined => nextReviewStop(doc, stops, from, direction)?.id;

  it("follows the text, without what is resolved or gone", () => {
    expect(stops.map((s) => s.id)).toEqual(["s1", "s2", "s3"]);
    expect(reviewStops(doc, review, "comment").map((s) => s.id)).toEqual(["t2"]);
  });

  it("stops at a deleted row, though it is noted at the table", () => {
    const row = (id: string, createdAt: number): Suggestion => ({ id, kind: "structural", anchor: anchor("t", 0, 0), author, createdAt, structural: { op: { type: "removeTableRow", tableId: "t", rowIndex: 1 }, blockId: "t" } }) as unknown as Suggestion;
    const at = { blockId: "a", offset: 5 };
    const withTable = { ...doc, blocks: [...doc.blocks, { kind: "table", id: "t", revision: 0, rows: [] }] } as unknown as Document;
    const all = reviewStops(withTable, { ...review, suggestions: [row("below", 4), row("above", 9000), ...review.suggestions] }, "suggestion", (id) => ({ id, start: at, end: at, rank: id === "above" ? 1 : 2 }));
    expect(all.map((s) => s.id)).toEqual(["s1", "s2", "above", "below", "s3"]);
  });

  it("goes on from the one it is at, also where two start together, and round", () => {
    expect([next("s1"), next("s2"), next("s3"), next("s1", -1)]).toEqual(["s2", "s3", "s1", "s3"]);
  });

  it("starts from the caret", () => {
    expect([next({ blockId: "a", offset: 4 }), next({ blockId: "b", offset: 5 }), next({ blockId: "b", offset: 0 }, -1), next(null), next(null, -1)]).toEqual(["s3", "s1", "s2", "s1", "s3"]);
    expect(nextReviewStop(doc, [], null, 1)).toBeNull();
  });
});

it("comments on the word at the caret", () => {
  const at = (offset: number): string | null => {
    const w = wordAt("Plan, now ", offset);
    return w && "Plan, now ".slice(w.start, w.end);
  };
  expect([at(0), at(2), at(4), at(5), at(9), at(10)]).toEqual(["Plan", "Plan", "Plan", null, "now", null]);
  expect(wordAt("", 0)).toBeNull();
});
