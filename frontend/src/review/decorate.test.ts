import "../layout/test-canvas-setup";
import { describe, expect, it } from "vitest";
import { blankDocument, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, emptyReview, type Document, type Paragraph, type Suggestion } from "@cw/shared";
import { createLayoutEngine } from "../layout/engine";
import { decorate } from "./decorate";

const p = (id: string, more = {}): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text: id, style: DEFAULT_CHAR_STYLE }], style: { ...DEFAULT_PARA_STYLE, ...more } });
const author = { id: "a", firstName: "Ann", lastName: "" };

describe("the marks of suggestions and comments", () => {
  const blank = blankDocument();
  const doc: Document = { ...blank, section: { ...blank.section, header: [p("header")] }, blocks: [p("one"), p("two", { pageBreakBefore: true })] };
  const tree = createLayoutEngine().layout(doc);
  const on = (blockId: string) => ({ start: { blockId, offset: 0 }, end: { blockId, offset: 3 } });
  const suggest = (kind: "insert" | "delete", blockId: string): Suggestion => ({ id: `${kind} ${blockId}`, kind, author, createdAt: 1, anchor: on(blockId) });
  const review = {
    ...emptyReview("d"),
    suggestions: [suggest("insert", "one"), suggest("delete", "two"), suggest("insert", "header")],
    threads: [{ id: "t", anchor: on("header"), status: "open" as const, comments: [{ id: "c", author, createdAt: 1, body: "?" }] }],
  };
  const pages = (scope?: Parameters<typeof decorate>[2]) => {
    const { inserts, deletes, comments, pins } = decorate(review as never, tree, scope);
    return [inserts, deletes, comments, pins].map((x) => x.map((r) => r.pageIndex).sort());
  };

  it("are in the text and in the header of every page, whatever is being edited", () => {
    expect(pages()).toEqual([[0, 0, 1], [1], [0, 1], [0]]);
    expect(pages({ band: "header", pageIndex: 0 })).toEqual(pages());
  });

  it("have the pin of a comment where the header is being edited", () => {
    expect(pages({ band: "header", pageIndex: 1 })).toEqual([[0, 0, 1], [1], [0, 1], [1]]);
  });
});
