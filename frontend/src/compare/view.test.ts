import "../layout/test-canvas-setup";

import { compareDocuments, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type Block, type CharStyle, type Comparison, type Document, type Paragraph, type TableBlock } from "@cw/shared";
import { describe, expect, it } from "vitest";
import { createLayoutEngine } from "../layout/engine";
import type { LayoutTree } from "../layout/layoutTree";
import { describeChanges } from "./describe";
import { drawComparison } from "./draw";

let n = 0;
const p = (text: string, char: Partial<CharStyle> = {}): Paragraph => ({
  kind: "paragraph", id: `p${n++}`, revision: 0, runs: [{ text, style: { ...DEFAULT_CHAR_STYLE, fontSizePx: 16, ...char } }], style: { ...DEFAULT_PARA_STYLE, lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0 },
});
const table = (...rows: string[][]): TableBlock => ({ kind: "table", id: `t${n++}`, revision: 0, rows: rows.map((r) => ({ cells: r.map((c) => ({ id: `c${n++}`, blocks: [p(c)] })) })) });
const image = (src: string): Block => ({ kind: "image", id: `i${n++}`, revision: 0, src, widthPx: 100, heightPx: 80, align: "left" });
const doc = (blocks: Block[], header?: Block[]): Document => ({
  section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 }, ...(header ? { header } : {}) }, blocks,
});
const compared = (before: Document, after: Document): [Comparison, LayoutTree] => {
  const c = compareDocuments(before, after);
  return [c, createLayoutEngine().layout(c.doc)];
};

describe("the comparison over the pages", () => {
  it("underlines what came and strikes what went, where it is in the line", () => {
    const { decorations: d, places } = drawComparison(...compared(doc([p("pay in 30 days")]), doc([p("pay in 14 days")])));
    // 8 px a letter, from the margin at 96.
    expect(d.deletes.map((r) => [r.x, r.width])).toEqual([[96 + 7 * 8, 16]]);
    expect(d.inserts.map((r) => [r.x, r.width])).toEqual([[96 + 9 * 8, 16]]);
    expect(places).toHaveLength(1);
  });

  it("is on every page in a header", () => {
    const long = (): Block[] => Array.from({ length: 120 }, (_, i) => p(`Line ${i}`));
    const [c, tree] = compared(doc(long(), [p("Draft")]), doc(long(), [p("Final")]));
    const { decorations: d } = drawComparison(c, tree);
    expect(tree.pages.length).toBeGreaterThan(1);
    expect(d.inserts.map((r) => r.pageIndex)).toEqual(tree.pages.map((page) => page.index));
  });

  it("frames a row and a picture", () => {
    const [c, tree] = compared(doc([table(["Rolls", "2"], ["Rye", "3"]), image("a")]), doc([table(["Rolls", "2"], ["Cake", "9"], ["Rye", "3"]), image("b")]));
    const { decorations: d, places } = drawComparison(c, tree);
    expect(c.changes.map((x) => x.kind)).toEqual(["insert", "replace"]);
    expect(places.every(Boolean)).toBe(true);
    expect(d.inserts.map((r) => Math.round(r.width))).toEqual([32, 8]); // "Cake" and "9"
    expect(d.deletes.map((r) => [r.width, r.height])).toEqual([[100, 80]]);
  });

  it("shows more of the change that was picked, and has a place for one without a mark", () => {
    const before = table(["a", "b"]);
    const [c, tree] = compared(doc([before, p("one two")]), doc([{ ...structuredClone(before), borders: { top: { widthPx: 3, style: "solid", color: "#ff0000" } } } as Block, p("one 2")]));
    const plain = drawComparison(c, tree).decorations.comments.length;
    expect(c.changes[0]).toMatchObject({ kind: "other", what: "tableFormat" });
    for (const i of [0, 1]) expect(drawComparison(c, tree, i).decorations.comments.length).toBeGreaterThan(plain);
    expect(drawComparison(c, tree).places.every(Boolean)).toBe(true);
  });
});

describe("the list of changes", () => {
  const texts = (before: Document, after: Document) => describeChanges(compareDocuments(before, after));

  it("says what changed in words", () => {
    const [bold] = texts(doc([p("Bergen")]), doc([p("Bergen", { bold: true, fontSizePx: 32, fontFamily: "Arial, sans-serif" })]));
    expect(bold).toMatchObject({ title: "Formatting", after: "Bergen" });
    expect(bold!.detail.split(", ").sort()).toEqual(["12 pt → 24 pt", "Georgia → Arial", "bold"]);
    expect(texts(doc([p("x")], [p("Draft one")]), doc([p("x")], [p("Draft")]))).toMatchObject([{ title: "Removed", where: "in the header", before: "one" }]);
  });

  it("names what has no text", () => {
    expect(texts(doc([p("x"), image("a")]), doc([p("x"), image("b")]))).toMatchObject([{ title: "Replaced", before: "(a picture)", after: "(a picture)" }]);
    expect(texts(doc([p("one two three four. Five six seven.")]), doc([p("one two three four. "), p("Five six seven.")]))).toMatchObject([{ title: "Added", after: "(a paragraph break)" }]);
  });
});
