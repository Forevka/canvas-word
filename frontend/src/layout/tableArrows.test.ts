// Arrow up and down in a table: to the cell above or below, not to the next one in reading order.
import "./test-canvas-setup";

import { describe, expect, it } from "vitest";
import type { Block, CharStyle, Document, Paragraph, ParaStyle, TableBlock, TableCell } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import { caretRect, positionOnAdjacentLine } from "./geometry";

const CHAR: CharStyle = { fontFamily: "Georgia, serif", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
const PARA: ParaStyle = { align: "left", lineHeight: 1, lineRule: "exact", lineHeightPx: 20, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const para = (id: string, text = id): Paragraph => ({ kind: "paragraph", id, revision: 0, style: PARA, runs: [{ text, style: CHAR }] });
const cell = (id: string, more: Partial<TableCell> = {}, ...blocks: Block[]): TableCell => ({ id: `cell-${id}`, blocks: blocks.length > 0 ? blocks : [para(id)], ...more });
const table = (rows: TableCell[][], more: Partial<TableBlock> = {}): TableBlock => ({ kind: "table", id: "t", revision: 0, rows: rows.map((cells) => ({ cells })), ...more });
const picture: Block = { kind: "image", id: "pic", revision: 0, src: "", widthPx: 30, heightPx: 20, align: "left" };
const treeOf = (...blocks: Block[]) => createLayoutEngine().layout({ section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks } as Document);
/** The paragraphs that the caret comes through from one place to the end. */
const way = (tree: ReturnType<typeof treeOf>, from: string, dir: "up" | "down", offset = 0): string[] => {
  const seen: string[] = [];
  let at = { blockId: from, offset };
  let goal: number | undefined;
  for (let i = 0; i < 90; i++) {
    const next = positionOnAdjacentLine(tree, at, dir, goal);
    if (!next) return seen;
    [at, goal] = [next.position, next.goalX];
    if (seen.at(-1) !== at.blockId) seen.push(at.blockId);
  }
  throw new Error(`goes in circles: ${seen.join(" ")}`);
};

describe("up and down in a table", () => {
  const plain = treeOf(para("before"), table([[cell("a1"), cell("b1")], [cell("a2"), cell("b2")], [cell("a3"), cell("b3")]]), para("after", "x".repeat(70)));
  it("stays in its column", () => {
    expect(way(plain, "a1", "down")).toEqual(["a2", "a3", "after"]);
    expect(way(plain, "b1", "down")).toEqual(["b2", "b3", "after"]);
    expect(way(plain, "b3", "up")).toEqual(["b2", "b1", "before"]);
    expect(way(plain, "a3", "up")).toEqual(["a2", "a1", "before"]);
  });
  it("comes into the column below or above the caret", () => {
    expect(way(plain, "before", "down")).toEqual(["a1", "a2", "a3", "after"]);
    expect(way(plain, "after", "up")).toEqual(["a3", "a2", "a1", "before"]);
    expect(way(plain, "after", "up", 60)).toEqual(["b3", "b2", "b1", "before"]);
  });
  it("goes through all paragraphs and lines of a cell first", () => {
    const tree = treeOf(table([[cell("a", {}, para("a1"), para("a2", "word ".repeat(120)), para("a3")), cell("b")], [cell("c"), cell("d", {}, para("d1"), para("d2"))]]), para("after"));
    expect(way(tree, "a1", "down")).toEqual(["a2", "a3", "c", "after"]);
    expect(way(tree, "b", "down")).toEqual(["d1", "d2", "after"]);
    expect(way(tree, "d1", "up")).toEqual(["b"]);
    expect(way(tree, "c", "up")).toEqual(["a3", "a2", "a1"]);
  });
  it("counts merged cells as all the rows and columns that they cover", () => {
    const tree = treeOf(table([[cell("wide", { colSpan: 2 })], [cell("tall", { rowSpan: 2 }), cell("b2")], [cell("b3")], [cell("a4"), cell("b4")]]), para("after"));
    expect(way(tree, "wide", "down")).toEqual(["tall", "a4", "after"]);
    expect(way(tree, "b2", "down")).toEqual(["b3", "b4", "after"]);
    expect(way(tree, "b4", "up")).toEqual(["b3", "b2", "wide"]);
    expect(way(tree, "a4", "up")).toEqual(["tall", "wide"]);
  });
  it("passes a cell and a row without text", () => {
    const tree = treeOf(table([[cell("a1"), cell("b1")], [cell("p", {}, picture), cell("q", {}, { ...picture, id: "q" })], [cell("a3"), cell("b3")]]), para("after"));
    expect(way(tree, "b1", "down")).toEqual(["b3", "after"]);
    expect(way(tree, "b3", "up")).toEqual(["b1"]);
  });
  it("goes from one table into the next", () => {
    const tree = treeOf(table([[cell("a1"), cell("b1")]]), table([[cell("c1"), cell("d1")], [cell("c2"), cell("d2")]], { id: "u" }), para("after"));
    expect(way(tree, "b1", "down")).toEqual(["d1", "d2", "after"]);
    expect(way(tree, "d2", "up")).toEqual(["d1", "b1"]);
  });
  it("goes below a merged cell that ends on the next page", () => {
    const rows = Array.from({ length: 60 }, (_, i) => (i === 30 ? [cell("tall", { rowSpan: 25 }), cell("b30")] : i > 30 && i < 55 ? [cell(`b${i}`)] : [cell(`a${i}`), cell(`b${i}`)]));
    const tree = treeOf(table(rows), para("after"));
    expect(caretRect(tree, { blockId: "tall", offset: 0 })!.pageIndex).toBe(0);
    expect(caretRect(tree, { blockId: "b54", offset: 0 })!.pageIndex).toBe(1);
    expect(way(tree, "tall", "down")).toEqual(["a55", "a56", "a57", "a58", "a59", "after"]);
    expect(way(tree, "a55", "up")[0]).toBe("tall");
  });
  it("goes on over the pages, past the header rows that are repeated", () => {
    const rows = Array.from({ length: 60 }, (_, i) => [cell(`a${i}`), cell(`b${i}`)]);
    const t = table(rows);
    t.rows[0] = { ...t.rows[0]!, props: { repeatHeader: true } };
    const tree = treeOf(para("before"), t, para("after"));
    expect(tree.pages.length).toBeGreaterThan(1);
    expect(tree.pages[1]!.blocks.some((b) => b.table?.repeated)).toBe(true);
    expect(caretRect(tree, { blockId: "a0", offset: 1 })!.pageIndex).toBe(0);
    expect(way(tree, "b0", "down")).toEqual([...rows.slice(1).map((_, i) => `b${i + 1}`), "after"]);
    expect(way(tree, "b59", "up")).toEqual([...rows.slice(1).map((_, i) => `b${58 - i}`), "before"]);
    expect(caretRect(tree, { blockId: "b59", offset: 0 })!.pageIndex).toBeGreaterThan(0);
  });
});
