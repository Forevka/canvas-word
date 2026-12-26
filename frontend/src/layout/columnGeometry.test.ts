// Clicks and the up/down keys on a page with columns and several sections.
import "./test-canvas-setup";

import { describe, expect, it } from "vitest";
import type { CharStyle, Document, Paragraph, ParaStyle, SectionPatch } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import { caretRect, hitTest, positionOnAdjacentLine } from "./geometry";
import { computePageGroups, groupStartIndices, reorderPageGroupsOps } from "./pageGroups";

const CHAR: CharStyle = { fontFamily: "Georgia, serif", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
const PARA: ParaStyle = { align: "left", lineHeight: 1, lineRule: "exact", lineHeightPx: 20, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const p = (id: string, text: string, props?: SectionPatch, type: "continuous" | "nextPage" = "nextPage"): Paragraph => ({
  kind: "paragraph", id, revision: 0, runs: [{ text, style: { ...CHAR } }], style: { ...PARA, ...(props ? { sectionBreak: { type, props } } : {}) },
});
const long = "a line that is long enough to see";
// title / two columns of three lines (a b c | d e) / text across the page
const doc: Document = {
  section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 }, breakType: "continuous" },
  blocks: [
    p("title", `${long} and across the page, over both columns of it`, {}),
    p("a", long), p("b", long), p("c", long), p("d", long), p("e", "short", { columns: { count: 2, gapPx: 24 } }, "continuous"),
    p("rest", `${long} and across the page, over both columns of it`),
  ],
};
const tree = createLayoutEngine().layout(doc);
const at = (id: string): { x: number; y: number } => tree.pages[0]!.blocks.find((b) => b.blockId === id)!;

describe("columns under the pointer", () => {
  it("lays out as the tests below expect", () => {
    expect([at("a"), at("d"), at("rest")].map((b) => [b.x, b.y])).toEqual([[96, 116], [420, 116], [96, 176]]);
  });

  it("stays in the clicked column, right of a short line and below its last one", () => {
    expect(hitTest(tree, 0, 700, at("e").y + 5)).toEqual({ blockId: "e", offset: 5 });
    expect(hitTest(tree, 0, 700, at("e").y + 25)).toEqual({ blockId: "e", offset: 5 }); // empty, beside "c"
    expect(hitTest(tree, 0, 403, at("c").y + 5)?.blockId).toBe("c");
  });

  it("goes from the foot of a column to the top of the next, at the same place in it", () => {
    const x = caretRect(tree, { blockId: "c", offset: 4 })!.x;
    const down = positionOnAdjacentLine(tree, { blockId: "c", offset: 4 }, "down", x)!;
    expect(down.position).toEqual({ blockId: "d", offset: 4 });
    expect(down.goalX).toBe(x + 324);
    const back = positionOnAdjacentLine(tree, down.position, "up", down.goalX)!;
    expect(back).toEqual({ position: { blockId: "c", offset: 4 }, goalX: x });
  });

  it("goes straight down out of the last column", () => {
    const x = caretRect(tree, { blockId: "e", offset: 3 })!.x;
    const down = positionOnAdjacentLine(tree, { blockId: "e", offset: 3 }, "down", x)!;
    expect(down.position.blockId).toBe("rest");
    expect(Math.abs(caretRect(tree, down.position)!.x - x)).toBeLessThan(6);
  });

  it("marks the end of each section with the kind of break that follows", () => {
    const marks = tree.pages[0]!.blocks.filter((b) => b.sectionBreak).map((b) => [b.blockId, b.sectionBreak]);
    expect(marks).toEqual([["title", { type: "continuous", right: 720 }], ["e", { type: "continuous", right: 720 }]]);
  });
});

describe("page groups", () => {
  it("doesn't take a continuous section for a new page", () => {
    expect(groupStartIndices(doc)).toEqual([0]);
    expect(computePageGroups(doc, tree)).toHaveLength(1);
  });

  it("gives moved pages a break of their own next to a continuous section", () => {
    const more: Document = { ...doc, blocks: [...doc.blocks, { ...p("next", "next page"), style: { ...PARA, pageBreakBefore: true } }] };
    const ops = reorderPageGroupsOps(more, "next", "next", "title");
    expect(ops.at(-1)).toMatchObject({ type: "setParaStyle", patch: { pageBreakBefore: false } });
    expect(ops).toContainEqual({ type: "setParaStyle", blockId: "title", patch: { pageBreakBefore: true } });
  });
});
