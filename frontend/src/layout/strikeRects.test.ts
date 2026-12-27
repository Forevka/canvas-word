// The line through deleted text goes through its letters, whatever the line's height.
import "./test-canvas-setup";

import { describe, expect, it } from "vitest";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type CharStyle, type Document, type ParaStyle } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import { selectionRects, strikeRects, strikesOf } from "./geometry";

const treeOf = (runs: [string, Partial<CharStyle>][], style: Partial<ParaStyle> = {}) =>
  createLayoutEngine().layout({
    section: { pageWidthPx: 600, pageHeightPx: 500, marginPx: { top: 50, right: 50, bottom: 50, left: 50 } },
    blocks: [{ kind: "paragraph", id: "p", revision: 0, runs: runs.map(([text, s]) => ({ text, style: { ...DEFAULT_CHAR_STYLE, fontSizePx: 16, ...s } })), style: { ...DEFAULT_PARA_STYLE, ...style } }],
  } as Document);
const range = (from: number, to: number) => ({ anchor: { blockId: "p", offset: from }, focus: { blockId: "p", offset: to } });

/** How far above the baseline each piece of the line is, in the middle of its thickness. */
const above = (tree: ReturnType<typeof treeOf>, from: number, to: number): number[] => {
  const block = tree.pages[0]!.blocks[0]!;
  return strikeRects(tree, range(from, to)).map((r) => block.y + block.lines[0]!.ascent - (r.y + r.height / 2));
};

describe("the line through deleted text", () => {
  it("is as high above the baseline with any line spacing", () => {
    const [single] = above(treeOf([["deleted", {}]], { lineHeight: 1 }), 0, 7);
    expect(single).toBeGreaterThan(16 * 0.2);
    expect(single).toBeLessThan(16 * 0.3);
    for (const lineHeight of [1.15, 1.5, 3]) expect(above(treeOf([["deleted", {}]], { lineHeight }), 0, 7)[0]).toBeCloseTo(single!, 5);
  });

  it("is in the middle of each size, and of what is raised or lowered", () => {
    const tree = treeOf([["big", { fontSizePx: 40 }], ["small", {}], ["up", { verticalAlign: "super" }], ["low", { verticalAlign: "sub" }]]);
    const [big, small, up, low] = above(tree, 0, 13);
    expect(big).toBeGreaterThan(40 * 0.2);
    expect(small).toBeCloseTo(above(treeOf([["small", {}]]), 0, 5)[0]!, 5);
    expect(up).toBeGreaterThan(small! + 3);
    expect(low).toBeLessThan(small! - 3);
    expect(low).toBeGreaterThan(-16 * 0.16); // its baseline
  });

  it("has no gaps, and covers what the selection of the range does", () => {
    const tree = treeOf([["one ", {}], ["two ", { fontSizePx: 30 }], ["three", {}]]);
    for (const [from, to] of [[0, 13], [2, 6], [5, 7], [9, 12]] as const) {
      const [all] = selectionRects(tree, range(from, to));
      const parts = strikeRects(tree, range(from, to));
      expect(parts[0]!.x).toBeCloseTo(all!.x, 5);
      parts.forEach((r, i) => expect(r.x + r.width).toBeCloseTo(parts[i + 1]?.x ?? all!.x + all!.width, 5));
    }
    expect(strikesOf(tree.pages[0]!.blocks[0]!.lines[0]!)).toHaveLength(3);
  });

  it("knows how much of a line is spacing below its text", () => {
    expect(selectionRects(treeOf([["text", {}]], { lineHeight: 1 }), range(0, 4))[0]!.leading).toBeUndefined();
    const [wide] = selectionRects(treeOf([["text", {}]], { lineHeight: 2 }), range(0, 4));
    expect(wide!.leading).toBeCloseTo(wide!.height / 2, 0);
  });
});
