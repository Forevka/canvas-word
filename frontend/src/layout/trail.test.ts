// @vitest-environment node
// Where the caret stands behind the text of a line: after spaces and tabs, which are no part of
// what is laid out. The places in pt, from the left margin, are Word's (Word for Microsoft 365).
import { beforeAll, describe, expect, it } from "vitest";
import type { Document, ParaStyle, Paragraph, Run } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import type * as Geometry from "./geometry";
import { installMeasureHost } from "../export/shared/measureHost";

// It wants a canvas as soon as it is loaded.
let caretRect: typeof Geometry.caretRect, hitTest: typeof Geometry.hitTest, lineEdges: typeof Geometry.lineEdges, selectionRects: typeof Geometry.selectionRects;
beforeAll(async () => {
  await installMeasureHost();
  ({ caretRect, hitTest, lineEdges, selectionRects } = await import("./geometry"));
});

const PX = 96 / 72;
const LEFT = 96;
const run = (text: string, i = 0): Run => ({ text, style: { fontFamily: "Times New Roman", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: `#00000${i}` } });
const tree = (text: string | string[], style: Partial<ParaStyle> = {}, before: Document["blocks"] = []) => {
  const p: Paragraph = { kind: "paragraph", id: "p", revision: 0, runs: [text].flat().map(run), style: { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0, ...style } };
  return createLayoutEngine().layout({ section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: LEFT } }, blocks: [...before, p] } as Document);
};
type Tree = ReturnType<typeof tree>;
const at = (t: Tree, offset: number): number => Math.round(((caretRect(t, { blockId: "p", offset })!.x - LEFT) / PX) * 10) / 10;
const end = (text: string, style: Partial<ParaStyle> = {}): number => at(tree(text, style), text.length);

describe("the caret behind the text of a line", () => {
  it("moves on with every space, however the text is aligned", () => {
    for (const [align, from] of [["left", 24], ["justify", 24], ["center", 246], ["right", 468]] as const) {
      expect([0, 1, 2, 5].map((n) => end("nnnn" + " ".repeat(n), { align }))).toEqual([from, from + 3, from + 6, from + 15]);
    }
  });

  it("goes on into the margin, but not off the page", () => {
    const full = "n".repeat(76); // 456 of 468 pt
    expect([4, 8].map((n) => end(full + " ".repeat(n)))).toEqual([468, 480]);
    expect(end(full + " ".repeat(200))).toBe(504);
  });

  it("stands where the text will begin in an empty paragraph, and moves there too", () => {
    expect(["left", "center", "right"].map((align) => end("", { align } as ParaStyle))).toEqual([0, 234, 468]);
    expect(["left", "center", "right"].map((align) => end("   ", { align } as ParaStyle))).toEqual([9, 243, 477]);
    expect(end("ab\v  ")).toBe(6);
  });

  it("moves on with a tab", () => {
    expect(end("nnnn\t")).toBe(36);
    expect(end("nnnn\t\t  ")).toBe(78);
    expect(end("nnnn \t")).toBe(36);
  });

  it("stands among several spaces where a line breaks", () => {
    const text = `${"n".repeat(20)} ${"n".repeat(20)} ${"n".repeat(20)} ${"n".repeat(8)}    ${"n".repeat(30)}`;
    const t = tree(text);
    expect([71, 72, 73, 74, 75, 76].map((o) => at(t, o))).toEqual([417, 420, 423, 426, 0, 6]);
    expect(lineEdges(t, { blockId: "p", offset: 30 })!.end.offset).toBe(74);
  });

  it("goes by the look of each space", () => {
    const t = tree(["nn ", "  "]);
    expect([2, 3, 4, 5].map((o) => at(t, o))).toEqual([12, 15, 18, 21]);
  });

  it("moves to the left where the text runs to the left", () => {
    const text = "שלום";
    const t = tree(text + "   ", { direction: "rtl" });
    const [none, one, , three] = [4, 5, 6, 7].map((o) => at(t, o));
    expect(one! - none!).toBeCloseTo(-3, 1);
    expect(three! - none!).toBeCloseTo(-9, 1);
  });

  it("is where one clicks, and what one selects", () => {
    const t = tree("nnnn    ");
    const y = 100;
    const offset = (pt: number): number => hitTest(t, 0, LEFT + pt * PX, y)!.offset;
    expect([23, 25, 29, 33.5, 300].map(offset)).toEqual([4, 4, 6, 7, 8]);
    expect(lineEdges(t, { blockId: "p", offset: 0 })!.end.offset).toBe(8);
    const [rect] = selectionRects(t, { anchor: { blockId: "p", offset: 4 }, focus: { blockId: "p", offset: 8 } });
    expect([(rect!.x - LEFT) / PX, rect!.width / PX]).toEqual([24, 12]);
  });

  it("does so beside a picture as well", () => {
    const image = { kind: "image", id: "i", revision: 0, src: "x", widthPx: 200, heightPx: 100, align: "left", wrap: "square" } as unknown as Document["blocks"][number];
    const [plain, spaces] = [tree("nnnn", {}, [image]), tree("nnnn   ", {}, [image])];
    expect(at(plain, 4)).toBeGreaterThan(150);
    expect(at(spaces, 7) - at(plain, 4)).toBeCloseTo(9, 1);
  });
});
