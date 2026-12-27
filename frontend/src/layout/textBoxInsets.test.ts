// The page draws a text box with its own margins and vertical place, as the saved file says.
import "./test-canvas-setup";
import { describe, expect, it } from "vitest";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type Document, type ShapeTextBody } from "@cw/shared";
import { createLayoutEngine } from "./engine";

const box = (body: Omit<ShapeTextBody, "blocks">): Document => ({
  section: { pageWidthPx: 800, pageHeightPx: 1000, marginPx: { top: 90, right: 90, bottom: 90, left: 90 } },
  blocks: [{
    kind: "shape", id: "s", revision: 0, geometry: { preset: "rect" }, widthPx: 200, heightPx: 100, align: "left",
    text: { ...body, blocks: [{ kind: "paragraph", id: "p", revision: 0, runs: [{ text: "x", style: { ...DEFAULT_CHAR_STYLE } }], style: { ...DEFAULT_PARA_STYLE, spaceAfterPx: 0 } }] },
  }],
});
const text = (body: Omit<ShapeTextBody, "blocks">): { x: number; y: number; height: number } => {
  const t = createLayoutEngine().layout(box(body)).pages[0]!.blocks[0]!.shape!.text!;
  const line = t.blocks[0]!.lines[0]!;
  return { x: t.offsetX, y: t.offsetY, height: line.height };
};

describe("the margins and vertical place of a text box on the page", () => {
  it("are the usual ones, with the text in the middle, in a box made here", () => {
    const t = text({});
    expect(t.x).toBe(9.6);
    expect(t.y).toBeCloseTo(4.8 + (100 - 9.6 - t.height) / 2);
  });

  it("are those of the box", () => {
    const insetsPx = { left: 0, top: 0, right: 0, bottom: 10 };
    expect(text({ insetsPx, anchor: "t" })).toMatchObject({ x: 0, y: 0 });
    const bottom = text({ insetsPx, anchor: "b" });
    expect(bottom.y).toBeCloseTo(90 - bottom.height);
    expect(text({ anchor: "t" })).toMatchObject({ x: 9.6, y: 4.8 });
  });

  it("stay within a page when they say something senseless", () => {
    const t = text({ insetsPx: { left: 1e30, top: Number.NaN }, anchor: "t" });
    expect(t).toMatchObject({ x: 2112, y: 4.8 });
  });
});
