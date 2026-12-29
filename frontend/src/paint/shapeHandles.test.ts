// The handles of a shape (a:avLst) say how round its corners are, how long the head of an arrow, …
// @vitest-environment node
import { blankDocument, type ShapeBlock } from "@cw/shared";
import { describe, expect, it } from "vitest";
import { installMeasureHost } from "../export/shared/measureHost";
import { createLayoutEngine } from "../layout/engine";
import type { PlacedShape } from "../layout/layoutTree";
import { cornerRadius, shapeCorners } from "./paintStyle";

const box = (preset: PlacedShape["preset"], adjust?: Record<string, number>, width = 200, height = 100): PlacedShape => ({ preset, width, height, ...(adjust ? { adjust } : {}) });
const corners = (s: PlacedShape): number[][] => shapeCorners(s, 0, 0)!.map((p) => p.map(Math.round));

describe("the handles of a shape", () => {
  it("say how round its corners are, up to half of its shorter side", () => {
    expect(cornerRadius(box("roundRect"))).toBeCloseTo(16.667);
    expect(cornerRadius(box("roundRect", { adj: 0 }))).toBe(0);
    expect(cornerRadius(box("roundRect", { adj: 30000 }))).toBe(30);
    expect(cornerRadius(box("roundRect", { adj: 90000 }))).toBe(50);
    expect(cornerRadius(box("roundRect", { adj: Number.NaN }))).toBeCloseTo(16.667);
  });

  it("say how long the head of an arrow is and how thick the rest", () => {
    expect(corners(box("rightArrow"))).toEqual([[0, 25], [150, 25], [150, 0], [200, 50], [150, 100], [150, 75], [0, 75]]);
    expect(corners(box("rightArrow", { adj1: 20000, adj2: 80000 }))).toEqual([[0, 40], [120, 40], [120, 0], [200, 50], [120, 100], [120, 60], [0, 60]]);
    expect(corners(box("leftArrow", { adj1: 20000, adj2: 80000 }))).toEqual([[200, 40], [80, 40], [80, 0], [0, 50], [80, 100], [80, 60], [200, 60]]);
    // A head is no longer than the arrow.
    expect(corners(box("downArrow", { adj2: 900000 }, 100, 200))).toEqual([[25, 0], [25, 0], [0, 0], [50, 200], [100, 0], [75, 0], [75, 0]]);
    expect(corners(box("upArrow", { adj2: 80000 }, 100, 200))).toEqual([[25, 200], [25, 80], [0, 80], [50, 0], [100, 80], [75, 80], [75, 200]]);
  });

  it("say where the others have their corners", () => {
    expect(corners(box("triangle"))).toEqual([[100, 0], [200, 100], [0, 100]]);
    expect(corners(box("triangle", { adj: 0 }))).toEqual([[0, 0], [200, 100], [0, 100]]);
    expect(corners(box("parallelogram"))).toEqual([[25, 0], [200, 0], [175, 100], [0, 100]]);
    expect(corners(box("parallelogram", { adj: 100000 }))).toEqual([[100, 0], [200, 0], [100, 100], [0, 100]]);
    expect(corners(box("trapezoid", { adj: 900000 }))).toEqual([[100, 0], [100, 0], [200, 100], [0, 100]]);
    expect(corners(box("hexagon", { adj: 40000 }))).toEqual([[40, 0], [160, 0], [200, 50], [160, 100], [40, 100], [0, 50]]);
  });

  it("are there when it is painted, also in a group", async () => {
    await installMeasureHost();
    const shape = (id: string, more: Partial<ShapeBlock>): ShapeBlock => ({ kind: "shape", id, revision: 0, geometry: { preset: "roundRect", adjust: { adj: 30000 } }, widthPx: 100, heightPx: 50, align: "left", ...more });
    const group = shape("g", { geometry: { preset: "rect" }, group: { childOffsetXPx: 0, childOffsetYPx: 0, childExtentXPx: 100, childExtentYPx: 50, children: [{ xPx: 0, yPx: 0, shape: shape("c", {}) }] } });
    const placed = createLayoutEngine().layout({ ...blankDocument(), blocks: [shape("s", {}), group] }).pages[0]!.blocks.map((b) => b.shape!);
    expect(placed.map((s) => (s.children?.[0]?.shape ?? s).adjust)).toEqual([{ adj: 30000 }, { adj: 30000 }]);
  });
});
