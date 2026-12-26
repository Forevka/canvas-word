// The box of a paragraph's fill and borders (issue #98). The canvas renderer and the PDF
// painter both take it from this helper, so they agree. Pure math, no canvas.
import { describe, expect, it } from "vitest";
import { paraDecorBox } from "./paintStyle";

describe("paraDecorBox", () => {
  it("adds to the text what there is on each side", () => {
    const box = paraDecorBox(100, 200, { width: 624, height: 16, pad: { top: 1, right: 2, bottom: 3, left: 4 } });
    expect(box).toEqual({ x: 96, y: 199, width: 630, height: 20 });
  });

  it("is the text itself where nothing is said", () => {
    expect(paraDecorBox(100, 200, { width: 624, height: 16 })).toEqual({ x: 100, y: 200, width: 624, height: 16 });
  });
});
