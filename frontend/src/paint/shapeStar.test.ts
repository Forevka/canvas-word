// The star is the same on screen and in the PDF, as both take its corners from here.
import { describe, expect, it } from "vitest";
import { star5Points } from "./paintStyle";

describe("star5Points", () => {
  const corners = star5Points(100, 200, 300, 150);

  it("reaches all edges of its box", () => {
    const [xs, ys] = [corners.map(([x]) => x), corners.map(([, y]) => y)];
    expect(Math.min(...xs)).toBeCloseTo(100, 1);
    expect(Math.max(...xs)).toBeCloseTo(400, 1);
    expect(Math.min(...ys)).toBeCloseTo(200, 1);
    expect(Math.max(...ys)).toBeCloseTo(350, 1);
  });

  it("has straight lines from point to point, not the sides of a pentagon", () => {
    // The two corners beside the upper point are as high as the points to the left and right.
    const y = (i: number): number => corners[i]![1];
    expect(y(1)).toBeCloseTo(y(2), 1);
    expect(y(9)).toBeCloseTo(y(8), 1);
  });
});
