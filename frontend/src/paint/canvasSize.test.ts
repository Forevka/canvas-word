import { describe, expect, it } from "vitest";
import { MOST_PIXELS, coarseScale, detailOf, holds, type Area } from "./canvasSize";

const [W, H] = [816, 1056];
const pixels = (a: Area, scale: number): number => Math.round(a.width * scale) * Math.round(a.height * scale);

describe("the size of a page's canvases", () => {
  it("is that of the page where it fits, as on a phone at 100%", () => {
    expect(coarseScale(W, H, 3)).toBe(3);
    expect(coarseScale(794, 1123, 3)).toBe(3); // A4
  });

  it("is never over the limit, nor is the sharp part, at any zoom, on any screen", () => {
    for (const ratio of [1, 2, 3, 4]) for (const zoom of [0.25, 1, 1.5, 2, 3, 5, 10]) for (const [w, h] of [[390, 664], [1180, 746], [3000, 1900], [5120, 2880]] as const) {
      const sharp = ratio * zoom;
      const coarse = coarseScale(W, H, sharp);
      expect(W * coarse * (H * coarse)).toBeLessThanOrEqual(MOST_PIXELS);
      const seen = { x: 10.3, y: 20.7, width: Math.min(W - 10.3, w / zoom), height: Math.min(H - 20.7, h / zoom) };
      const detail = detailOf(seen, W, H, sharp);
      expect(pixels(detail.area, detail.scale)).toBeLessThanOrEqual(MOST_PIXELS);
      expect(holds(detail, seen, sharp)).toBe(true);
      expect(detail.area.x + detail.area.width).toBeLessThanOrEqual(W + 1 / detail.scale);
    }
  });

  it("the sharp part has something around what is seen, and is made anew once that is used up", () => {
    const seen = { x: 200, y: 300, width: 78, height: 133 };
    const detail = detailOf(seen, W, H, 15);
    expect(detail.scale).toBe(15);
    expect(holds(detail, { ...seen, y: 325 }, 15)).toBe(true);
    expect(holds(detail, { ...seen, y: 500 }, 15)).toBe(false);
    expect(holds(detail, seen, 12)).toBe(false);
  });

  it("the sharp part is made anew when less is seen, if it had to be less sharp for its size", () => {
    const seen = { x: 0, y: 0, width: 601.6, height: 338.4 };
    const detail = detailOf(seen, W, H, 10);
    expect(detail.scale).toBeLessThan(10);
    expect(holds(detail, seen, 10)).toBe(true);
    const less = { ...seen, width: 200, height: 160 };
    expect(holds(detail, less, 10)).toBe(false);
    expect(holds(detailOf(less, W, H, 10), less, 10)).toBe(true);
  });
});
