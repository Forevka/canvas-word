import type { DocPosition } from "@cw/shared";
import { describe, expect, it } from "vitest";
import { edgeSpeed, placeMenu, reachTo } from "./touchSelection";

const p = (offset: number): DocPosition => ({ blockId: "a", offset });
const compare = (a: DocPosition, b: DocPosition): number => a.offset - b.offset;
const word = (start: number, end: number) => ({ start: p(start), end: p(end) });

describe("reachTo", () => {
  it("goes on from the word a finger was held on, in both directions, and keeps that word", () => {
    expect(reachTo(word(10, 16), word(20, 24), compare)).toEqual({ anchor: p(10), focus: p(24) });
    expect(reachTo(word(10, 16), word(2, 5), compare)).toEqual({ anchor: p(16), focus: p(2) });
    expect(reachTo(word(10, 16), word(12, 12), compare)).toEqual({ anchor: p(10), focus: p(16) });
  });

  it("lets a handle pass the other one", () => {
    expect(reachTo(word(10, 10), word(14, 14), compare)).toEqual({ anchor: p(10), focus: p(14) });
    expect(reachTo(word(10, 10), word(3, 3), compare)).toEqual({ anchor: p(10), focus: p(3) });
  });
});

describe("placeMenu", () => {
  const seen = { left: 0, top: 100, right: 390, bottom: 400 };
  const size = { width: 300, height: 44 };
  const line = (top: number, left = 100, right = 200) => ({ left, right, top, bottom: top + 20 });

  it("is over the text, and never outside of what is seen", () => {
    expect(placeMenu(size, line(300), line(300), seen)).toEqual({ left: 6, top: 230 });
    expect(placeMenu(size, line(300, 350, 380), line(300), seen)).toEqual({ left: 84, top: 230 });
  });
  it("is under the text where there is no room above, and clear of the handle", () => {
    expect(placeMenu(size, line(110), line(150), seen)!.top).toBe(196);
  });
  it("is clear of the only end that is seen", () => {
    expect(placeMenu(size, line(-500), line(370), seen)!.top).toBe(316);
    expect(placeMenu(size, line(105), line(900), seen)!.top).toBe(135);
  });
  it("is in the middle for more text than is seen, and nowhere for text that isn't", () => {
    expect(placeMenu(size, line(-500), line(900), seen)!.top).toBe(228);
    expect(placeMenu(size, line(20), line(60), seen)).toBeNull();
    expect(placeMenu(size, line(420), line(500), seen)).toBeNull();
  });
});

describe("edgeSpeed", () => {
  it("scrolls near the edges only, faster further out", () => {
    expect(edgeSpeed(300, 100, 600)).toBe(0);
    expect(edgeSpeed(590, 100, 600)).toBeGreaterThan(0);
    expect(edgeSpeed(620, 100, 600)).toBeGreaterThan(edgeSpeed(590, 100, 600));
    expect(edgeSpeed(90, 100, 600)).toBeLessThan(0);
    expect(Math.abs(edgeSpeed(-900, 100, 600))).toBe(16);
  });
  it("leaves room to select in a low view", () => {
    expect(edgeSpeed(150, 100, 200)).toBe(0);
  });
});
