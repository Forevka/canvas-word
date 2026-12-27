import { describe, expect, it } from "vitest";
import { isPhotograph } from "./drawable";

const webp = (...parts: [name: string, size: number][]): Uint8Array => {
  const bytes = (s: string): number[] => [...s].map((c) => c.charCodeAt(0));
  const all = parts.flatMap(([name, size]) => [...bytes(name), size, 0, 0, 0, ...new Array<number>(size + (size & 1)).fill(1)]);
  return Uint8Array.from([...bytes("RIFF"), all.length + 4, 0, 0, 0, ...bytes("WEBP"), ...all]);
};

describe("a WebP that is stored like a JPEG", () => {
  it("is found behind the other parts of its file", () => {
    expect(isPhotograph(webp(["VP8 ", 9]))).toBe(true);
    expect(isPhotograph(webp(["VP8X", 10], ["ICCP", 5], ["ALPH", 3], ["VP8 ", 9]))).toBe(true);
  });
  it("isn't a drawing, an animation, a damaged file or another kind", () => {
    expect(isPhotograph(webp(["VP8L", 9]))).toBe(false);
    expect(isPhotograph(webp(["VP8X", 10], ["ICCP", 5], ["VP8L", 9]))).toBe(false);
    expect(isPhotograph(webp(["VP8X", 10], ["ANIM", 6], ["ANMF", 40]))).toBe(false);
    expect(isPhotograph(webp(["VP8X", 10]).subarray(0, 25))).toBe(false);
    expect(isPhotograph(new Uint8Array(3))).toBe(false);
  });
});
