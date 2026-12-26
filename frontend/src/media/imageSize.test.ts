import { describe, expect, it } from "vitest";
import { imageSize, isHuge } from "./imageSize";
import { PNG_1PX, pngHeader } from "../import/docx/fixture";

const bytes = (...parts: (string | number[])[]): Uint8Array => Uint8Array.from(parts.flatMap((p) => (typeof p === "string" ? [...p].map((c) => c.charCodeAt(0)) : p)));
const zeros = (n: number): number[] => new Array<number>(n).fill(0);

describe("the size of a picture", () => {
  it("stands at the start of its file", () => {
    expect(imageSize(PNG_1PX)).toEqual([1, 1]);
    expect(imageSize(pngHeader(60_000, 50_000))).toEqual([60_000, 50_000]);
    expect(imageSize(bytes("GIF89a", [0x40, 1, 0xf0, 0]))).toEqual([320, 240]);
    expect(imageSize(bytes("BM", zeros(12), [40, 0, 0, 0, 0x40, 1, 0, 0, 0x10, 0xff, 0xff, 0xff]))).toEqual([320, 240]);
    expect(imageSize(bytes("RIFF", zeros(4), "WEBPVP8X", zeros(8), [0x3f, 1, 0, 0xef, 0, 0]))).toEqual([320, 240]);
    // A JPEG with a comment, a table (C4) and padding in front of the frame.
    expect(imageSize(bytes([0xff, 0xd8, 0xff, 0xfe, 0, 4, 1, 2, 0xff, 0xc4, 0, 3, 9, 0xff, 0xff, 0xc2, 0, 17, 8, 0, 240, 1, 0x40, 3]))).toEqual([320, 240]);
  });

  it("is unknown for a drawing, or a file that ends too soon", () => {
    for (const b of [bytes("<svg/>"), bytes("GIF8"), bytes([0xff, 0xd8, 0xff, 0xe0]), bytes([0xff, 0xd8, ...zeros(50)]), new Uint8Array()]) expect(imageSize(b)).toBeUndefined();
  });

  it("is too much from a gigabyte on", () => {
    expect(isHuge(pngHeader(60_000, 60_000))).toBe(true);
    // The largest photographs that a phone takes.
    expect(isHuge(pngHeader(16_320, 12_240))).toBe(false);
    expect(isHuge(bytes("<svg/>"))).toBe(false);
  });
});
