// A picture from a stranger must not fill the memory of who makes a PDF of it.
import { deflateSync } from "node:zlib";
import { blankDocument, type Document } from "@cw/shared";
import { describe, expect, it } from "vitest";
import { runExport } from "../pipeline";
import { checkPng } from "./png";

type Chunk = [type: string, data: Uint8Array | number[]];
const be = (n: number): number[] => [n >>> 24, (n >>> 16) & 255, (n >>> 8) & 255, n & 255];
const png = (...chunks: Chunk[]): Uint8Array =>
  new Uint8Array(Buffer.concat([Uint8Array.of(0x89, 0x50, 0x4e, 0x47, 13, 10, 26, 10), ...chunks.flatMap(([type, data]) => [Uint8Array.from(be(data.length)), Buffer.from(type), Uint8Array.from(data), new Uint8Array(4)])]));
const header = (width: number, height: number, bits: number, colour: number, interlaced = 0): Chunk => ["IHDR", [...be(width), ...be(height), bits, colour, 0, 0, interlaced]];
const zeros = (n: number): Chunk => ["IDAT", deflateSync(new Uint8Array(n), { level: 9 })];
const END: Chunk = ["IEND", []];
const PALETTE: Chunk[] = [["PLTE", [1, 2, 3, 4, 5, 6]], ["tRNS", [0]]];
const SPARE = 65_536;

const pdfOf = (bytes: Uint8Array): ReturnType<typeof runExport> => {
  const doc: Document = { ...blankDocument(), blocks: [{ kind: "image", id: "i", revision: 0, src: "m", widthPx: 50, heightPx: 50, align: "left" }] };
  return runExport(doc, "pdf", { m: bytes });
};

describe("a PNG that is taken apart for a PDF", () => {
  // Bytes of an 11 by 5 picture: each row has one more. Interlaced, there are 7 pictures in it.
  it.each<[string, Chunk, Chunk[], number]>([
    ["colour with transparency", header(11, 5, 8, 6), [], 5 * 45],
    ["the same in 16 bits", header(11, 5, 16, 6), [], 5 * 89],
    ["grey with transparency", header(11, 5, 8, 4), [], 5 * 23],
    ["a palette with transparency, in 1 bit", header(11, 5, 1, 3), PALETTE, 5 * 3],
    ["interlaced colour", header(11, 5, 8, 2, 1), [], 7 + 4 + 10 + 2 * 10 + 19 + 3 * 16 + 2 * 34],
  ])("may hold as much as its size says, and little more: %s", async (_, head, more, size) => {
    expect(() => checkPng(png(head, ...more, zeros(size + SPARE), END))).not.toThrow();
    expect(() => checkPng(png(head, ...more, zeros(size + SPARE + 1), END))).toThrow("more data than pixels");
    expect((await pdfOf(png(head, ...more, zeros(size), END))).warnings).toEqual([]);
  });

  it("is a frame and a warning when it would unpack to hundreds of megabytes", async () => {
    const data = deflateSync(new Uint8Array(300_000_000));
    const parts: Chunk[] = [["IDAT", data.subarray(0, 1000)], ["IDAT", data.subarray(1000, 1001)], ["IDAT", data.subarray(1001)]];
    const before = process.memoryUsage().arrayBuffers;
    const { warnings, bytes } = await pdfOf(png(header(1, 1, 8, 6), ...parts, END));
    expect(process.memoryUsage().arrayBuffers - before).toBeLessThan(100_000_000);
    expect(warnings.map((w) => w.code)).toEqual(["image-format-unsupported"]);
    expect(Buffer.from(bytes.subarray(0, 5)).toString()).toBe("%PDF-");
  });

  it("isn't when its data can't be unpacked", async () => {
    const whole = deflateSync(new Uint8Array(5 * 45));
    const changed = (at: number): Uint8Array => whole.map((byte, i) => (i === (at + whole.length) % whole.length ? byte ^ 1 : byte));
    // Cut short, not packed at all, a wrong beginning, a wrong or missing checksum, and the right one after a wrong one.
    for (const data of [whole.subarray(0, 6), Uint8Array.of(0x78, 0x9c, 7, 7, 7, 7, 7, 7), changed(0), changed(-1), whole.subarray(0, -4), Buffer.concat([changed(-1), whole.subarray(-4)])]) {
      expect((await pdfOf(png(header(11, 5, 8, 6), ["IDAT", data], END))).warnings.map((w) => w.code)).toEqual(["image-format-unsupported"]);
    }
  });

  it("is a frame and a warning when a row is damaged, or when pdfkit would misread it", async () => {
    const rows = (last: number): Chunk => ["IDAT", deflateSync(Uint8Array.from(Array.from({ length: 5 }, (_, row) => [row === 4 ? last : row, ...new Array<number>(44).fill(200)]).flat()))];
    expect((await pdfOf(png(header(11, 5, 8, 6), rows(4), END))).warnings).toEqual([]);
    expect((await pdfOf(png(header(11, 5, 8, 6), rows(5), END))).warnings.map((w) => w.code)).toEqual(["image-format-unsupported"]);
    const narrow = png(header(4, 1, 8, 2, 1), ["IDAT", deflateSync(Uint8Array.of(0, 9, 9, 9, 0, 9, 9, 9, 0, 9, 9, 9, 9, 9, 9))], END);
    expect((await pdfOf(narrow)).warnings.map((w) => w.code)).toEqual(["image-format-unsupported"]);
    // From 5 by 5 on a picture has all seven passes.
    const passes = [[1, 1], [1, 1], [2, 1], [1, 2], [3, 1], [2, 3], [5, 2]].flatMap(([across, down]) => Array.from({ length: down! }, (_, i) => [i, ...new Array<number>(across! * 3).fill(200)]).flat());
    expect((await pdfOf(png(header(5, 5, 8, 2, 1), ["IDAT", deflateSync(Uint8Array.from(passes))], END))).warnings).toEqual([]);
  });

  it("can't hide its real size", () => {
    const large = header(60_000, 60_000, 8, 6);
    const small = header(1, 1, 8, 6);
    const inside = png(large).subarray(8);
    for (const chunks of [
      [small, large, zeros(5)],
      [["IHDR", []], large, zeros(5)],
      [small, ["tRNS", inside], zeros(5)],
      [["tEXt", [...header(1, 1, 8, 6)[1]]], large, zeros(5)],
      [header(1, 1, 255, 6), zeros(5)],
      [header(1, 1, 8, 7), zeros(5)],
      [header(9, 9, 8, 6, 2), zeros(5)],
    ] as Chunk[][]) {
      expect(() => checkPng(png(...chunks, END))).toThrow("not a PNG");
    }
    expect(() => checkPng(png(small, zeros(5)))).toThrow();
    expect(() => checkPng(png(small, zeros(5), END).subarray(0, 40))).toThrow();
  });

  it("isn't unpacked when it goes into the PDF as it is", () => {
    expect(() => checkPng(png(header(1, 1, 8, 2), zeros(1_000_000), END))).not.toThrow();
  });
});
