// A PNG is in the PDF as it looks, and one from a stranger doesn't fill the memory of who makes it.
import { deflateSync, inflateSync } from "node:zlib";
import { blankDocument, type Document } from "@cw/shared";
import { describe, expect, it } from "vitest";
import { runExport } from "../pipeline";
import { readPng } from "./png";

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

const DEPTHS: Record<number, number[]> = { 0: [1, 2, 4, 8, 16], 2: [8, 16], 3: [1, 2, 4, 8], 4: [8, 16], 6: [8, 16] };
const SAMPLES: Record<number, number> = { 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 };
const PASSES = [[0, 0, 8, 8], [4, 0, 8, 8], [0, 4, 4, 8], [2, 0, 4, 4], [0, 2, 2, 4], [1, 0, 2, 2], [0, 1, 1, 2]];

/** A picture with something of every filter in it. */
const drawn = (width: number, height: number, colour: number, bits: number, interlaced: number, more: Chunk[]): Uint8Array => {
  const n = SAMPLES[colour]!;
  const bytes: number[] = [];
  const back = Math.max(1, (n * bits) >> 3);
  let filter = 0;
  for (const [x0, y0, dx, dy] of interlaced ? PASSES : [[0, 0, 1, 1]]) {
    let above: number[] | undefined;
    for (let y = y0!; y < height && x0! < width; y += dy!) {
      let line = "";
      for (let x = x0!; x < width; x += dx!) {
        for (let c = 0; c < n; c++) line += sampleAt(x, y, c, colour, bits).toString(2).padStart(bits, "0");
      }
      const row = (line.match(/.{1,8}/g) ?? []).map((b) => parseInt(b.padEnd(8, "0"), 2));
      const kind = filter++ % 5;
      bytes.push(kind, ...row.map((b, i) => {
        const [left, up, corner] = [row[i - back] ?? 0, above?.[i] ?? 0, above?.[i - back] ?? 0];
        const p = left + up - corner;
        const near = [left, up, corner].reduce((best, v) => (Math.abs(p - v) < Math.abs(p - best) ? v : best), left);
        return (b - [0, left, up, (left + up) >> 1, near][kind]!) & 255;
      }));
      above = row;
    }
  }
  return png(header(width, height, bits, colour, interlaced), ...more, ["IDAT", deflateSync(Uint8Array.from(bytes))], END);
};
/** The number at a pixel, one of the kinds that a file of that colour type has. */
const sampleAt = (x: number, y: number, c: number, colour: number, bits: number): number =>
  colour > 3 && c === SAMPLES[colour]! - 1 ? ((x + y) % 3) * ((2 ** bits - 1) / 3) : ((x * 7 + y * 13 + c * 5 + x * y) % 2 ** Math.min(bits, 8)) * (bits === 16 ? 257 : 1);

describe("a PNG in a PDF", () => {
  const kinds = Object.entries(DEPTHS).flatMap(([colour, depths]) => depths.flatMap((bits) => [0, 1].flatMap((interlaced) => [false, true].map((clear) => [Number(colour), bits, interlaced, clear] as const))));
  it.each(kinds.filter(([colour, , interlaced, clear]) => (clear ? colour < 4 : interlaced || colour > 3)))("has its pixels: colour type %i, %i bits, interlaced %i, a transparent colour %s", (colour, bits, interlaced, clear) => {
    const palette = Array.from({ length: 3 * 2 ** bits }, (_, i) => (i * 37) % 256);
    const n = colour & 2 ? 3 : 1;
    // As the pixel at 1, 0 is. In a palette, how much the first two are to be seen.
    const key = Array.from({ length: n }, (_, c) => sampleAt(1, 0, c, colour, bits));
    const clearing: Chunk = ["tRNS", colour === 3 ? [0, 99] : key.flatMap((v) => [v >> 8, v & 255])];
    const byte = (v: number): number => Math.floor(bits === 16 ? v / 257 : (v * 255) / (2 ** bits - 1));
    for (const [width, height] of [[13, 11], [3, 2], [1, 1]] as const) {
      const pixels = Array.from({ length: width * height }, (_, i) => Array.from({ length: SAMPLES[colour]! }, (_, c) => sampleAt(i % width, Math.floor(i / width), c, colour, bits)));
      const got = readPng(drawn(width, height, colour, bits, interlaced, [...(colour === 3 ? [["PLTE", palette] as Chunk] : []), ...(clear ? [clearing] : [])]))!;
      expect(got.channels).toBe(n);
      expect([...got.colours]).toEqual(pixels.flatMap((p) => (colour === 3 ? palette.slice(p[0]! * 3, p[0]! * 3 + 3) : p.slice(0, n).map(byte))));
      const alpha = pixels.map((p) => (colour > 3 ? byte(p[n]!) : !clear ? 255 : colour === 3 ? ([0, 99][p[0]!] ?? 255) : p.every((v, c) => v === key[c]) ? 0 : 255));
      expect(got.alpha ? [...got.alpha] : alpha.map(() => 255)).toEqual(alpha);
      if (width === 13) expect(!!got.alpha).toBe(clear || colour > 3);
    }
  });

  it("is drawn with a mask of what is transparent", async () => {
    const { bytes, warnings } = await pdfOf(drawn(13, 11, 6, 8, 0, []));
    expect(warnings).toEqual([]);
    const file = Buffer.from(bytes).toString("latin1");
    const [mask, picture] = [...file.matchAll(/\/Subtype \/Image[\s\S]*?\/ColorSpace \/(\w+)([\s\S]*?)stream\n([\s\S]*?)\nendstream/g)];
    expect([mask![1], picture![1]]).toEqual(["DeviceGray", "DeviceRGB"]);
    expect(picture![2]).toMatch(/\/SMask \d+ 0 R/);
    expect([mask, picture].map((m) => inflateSync(Buffer.from(m![3]!, "latin1")).length)).toEqual([13 * 11, 13 * 11 * 3]);
  });

  it("isn't taken for one with a palette because it proposes one", () => {
    expect(readPng(drawn(3, 2, 2, 8, 0, [["PLTE", [1, 2, 3]]]))).toMatchObject({ channels: 3, alpha: undefined });
    expect(readPng(drawn(3, 2, 2, 8, 0, []))).toBeUndefined();
  });
});

describe("a PNG that is taken apart for a PDF", () => {
  // Bytes of an 11 by 5 picture: each row has one more. Interlaced, there are 7 pictures in it.
  it.each<[string, Chunk, Chunk[], number]>([
    ["colour with transparency", header(11, 5, 8, 6), [], 5 * 45],
    ["the same in 16 bits", header(11, 5, 16, 6), [], 5 * 89],
    ["grey with transparency", header(11, 5, 8, 4), [], 5 * 23],
    ["a palette with transparency, in 1 bit", header(11, 5, 1, 3), PALETTE, 5 * 3],
    ["interlaced colour", header(11, 5, 8, 2, 1), [], 7 + 4 + 10 + 2 * 10 + 19 + 3 * 16 + 2 * 34],
  ])("may hold as much as its size says, and little more: %s", async (_, head, more, size) => {
    expect(() => readPng(png(head, ...more, zeros(size + SPARE), END))).not.toThrow();
    expect(() => readPng(png(head, ...more, zeros(size + SPARE + 1), END))).toThrow("more data than pixels");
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
    // Cut short, not packed at all, a wrong beginning, and nothing.
    for (const data of [whole.subarray(0, 6), Uint8Array.of(0x78, 0x9c, 7, 7, 7, 7, 7, 7), changed(0), new Uint8Array(0)]) {
      expect((await pdfOf(png(header(11, 5, 8, 6), ["IDAT", data], END))).warnings.map((w) => w.code)).toEqual(["image-format-unsupported"]);
    }
    // As in browsers, a wrong checksum is no reason to leave it out.
    expect((await pdfOf(png(header(11, 5, 8, 6), ["IDAT", changed(-1)], END))).warnings).toEqual([]);
  });

  it("is a frame and a warning when a row is damaged", async () => {
    const rows = (last: number): Chunk => ["IDAT", deflateSync(Uint8Array.from(Array.from({ length: 5 }, (_, row) => [row === 4 ? last : row, ...new Array<number>(44).fill(200)]).flat()))];
    expect((await pdfOf(png(header(11, 5, 8, 6), rows(4), END))).warnings).toEqual([]);
    expect((await pdfOf(png(header(11, 5, 8, 6), rows(5), END))).warnings.map((w) => w.code)).toEqual(["image-format-unsupported"]);
    const narrow = png(header(4, 1, 8, 2, 1), ["IDAT", deflateSync(Uint8Array.of(0, 9, 9, 9, 0, 9, 9, 9, 0, 9, 9, 9, 9, 9, 9))], END);
    expect((await pdfOf(narrow)).warnings).toEqual([]); // it lacks some passes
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
      expect(() => readPng(png(...chunks, END))).toThrow("not a PNG");
    }
    expect(() => readPng(png(small, zeros(5)))).toThrow();
    expect(() => readPng(png(small, zeros(5), END).subarray(0, 40))).toThrow();
  });

  it("isn't unpacked when it goes into the PDF as it is", () => {
    expect(() => readPng(png(header(1, 1, 8, 2), zeros(1_000_000), END))).not.toThrow();
  });
});
