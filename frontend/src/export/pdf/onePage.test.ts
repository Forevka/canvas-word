// One page as a PDF of its own (exportPage). That it looks as in the whole PDF is tested in pixels
// by the server (backend/src/isolate/picture.test.ts).
import { crc32, deflateSync } from "node:zlib";
import type { Block, CharStyle, Document, Paragraph } from "@cw/shared";
import { describe, expect, it } from "vitest";
import { exportPage } from "../pipeline";

const CHAR: CharStyle = { fontFamily: "Calibri, sans-serif", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#202124" };
const para = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: CHAR }], style: { align: "left", lineHeight: 1.5, spaceBeforePx: 0, spaceAfterPx: 8, indentFirstLinePx: 0, indentLeftPx: 0 } });
const image = (src: string): Block => ({ kind: "image", id: src, revision: 0, src, widthPx: 500, heightPx: 500, align: "left" });
const doc = (blocks: Block[], more: Partial<Document> = {}): Document => ({ section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks, ...more });
const textOf = (bytes: Uint8Array): string => Buffer.from(bytes).toString("latin1");

/** A PNG in one shade of grey. */
const png = (width: number, height: number): Uint8Array => {
  const chunk = (type: string, body: Uint8Array): Buffer => {
    const out = Buffer.alloc(body.length + 12);
    out.writeUInt32BE(body.length, 0);
    out.write(type, 4, "latin1");
    out.set(body, 8);
    out.writeUInt32BE(crc32(out.subarray(4, -4)), body.length + 8);
    return out;
  };
  const header = Buffer.from([0, 0, 0, 0, 0, 0, 0, 0, 8, 0, 0, 0, 0]);
  header.writeUInt32BE(width, 0);
  header.writeUInt32BE(height, 4);
  return Buffer.concat([Buffer.from("\x89PNG\r\n\x1a\n", "latin1"), chunk("IHDR", header), chunk("IDAT", deflateSync(Buffer.alloc((width + 1) * height))), chunk("IEND", Buffer.alloc(0))]);
};

describe("one page as a PDF", () => {
  it("has one page, says how large it is, and how many there are if that is known", async () => {
    const short = (await exportPage(doc([para("a", "Hello")]), 1))!;
    expect(textOf(short.bytes)).toContain("/Count 1");
    expect(short).toMatchObject({ widthPx: 816, heightPx: 1056, pages: 1, warnings: [] });
    const long = (await exportPage(doc(Array.from({ length: 2000 }, (_, i) => para(`p${i}`, `line ${i}`))), 2))!;
    expect(textOf(long.bytes)).toContain("/Count 1");
    expect(long.pages).toBeUndefined();
  });

  it("is null if there is no such page", async () => {
    expect(await exportPage(doc([para("a", "Hello")]), 2)).toBeNull();
  });

  it("asks once for the pictures on it, those of its watermark and header too", async () => {
    const asked: string[][] = [];
    const blocks = [image("a"), image("b"), image("c"), para("p", "text")];
    const section = { ...doc([]).section, header: [{ ...image("logo"), heightPx: 20 } as Block] };
    const watermark = { kind: "picture", src: "mark", widthPx: 100, heightPx: 100, washout: true, notOnFirst: false } as unknown as NonNullable<Document["watermark"]>;
    const page = (await exportPage(doc(blocks, { section, watermark }), 2, { images: (srcs) => (asked.push(srcs), Object.fromEntries(srcs.map((s) => [s, png(10, 10)]))) }))!;
    expect(asked.map((a) => [...a].sort())).toEqual([["b", "logo", "mark"]]);
    expect(page.warnings).toEqual([]);
    await exportPage(doc([para("a", "Hello")]), 1, { images: () => { throw new Error("there are none"); } });
  });

  it("draws an empty box for a PNG of more than 20 million pixels", async () => {
    const imagesIn = async (width: number, height: number): Promise<number> =>
      textOf((await exportPage(doc([image("a")]), 1, { images: () => ({ a: png(width, height) }) }))!.bytes).split("/Subtype /Image").length - 1;
    expect(await imagesIn(5000, 4000)).toBe(1);
    expect(await imagesIn(5000, 4200)).toBe(0);
  });
});
