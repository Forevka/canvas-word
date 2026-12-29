// A picture of a page is the page of the PDF, for documents with everything in them, though only
// the beginning of the document is laid out and only that page is written.
import { readFile } from "node:fs/promises";
import { createRequire } from "node:module";
import { deflateSync, inflateSync } from "node:zlib";
import { init } from "@embedpdf/pdfium";
import { runExport } from "@forevka/wordcanvas/export";
import { bakeSuggestions, type Block, type Document, type Paragraph, type ReviewLayer } from "@cw/shared";
import { describe, expect, it, vi } from "vitest";
import { sampleDoc } from "../../../frontend/src/model/sampleDoc";
import { picture, pngOf } from "./picture";

vi.setConfig({ testTimeout: 300_000 });

const pdfium = init({ wasmBinary: (await readFile(createRequire(import.meta.url).resolve("@embedpdf/pdfium/pdfium.wasm"))).buffer as ArrayBuffer }).then((lib) => (lib.FPDF_InitLibrary(), lib));

/** The pixels of every page of a PDF, three bytes each, at a width. */
async function pagesOf(pdf: Uint8Array, width: number): Promise<{ height: number; rgb: Buffer }[]> {
  const lib = await pdfium;
  const heap = (): Uint8Array => (lib.pdfium as unknown as { HEAPU8: Uint8Array }).HEAPU8;
  const at = lib.pdfium.wasmExports.malloc(pdf.length);
  heap().set(pdf, at);
  const doc = lib.FPDF_LoadMemDocument(at, pdf.length, "");
  return Array.from({ length: lib.FPDF_GetPageCount(doc) }, (_, i) => {
    const page = lib.FPDF_LoadPage(doc, i);
    const height = Math.round((width * lib.FPDF_GetPageHeightF(page)) / lib.FPDF_GetPageWidthF(page));
    const bitmap = lib.FPDFBitmap_CreateEx(width, height, 3, 0, 0);
    lib.FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0xffffffff);
    lib.FPDF_RenderPageBitmap(bitmap, page, 0, 0, width, height, 0, 0x10);
    const from = lib.FPDFBitmap_GetBuffer(bitmap);
    const rgb = Buffer.from(heap().subarray(from, from + width * height * 4).filter((_v, b) => b % 4 !== 3));
    lib.FPDFBitmap_Destroy(bitmap);
    lib.FPDF_ClosePage(page);
    return { height, rgb };
  });
}

/** The pixels of a PNG as pngOf writes it. */
function pixelsOf(png: Uint8Array): { width: number; height: number; rgb: Buffer } {
  const file = Buffer.from(png);
  const [width, height, length] = [file.readUInt32BE(16), file.readUInt32BE(20), file.readUInt32BE(33)];
  const data = inflateSync(file.subarray(41, 41 + length));
  const row = width * 3;
  const rgb = Buffer.alloc(row * height);
  for (let y = 0; y < height; y++) {
    const filter = data[y * (row + 1)];
    for (let x = 0; x < row; x++) {
      const left = x > 2 ? rgb[y * row + x - 3]! : 0;
      const up = y > 0 ? rgb[(y - 1) * row + x]! : 0;
      const corner = x > 2 && y > 0 ? rgb[(y - 1) * row + x - 3]! : 0;
      const p = left + up - corner;
      const nearest = [left, up, corner].reduce((a, b) => (Math.abs(p - b) < Math.abs(p - a) ? b : a));
      rgb[y * row + x] = data[y * (row + 1) + 1 + x]! + (filter === 4 ? nearest : 0);
    }
  }
  return { width, height, rgb };
}

/** How many pixels are clearly different, of a thousand. */
const difference = (a: Buffer, b: Buffer): number => {
  let n = 0;
  for (let i = 0; i < a.length; i += 3) if (Math.abs(a[i]! - b[i]!) + Math.abs(a[i + 1]! - b[i + 1]!) + Math.abs(a[i + 2]! - b[i + 2]!) > 30) n++;
  return (n * 3000) / a.length;
};

const NO_REVIEW: ReviewLayer = { docId: "", baseVersion: 0, suggestions: [], threads: [] };
const none = async (): Promise<Record<string, Uint8Array>> => ({});
const style = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
const para = (id: string, text: string, more: object = {}): Paragraph => ({
  kind: "paragraph", id, revision: 0, runs: [{ text, style }],
  style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 8, indentFirstLinePx: 0, indentLeftPx: 0, ...more },
});
const SECTION = { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } };

/** A PNG with a colour that changes from corner to corner. */
const photo = (width: number, height: number): Uint8Array =>
  pngOf(Uint8Array.from({ length: width * height * 4 }, (_, i) => [(i / 4) % width, i / 4 / width, 128, 255][i % 4]! & 255), width, height);

/** Compares every page. Gives those for which not all of the document was laid out; their footer isn't
 *  compared, from `footerFrom` of the height on: it says "3 of …". */
async function expectAsInPdf(doc: Document, images: Record<string, Uint8Array> = {}, review = NO_REVIEW, footerFrom = 1): Promise<number[]> {
  const whole = await pagesOf((await runExport(bakeSuggestions(structuredClone(doc), review, "reject").doc, "pdf", images)).bytes, 480);
  const early: number[] = [];
  for (const [i, page] of whole.entries()) {
    const drawn = (await picture({ doc: structuredClone(doc), review, fonts: undefined, page: i + 1, width: 480 }, async () => images))!;
    const { width, height, rgb } = pixelsOf(drawn.png);
    expect([width, height, drawn.width, drawn.height], `page ${i + 1}`).toEqual([480, page.height, 480, page.height]);
    const end = drawn.pages === undefined ? Math.floor(height * footerFrom) * width * 3 : rgb.length;
    expect(difference(rgb.subarray(0, end), page.rgb.subarray(0, end)), `page ${i + 1} of ${whole.length}`).toBe(0);
    if (drawn.pages === undefined) early.push(i + 1);
    else expect(drawn.pages).toBe(whole.length);
  }
  expect(await picture({ doc: structuredClone(doc), review, fonts: undefined, page: whole.length + 1, width: 480 }, none)).toBeNull();
  return early;
}

describe("a picture of a page", () => {
  it("is the page of the PDF, for a document with everything in it", async () => {
    const early = await expectAsInPdf(sampleDoc(), {}, NO_REVIEW, 0.92);
    expect(early.length).toBeGreaterThan(0);
  });

  it("is the page of the PDF also when only the beginning is laid out: other scripts, pictures, bands, sections", async () => {
    const cjk = "文書を開く前に一目で見たい。文档一览。문서를 한눈에 봅니다. ".repeat(4);
    const arabic = "يرى الناس المستند قبل فتحه 123 ثم يفتحونه. ".repeat(5);
    const blocks: Block[] = Array.from({ length: 260 }, (_, i) =>
      i % 12 === 3 ? para(`p${i}`, cjk) : i % 12 === 7 ? para(`p${i}`, arabic, { direction: "rtl", align: "right" })
      : i % 40 === 20 ? { kind: "image", id: `p${i}`, revision: 0, src: "photo", widthPx: 300, heightPx: 200, align: "center" } as Block
      : para(`p${i}`, `Paragraph ${i} with some words in it. `.repeat(1 + (i % 7)), i === 130 ? { sectionBreak: { type: "nextPage", props: { pageWidthPx: 1056, pageHeightPx: 816 } } } : {}));
    const early = await expectAsInPdf({ section: { ...SECTION, header: [para("h", "Page {page}")] }, blocks }, { photo: photo(300, 200) });
    expect(early.slice(0, 5)).toEqual([1, 2, 3, 4, 5]);
  });

  it("shows no suggestions and no comments, as the PDF does by default", async () => {
    const doc: Document = { section: SECTION, blocks: [para("a", "What is there and what is new"), para("b", "Another")] };
    const author = { id: "a", firstName: "A", lastName: "" };
    const at = { start: { blockId: "a", offset: 13 }, end: { blockId: "a", offset: 29 } };
    const all = { start: { blockId: "b", offset: 0 }, end: { blockId: "b", offset: 7 } };
    const review = { ...NO_REVIEW, suggestions: [{ id: "s", kind: "insert" as const, anchor: at, author, createdAt: 1 }, { id: "d", kind: "delete" as const, anchor: all, author, createdAt: 1 }], threads: [{ id: "t", status: "open" as const, anchor: all, comments: [] }] };
    await expectAsInPdf(doc, {}, review);
    // What is suggested to go is there, what is suggested to come isn't, and nothing marks either.
    const original: Document = { section: SECTION, blocks: [para("a", "What is there"), para("b", "Another")] };
    const seen = await Promise.all(([[doc, review], [original, NO_REVIEW]] as const).map(([d, r]) => picture({ doc: structuredClone(d), review: r, fonts: undefined, page: 1, width: 480 }, none)));
    expect(seen[0]!.png).toEqual(seen[1]!.png);
    const [with_, without] = await Promise.all([review, NO_REVIEW].map((r) => picture({ doc: structuredClone(doc), review: r, fonts: undefined, page: 1, width: 480 }, none)));
    expect(difference(pixelsOf(with_!.png).rgb, pixelsOf(without!.png).rgb)).toBeGreaterThan(0.5);
  });

  it("has a first page for a document without anything in it, and says that nothing is to be seen", async () => {
    const draw = (blocks: Block[], section: Document["section"] = SECTION) => picture({ doc: { section, blocks }, review: NO_REVIEW, fonts: undefined, page: 1, width: 100 }, none);
    for (const blocks of [[], [para("a", "")], [para("a", "  "), para("b", "")]]) expect(await draw(blocks)).toMatchObject({ pages: 1, empty: true, width: 100, height: 129 });
    expect((await draw([para("a", "x")]))!.empty).toBe(false);
    expect((await draw([para("a", "")], { ...SECTION, header: [para("h", "Letterhead")] }))!.empty).toBe(false);
  });

  it("asks for the images of that page only", async () => {
    const image = (id: string): Block => ({ kind: "image", id, revision: 0, src: id, widthPx: 600, heightPx: 700, align: "left" }) as Block;
    const asked: string[][] = [];
    const imagesOf = async (ids: string[]) => (asked.push(ids), Object.fromEntries(ids.map((id) => [id, photo(60, 70)])));
    const doc: Document = { section: SECTION, blocks: [image("one"), image("two"), image("three")] };
    await picture({ doc, review: NO_REVIEW, fonts: undefined, page: 2, width: 200 }, imagesOf);
    expect(asked).toEqual([["two"]]);
  });

  it("has the shape of the page, but is never more than four times as high as wide", async () => {
    const size = async (pageWidthPx: number, pageHeightPx: number, width: number) => {
      const p = (await picture({ doc: { section: { ...SECTION, pageWidthPx, pageHeightPx, marginPx: { top: 0, right: 0, bottom: 0, left: 0 } }, blocks: [para("a", "x")] }, review: NO_REVIEW, fonts: undefined, page: 1, width }, none))!;
      expect(pixelsOf(p.png)).toMatchObject({ width: p.width, height: p.height });
      return [p.width, p.height];
    };
    expect(await size(816, 1056, 64)).toEqual([64, 83]);
    expect(await size(1056, 816, 1600)).toEqual([1600, 1236]);
    expect(await size(200, 18898, 480)).toEqual([20, 1920]); // 5 m
    expect(await size(18898, 200, 480)).toEqual([480, 5]);
  });

  it("does without a picture that has too many pixels", async () => {
    const image = (id: string): Block => ({ kind: "image", id, revision: 0, src: id, widthPx: 300, heightPx: 200, align: "left" }) as Block;
    const doc: Document = { section: SECTION, blocks: [image("big")] };
    // 60,000 pixels each way, says its header.
    const huge = photo(10, 10);
    Buffer.from(huge.buffer, huge.byteOffset).writeUInt32BE(60_000, 16);
    Buffer.from(huge.buffer, huge.byteOffset).writeUInt32BE(60_000, 20);
    const box = await picture({ doc: structuredClone(doc), review: NO_REVIEW, fonts: undefined, page: 1, width: 100 }, none);
    expect((await picture({ doc: structuredClone(doc), review: NO_REVIEW, fonts: undefined, page: 1, width: 100 }, async () => ({ big: huge })))!.png).toEqual(box!.png);
  });

  it("shows every photograph of a page that is full of them, or none of the page", async () => {
    vi.resetModules();
    const fresh = await import("./picture");
    const cell = (i: number) => ({ id: `c${i}`, blocks: [{ kind: "image", id: `i${i}`, revision: 0, src: `s${i}`, widthPx: 140, heightPx: 105, align: "left" }] });
    const rows = Array.from({ length: 6 }, (_, r) => ({ cells: [0, 1, 2, 3].map((c) => cell(r * 4 + c)) }));
    const input = () => ({ doc: { section: SECTION, blocks: [{ kind: "table", id: "t", revision: 0, defaultBorders: {}, colFractions: [0.25, 0.25, 0.25, 0.25], rows } as Block] }, review: NO_REVIEW, fonts: undefined, page: 1, width: 480 });
    const image = photo(2400, 2400);
    // Each with another byte behind it, since the same image is only once in the PDF.
    const imagesOf = async (ids: string[]) => Object.fromEntries(ids.map((id, i) => [id, Uint8Array.from([...image, i])]));
    // Unpacked they take 400 MB.
    const drawn = (await fresh.picture(input(), imagesOf, 200 * 1024 * 1024))!;
    const all = pixelsOf(drawn.png);
    // In the middle of each: cells of 92 by 65 pixels, from the corner of the text on.
    const blueAt = (x: number, y: number): number => all.rgb[(Math.round(y) * all.width + Math.round(x)) * 3 + 2]!;
    const seen = rows.flatMap((row, r) => row.cells.map((_, c) => Math.abs(blueAt(56 + 92 * (c + 0.45), 56 + 65 * (r + 0.45)) - 128) < 20));
    expect(seen.filter(Boolean)).toHaveLength(24);
    // Not even one fits.
    vi.resetModules();
    await expect((await import("./picture")).picture(input(), imagesOf, 18 * 1024 * 1024)).rejects.toMatchObject({ statusCode: 422, message: expect.stringContaining("too much memory") });
  });

  it("says what is wrong when PDFium fails for another reason, and starts it again for the next page", async () => {
    vi.resetModules();
    let starts = 0;
    vi.doMock("@embedpdf/pdfium", async (original) => {
      const real = await original<typeof import("@embedpdf/pdfium")>();
      return {
        ...real,
        init: async (options: Parameters<typeof init>[0]) => {
          starts++;
          if (starts === 1) throw new Error("no such file");
          const lib = await real.init(options);
          return starts > 2 ? lib : { ...lib, FPDF_RenderPageBitmap: () => { throw new WebAssembly.RuntimeError("unreachable"); } };
        },
      };
    });
    try {
      const fresh = await import("./picture");
      const draw = () => fresh.picture({ doc: { section: SECTION, blocks: [para("a", "x")] }, review: NO_REVIEW, fonts: undefined, page: 1, width: 100 }, none);
      for (const message of ["PDFium: no such file", "PDFium: unreachable"]) {
        const e = await draw().then(() => undefined, (e: Error & { statusCode?: number }) => e);
        expect([e?.message, e?.statusCode]).toEqual([message, undefined]);
      }
      expect((await draw())!.empty).toBe(false);
      expect((await draw())!.empty).toBe(false);
      expect(starts).toBe(3);
    } finally {
      vi.doUnmock("@embedpdf/pdfium");
    }
  });

  it("gives up on a page that takes more memory than it may, and draws the next one", async () => {
    vi.resetModules();
    const fresh = await import("./picture"); // with a PDFium of its own
    const input = (width: number) => ({ doc: { section: { ...SECTION, pageHeightPx: 3000 }, blocks: [para("a", "x")] }, review: NO_REVIEW, fonts: undefined, page: 1, width });
    await expect(fresh.picture(input(1600), none, 20 * 1024 * 1024)).rejects.toMatchObject({ statusCode: 422, message: expect.stringContaining("too much memory") });
    expect((await fresh.picture(input(1600), none))!.height).toBe(5882);
  });
});

describe("the PNG", () => {
  it("has the pixels it was given, letters and photographs", () => {
    for (const [w, h, at] of [[7, 5, (i: number) => (i * 37) % 251], [64, 40, (i: number) => (i >> 2) % 256], [30, 30, (i: number) => (i % 97 < 4 ? 0 : 255)]] as [number, number, (i: number) => number][]) {
      const rgbx = Uint8Array.from({ length: w * h * 4 }, (_, i) => at(i));
      const png = pngOf(rgbx, w, h);
      expect(pixelsOf(png)).toEqual({ width: w, height: h, rgb: Buffer.from(rgbx.filter((_v, i) => i % 4 !== 3)) });
      expect(png.length).toBeLessThanOrEqual(deflateSync(Buffer.alloc(0)).length + (w * 3 + 1) * h + 100);
    }
  });
});
