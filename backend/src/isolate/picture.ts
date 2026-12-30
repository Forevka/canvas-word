// Draws a page of a document as a PNG, for worker.mjs: the engine makes a PDF of that page
// (exportPage) and PDFium, compiled to WebAssembly, turns it into pixels. So a picture looks like
// the PDF. Bundled into dist/picture.js.
//
// PDFium gets only PDFs that were written here a moment ago, never one from outside: reading PDFs of
// strangers is what its security holes are about. Keep it so. What does come from outside in them is
// the images of a document, whose data can be embedded as it is, and parts of the fonts that its host
// brings. They meet the sandbox of WebAssembly, in a process without the server's secrets.
import { readFile } from "node:fs/promises";
import { createRequire } from "node:module";
import { crc32, deflateSync } from "node:zlib";
import { init, type WrappedPdfiumModule } from "@embedpdf/pdfium";
import { exportPage, type CustomFontPayload } from "@forevka/wordcanvas/export";
import { bakeSuggestions, type Document, type ReviewLayer } from "@cw/shared";

export interface PictureInput {
  doc: Document;
  review: ReviewLayer;
  fonts: CustomFontPayload | undefined;
  /** The first is 1. */
  page: number;
  /** In pixels. A page that is very high for its width gives a narrower picture. */
  width: number;
}
export interface Picture {
  png: Uint8Array;
  width: number;
  height: number;
  /** Nothing is to be seen on the page: every pixel is white. */
  empty: boolean;
  /** How many pages the document has, if that came to light. */
  pages?: number;
}

/** A picture is at most this many times as high as it is wide: a page can be 5 m long. */
const MAX_RATIO = 4;
const MB = 1024 * 1024;
/** What PDFium may take. The limit on the memory of a worker doesn't cover it. */
const MAX_WASM = 384 * MB;
/** It never gives any back, so past this it is started anew for the next picture. */
const KEEP_WASM = 64 * MB;

/** The memory of PDFium, which its types leave out. It is another array after it has grown. */
const memoryOf = (lib: WrappedPdfiumModule): Uint8Array => (lib.pdfium as unknown as { HEAPU8: Uint8Array }).HEAPU8;

let compiled: Promise<WebAssembly.Module> | undefined;
let running: Promise<WrappedPdfiumModule> | undefined;
/** It has asked for more memory than it may have. An image that it has none for it just leaves out. */
let short = false;

async function start(maxBytes: number): Promise<WrappedPdfiumModule> {
  compiled ??= readFile(createRequire(import.meta.url).resolve("@embedpdf/pdfium/pdfium.wasm")).then((b) => WebAssembly.compile(b));
  const code = await compiled;
  const lib = await init({
    instantiateWasm: (imports: WebAssembly.Imports, ready: (instance: WebAssembly.Instance) => WebAssembly.Exports) => {
      const grow = imports["env"]!["emscripten_resize_heap"] as (size: number) => number;
      const env = {
        ...imports["env"],
        emscripten_resize_heap: (size: number): number => {
          const grown = size >>> 0 > maxBytes ? 0 : grow(size);
          short ||= !grown;
          return grown;
        },
      };
      return ready(new WebAssembly.Instance(code, { ...imports, env }));
    },
  } as unknown as Parameters<typeof init>[0]);
  lib.FPDF_InitLibrary();
  return lib;
}

/** Null if there is no such page. `imagesOf` gets the bytes of the pictures that are on it. */
export async function picture({ doc, review, fonts, page, width }: PictureInput, imagesOf: (ids: string[]) => Promise<Record<string, Uint8Array>>, maxWasm = MAX_WASM): Promise<Picture | null> {
  const made = await exportPage(bakeSuggestions(doc, review, "reject").doc, page, { ...(fonts ? { fonts } : {}), images: imagesOf });
  if (!made) return null;
  const ratio = made.heightPx / made.widthPx;
  const w = Math.max(1, Math.round(ratio > MAX_RATIO ? (width * MAX_RATIO) / ratio : width));
  const h = Math.max(1, Math.round(ratio > MAX_RATIO ? width * MAX_RATIO : width * ratio));
  let failed: unknown;
  let seen: Pick<Picture, "png" | "empty"> | undefined;
  short = false;
  try {
    const lib = await (running ??= start(maxWasm));
    seen = drawn(lib, made.bytes, w, h);
    if (memoryOf(lib).length > KEEP_WASM) running = undefined;
  } catch (e) {
    failed = e;
  }
  if (seen && !short) return { ...seen, width: w, height: h, ...(made.pages === undefined ? {} : { pages: made.pages }) };
  running = compiled = undefined; // it didn't start, or stopped halfway
  if (short) throw Object.assign(new Error("this page needs too much memory to draw"), { statusCode: 422 });
  // One of ours, for the log: PDFium knows nothing of the text, only of the PDF.
  throw new Error(`PDFium: ${failed instanceof Error ? failed.message : String(failed)}`, { cause: failed });
}

/** FPDF_REVERSE_BYTE_ORDER: red first. FPDF_RENDER_LIMITEDIMAGECACHE: it otherwise holds all the
 *  images of a page unpacked at once, 36 MB for each photograph. */
const FLAGS = 0x10 | 0x200;
const FORMAT_BGRX = 3;

/** The first page of `pdf` on white. */
function drawn(lib: WrappedPdfiumModule, pdf: Uint8Array, width: number, height: number): Pick<Picture, "png" | "empty"> {
  const { pdfium } = lib;
  const file = pdfium.wasmExports.malloc(pdf.length);
  if (!file) throw new Error("no memory for the PDF");
  memoryOf(lib).set(pdf, file);
  const doc = lib.FPDF_LoadMemDocument(file, pdf.length, "");
  const page = lib.FPDF_LoadPage(doc, 0);
  const bitmap = lib.FPDFBitmap_CreateEx(width, height, FORMAT_BGRX, 0, 0);
  if (!doc || !page || !bitmap) throw new Error("it can't open the page");
  lib.FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0xffffffff);
  lib.FPDF_RenderPageBitmap(bitmap, page, 0, 0, width, height, 0, FLAGS);
  const at = lib.FPDFBitmap_GetBuffer(bitmap);
  const pixels = memoryOf(lib).subarray(at, at + width * height * 4);
  const png = pngOf(pixels, width, height);
  const empty = pixels.every((v, i) => v === 255 || i % 4 === 3);
  lib.FPDFBitmap_Destroy(bitmap);
  lib.FPDF_ClosePage(page);
  lib.FPDF_CloseDocument(doc);
  pdfium.wasmExports.free(file);
  return { png, empty };
}

/** A PNG of pixels with four bytes each, the last of which says nothing. */
export function pngOf(rgbx: Uint8Array, width: number, height: number): Uint8Array {
  const row = width * 3;
  // Letters on white are smallest as they are, photographs as the difference to what is around.
  const plain = Buffer.alloc((row + 1) * height);
  const paeth = Buffer.alloc((row + 1) * height);
  for (let y = 0; y < height; y++) {
    const start = y * (row + 1);
    paeth[start] = 4;
    for (let x = 0; x < row; x++) {
      const at = start + 1 + x;
      const v = (plain[at] = rgbx[(y * width + Math.floor(x / 3)) * 4 + (x % 3)]!);
      const left = x > 2 ? plain[at - 3]! : 0;
      const up = y > 0 ? plain[at - row - 1]! : 0;
      const corner = x > 2 && y > 0 ? plain[at - row - 4]! : 0;
      const a = Math.abs(up - corner);
      const b = Math.abs(left - corner);
      const c = Math.abs(left + up - 2 * corner);
      paeth[at] = v - (a <= b && a <= c ? left : b <= c ? up : corner);
    }
  }
  const header = Buffer.from([0, 0, 0, 0, 0, 0, 0, 0, 8, 2, 0, 0, 0]); // 8 bits of red, green and blue
  header.writeUInt32BE(width, 0);
  header.writeUInt32BE(height, 4);
  const [data] = [deflateSync(plain), deflateSync(paeth)].sort((p, q) => p.length - q.length);
  const chunk = (type: string, body: Uint8Array): Buffer => {
    const out = Buffer.alloc(body.length + 12);
    out.writeUInt32BE(body.length, 0);
    out.write(type, 4, "latin1");
    out.set(body, 8);
    out.writeUInt32BE(crc32(out.subarray(4, -4)), body.length + 8);
    return out;
  };
  return Buffer.concat([Buffer.from("\x89PNG\r\n\x1a\n", "latin1"), chunk("IHDR", header), chunk("IDAT", data!), chunk("IEND", Buffer.alloc(0))]);
}
