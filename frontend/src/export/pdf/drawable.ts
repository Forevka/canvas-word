// A PDF can have PNGs and JPEGs. What else a browser shows (GIF, WebP, AVIF, BMP) becomes one of
// those here, on the page: Node has nothing that reads them, so there it stays a frame and a warning.

import { isHuge } from "../../media/imageSize";
import type { ImageBytes } from "../types";

const text = (b: Uint8Array, from: number, to: number): string => String.fromCharCode(...b.subarray(from, to));

/** The pictures as a PDF can have them. One that the browser can't read stays as it is. */
export async function drawable(images: ImageBytes): Promise<ImageBytes> {
  const out: ImageBytes = { ...images };
  for (const [src, bytes] of Object.entries(images)) {
    if (text(bytes, 1, 4) === "PNG" || (bytes[0] === 0xff && bytes[1] === 0xd8) || isHuge(bytes)) continue;
    out[src] = await converted(bytes).catch(() => bytes);
  }
  return out;
}

async function converted(bytes: Uint8Array): Promise<Uint8Array> {
  const bitmap = await createImageBitmap(new Blob([bytes as BlobPart]));
  try {
    // Not an OffscreenCanvas: an export on the page puts one in its place that only measures.
    const canvas = document.createElement("canvas");
    [canvas.width, canvas.height] = [bitmap.width, bitmap.height];
    canvas.getContext("2d")!.drawImage(bitmap, 0, 0);
    // A plain WebP is a photograph without transparency. As a PNG it would be many times as large.
    const type = text(bytes, 8, 16) === "WEBPVP8 " ? "image/jpeg" : "image/png";
    const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, type, 0.92));
    if (!blob) throw new Error("the browser can't write it");
    return new Uint8Array(await blob.arrayBuffer());
  } finally {
    bitmap.close();
  }
}
