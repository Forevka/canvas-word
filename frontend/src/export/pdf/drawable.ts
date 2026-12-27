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
    const ctx = canvas.getContext("2d")!;
    ctx.drawImage(bitmap, 0, 0);
    // As a PNG, a photograph would be many times as large.
    const opaque = (): boolean => {
      const { data } = ctx.getImageData(0, 0, canvas.width, canvas.height);
      for (let i = 3; i < data.length; i += 4) if (data[i] !== 255) return false;
      return true;
    };
    const type = isPhotograph(bytes) && opaque() ? "image/jpeg" : "image/png";
    const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, type, 0.92));
    if (!blob) throw new Error("the browser can't write it");
    return new Uint8Array(await blob.arrayBuffer());
  } finally {
    bitmap.close();
  }
}

/** Whether it is a WebP that is stored like a JPEG. Beside the picture there can be other parts, such
 *  as its transparency, even if nothing in it is transparent. */
export function isPhotograph(b: Uint8Array): boolean {
  if (text(b, 0, 4) !== "RIFF" || text(b, 8, 12) !== "WEBP") return false;
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
  for (let at = 12; at + 8 <= b.length; at += 8 + v.getUint32(at + 4, true) + (v.getUint32(at + 4, true) & 1)) {
    if (text(b, at, at + 4) === "VP8 ") return true;
  }
  return false;
}
