// Pictures from the clipboard or dropped files, on their way into the media store.

import { base64ToBytes } from "@cw/shared";
import { isHuge } from "../media/imageSize";
import { mediaUrl, registerMediaBytes } from "../media/store";
import type { PastedImage } from "./pasteHtml";

/** What both a .docx and a PDF can hold. */
const KEPT = new Set(["image/png", "image/jpeg", "image/gif"]);

async function decode(blob: Blob): Promise<HTMLImageElement> {
  const url = URL.createObjectURL(blob);
  try {
    const img = new Image();
    img.src = url;
    await img.decode();
    return img;
  } finally {
    URL.revokeObjectURL(url);
  }
}

/** The stored picture; rejects for something that the browser can't show. */
export async function storeImage(blob: Blob): Promise<PastedImage & { mediaId: string; widthPx: number; heightPx: number }> {
  if (isHuge(new Uint8Array(await blob.arrayBuffer()))) throw new Error("too many pixels");
  const img = await decode(blob);
  const [widthPx, heightPx] = [img.naturalWidth || 300, img.naturalHeight || 150];
  let kept = blob;
  if (!KEPT.has(blob.type)) {
    // Twice the size for a drawing (SVG), which has no pixels of its own.
    const scale = blob.type === "image/svg+xml" ? 2 : 1;
    const canvas = document.createElement("canvas");
    canvas.width = widthPx * scale;
    canvas.height = heightPx * scale;
    canvas.getContext("2d")!.drawImage(img, 0, 0, canvas.width, canvas.height);
    kept = await new Promise<Blob>((done, fail) => canvas.toBlob((b) => (b ? done(b) : fail(new Error("not a picture"))), "image/png"));
  }
  const mediaId = await registerMediaBytes(new Uint8Array(await kept.arrayBuffer()), kept.type);
  return { kind: "image", src: mediaUrl(mediaId)!, mediaId, widthPx, heightPx };
}

function blobOf(dataUrl: string): Blob {
  const at = dataUrl.indexOf(",");
  const head = dataUrl.slice(5, at);
  const data = dataUrl.slice(at + 1);
  const type = head.split(";")[0]!.toLowerCase();
  return new Blob([head.endsWith(";base64") ? new Uint8Array(base64ToBytes(data)) : decodeURIComponent(data)], { type });
}

/** Store the pictures of a paste; returns how many could not be read. */
export async function storePasted(images: PastedImage[]): Promise<number> {
  const results = await Promise.allSettled(
    images.map(async (image) => {
      const { src, mediaId, widthPx, heightPx } = await storeImage(blobOf(image.src));
      // One side given keeps the proportions.
      const width = image.widthPx ?? (image.heightPx ? (widthPx * image.heightPx) / heightPx : widthPx);
      Object.assign(image, { src, mediaId, widthPx: width, heightPx: image.heightPx ?? (heightPx * width) / widthPx });
    }),
  );
  return results.filter((r) => r.status === "rejected").length;
}
