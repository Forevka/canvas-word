// How many pixels a picture has, from the start of its file. A kilobyte can say that it is
// 60,000 pixels wide and high, and whoever decodes it needs 14 GB.

/** 268 million pixels with four bytes each. The largest photographs of a phone have 200 million. */
const MAX_BYTES = 2 ** 30;

/** Width and height, or undefined for a kind that has no pixels (SVG) or can't have too many:
 *  a plain WebP has at most 16,383 each way. */
export function imageSize(b: Uint8Array): [number, number] | undefined {
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
  const text = (at: number, length: number): string => String.fromCharCode(...b.subarray(at, at + length));
  try {
    if (text(1, 3) === "PNG") return [v.getUint32(16), v.getUint32(20)];
    if (text(0, 3) === "GIF") return [v.getUint16(6, true), v.getUint16(8, true)];
    if (text(0, 2) === "BM") return v.getUint32(14, true) === 12 ? [v.getUint16(18, true), v.getUint16(20, true)] : [Math.abs(v.getInt32(18, true)), Math.abs(v.getInt32(22, true))];
    if (text(8, 8) === "WEBPVP8X") return [1 + (v.getUint32(24, true) & 0xffffff), 1 + (v.getUint32(26, true) >>> 8)];
    if (b[0] !== 0xff || b[1] !== 0xd8) return undefined;
    for (let at = 2; ; ) {
      if (v.getUint8(at) !== 0xff) at++;
      else if (v.getUint8(at + 1) === 0xff) at++; // filled up
      else {
        const marker = v.getUint8(at + 1);
        // The start of a frame. C4, C8 and CC are something else.
        if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker)) return [v.getUint16(at + 7), v.getUint16(at + 5)];
        at += marker === 0 || marker === 1 || (marker >= 0xd0 && marker <= 0xd8) ? 2 : 2 + v.getUint16(at + 2);
      }
    }
  } catch {
    return undefined; // it ends before it says so
  }
}

/** Whether a picture would fill the memory of who decodes it. */
export function isHuge(bytes: Uint8Array, perPixel = 4): boolean {
  const [width, height] = imageSize(bytes) ?? [0, 0];
  return width * height * perPixel > MAX_BYTES;
}
