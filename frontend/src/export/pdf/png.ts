// pdfkit takes a PNG with transparency or interlacing apart, and unpacks whatever its data holds:
// a few megabytes can be gigabytes, which are no part of the memory a server allows an export.
// How much there has to be follows from the size of the picture.

import { inflateSync } from "zlib";
import { Inflate } from "fflate";

/** Samples of a pixel, by colour type. */
const CHANNELS: Record<number, number> = { 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 };
/** Where the seven passes of interlacing begin, and their steps. */
const PASSES = [[0, 0, 8, 8], [4, 0, 8, 8], [0, 4, 4, 8], [2, 0, 4, 4], [0, 2, 2, 4], [1, 0, 2, 2], [0, 1, 1, 2]] as const;
/** Some programs leave a little behind the picture. */
const SPARE = 65_536;
/** Bytes at a time: they unpack to a thousand times as many at most. */
const STEP = 16_384;

/** Throws if pdfkit can't read the PNG, or would unpack more than the picture has. What pdfkit
 *  throws itself while it unpacks can't be caught, and the export would never end. */
export function checkPng(png: Uint8Array): void {
  const v = new DataView(png.buffer, png.byteOffset, png.byteLength);
  const data: Uint8Array[] = [];
  let transparent = false;
  const [width, height, bits, colour, interlaced] = [v.getUint32(16), v.getUint32(20), png[24]!, png[25]!, png[28]!];
  for (let at = 8; ; ) {
    const [size, type] = [v.getUint32(at), String.fromCharCode(...png.subarray(at + 4, at + 8))];
    if (type === "IEND") break;
    // pdfkit goes by the last header, whatever length that says it has, and goes on within a tRNS
    // that shouldn't be there: it could find another picture than this does.
    if (at + size + 12 > png.length || (type === "IHDR") !== (at === 8) || (at === 8 && size !== 13) || (type === "tRNS" && colour > 3)) throw new Error("not a PNG");
    if (type === "IDAT") data.push(png.subarray(at + 8, at + 8 + size));
    if (type === "tRNS") transparent = true;
    at += size + 12;
  }
  const channels = CHANNELS[colour];
  if (!channels || ![1, 2, 4, 8, 16].includes(bits) || interlaced! > 1) throw new Error("not a PNG");
  if (colour < 4 && !interlaced && !(colour === 3 && transparent)) return; // goes into the PDF as it is

  // It looks for rows in the passes of interlacing that such a picture doesn't have.
  if (interlaced && width < 5) throw new Error("too narrow");

  const rows: { count: number; length: number }[] = [];
  let left = SPARE;
  for (const [x, y, dx, dy] of interlaced ? PASSES : [[0, 0, 1, 1]] as const) {
    const [across, down] = [Math.ceil((width - x) / dx), Math.ceil((height - y) / dy)];
    if (across <= 0 || down <= 0) continue;
    const length = 1 + Math.ceil((across * bits * channels) / 8);
    rows.push({ count: down, length });
    left += down * length;
  }
  const inflate = new Inflate((chunk) => {
    if ((left -= chunk.length) < 0) throw new Error("more data than pixels");
  });
  const packed = new Uint8Array(data.reduce((n, d) => n + d.length, 0));
  let at = 0;
  for (const d of data) {
    packed.set(d, at);
    at += d.length;
  }
  for (let i = 2; i < packed.length; i += STEP) inflate.push(packed.subarray(i, i + STEP), i + STEP >= packed.length);

  // The same zlib as pdfkit's, so that it finds fault with the same data. A row begins with its filter.
  const unpacked = inflateSync(packed);
  let row = 0;
  for (const { count, length } of rows) {
    for (let i = 0; i < count; i++, row += length) if (unpacked[row]! > 4) throw new Error("not a row");
  }
}
