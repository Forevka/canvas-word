// pdfkit puts a plain PNG into the PDF as it is. One with transparency or interlacing has to be
// taken apart, which is done here: pdfkit gets palettes under 8 bits and transparent colours wrong,
// and can't be stopped when a few megabytes unpack to gigabytes, or when they are damaged.

import { Unzlib } from "fflate";
import { isHuge } from "../../media/imageSize";

/** Samples of a pixel, by colour type. */
const CHANNELS: Record<number, number> = { 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 };
/** Where the seven passes of interlacing begin, and their steps. */
const PASSES = [[0, 0, 8, 8], [4, 0, 8, 8], [0, 4, 4, 8], [2, 0, 4, 4], [0, 2, 2, 4], [1, 0, 2, 2], [0, 1, 1, 2]] as const;
/** Some programs leave a little behind the picture. */
const SPARE = 65_536;
/** Bytes at a time: they unpack to a thousand times as many at most. */
const STEP = 16_384;

export interface Pixels {
  width: number;
  height: number;
  /** One byte for each: grey, or red, green and blue. */
  channels: 1 | 3;
  colours: Uint8Array;
  /** A byte for each pixel, if any is transparent. */
  alpha: Uint8Array | undefined;
}

/** The pixels of a PNG, or undefined if pdfkit can take it as it is. Throws if it isn't one, or
 *  would unpack to more than the picture has. */
export function readPng(png: Uint8Array): Pixels | undefined {
  const v = new DataView(png.buffer, png.byteOffset, png.byteLength);
  const data: Uint8Array[] = [];
  let palette: Uint8Array | undefined;
  let transparent: Uint8Array | undefined;
  const [width, height, bits, colour, interlaced] = [v.getUint32(16), v.getUint32(20), png[24]!, png[25]!, png[28]!];
  for (let at = 8; ; ) {
    const [size, type] = [v.getUint32(at), String.fromCharCode(...png.subarray(at + 4, at + 8))];
    if (type === "IEND") break;
    // pdfkit goes by the last header, whatever length that says it has, and goes on within a tRNS
    // that shouldn't be there: it could find another picture than this does.
    if (at + size + 12 > png.length || (type === "IHDR") !== (at === 8) || (at === 8 && size !== 13) || (type === "tRNS" && colour > 3)) throw new Error("not a PNG");
    const content = png.subarray(at + 8, at + 8 + size);
    if (type === "IDAT") data.push(content);
    if (type === "PLTE") palette = content;
    if (type === "tRNS") transparent = content;
    at += size + 12;
  }
  const samples = CHANNELS[colour];
  if (!samples || ![1, 2, 4, 8, 16].includes(bits) || interlaced > 1) throw new Error("not a PNG");
  // A palette beside full colour is only a proposal, which pdfkit would take for the colours.
  if (colour < 4 && !interlaced && !transparent && (colour === 3 || !palette)) return undefined;
  if (colour === 3 && (!palette || bits > 8)) throw new Error("not a PNG");
  if (isHuge(png, 8)) throw new Error("too many pixels");

  const passes = (interlaced ? PASSES : [[0, 0, 1, 1]] as const)
    .map(([x, y, dx, dy]) => ({ x, y, dx, dy, across: Math.ceil((width - x) / dx), down: Math.ceil((height - y) / dy) }))
    .filter((p) => p.across > 0 && p.down > 0)
    .map((p) => ({ ...p, length: 1 + Math.ceil((p.across * bits * samples) / 8) }));
  const rows = unpack(data, passes.reduce((n, p) => n + p.down * p.length, 0));

  const channels = colour & 2 ? 3 : 1;
  const colours = new Uint8Array(width * height * channels);
  const alpha = transparent || colour > 3 ? new Uint8Array(width * height) : undefined;
  const most = 2 ** bits - 1;
  const byte = (sample: number): number => (bits === 16 ? sample >> 8 : bits === 8 ? sample : (sample * 255) / most);
  // The one colour that is transparent, for those without a palette.
  const clear = transparent && colour !== 3 ? Array.from({ length: samples }, (_, i) => ((transparent[2 * i]! << 8) | transparent[2 * i + 1]!) & most) : undefined;
  const back = Math.max(1, (bits * samples) >> 3);
  let start = 0;
  for (const { x, y, dx, dy, across, down, length } of passes) {
    let above: Uint8Array | undefined;
    for (let j = 0; j < down; j++, start += length) {
      const row = rows.subarray(start + 1, start + length);
      unfilter(rows[start]!, row, above, back);
      above = row;
      const sample = (i: number): number =>
        bits === 8 ? row[i]! : bits === 16 ? (row[2 * i]! << 8) | row[2 * i + 1]! : (row[(i * bits) >> 3]! >> (8 - bits - ((i * bits) & 7))) & most;
      for (let i = 0; i < across; i++) {
        const to = (y + j * dy) * width + x + i * dx;
        if (colour === 3) {
          const k = sample(i);
          for (let c = 0; c < 3; c++) colours[to * 3 + c] = palette![k * 3 + c] ?? 0;
          if (alpha) alpha[to] = transparent![k] ?? 255;
          continue;
        }
        let same = !!clear;
        for (let c = 0; c < channels; c++) {
          const s = sample(i * samples + c);
          colours[to * channels + c] = byte(s);
          if (clear && s !== clear[c]) same = false;
        }
        if (alpha) alpha[to] = colour > 3 ? byte(sample(i * samples + channels)) : same ? 0 : 255;
      }
    }
  }
  return { width, height, channels, colours, alpha: alpha?.some((a) => a < 255) ? alpha : undefined };
}

/** The rows, each behind the number of its filter. */
function unpack(data: Uint8Array[], size: number): Uint8Array {
  const rows = new Uint8Array(size);
  let at = 0;
  const unzip = new Unzlib((chunk) => {
    if (at + chunk.length > size + SPARE) throw new Error("more data than pixels");
    if (at < size) rows.set(chunk.subarray(0, size - at), at);
    at += chunk.length;
  });
  const packed = new Uint8Array(data.reduce((n, d) => n + d.length, 0));
  let end = 0;
  for (const d of data) {
    packed.set(d, end);
    end += d.length;
  }
  for (let i = 0; i < packed.length; i += STEP) unzip.push(packed.subarray(i, i + STEP), i + STEP >= packed.length);
  if (at < size) throw new Error("fewer data than pixels");
  return rows;
}

/** A row says how each of its bytes differs from the one before it and the one above. */
function unfilter(filter: number, row: Uint8Array, above: Uint8Array | undefined, back: number): void {
  if (filter > 4) throw new Error("not a row");
  if (filter === 0) return;
  for (let i = 0; i < row.length; i++) {
    const left = i < back ? 0 : row[i - back]!;
    const up = above ? above[i]! : 0;
    if (filter === 1) row[i]! += left;
    else if (filter === 2) row[i]! += up;
    else if (filter === 3) row[i]! += (left + up) >> 1;
    else {
      const corner = above && i >= back ? above[i - back]! : 0;
      const [a, b, c] = [Math.abs(up - corner), Math.abs(left - corner), Math.abs(left + up - 2 * corner)];
      row[i]! += a <= b && a <= c ? left : b <= c ? up : corner;
    }
  }
}
