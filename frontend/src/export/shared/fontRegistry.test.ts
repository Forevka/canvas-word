// WOFF isn't supported by its address, but a server may be given one all the same.
import { deflateSync } from "node:zlib";
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { registerFont } from "./fontRegistry";

const be = (n: number): number[] => [n >>> 24, (n >>> 16) & 255, (n >>> 8) & 255, n & 255];
/** `font` as a WOFF. `claim` makes one of its tables say that it is so long. */
function woff(font: Uint8Array, claim?: number): Uint8Array {
  const v = new DataView(font.buffer, font.byteOffset, font.byteLength);
  const count = v.getUint16(4);
  const tables: number[] = [];
  const parts: Uint8Array[] = [];
  let at = 44 + 20 * count;
  for (let i = 0; i < count; i++) {
    const entry = 12 + 16 * i;
    const [start, length] = [v.getUint32(entry + 8), v.getUint32(entry + 12)];
    const table = font.subarray(start, start + length);
    const packed = deflateSync(table);
    const data = packed.length < length ? packed : table;
    tables.push(...font.subarray(entry, entry + 4), ...be(at), ...be(data.length), ...be(i === 0 && claim ? claim : length), 0, 0, 0, 0);
    parts.push(data);
    at += data.length;
  }
  const head = [...Buffer.from("wOFF"), 0, 1, 0, 0, ...be(at), count >> 8, count & 255, 0, 0, ...be(0), 0, 1, 0, 0, ...be(0), ...be(0), ...be(0), ...be(0), ...be(0)];
  return new Uint8Array(Buffer.concat([Uint8Array.from(head), Uint8Array.from(tables), ...parts]));
}
/** A WOFF2 of one table, which says how long that is. */
const woff2 = (length: number[]): Uint8Array => Uint8Array.from([...Buffer.from("wOF2"), 0, 1, 0, 0, ...be(60), 0, 1, 0, 0, ...be(0), ...be(4), 0, 1, 0, 0, ...be(0), ...be(0), ...be(0), ...be(0), ...be(0), 1, ...length, 0, 0, 0, 0]);

describe("a compressed font", () => {
  it("is taken unless it would unpack to more than any font has", () => {
    const font = new Uint8Array(readFileSync(new URL("./fonts/Arimo-Regular.ttf", import.meta.url)));
    expect(() => registerFont("a", woff(font))).not.toThrow();
    expect(() => registerFont("b", woff(font, 4_000_000_000))).toThrow("too large when it is unpacked");
    expect(() => registerFont("c", woff2([0x87, 0xff, 0xff, 0xff, 0x7f]))).toThrow("too large when it is unpacked");
  });
});
