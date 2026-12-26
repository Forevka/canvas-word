// OPC container access: a .docx is a zip of "parts". fflate does the inflation;
// this module adds magic-byte sniffing (the difference between "not a docx" and
// "password-protected docx" is a real UX distinction), UTF-8 part reads, and limits: a few
// kilobytes from a stranger can unpack to gigabytes. A part is unpacked when it is asked for,
// and counted as it comes out, because a zip can say anything about its sizes.

import { Inflate, strFromU8 } from "fflate";
import { ImportError, type ImportLimits } from "./types";
import { heapFor } from "./xml";

const ZIP_MAGIC = [0x50, 0x4b]; // "PK"
/** OLE compound file — what Word writes for password-protected documents. */
const OLE_MAGIC = [0xd0, 0xcf, 0x11, 0xe0];

const startsWith = (bytes: Uint8Array, magic: number[]): boolean =>
  magic.every((b, i) => bytes[i] === b);

/** Bytes that may be unpacked in all: a few times a long report full of photographs. */
const MAX_UNPACKED = 1_500_000_000;
/** And for one part. No browser has a longer text. */
const MAX_PART = 500_000_000;
const MAX_PARTS = 50_000;
/** Of the 4 GB that a page has in Chrome, with room for the document that comes out. */
export const MAX_HEAP = 2_000_000_000;

export interface Archive {
  /** Raw bytes of a part by exact name, e.g. "word/document.xml". */
  part(name: string): Uint8Array | undefined;
  /** Part decoded as UTF-8 text. */
  text(name: string): string | undefined;
  names(): string[];
}

export function openArchive(bytes: Uint8Array, { unpacked = MAX_UNPACKED, heap = MAX_HEAP }: ImportLimits = {}): Archive {
  if (startsWith(bytes, OLE_MAGIC)) {
    throw new ImportError("ENCRYPTED", "Password-protected documents are not supported.");
  }
  if (!startsWith(bytes, ZIP_MAGIC)) {
    throw new ImportError("NOT_ZIP", "Not a .docx file (zip container signature missing).");
  }
  const directory = readDirectory(bytes);
  const parts = new Map<string, Uint8Array>();
  const texts = new Map<string, string>();
  let [left, heapLeft] = [unpacked, heap];
  const part = (name: string): Uint8Array | undefined => {
    let data = parts.get(name);
    const entry = data ? undefined : directory.get(name);
    if (entry) {
      parts.set(name, (data = unpack(bytes, entry, Math.min(left, MAX_PART))));
      left -= data.length;
    }
    return data;
  };
  return {
    part,
    text(name) {
      const cached = texts.get(name);
      if (cached !== undefined) return cached;
      const raw = part(name);
      if (!raw) return undefined;
      const decoded = strFromU8(raw);
      // Texts are asked for to be read as XML.
      if ((heapLeft -= heapFor(decoded)) < 0) throw tooMuch();
      texts.set(name, decoded);
      return decoded;
    },
    names: () => [...directory.keys()],
  };
}

const tooLarge = (): ImportError => new ImportError("TOO_LARGE", "The file is too large when it is unpacked.");
export const tooMuch = (): ImportError => new ImportError("TOO_LARGE", "There is too much in it to be opened.");
const corrupt = (why: string): ImportError => new ImportError("NOT_ZIP", `Corrupt zip container: ${why}`);

interface Entry {
  method: number;
  /** Of what is in the zip, and what it says it unpacks to. */
  packed: number;
  claimed: number;
  /** Where its own header is. */
  at: number;
}

function readDirectory(zip: Uint8Array): Map<string, Entry> {
  const v = new DataView(zip.buffer, zip.byteOffset, zip.byteLength);
  const is = (at: number, signature: number): boolean => at >= 0 && at + 4 <= zip.length && v.getUint32(at, true) === signature;
  const long = (at: number): number => v.getUint32(at, true) + v.getUint32(at + 4, true) * 2 ** 32;
  // The end record is followed by a comment of at most 64 kB.
  let end = zip.length - 22;
  while (end >= 0 && end > zip.length - 65_558 && !is(end, 0x06054b50)) end--;
  if (!is(end, 0x06054b50)) throw corrupt("it has no directory");
  const entries = new Map<string, Entry>();
  try {
    let at = v.getUint32(end + 16, true);
    if (is(end - 20, 0x07064b50) && is(long(end - 12), 0x06064b50)) at = long(long(end - 12) + 48);
    // The number of entries stands in two places, which may disagree. What is there counts.
    for (let n = 0; is(at, 0x02014b50); n++) {
      if (n === MAX_PARTS) throw tooLarge();
      const [nameLength, extraLength] = [v.getUint16(at + 28, true), v.getUint16(at + 30, true)];
      const extra = at + 46 + nameLength;
      const name = strFromU8(zip.subarray(at + 46, extra), !(v.getUint16(at + 8, true) & 2048));
      // Sizes that don't fit have their place in an extra field, in this order.
      let big = 0;
      for (let x = extra; x + 4 <= extra + extraLength && !big; x += 4 + v.getUint16(x + 2, true)) if (v.getUint16(x, true) === 1) big = x + 4;
      const size = (where: number): number => {
        const short = v.getUint32(where, true);
        return short === 0xffffffff && big ? long((big += 8) - 8) : short;
      };
      const [claimed, packed, own] = [size(at + 24), size(at + 20), size(at + 42)];
      entries.set(name, { method: v.getUint16(at + 10, true), packed, claimed, at: own });
      at = extra + extraLength + v.getUint16(at + 32, true);
    }
  } catch (e) {
    throw e instanceof ImportError ? e : corrupt("its directory is cut off");
  }
  return entries;
}

/** Bytes at a time: they unpack to a thousand times as many at most. */
const STEP = 16_384;

function unpack(zip: Uint8Array, { method, packed, claimed, at }: Entry, most: number): Uint8Array {
  if (at + 30 > zip.length) throw corrupt("a part is missing");
  const v = new DataView(zip.buffer, zip.byteOffset + at, 30);
  const from = at + 30 + v.getUint16(26, true) + v.getUint16(28, true);
  const data = zip.subarray(from, from + packed);
  if (method === 0) {
    if (data.length > most) throw tooLarge();
    return data.slice();
  }
  if (method !== 8) throw corrupt(`unknown compression ${method}`);
  let out = new Uint8Array();
  let length = 0;
  const inflate = new Inflate((chunk) => {
    if (length + chunk.length > most) throw tooLarge();
    if (length + chunk.length > out.length) {
      const larger = new Uint8Array(Math.min(most, Math.max(length + chunk.length, out.length * 2)));
      larger.set(out.subarray(0, length));
      out = larger;
    }
    out.set(chunk, length);
    length += chunk.length;
  });
  try {
    // As large as it says, if that can be; it grows when that was too little.
    out = new Uint8Array(Math.min(claimed, data.length * 1032, most));
    for (let i = 0; i < data.length; i += STEP) inflate.push(data.subarray(i, i + STEP), i + STEP >= data.length);
  } catch (e) {
    if (e instanceof RangeError) throw tooLarge(); // no memory for it
    throw e instanceof ImportError ? e : corrupt(e instanceof Error ? e.message : String(e));
  }
  return length === out.length ? out : out.slice(0, length);
}
