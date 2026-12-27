// Kinds of pictures that Word shows and a browser can't. They stay in the document with their
// bytes as they were, and a box says in their place what they are.
import { Gunzip } from "fflate";

export interface OldPicture {
  label: string;
  ext: string;
  contentType: string;
}

const kind = (name: string, ext: string, contentType: string): OldPicture => ({ label: `Picture (${name})`, ext, contentType });

const startsWith = (b: Uint8Array, ...bytes: number[]): boolean => bytes.every((x, i) => b[i] === x);

/** The first bytes of what is packed in a gzip file. */
function unpacked(b: Uint8Array): Uint8Array {
  let out = new Uint8Array(0);
  try {
    new Gunzip((chunk) => {
      if (out.length === 0) out = new Uint8Array(chunk.subarray(0, 64));
    }).push(b.subarray(0, 4096));
  } catch {
    // It is no picture then.
  }
  return out;
}

/** Which of them it is, by what it begins with, or undefined for all others. */
export function oldPicture(b: Uint8Array): OldPicture | undefined {
  if (startsWith(b, 0x1f, 0x8b)) {
    const inner = oldPicture(unpacked(b));
    return inner?.ext === "emf" ? kind("EMF", "emz", "image/x-emz") : inner?.ext === "wmf" ? kind("WMF", "wmz", "image/x-wmz") : undefined;
  }
  // " EMF" at 40, behind the size of the picture.
  if (startsWith(b, 1, 0, 0, 0) && [0x20, 0x45, 0x4d, 0x46].every((x, i) => b[40 + i] === x)) return kind("EMF", "emf", "image/x-emf");
  if (startsWith(b, 0xd7, 0xcd, 0xc6, 0x9a) || startsWith(b, 1, 0, 9, 0, 0, 1) || startsWith(b, 1, 0, 9, 0, 0, 3)) return kind("WMF", "wmf", "image/x-wmf");
  if (startsWith(b, 0x49, 0x49, 0x2a, 0) || startsWith(b, 0x4d, 0x4d, 0, 0x2a)) return kind("TIFF", "tiff", "image/tiff");
  if (startsWith(b, 0x49, 0x49, 0xbc)) return kind("JPEG XR", "wdp", "image/vnd.ms-photo");
  return undefined;
}
