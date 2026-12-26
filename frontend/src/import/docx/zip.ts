// OPC container access: a .docx is a zip of "parts". fflate does the inflation;
// this module adds magic-byte sniffing (the difference between "not a docx" and
// "password-protected docx" is a real UX distinction) and UTF-8 part reads.

import { strFromU8, unzipSync, type UnzipFileInfo } from "fflate";
import { ImportError } from "./types";

const ZIP_MAGIC = [0x50, 0x4b]; // "PK"
/** OLE compound file — what Word writes for password-protected documents. */
const OLE_MAGIC = [0xd0, 0xcf, 0x11, 0xe0];

const startsWith = (bytes: Uint8Array, magic: number[]): boolean =>
  magic.every((b, i) => bytes[i] === b);

export interface Archive {
  /** Raw bytes of a part by exact name, e.g. "word/document.xml". */
  part(name: string): Uint8Array | undefined;
  /** Part decoded as UTF-8 text. */
  text(name: string): string | undefined;
  names(): string[];
}

/** `wanted` can leave out parts, before they are unpacked. */
export function openArchive(bytes: Uint8Array, wanted: (f: UnzipFileInfo) => boolean = () => true): Archive {
  if (startsWith(bytes, OLE_MAGIC)) {
    throw new ImportError("ENCRYPTED", "Password-protected documents are not supported.");
  }
  if (!startsWith(bytes, ZIP_MAGIC)) {
    throw new ImportError("NOT_ZIP", "Not a .docx file (zip container signature missing).");
  }
  // Media is the bulk of a rich docx (often megabytes of JPEGs) but only the
  // referenced parts are ever read — inflate everything EXCEPT media up front,
  // and pull media parts on demand.
  const isMedia = (name: string): boolean => /^word\/media\//.test(name);
  let entries: Record<string, Uint8Array>;
  let mediaNames: string[];
  try {
    mediaNames = [];
    entries = unzipSync(bytes, {
      filter: (f) => {
        if (!wanted(f)) return false;
        if (!isMedia(f.name)) return true;
        mediaNames.push(f.name);
        return false;
      },
    });
  } catch (e) {
    throw new ImportError("NOT_ZIP", `Corrupt zip container: ${e instanceof Error ? e.message : String(e)}`);
  }
  const texts = new Map<string, string>();
  // Media parts inflate on FIRST media access, all in one pass: each unzipSync
  // call re-parses the container's central directory, so pulling N images one
  // at a time cost N full scans (O(images × entries) on image-heavy reports).
  // A docx whose images are never resolved still pays nothing — the batch only
  // runs once something requests a media part.
  let mediaBatchTried = false;
  const lazyExtract = (name: string): Uint8Array | undefined => {
    if (!mediaBatchTried) {
      mediaBatchTried = true;
      try {
        Object.assign(entries, unzipSync(bytes, { filter: (f) => isMedia(f.name) }));
        return entries[name];
      } catch {
        // A corrupt sibling media entry must not take down every other image —
        // fall through to the old per-part extraction for just the parts asked for.
      }
    }
    const extracted = unzipSync(bytes, { filter: (f) => f.name === name })[name];
    if (extracted) entries[name] = extracted; // cache for repeated references
    return extracted;
  };
  return {
    part: (name) => entries[name] ?? (isMedia(name) ? lazyExtract(name) : undefined),
    text(name) {
      const cached = texts.get(name);
      if (cached !== undefined) return cached;
      const raw = entries[name];
      if (!raw) return undefined;
      const decoded = strFromU8(raw);
      texts.set(name, decoded);
      return decoded;
    },
    names: () => [...Object.keys(entries), ...mediaNames.filter((n) => !(n in entries))],
  };
}
