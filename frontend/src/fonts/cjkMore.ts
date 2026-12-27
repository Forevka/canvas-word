// Which text needs the second CJK font, NotoSansSCMore: a Chinese character or Japanese
// letter that the first one, a small subset, lacks. It is fetched for such text only.

const CJK = /[\u2e80-\u9fff\uf900-\ufaff\ufe30-\ufe6f\uff00-\uffef\u{20000}-\u{3ffff}]/gu;

import { CARRIED_OBJECT } from "@cw/shared";

/** Keys under which a document has nothing that is drawn: what is kept of a Word file for saving it,
 *  and the names of fonts. */
const NOT_DRAWN = /^(carried|fontFamily)/;

/** Whether any string in `value` (text, a document, merge records) has a CJK character that `has` says no to. */
export function lacksCjk(value: unknown, has: (codePoint: number) => boolean): boolean {
  if (typeof value === "string") {
    for (const [c] of value.matchAll(CJK)) if (!has(c.codePointAt(0)!)) return true;
    return false;
  }
  if (!value || typeof value !== "object" || ArrayBuffer.isView(value)) return false;
  const object = value as { customType?: unknown; data?: { label?: unknown }; blocks?: unknown };
  // Of a chart or the like that is kept from a Word file, its label alone is drawn.
  if (object.customType === CARRIED_OBJECT) return lacksCjk(object.data?.label, has);
  // A document's `parts` are Word's own (its theme names Asian fonts in their own letters); a custom
  // block may have something of that name that is drawn.
  return Object.entries(value).some(([key, v]) => !NOT_DRAWN.test(key) && !(key === "parts" && object.blocks) && lacksCjk(v, has));
}

/** The code points that a TrueType font draws, from its cmap table: for the page, which has no fontkit. */
export function charactersOf(bytes: Uint8Array): Set<number> {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u16 = (at: number): number => view.getUint16(at);
  const u32 = (at: number): number => view.getUint32(at);
  const found = new Set<number>();
  let cmap = 12;
  while (u32(cmap) !== 0x636d6170) cmap += 16; // "cmap"
  cmap = u32(cmap + 8);
  for (let i = 0; i < u16(cmap + 2); i++) {
    const table = cmap + u32(cmap + 8 + i * 8);
    if (u16(table) === 12) {
      for (let g = 0; g < u32(table + 12); g++) {
        const at = table + 16 + g * 12;
        for (let c = u32(at); c <= u32(at + 4); c++) found.add(c);
      }
    } else if (u16(table) === 4) {
      const size = u16(table + 6);
      // A segment may have holes, which only matter for a font that is written so.
      for (let s = 0; s < size; s += 2) for (let c = u16(table + 16 + size + s); c <= u16(table + 14 + s) && c < 0xffff; c++) found.add(c);
    }
  }
  return found;
}
