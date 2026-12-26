// Word sets text without kerning unless it is asked for (w:kern), and without ligatures.
// Whether a canvas can be told so differs from browser to browser, and pretext keeps widths by
// font name: so each face is there twice, as a font of its own with what Word leaves out taken
// from its tables. The editor, the exporters and a server then measure and draw the same.

/** What Word doesn't do: in plain text, and in text it kerns. */
export const PLAIN = ["kern", "liga", "clig"];
export const KERNED_ONLY = ["liga", "clig"];

/** A copy of a TrueType or OpenType font in which these features do nothing. A font in another
 *  container (WOFF), or one that can't be read, stays as it is. */
export function withoutFeatures(bytes: Uint8Array, features: readonly string[]): Uint8Array<ArrayBuffer> {
  const copy = new Uint8Array(bytes) as Uint8Array<ArrayBuffer>; // slice() of a Node buffer shares its memory
  const view = new DataView(copy.buffer);
  const tag = (at: number): string => String.fromCharCode(...copy.subarray(at, at + 4));
  let changed = 0; // in the sum of the file
  const clear = (at: number): void => {
    changed -= view.getUint16(at) * (at % 4 === 0 ? 0x10000 : 1);
    view.setUint16(at, 0);
  };
  let head = 0;
  try {
    if (view.getUint32(0) !== 0x00010000 && tag(0) !== "OTTO" && tag(0) !== "true") return copy;
    for (let i = 0; i < view.getUint16(4); i++) {
      const entry = 12 + 16 * i;
      const table = view.getUint32(entry + 8);
      if (tag(entry) === "kern" && features.includes("kern")) clear(table + 2); // no subtables
      if (tag(entry) === "head") head = table;
      if (tag(entry) !== "GPOS" && tag(entry) !== "GSUB") continue;
      const list = table + view.getUint16(table + 6);
      for (let j = 0; j < view.getUint16(list); j++) {
        const record = list + 2 + 6 * j;
        if (features.includes(tag(record))) clear(list + view.getUint16(record + 4) + 2); // no lookups
      }
    }
    // Fonts of one name are told apart in a PDF by their checksum.
    if (head > 0) view.setUint32(head + 8, view.getUint32(head + 8) - changed);
    return copy;
  } catch {
    return new Uint8Array(bytes); // cut short
  }
}
