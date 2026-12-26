// Postgres takes neither the character NUL nor half of a surrogate pair in JSON. Both can be
// in a document: pasted, or left when an edit takes out half of an emoji. They become U+FFFD,
// which is as long, so that positions stay right.

const SUSPECT = /\\u(?:0000|d[89a-f])/i;
/** Every escape, so that what follows an escaped backslash isn't taken for one. Whole pairs
 *  and all others stay. */
const ESCAPE = /\\(?:ud[89ab][0-9a-f]{2}\\ud[c-f][0-9a-f]{2}|u(0000|d[89a-f][0-9a-f]{2})|[^])/gi;

/** As JSON that can be stored. */
export function toJson(value: unknown): string {
  const json = JSON.stringify(value);
  return SUSPECT.test(json) ? json.replace(ESCAPE, (all, bad?: string) => (bad === undefined ? all : "\ufffd")) : json;
}

/** The value as it will be read back. */
export function storable<T>(value: T): T {
  const json = toJson(value);
  return json.includes("\ufffd") ? (JSON.parse(json) as T) : value;
}
