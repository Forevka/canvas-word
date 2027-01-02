import { mergeKey } from "./recipients";

/** Names that Windows keeps for itself. */
const RESERVED = /^(con|prn|aux|nul|com\d|lpt\d)$/i;

/** A name for each letter from a pattern such as "Offer {Company}", none of them twice. */
export function letterNames(pattern: string, fields: readonly string[], rows: readonly (readonly string[])[], extension: string, nameless = (n: number): string => `Letter ${n}`): string[] {
  const column = new Map(fields.map((name, i) => [mergeKey(name), i]));
  const taken = new Set<string>();
  const next = new Map<string, number>(); // the number to try for a name that is taken
  return rows.map((row, n) => {
    const filled = pattern.replace(/\{([^{}]*)\}/g, (all, name: string) => {
      const i = column.get(mergeKey(name));
      return i === undefined ? all : row[i] ?? "";
    });
    // What no system takes in a name, a dot or blank at an end, and what would be a folder.
    // eslint-disable-next-line no-control-regex
    const clean = filled.replace(/[\u0000-\u001f\\/:*?"<>|]+/g, " ").replace(/\s+/g, " ").replace(/^[. ]+/, "").slice(0, 120).replace(/[. ]+$/, "");
    const base = !clean ? nameless(n + 1) : RESERVED.test(clean) ? `${clean}_` : clean;
    const key = base.toLowerCase();
    let name = base;
    let i = next.get(key) ?? 2;
    while (taken.has(name.toLowerCase())) name = `${base} (${i++})`;
    next.set(key, i);
    taken.add(name.toLowerCase());
    return `${name}.${extension}`;
  });
}

/** The pattern that is offered: the document's name, and the first column that says something
 *  else in every row. Without such a column the names are numbered, as equal names are. */
export function suggestedNamePattern(name: string, fields: readonly string[], rows: readonly (readonly string[])[]): string {
  const field = fields.find((_, i) => new Set(rows.map((r) => (r[i] ?? "").trim().toLowerCase()).filter(Boolean)).size === rows.length);
  return field === undefined ? name : `${name} {${field}}`;
}
