import { mergeKey } from "./recipients";

/** Names that Windows keeps for itself. */
const RESERVED = /^(con|prn|aux|nul|com\d|lpt\d)$/i;

/** A name for each letter from a pattern such as "Offer {Company}", none of them twice. */
export function letterNames(pattern: string, fields: readonly string[], rows: readonly (readonly string[])[], extension: string): string[] {
  const column = new Map(fields.map((name, i) => [mergeKey(name), i]));
  const taken = new Set<string>();
  return rows.map((row, n) => {
    const filled = pattern.replace(/\{([^{}]*)\}/g, (all, name: string) => {
      const i = column.get(mergeKey(name));
      return i === undefined ? all : row[i] ?? "";
    });
    // What no system takes in a name, a dot or blank at an end, and what would be a folder.
    // eslint-disable-next-line no-control-regex
    const clean = filled.replace(/[\u0000-\u001f\\/:*?"<>|]+/g, " ").replace(/\s+/g, " ").replace(/^[. ]+/, "").slice(0, 120).replace(/[. ]+$/, "");
    const base = !clean ? `Letter ${n + 1}` : RESERVED.test(clean) ? `${clean}_` : clean;
    let name = base;
    for (let i = 2; taken.has(name.toLowerCase()); i++) name = `${base} (${i})`;
    taken.add(name.toLowerCase());
    return `${name}.${extension}`;
  });
}
