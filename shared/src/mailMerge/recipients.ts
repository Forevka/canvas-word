// The people a letter goes to: a table whose first row names the columns. It comes from a
// file (CSV, TSV), from cells copied out of a spreadsheet, or from a small table that is
// filled in by hand. Every cell is text as it stands there: nothing is worked out, so
// "=1+1" and "+47 22 33" stay what they are.

export interface Recipients {
  /** The columns, each with a name of its own. */
  fields: string[];
  /** One row for each recipient, as long as `fields`. */
  rows: string[][];
}

/** As many columns as Word takes. The rest is left out. */
export const MAX_RECIPIENT_FIELDS = 255;

export type TextEncoding = "utf-8" | "utf-16le" | "utf-16be" | "windows-1251" | "windows-1252";

/** What a text file is most likely written in. Files without a mark of their own that aren't
 *  UTF-8 come from Excel on a Windows of that language: Cyrillic words are made of nothing
 *  but letters beyond ASCII, while western ones have them here and there. */
export function guessEncoding(bytes: Uint8Array): TextEncoding {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return "utf-16le";
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return "utf-16be";
  try {
    new TextDecoder("utf-8", { fatal: true }).decode(bytes);
    return "utf-8";
  } catch {
    let [letters, beside] = [0, 0];
    for (let i = 0; i < bytes.length; i++) {
      if (bytes[i]! < 0xc0) continue;
      letters++;
      if ((bytes[i - 1] ?? 0) >= 0xc0 || (bytes[i + 1] ?? 0) >= 0xc0) beside++;
    }
    return beside * 2 > letters ? "windows-1251" : "windows-1252";
  }
}

export function decodeText(bytes: Uint8Array, encoding: TextEncoding = guessEncoding(bytes)): string {
  return new TextDecoder(encoding).decode(bytes); // leaves out a byte order mark
}

const DELIMITERS = ["\t", ";", ","] as const;

/** The one that parts the first line. `sep=;` is how Excel is told, and what it writes. */
function guessDelimiter(text: string): string {
  let best: string = ",";
  let most = 0;
  for (const d of DELIMITERS) {
    const n = parseDelimited(text, d, 1)[0]?.length ?? 0;
    if (n > most) [best, most] = [d, n];
  }
  return best;
}

/** The cells of a CSV or TSV text, or of what a spreadsheet puts on the clipboard. */
export function parseDelimited(text: string, delimiter?: string, maxRows = Infinity): string[][] {
  if (delimiter === undefined) {
    const told = /^\uFEFF?"?sep=(.)"?(?:\r\n?|\n)/i.exec(text);
    if (told) return parseDelimited(text.slice(told[0].length), told[1]!);
    const start = /^\s*(?:\r|\n)/.exec(text)?.[0].length ?? 0; // blank lines say nothing
    delimiter = guessDelimiter(text.slice(start));
  }
  const rows: string[][] = [];
  let row: string[] = [];
  let i = text.charCodeAt(0) === 0xfeff ? 1 : 0;
  while (i < text.length && rows.length < maxRows) {
    let cell = "";
    // A quotation mark counts only at the start of a cell, and only if there is another one.
    if (text[i] === '"') {
      let end = i + 1;
      let quoted = "";
      for (;;) {
        const q = text.indexOf('"', end);
        if (q < 0) {
          end = -1;
          break;
        }
        quoted += text.slice(end, q);
        end = q + 1;
        if (text[end] !== '"') break;
        quoted += '"';
        end++;
      }
      if (end >= 0) {
        cell = quoted;
        i = end;
      }
    }
    const from = i;
    while (i < text.length && text[i] !== delimiter && text[i] !== "\n" && text[i] !== "\r") i++;
    row.push(cell + text.slice(from, i));
    if (text[i] === delimiter) {
      i++;
      if (i < text.length) continue;
      row.push("");
    } else if (text[i] === "\r" && text[i + 1] === "\n") i += 2;
    else i++;
    rows.push(row);
    row = [];
  }
  return rows;
}

/** Line breaks of one kind, and nothing that a document can't hold. */
// eslint-disable-next-line no-control-regex
const clean = (cell: string): string => cell.replace(/\r\n?/g, "\n").replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, "").trim();

/** Recipients from cells whose first row that isn't empty names the columns. `nameless` is what the third is called if it has no name there. */
export function toRecipients(cells: readonly (readonly string[])[], nameless = (n: number): string => `Column ${n}`): Recipients {
  const all = cells.map((row) => row.slice(0, MAX_RECIPIENT_FIELDS).map(clean)).filter((row) => row.some((cell) => cell !== ""));
  const [head = [], ...rows] = all;
  const width = all.reduce((most, row) => Math.max(most, row.length), 0);
  const used = Array.from({ length: width }, (_, i) => i).filter((i) => head[i] || rows.some((row) => row[i]));
  const taken = new Set<string>();
  const unique = (name: string): string => {
    // Word looks at the first 40 characters only, so the number has to be among them.
    const start = name.slice(0, 30).replace(/[\s\uD800-\uDBFF]$/, "");
    for (let n = 1; ; n++) {
      const tried = n === 1 ? name : `${start} ${n}`;
      const key = mergeKey(tried);
      if (taken.has(key)) continue;
      taken.add(key);
      return tried;
    }
  };
  // The names that are there keep to themselves; what is made up goes around them.
  const names = new Map<number, string>();
  for (const i of used) if (head[i]) names.set(i, unique(head[i].replace(/\s+/g, " ")));
  for (const i of used) if (!head[i]) names.set(i, unique(nameless(i + 1)));
  return { fields: used.map((i) => names.get(i)!), rows: rows.map((row) => used.map((i) => row[i] ?? "")) };
}

/** The name that Word gives a column in its fields: "2nd line" is M_2nd_line there. */
export function wordFieldName(name: string): string {
  const kept = name.trim().replace(/\s/g, "_").replace(/[^\p{L}\p{M}\p{N}_]/gu, "") || "Field";
  return `${/^\d/.test(kept) ? "M_" : ""}${kept}`.slice(0, 40);
}

/** What two names have in common if they mean the same column. Word doesn't look at capitals. */
export const mergeKey = (name: string): string => wordFieldName(name).toLowerCase();
