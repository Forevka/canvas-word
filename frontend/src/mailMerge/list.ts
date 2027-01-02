// The recipients that the page has: a table that can be changed by hand, and who of them
// gets a letter. It is kept here and nowhere else: these are people's names and addresses,
// and in the document they would go to everybody who can open it.

import { decodeText, guessEncoding, MAX_RECIPIENT_FIELDS, parseDelimited, toRecipients, type Recipients, type TextEncoding } from "@cw/shared";
import { say } from "../texts/en/mailMerge";

/** What a column is called that has no name. It becomes the name of a field in the document, so it is in its language. */
const column = (ukrainian: boolean) => (n: number): string => (ukrainian ? `Стовпець ${n}` : `Column ${n}`);

/** A list to type in, for a document in Ukrainian or not. */
export const blank = (ukrainian = false): RecipientList => ({
  fields: ukrainian ? ["Ім’я", "Прізвище", "Адреса"] : ["First name", "Last name", "Address"],
  rows: Array.from({ length: 5 }, () => ["", "", ""]),
  on: Array.from({ length: 5 }, () => true),
});

export interface RecipientList extends Recipients {
  /** Whether the row with the same number gets a letter. */
  on: boolean[];
  /** The text file it came from, to read it again in another encoding. */
  file?: { bytes: Uint8Array; encoding: TextEncoding };
}

export const listOf = (r: Recipients, file?: RecipientList["file"]): RecipientList => ({ ...r, on: r.rows.map(() => true), ...(file ? { file } : {}) });

const isZip = (b: Uint8Array): boolean => b[0] === 0x50 && b[1] === 0x4b;
const isOldOffice = (b: Uint8Array): boolean => b[0] === 0xd0 && b[1] === 0xcf;

export async function readFile(bytes: Uint8Array, ukrainian = false): Promise<RecipientList> {
  if (isZip(bytes) || isOldOffice(bytes)) {
    const { readXlsx } = await import("./xlsx");
    return checked(listOf(toRecipients(readXlsx(bytes), column(ukrainian))));
  }
  return readText(bytes, guessEncoding(bytes), ukrainian);
}

export const readText = (bytes: Uint8Array, encoding: TextEncoding, ukrainian = false): RecipientList =>
  checked(listOf(toRecipients(parseDelimited(decodeText(bytes, encoding)), column(ukrainian)), { bytes, encoding }));

export const readPasted = (text: string, ukrainian = false): RecipientList => checked(listOf(toRecipients(parseDelimited(text), column(ukrainian))));

function checked(list: RecipientList): RecipientList {
  if (list.fields.length === 0) throw new Error(say("mailMerge.thereIsNothingInIt"));
  if (list.rows.length === 0) throw new Error(say("mailMerge.thereIsOnlyOneRowIn"));
  return list;
}

/** Without the rows and columns that were left empty, and every column with a name of its own. */
export function tidy(list: RecipientList, ukrainian = false): RecipientList | undefined {
  const kept = list.rows.flatMap((row, i) => (row.some((c) => c.trim()) ? [i] : []));
  if (kept.length === 0) return undefined;
  const names = list.fields.map((name, i) => (name.trim() || !kept.some((r) => list.rows[r]![i]?.trim()) ? name : column(ukrainian)(i + 1)));
  return { ...list, ...toRecipients([names, ...kept.map((i) => list.rows[i]!)], column(ukrainian)), on: kept.map((i) => list.on[i]!) };
}

/** Puts copied cells into the table, from this cell on. */
export function pasteCells(list: RecipientList, copied: string[][], row: number, column: number): void {
  const cells = copied.map((line) => line.slice(0, Math.max(0, MAX_RECIPIENT_FIELDS - column)));
  const width = cells.reduce((most, line) => Math.max(most, column + line.length), list.fields.length);
  while (list.fields.length < width) list.fields.push("");
  while (list.rows.length < row + cells.length) {
    list.rows.push([]);
    list.on.push(true);
  }
  for (const r of list.rows) while (r.length < width) r.push("");
  cells.forEach((line, i) => line.forEach((text, j) => {
    if (row + i < 0) list.fields[column + j] = text;
    else list.rows[row + i]![column + j] = text;
  }));
}

/** Those who get a letter. */
export const chosen = (list: RecipientList): string[][] => list.rows.filter((_, i) => list.on[i]);
