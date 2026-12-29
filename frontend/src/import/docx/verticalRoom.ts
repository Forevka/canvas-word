// Vertical text makes its row higher here, and its column wider. Word doesn't do that by itself, so
// a saved file has heights and widths that are no choice of the author. A document variable says
// which, for the reader and the writer both, so that the text goes on making room once the file is opened.
import type { Block, TableCell } from "@cw/shared";
import { hashOf } from "./theme";

export const VERTICAL_ROOM_VAR = "WordCanvas.VerticalRoom";

/** What is written of a row for its vertical text, in twips. */
export interface RowRoom {
  height: number;
  /** The height that the author gave it. */
  own?: number | undefined;
  /** By the column where a cell begins: "d2250" is a width in twips, "p533" in fiftieths of a percent. */
  widths: ReadonlyMap<number, string>;
}

/** The part of the body, whatever its file is called. */
export const BODY = "document";
/** Where a table stands: the part it is in, and which of the tables there it is. */
export const tablePlace = (part: string, nth: number): string => `${part}.${nth}`;

/** Which row it is: by its place and by what it says, and how many the table has. Somebody may change
 *  the file in Word, and choose the same height for another row. One that isn't quite the same is theirs. */
export const rowPlace = (table: string, row: number, rows: number, cells: readonly TableCell[]): string =>
  `${table}.${row}.${rows}.${hashOf(cells.flatMap((c) => c.blocks).map(plainText).join(""))}`;

/** Without spaces, which may be others in the file, and without what is worked out, such as a number. */
function plainText(b: Block): string {
  if (b.kind === "table") return b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks)).map(plainText).join("");
  if (b.kind !== "paragraph") return "";
  return b.runs.map(({ text, style }) => (style.fieldId ?? style.footnoteRef ?? style.endnoteRef ? "" : text)).join("").replace(/[\s\ufffc]/g, "");
}

export const sayRoom = (place: string, { height, own, widths }: RowRoom): string =>
  [place, own === undefined ? height : `${height}=${own}`, ...[...widths].map(([col, width]) => `${col}${width}`)].join(":");

/** Word has no higher rows, and no wider cells. */
const MOST = 31_680;
const number = (said: string | undefined): number | undefined => (said !== undefined && /^\d{1,5}$/.test(said) && Number(said) <= MOST ? Number(said) : undefined);

/** What a file says of its rows. A row of which it says something that can't be isn't among them. */
export function readRooms(said: string): Map<string, RowRoom> {
  const out = new Map<string, RowRoom>();
  for (const row of said.split(" ")) {
    const [place, size = "", ...cells] = row.split(":");
    const [high, before, ...more] = size.split("=");
    const [height, own] = [number(high), number(before)];
    const widths = cells.map((c) => /^(\d{1,3})([dp]\d{1,5})$/.exec(c)).filter((m) => m && number(m[2]!.slice(1)) !== undefined);
    if (!place || height === undefined || (before !== undefined && own === undefined) || more.length > 0 || widths.length < cells.length) continue;
    out.set(place, { height, own, widths: new Map(widths.map((m) => [Number(m![1]), m![2]!])) });
  }
  return out;
}
