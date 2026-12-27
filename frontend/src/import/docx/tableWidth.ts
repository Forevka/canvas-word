// How wide a table is in a Word file. The model has the columns as fractions of the text
// width and the layout draws them so, but a file says how wide each is: that is kept as it
// was read, and every other table is written as wide as it is laid out.
import { buildTableGrid, effectiveFractions, resolveSections, type Block, type Carried, type Document, type SectionProps, type TableBlock, type TableCell } from "@cw/shared";
import type { IRTable } from "./types";
import { round2, twipsToPx } from "./units";
import { attr, numAttr, parseXml, rootEl, els, type XmlNode } from "./xml";

const GRID = "w:tblGrid";
/** Padding of a cell that has none of its own, as in the layout. */
export const DEFAULT_CELL_MARGIN = { top: 0, right: 7.2, bottom: 0, left: 7.2 };
const TWIPS = 15;

/** What the file said, for `TableBlock.carried`. The width that the table had to itself is
 *  added by `keepTableWidths`, as w:w of the grid. */
export const carriedGrid = (widths: readonly number[]): Carried => ({
  [GRID]: `<w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${Math.round(w)}"/>`).join("")}</w:tblGrid>`,
});

/** Column-sizing strategy (w:tblLayout + w:tblW). Without a layout Word fits the columns to their
 *  content too; only a table of a width of its own keeps them here. */
export function tableSize(layout: XmlNode | undefined, tblW: XmlNode | undefined): Pick<IRTable, "widthMode" | "preferredWidthTwips" | "preferredWidthPct" | "asWideAsColumns"> {
  const layoutType = layout && attr(layout, "w:type");
  const type = tblW && attr(tblW, "w:type");
  const width = numAttr(tblW, "w:w") ?? 0;
  const isPct = type === "pct" && width > 0;
  const isDxa = type === "dxa" && width > 0;
  if (layoutType === "autofit" || (layoutType !== "fixed" && !isDxa)) return { widthMode: isPct ? "autofitWindow" : "autofitContents", ...(isPct && width !== 5000 ? { preferredWidthPct: width / 50 } : {}) };
  // A fixed-layout table can still carry an explicit preferred TOTAL width: absolute (dxa), or a
  // percentage when the layout is explicitly fixed. Without one it is as wide as its columns.
  if (isDxa) return { preferredWidthTwips: width };
  return isPct ? { preferredWidthPct: width / 50 } : { asWideAsColumns: true };
}

/** Whether what the file said about the width of the whole table is still so. The model doesn't
 *  tell a table that is exactly so wide from one that only would like to be. */
export function sizeAsRead(t: TableBlock): boolean {
  const layout = kept(t, "w:tblLayout");
  if (!layout) return false;
  const { widthMode = "fixed", preferredWidthTwips: twips, preferredWidthPct: pct, asWideAsColumns } = tableSize(layout, kept(t, "w:tblW"));
  const now = t.preferredWidth;
  const same = twips ? now?.type === "px" && now.value === round2(twipsToPx(twips)) : pct ? now?.type === "pct" && now.value === pct : !now || (asWideAsColumns === true && now.type === "px" && Math.abs(now.value * TWIPS - sum(gridOfFile(t)?.widths ?? [])) < 1);
  return same && (t.widthMode ?? "fixed") === widthMode;
}

function kept(t: TableBlock, tag: string): XmlNode | undefined {
  const xml = t.carried?.[tag];
  if (typeof xml !== "string") return undefined;
  try {
    return rootEl(parseXml(xml, tag), tag);
  } catch {
    return undefined;
  }
}

function gridOfFile(t: TableBlock): { widths: number[]; room: number } | undefined {
  const grid = kept(t, GRID);
  const widths = grid ? els(grid, "w:gridCol").map((c) => numAttr(c, "w:w") ?? 0) : [];
  const room = grid && numAttr(grid, "w:w");
  return room !== undefined && widths.length > 0 && widths.every((w) => w > 0 && w < 32_000) ? { widths, room } : undefined;
}

/** Whether a file has said how wide it is. */
export const hasOwnWidth = (t: TableBlock): boolean => gridOfFile(t) !== undefined;

const sum = (list: readonly number[]): number => list.reduce((a, b) => a + b, 0);

/** The columns of a table with fixed ones, in twips: in Word the widths of its cells count, and
 *  the grid only for columns without one. Where they are too wide together, each gives in proportion
 *  to what it has over its least width, `margins` and a point. Percentages count from the left until
 *  they make 100; a column after that has its least width, which the others give in equal parts.
 *  Nothing if the grid says the same. */
export function columnsOfCells(ir: IRTable, count: number, margins: number): number[] | undefined {
  const grid = ir.colWidthsTwips;
  if ((ir.widthMode ?? "fixed") !== "fixed") return undefined;
  if (grid?.length !== count || grid.includes(0)) return columnsWithoutGrid(ir, count);
  const own = new Array<number>(count).fill(0);
  const whole = ir.preferredWidthTwips ?? sum(grid);
  let percent = false;
  const each = (visit: (col: number, span: number, width: number) => void): void => {
    for (const row of ir.rows) {
      let col = row.gapBefore ?? 0;
      for (const { gridSpan, preferredWidth: w } of row.cells) {
        const span = Math.max(1, gridSpan);
        if (w && col + span <= count) visit(col, span, w.type === "pct" ? w.frac * whole : w.twips);
        if (w?.type === "pct") percent = true;
        col += span;
      }
    }
  };
  each((col, span, width) => {
    if (span === 1) own[col] = Math.max(own[col]!, width);
  });
  const single = own.slice();
  each((col, span, width) => {
    if (span === 1 || single.slice(col, col + span).some((w) => w > 0)) return;
    const part = sum(grid.slice(col, col + span));
    for (let c = col; c < col + span; c++) own[c] = Math.max(own[c]!, (width * grid[c]!) / part);
  });
  let widths = own.map((w, c) => w || grid[c]!);
  const least = margins + 20;
  if (percent) {
    let left = whole;
    const got = widths.map((w) => {
      const part = Math.min(w, left);
      left -= part;
      return part;
    });
    const short = got.map((w, c) => w < widths[c]! - 1 && w < least);
    const lacking = got.map((w, c) => (short[c] ? least - w : 0));
    const give = sum(lacking) / Math.max(1, short.filter((s) => !s).length);
    widths = got.map((w, c) => (short[c] ? least : w <= least ? w : Math.max(least, w - give)));
  } else if (!ir.asWideAsColumns && sum(widths) > whole && whole > count * least) {
    const over = widths.map((w) => Math.max(0, w - least));
    const part = (whole - count * least) / sum(over);
    widths = over.map((w) => least + w * part);
  }
  const scale = ir.asWideAsColumns ? 1 : sum(grid) / sum(widths);
  widths = widths.map((w) => Math.max(1, Math.round(w * scale)));
  return widths.some((w, c) => Math.abs(w - grid[c]!) > sum(grid) * 0.005) ? widths : undefined;
}

/** What Word gives a column that nothing is said about. */
const UNTOLD = 360;

/** The same where the grid is missing or isn't that of the rows: a column ends where the widest of
 *  the cells that end with it does. Nothing if no width is said at all. */
function columnsWithoutGrid({ rows, colWidthsTwips: grid = [], preferredWidthTwips: whole = 9000 }: IRTable, count: number): number[] | undefined {
  const ending = Array.from({ length: count }, (): { start: number; width: number }[] => []);
  for (const row of rows) {
    let start = row.gapBefore ?? 0;
    for (const { gridSpan, preferredWidth: w } of row.cells) {
      const next = start + Math.max(1, gridSpan);
      if (w) ending[next - 1]!.push({ start, width: w.type === "pct" ? w.frac * whole : w.twips });
      start = next;
    }
  }
  if (grid.length === 0 && ending.every((cells) => cells.length === 0)) return undefined;
  const edges = [0];
  ending.forEach((cells, c) => edges.push(cells.reduce((edge, { start, width }) => Math.max(edge, edges[start]! + Math.round(width)), edges[c]! + (cells.length > 0 ? 1 : grid[c] || UNTOLD))));
  return edges.slice(1).map((edge, c) => edge - edges[c]!);
}

export interface ColumnWidths {
  /** In twips. */
  widths: number[];
  /** They are the file's, so what it says about the width of a cell still holds. */
  asRead: boolean;
}

/** The columns of a table in a file, where it has `room` twips to itself. */
export function columnWidths(t: TableBlock, room: number): ColumnWidths {
  const fractions = effectiveFractions(t);
  const mode = t.widthMode ?? "fixed";
  const file = gridOfFile(t);
  const preferred = mode === "fixed" ? t.preferredWidth : undefined;
  const agrees = file?.widths.length === fractions.length && file.widths.every((w, i) => Math.abs(w / sum(file.widths) - fractions[i]!) < 0.0006);
  if (agrees && sizeAsRead(t) && (preferred?.type === "px" || Math.abs(room - file.room) <= 20)) return { widths: file.widths, asRead: true };
  let total = room;
  if (preferred) total = preferred.type === "px" ? preferred.value * TWIPS : (preferred.value / 100) * room;
  else if (file && mode !== "autofitWindow") {
    const was = sum(file.widths);
    // One that filled its place fills it still, on other paper or in a column. Word lets a
    // table stand out by the padding of its cells.
    const filled = Math.abs(was - file.room) <= Math.max(file.room * 0.03, 2 * DEFAULT_CELL_MARGIN.left * TWIPS + 20);
    total = filled && Math.abs(room - file.room) > 20 ? (was * room) / file.room : was;
  }
  if (agrees && Math.abs(total - sum(file.widths)) <= sum(file.widths) * 0.02) return { widths: file.widths, asRead: true };
  return { widths: fractions.map((f) => Math.max(1, Math.round(f * total))), asRead: false };
}

/** Calls `visit` for every table in a story, those in cells too, with the twips it has to
 *  itself. `room` tells that of the outer ones, by the index of their block. */
export function eachTable(blocks: readonly Block[], room: (index: number) => number, visit: (t: TableBlock, room: number) => void): void {
  blocks.forEach((t, index) => {
    if (t.kind !== "table") return;
    const own = room(index);
    visit(t, own);
    if (!t.rows.some((r) => r.cells.some((c) => c.blocks.some((b) => b.kind === "table")))) return;
    const { widths } = columnWidths(t, own);
    const seen = new Set<TableCell>();
    for (const row of buildTableGrid(t).slots)
      for (const slot of row) {
        if (!slot || seen.has(slot.cell)) continue;
        seen.add(slot.cell);
        const { left, right } = slot.cell.margin ?? DEFAULT_CELL_MARGIN;
        const inside = Math.max(100, sum(widths.slice(slot.originCol, slot.originCol + slot.colSpan)) - (left + right) * TWIPS);
        eachTable(slot.cell.blocks, () => inside, visit);
      }
  });
}

/** Between the margins, in twips: how wide a header is. */
export const textWidth = (s: SectionProps): number => (s.pageWidthPx - s.marginPx.left - s.marginPx.right) * TWIPS;

/** How wide a column is, the first one if they differ. */
function columnWidth(s: SectionProps): number {
  const count = Math.max(1, s.columns?.count ?? 1);
  const own = s.columns?.cols;
  if (count === 1 || !s.columns) return textWidth(s);
  return own?.length === count ? own[0]!.widthPx * TWIPS : (textWidth(s) - (count - 1) * s.columns.gapPx * TWIPS) / count;
}

/** The room of the body's blocks, by index. */
export function bodyRoom(doc: Document): (index: number) => number {
  const sections = resolveSections(doc);
  return (index) => columnWidth((sections.find((s) => index <= s.endBlock) ?? sections[sections.length - 1]!).props);
}

/** Whether only the layout knows how wide a table is, because columns differ. */
export function tablesInUnequalColumns(doc: Document): boolean {
  return resolveSections(doc).some(({ props: { columns }, startBlock, endBlock }) =>
    columns?.cols?.length === columns?.count && new Set(columns?.cols?.map((c) => Math.round(c.widthPx))).size > 1 && doc.blocks.slice(startBlock, endBlock + 1).some((b) => b.kind === "table"));
}

const MARGIN = JSON.stringify(DEFAULT_CELL_MARGIN);

/** After reading a file: notes at each table how much room it had. Padding that cells have
 *  anyway isn't noted, or a table would differ from itself after saving and opening. Those in
 *  `asWideAsColumns` get the width of their columns, unless they just fill their room. */
export function keepTableWidths(doc: Document, stories: Iterable<readonly [Block[], SectionProps]>, asWideAsColumns: ReadonlySet<string>): void {
  const keep = (t: TableBlock, room: number): void => {
    if (JSON.stringify(t.defaultCellMargin) === MARGIN) delete t.defaultCellMargin;
    if (t.carried?.[GRID] !== undefined) t.carried = { ...t.carried, [GRID]: t.carried[GRID].replace(/^<w:tblGrid[^>]*>/, `<w:tblGrid w:w="${Math.round(room)}">`) };
    const file = asWideAsColumns.has(t.id) ? gridOfFile(t) : undefined;
    if (file && Math.abs(sum(file.widths) - room) > TWIPS) t.preferredWidth = { type: "px", value: sum(file.widths) / TWIPS };
  };
  eachTable(doc.blocks, bodyRoom(doc), keep);
  for (const [blocks, section] of stories) eachTable(blocks, () => textWidth(section), keep);
}
