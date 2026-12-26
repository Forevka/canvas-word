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

/** Column-sizing strategy (w:tblLayout + w:tblW). Conservative mapping: a table is autofit ONLY
 *  when it explicitly declares so (w:tblLayout type="autofit", or a percentage w:tblW). An absent
 *  layout with auto/dxa width keeps the historical fixed-proportional behavior, so existing
 *  imports never shift. */
export function tableSize(layout: XmlNode | undefined, tblW: XmlNode | undefined): Pick<IRTable, "widthMode" | "preferredWidthTwips" | "preferredWidthPct"> {
  const layoutType = layout && attr(layout, "w:type");
  const type = tblW && attr(tblW, "w:type");
  const width = numAttr(tblW, "w:w") ?? 0;
  const isPct = type === "pct" && width > 0;
  if (layoutType === "autofit") return { widthMode: isPct ? "autofitWindow" : "autofitContents" };
  if (layoutType !== "fixed" && isPct) return { widthMode: "autofitWindow" };
  // A fixed-layout table can still carry an explicit preferred TOTAL width: absolute (dxa), or a
  // percentage when the layout is explicitly fixed.
  if (type === "dxa" && width > 0) return { preferredWidthTwips: width };
  return isPct ? { preferredWidthPct: width / 50 } : {};
}

/** Whether what the file said about the width of the whole table is still so. The model doesn't
 *  tell a table that is exactly so wide from one that only would like to be. */
export function sizeAsRead(t: TableBlock): boolean {
  const layout = kept(t, "w:tblLayout");
  if (!layout) return false;
  const { widthMode = "fixed", preferredWidthTwips: twips, preferredWidthPct: pct } = tableSize(layout, kept(t, "w:tblW"));
  const now = t.preferredWidth;
  const same = twips ? now?.type === "px" && now.value === round2(twipsToPx(twips)) : pct ? now?.type === "pct" && now.value === pct : !now;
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
 *  anyway isn't noted, or a table would differ from itself after saving and opening. */
export function keepTableWidths(doc: Document, stories: Iterable<readonly [Block[], SectionProps]>): void {
  const keep = (t: TableBlock, room: number): void => {
    if (JSON.stringify(t.defaultCellMargin) === MARGIN) delete t.defaultCellMargin;
    if (t.carried?.[GRID] !== undefined) t.carried = { ...t.carried, [GRID]: t.carried[GRID].replace(/^<w:tblGrid[^>]*>/, `<w:tblGrid w:w="${Math.round(room)}">`) };
  };
  eachTable(doc.blocks, bodyRoom(doc), keep);
  for (const [blocks, section] of stories) eachTable(blocks, () => textWidth(section), keep);
}
