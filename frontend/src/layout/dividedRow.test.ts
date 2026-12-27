// A row that goes on on the next page is used like any other: caret, clicks, selection, edges.
import "./test-canvas-setup";

import { describe, expect, it } from "vitest";
import type { CharStyle, Document, Paragraph, ParaStyle, TableBlock } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import { caretRect, cellRangeRects, hitTest, hitTestCell, hitTestRowBoundary, positionOnAdjacentLine, selectionRects } from "./geometry";

const CHAR: CharStyle = { fontFamily: "Georgia, serif", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
const PARA: ParaStyle = { align: "left", lineHeight: 1, lineRule: "exact", lineHeightPx: 20, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
/** Each line holds one word of so many letters, and the space after it. */
const WORD = 24;
const LINE = WORD + 1;
const para = (id: string, lines: number): Paragraph => ({ kind: "paragraph", id, revision: 0, style: PARA, runs: [{ text: Array.from({ length: lines }, () => "w".repeat(WORD)).join(" "), style: CHAR }] });

describe("a divided row", () => {
  const row = (id: string, a: number, b: number) => ({ cells: [{ id: `${id}a`, blocks: [para(`${id}A`, a)] }, { id: `${id}b`, blocks: [para(`${id}B`, b)] }] });
  // 43 lines have room on a page; the second row begins below the 36th.
  const table: TableBlock = { kind: "table", id: "t", revision: 0, rows: [row("1", 1, 1), row("2", 12, 10), row("3", 1, 1)] };
  const doc: Document = { section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks: [...Array.from({ length: 35 }, (_, i) => para(`p${i}`, 1)), table, para("after", 1)] };
  const tree = createLayoutEngine().layout(doc);
  const parts = tree.pages.flatMap((p) => p.blocks.filter((b) => b.table).map((b) => ({ page: p.index, first: b.firstLineIndex, rows: b.table!.rows })));
  const [upper, lower] = [parts[0]!.rows[1]!, parts[1]!.rows[0]!];
  const linesOn = (page: number, id: string): number => parts.filter((p) => p.page === page).flatMap((p) => p.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks))).filter((b) => b.blockId === id).reduce((n, b) => n + b.lines.length, 0);

  it("is on both pages", () => {
    expect(parts.map((p) => [p.page, p.first, p.rows.length])).toEqual([[0, 0, 2], [1, 1, 2]]);
    expect([linesOn(0, "2A"), linesOn(1, "2A"), linesOn(0, "2B"), linesOn(1, "2B")]).toEqual([7, 5, 7, 3]);
  });

  it.each(["2A", "2B"])("%s: every place of the caret is found again by a click", (id) => {
    const length = (linesOn(0, id) + linesOn(1, id)) * LINE - 1;
    for (let offset = 0; offset <= length; offset++) {
      const at = caretRect(tree, { blockId: id, offset })!;
      expect(at.pageIndex, `${offset}`).toBe(offset < linesOn(0, id) * LINE ? 0 : 1);
      expect(hitTest(tree, at.pageIndex, at.x - 0.5, at.y + at.height / 2)).toMatchObject({ blockId: id, offset });
    }
  });

  it.each(["2A", "2B"])("%s: the arrows go from its last line here to its first there, and back", (id) => {
    const last = { blockId: id, offset: (linesOn(0, id) - 1) * LINE + 2 };
    const x = caretRect(tree, last)!.x;
    const next = positionOnAdjacentLine(tree, last, "down", x)!;
    expect(next.position).toEqual({ blockId: id, offset: last.offset + LINE });
    expect(positionOnAdjacentLine(tree, next.position, "up", x)!.position).toEqual(last);
  });

  it("text and cells are marked on both pages", () => {
    const text = selectionRects(tree, { anchor: { blockId: "2A", offset: LINE * 5 }, focus: { blockId: "2A", offset: LINE * 9 } });
    expect(text.map((r) => r.pageIndex)).toEqual([0, 0, 1, 1]);
    const cells = cellRangeRects(tree, "t", 1, 0, 1, 1);
    expect(cells.map((r) => [r.pageIndex, r.y, r.height])).toEqual([[0, upper.y, upper.height], [1, lower.y, lower.height]]);
    for (const [page, r] of [[0, upper], [1, lower]] as const) expect(hitTestCell(tree, page, r.cells[1]!.x + 5, r.y + 5)).toEqual({ tableId: "t", row: 1, col: 1 });
  });

  it("has its edge where it ends, and its whole height", () => {
    const x = upper.cells[0]!.x + 40;
    expect(hitTestRowBoundary(tree, 0, x, upper.y + upper.height)).toBeNull();
    expect(hitTestRowBoundary(tree, 0, x, upper.y)).toMatchObject({ rowIndex: 0 });
    const hit = hitTestRowBoundary(tree, 1, x, lower.y + lower.height)!;
    expect([hit.rowIndex, hit.y - hit.rowTop]).toEqual([1, upper.height + lower.height]);
    expect(hitTestRowBoundary(tree, 1, x, lower.y + lower.height + parts[1]!.rows[1]!.height)).toMatchObject({ rowIndex: 2, rowTop: parts[1]!.rows[1]!.y });
  });

  it("the edge of a header that is repeated is on every page", () => {
    const header = { ...table.rows[0]!, props: { repeatHeader: true } };
    const pages = createLayoutEngine().layout({ ...doc, blocks: doc.blocks.map((b) => (b === table ? { ...table, rows: [header, ...table.rows.slice(1)] } : b)) });
    for (const page of [0, 1]) {
      const top = pages.pages[page]!.blocks.find((b) => b.table)!.table!.rows[0]!;
      expect(hitTestRowBoundary(pages, page, top.cells[0]!.x + 40, top.y + top.height)).toMatchObject({ rowIndex: 0, rowTop: top.y });
    }
  });
});
