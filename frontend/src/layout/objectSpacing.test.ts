// @vitest-environment node
// The room that tables, pictures and equations take. All numbers in pt are measured from
// documents that Word printed (Word for Microsoft 365, compatibility modes 12 and 15).
import { beforeAll, describe, expect, it } from "vitest";
import type { Block, CellBorder, CharStyle, Document, EquationBlock, ImageBlock, ObjectSpacing, Paragraph, ParaStyle, RowProps, ShapeBlock, TableBlock, TableCell } from "@cw/shared";
import { CARRIED_OBJECT, insertedSpacing } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import type { LayoutTree } from "./layoutTree";
import { installMeasureHost } from "../export/shared/measureHost";
import { parseMathml } from "../mathml/parse";

beforeAll(() => installMeasureHost());

const PX = 96 / 72;
const CHAR: CharStyle = { fontFamily: "Calibri, serif", fontSizePx: 11 * PX, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
const PARA: ParaStyle = { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const TEXT = 13.43; // a line of it
let n = 0;
const id = (): string => `b${n++}`;
/** `before` and `after` in pt, as everywhere here. */
const para = (text: string, before = 0, after = 0, style: Partial<ParaStyle> = {}): Paragraph => ({ kind: "paragraph", id: id(), revision: 0, runs: [{ text, style: CHAR }], style: { ...PARA, spaceBeforePx: before * PX, spaceAfterPx: after * PX, ...style } });
const spacing = (before = 0, after = 0, more: Partial<ObjectSpacing> = {}): { spacing: ObjectSpacing } => ({ spacing: { spaceBeforePx: before * PX, spaceAfterPx: after * PX, ...more } });
/** 50 pt high. */
const picture = (more: Partial<ImageBlock> = {}): ImageBlock => ({ kind: "image", id: id(), revision: 0, src: "x", widthPx: 100, heightPx: 50 * PX, align: "left", ...more });
const line = (pt: number, style?: CellBorder["style"]): CellBorder => ({ color: "#000000", widthPx: pt * PX, ...(style ? { style } : {}) });
const all = (b: CellBorder): Partial<TableCell> => ({ borders: { top: b, right: b, bottom: b, left: b } });
const cell = (blocks: Block[], more: Partial<TableCell> = {}): TableCell => ({ id: id(), blocks, ...more });
const table = (rows: TableCell[][], props?: RowProps): TableBlock => ({ kind: "table", id: id(), revision: 0, defaultBorders: {}, colFractions: [0.5, 0.5], rows: rows.map((cells) => ({ cells, ...(props ? { props } : {}) })) });
const rowsOf = (count: number, more: Partial<TableCell> = {}, text = (): Paragraph => para("x")): TableCell[][] => Array.from({ length: count }, () => [cell([text()], more), cell([para("y")], more)]);
const layout = (blocks: Block[], more: Partial<Document> = {}): LayoutTree =>
  createLayoutEngine().layout({ section: { pageWidthPx: 11906 / 15, pageHeightPx: 16838 / 15, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks, ...more });
/** How much the blocks take: from the top of the page to a line of text after them. */
const height = (...blocks: Block[]): number => {
  const last = para("end");
  return (layout([...blocks, last]).pages[0]!.blocks.find((b) => b.blockId === last.id)!.y - 96) / PX;
};
const near = (got: number, word: number, by = 0.16): void => expect(Math.abs(got - word), `${got}, in Word ${word}`).toBeLessThan(by);

describe("a turned picture", () => {
  // 80 by 40 pt, and what Word wrote for how far its corners reach above and below.
  const turned = (rotation: number, above?: number, below = 0): ImageBlock =>
    picture({ widthPx: 80 * PX, heightPx: 40 * PX, rotation, ...(above === undefined ? {} : spacing(0, 0, { effectAbovePx: above * PX, effectBelowPx: below * PX })) });

  it.each([[18, 12, 12.5, 64.5], [40, 22.5, 21.5, 84], [50, 4, 4.5, 88.5], [60, 5.5, 6, 91.5], [90, 0, 0, 80], [135, 22.5, 23, 85.5], [180, 0, 0.5, 40.5], [300, 5.5, 6, 91.5]])("by %d degrees has room for its corners", (rotation, above, below, word) => {
    near(height(turned(rotation, above, below)), word);
    near(height(turned(rotation)), word, 2.5); // Word makes it up to 2.2 pt more than it is
  });

  it("is in the middle of its room", () => {
    const b = turned(90);
    const placed = layout([b]).pages[0]!.blocks.find((x) => x.blockId === b.id)!;
    near((placed.y - 96) / PX, 20);
  });
});

describe("a table", () => {
  it("has no space of its own around it, only that of the paragraphs beside it", () => {
    near(height(para("p"), table(rowsOf(1)), para("p")), 3 * TEXT);
    near(height(para("p", 0, 10), table(rowsOf(1)), para("p", 6)), 3 * TEXT + 16);
  });

  it.each([[0.5, 42.28], [1, 44.2], [1.5, 46.24], [3, 52.24]])("of 3 rows with lines of %d pt has room for all four of them", (pt, word) => near(height(table(rowsOf(3, all(line(pt))))), word));

  it("has room for the thickest line of a row", () => {
    const bottom = { borders: { bottom: line(3) } };
    near(height(table([[cell([para("x")], { borders: { top: line(3) } }), cell([para("y")])]])), 16.36);
    near(height(table([[cell([para("x")], bottom), cell([para("y")])]])), 16.36);
    near(height(table([[cell([para("x")], bottom), cell([para("y")], bottom)], ...rowsOf(1, { borders: { top: line(1) } })])), 29.8);
    near(height(table(rowsOf(2, all(line(0.5, "double"))))), 31.36);
  });

  it.each<[string, number, number, number, number]>([
    ["no margins", 0.75, 0, 0, 42.52],
    ["lower margins", 0.75, 1, 1, 46.96],
    ["higher margins", 0.75, 4, 4, 64.96],
    ["a thick line and lower margins", 3, 1, 1, 53.2],
    ["a thick line and higher margins", 3, 4, 4, 67.24],
    ["only top margins", 3, 4, 0, 55.24],
    ["only bottom margins", 3, 0, 4, 61.24],
  ])("puts lines that only the cells above them have into the top margin: %s", (_, pt, top, bottom, word) =>
    near(height(table(rowsOf(3, { borders: { bottom: line(pt) }, margin: { top: top * PX, right: 0, bottom: bottom * PX, left: 0 } }))), word, 0.3));

  it("adds a line of their own to the top margin", () => {
    const margin = { top: 4 * PX, right: 0, bottom: 4 * PX, left: 0 };
    near(height(table(rowsOf(3, { borders: { top: line(3) }, margin }))), 73.24);
    near(height(table(rowsOf(3, { borders: { top: line(3), bottom: line(3) }, margin }))), 76.24);
  });

  it("adds them to the least height of a row, but not to an exact one", () => {
    const rows = (rule: "atLeast" | "exact", pt: number): number => height(table(rowsOf(3, all(line(pt))), { height: { value: 20 * PX, rule } }));
    near(rows("atLeast", 0.5), 61.96);
    near(rows("atLeast", 3), 71.92);
    near(rows("exact", 0.5), 60.52);
    near(rows("exact", 3), 62.92);
  });

  const margin = (top: number, bottom: number): Partial<TableCell> => ({ margin: { top: top * PX, right: 0, bottom: bottom * PX, left: 0 } });

  it("gives all cells of a row the largest margins that one of them has", () => {
    // In Word with lines of 13.8 pt.
    const word = (pt: number, lines: number): number => pt - lines * (13.8 - TEXT);
    const row = [cell([para("x")], margin(5, 2)), cell([para("y"), para("y")], margin(1, 10))];
    near(height(table([row])), word(42.6, 2));
    const at = layout([table([row])]).pages[0]!.blocks[0]!.table!.rows[0]!.cells.map((c) => (c.blocks[0]!.y - 96) / PX);
    near(at[0]!, 5);
    near(at[1]!, 5);
    // A merged cell gives its own to every row that it reaches into.
    near(height(table([[cell([para("x")], { rowSpan: 2, ...margin(5, 0) }), cell([para("y")])], [cell([para("y")])]])), word(37.7, 2));
    // The line of a cell without margin lies in the margin of the other one.
    near(height(table([[cell([para("x")], margin(3.5, 0)), cell([para("y")], { borders: { top: line(3) }, ...margin(0, 0) })]])), word(17.3, 1));
  });

  it("has its margins outside the least height of a row, and the upper one inside an exact height", () => {
    const rows = (rule: "atLeast" | "exact", pt: number, vAlign?: TableCell["vAlign"]) => table(rowsOf(2, { ...margin(3.5, 2), ...(vAlign ? { vAlign } : {}) }), { height: { value: pt * PX, rule } });
    near(height(rows("atLeast", 60)), 131);
    near(height(rows("atLeast", 18)), 47);
    near(height(rows("exact", 40)), 84);
    const first = (t: TableBlock): number => (layout([t]).pages[0]!.blocks[0]!.table!.rows[0]!.cells[0]!.blocks[0]!.y - 96) / PX;
    near(first(rows("atLeast", 60, "center")), 3.5 + (60 - TEXT) / 2);
    near(first(rows("exact", 40, "bottom")), 40 - TEXT);
  });

  it("has no line inside a merged cell", () => {
    const text = [para("m"), para("m"), para("m")];
    near(height(table([[cell(text, { rowSpan: 2, ...all(line(0.5)) }), cell([para("y")], all(line(0.5)))], [cell([para("y")], all(line(0.5)))]])), 41.2);
  });

  it("begins its text below the line, and paints the line in the middle of its room", () => {
    const placed = layout([table(rowsOf(2, all(line(3))))]).pages[0]!.blocks[0]!.table!;
    const [first, second] = placed.rows.map((r) => r.cells[0]!);
    near((first!.blocks[0]!.y - 96) / PX, 3);
    near((first!.y - 96) / PX, 1.5);
    near((second!.y - 96) / PX, 3 + TEXT + 1.5);
    expect(first!.y + first!.height).toBeCloseTo(second!.y, 5);
  });

  it("in a cell needs no room for the empty paragraph that has to follow it", () => {
    const inner = (): TableBlock => table(rowsOf(1, all(line(0.5))));
    near(height(table([[cell([inner(), para("")], all(line(0.5))), cell([para("y")], all(line(0.5)))]])), 15.4);
    near(height(table([[cell([inner(), para("text")]), cell([para("y")])]])), 2 * TEXT + 1);
  });

  it.each<[string, () => TableCell[][], number]>([
    ["no lines", () => rowsOf(130), 51],
    ["lines of 0 pt, which are drawn but take no room", () => rowsOf(130, all(line(0))), 51],
    ["lines of 0.25 pt", () => rowsOf(130, all(line(0.25))), 51],
    ["double lines of 0.25 pt", () => rowsOf(130, all(line(0.25, "double"))), 49],
    ["lines of 0.5 pt", () => rowsOf(130, all(line(0.5))), 50],
    ["lines of 4 pt, the last one too", () => rowsOf(130, all(line(4))), 39],
    ["lines of 6 pt", () => rowsOf(130, all(line(6))), 35],
    ["double line spacing, which counts in full", () => rowsOf(130, {}, () => para("x", 0, 0, { lineHeight: 2 })), 25],
    ["space after, which counts in full", () => rowsOf(130, {}, () => para("x", 0, 20)), 20],
  ])("over several pages with %s", (_, rows, perPage) => {
    const t = table(rows());
    const counts = layout([t]).pages.map((p) => p.blocks[0]!.table!.rows.length);
    expect(counts.slice(0, 2)).toEqual([perPage, perPage]);
    expect(counts.reduce((a, b) => a + b)).toBe(130);
  });

  it("repeats its header without another line", () => {
    const rows = rowsOf(130, all(line(3)));
    const t = table(rows);
    t.rows[0]!.props = { repeatHeader: true };
    const pages = layout([t]).pages.map((p) => p.blocks.map((b) => b.table!.rows.length));
    expect(pages.slice(0, 3)).toEqual([[42], [1, 41], [1, 41]]);
  });

  it("comes to an end with margins that fill a page", () => {
    for (const margin of [{ top: 2000, right: 0, bottom: 0, left: 0 }, { top: 0, right: 0, bottom: 2000, left: 0 }]) {
      const tall = table([[cell([para("x")], { margin })]], { height: { value: 3000, rule: "atLeast" } });
      expect(layout([tall, para("end")]).pages.length).toBeLessThan(5);
    }
  });

  it("divides a row that is taller than a page, with a line at both ends", () => {
    const t = table([[cell(Array.from({ length: 130 }, () => para("x")), all(line(4))), cell([para("y")], all(line(4)))]]);
    const tree = layout([t]);
    const parts = tree.pages.map((p) => p.blocks[0]!.table!.rows[0]!.cells[0]!);
    expect(parts.flatMap((c) => c.blocks).length).toBe(130);
    for (const c of parts) {
      const last = c.blocks.at(-1)!;
      expect(last.y + last.lines.at(-1)!.y + last.lines.at(-1)!.height).toBeLessThan(c.y + c.height);
      expect(c.y + c.height + 2 * PX).toBeLessThan(tree.pages[0]!.heightPx - 96 + 0.6);
    }
  });
});

describe("a picture on a line of its own", () => {
  it("takes its height and no more", () => {
    near(height(picture()), 49.96);
    near(height(para("p"), picture(), picture(), para("p")), 2 * TEXT + 100);
  });

  it("shares the space with its neighbours as a paragraph does: the larger of the two", () => {
    near(height(picture(spacing(6, 6))), 61.96);
    near(height(para("p", 0, 10), picture(spacing(12))), 75.4);
    near(height(para("p", 0, 10), picture(spacing(6))), 73.36);
    near(height(picture(spacing(0, 10)), para("p", 6)), 73.36);
  });

  it("adds both where the document says so", () => {
    const last = para("end");
    const tree = layout([para("p", 0, 10), picture(spacing(12)), last], { sumParagraphSpacing: true });
    near((tree.pages[0]!.blocks.at(-1)!.y - 96) / PX, TEXT + 72);
  });

  it.each<[string, Partial<ObjectSpacing>, number]>([
    ["times 1.15", { lineHeight: 1.15 }, 52],
    ["times 1.5", { lineHeight: 1.5 }, 56.68],
    ["times 1.5 in 24 pt", { lineHeight: 1.5, fontFamily: "Calibri", fontSizePx: 24 * PX }, 64.6],
    ["exactly 14 pt", { lineRule: "exact", lineHeightPx: 14 * PX }, 13.96],
    ["exactly 70 pt", { lineRule: "exact", lineHeightPx: 70 * PX }, 70],
    ["at least 14 pt", { lineRule: "atLeast", lineHeightPx: 14 * PX }, 50],
    ["at least 70 pt", { lineRule: "atLeast", lineHeightPx: 70 * PX }, 70],
  ])("with a line spacing of %s", (_, more, word) => near(height(picture(spacing(0, 0, more))), word));

  it.each<[string, number, Partial<ObjectSpacing>, number]>([
    ["3 pt", 3, {}, 13.36],
    ["12 pt", 12, {}, 13.36],
    ["16 pt", 16, {}, 16],
    ["3 pt in 24 pt", 3, { fontFamily: "Calibri", fontSizePx: 24 * PX }, 29.2],
    ["12 pt times 1.5", 12, { lineHeight: 1.5 }, 20.08],
    ["12 pt times 2 in 24 pt", 12, { lineHeight: 2, fontFamily: "Calibri", fontSizePx: 24 * PX }, 58.6],
    ["3 pt, at least 20 pt", 3, { lineRule: "atLeast", lineHeightPx: 20 * PX }, 20],
  ])("has a line as high as one of text at least, with the picture at its bottom: %s", (_, pt, more, word) => {
    const small = picture({ heightPx: pt * PX, ...spacing(0, 0, more) });
    near(height(small), word);
    const placed = layout([small]).pages[0]!.blocks[0]!;
    const under = more.lineHeight ? word / more.lineHeight : word;
    near((placed.y - 96) / PX + pt, under);
  });

  it.each<[string, number, number, number, number]>([["above", 5, 0, 44.92, 5], ["below", 0, 5, 44.92, 0], ["on both sides", 4, 6, 49.96, 4]])("has room for what is drawn beyond it %s", (_, over, under, word, begins) => {
    const outlined = picture({ heightPx: 40 * PX, ...spacing(0, 0, { effectAbovePx: over * PX, effectBelowPx: under * PX }) });
    near(height(outlined), word);
    near((layout([outlined]).pages[0]!.blocks[0]!.y - 96) / PX, begins);
  });

  it("is cut off by an exact height that is lower, and stands on the bottom of a higher one", () => {
    const at = (pt: number, rule: "exact" | "atLeast") => layout([picture(spacing(0, 0, { lineRule: rule, lineHeightPx: pt * PX }))]).pages[0]!.blocks[0]!;
    expect(at(14, "exact").image!.clip).toMatchObject({ y: 96, height: expect.closeTo(14 * PX, 6) });
    expect(at(70, "atLeast").image!.clip).toBeUndefined();
    near((at(70, "atLeast").y - 96) / PX, 20);
  });

  it("counts like that in a cell and in a header too", () => {
    near(height(table([[cell([picture()]), cell([para("y")])]])), 49.96);
    near(height(table([[cell([picture(spacing(6, 6))]), cell([para("y")])]])), 61.96);
    near(height(table([[cell([picture(), para("p")]), cell([para("y")])]])), 63.4);
    const band = [picture(spacing(6, 6)), para("under it")];
    const tree = createLayoutEngine().layout({ section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 200, right: 96, bottom: 96, left: 96 }, header: band }, blocks: [para("p")] });
    const [top, under] = tree.pages[0]!.header!;
    near((under!.y - top!.y) / PX, 56);
  });

  it("floats without moving the text beside it", () => {
    for (const block of [picture({ wrap: "square", ...spacing(20, 20) }), { kind: "shape", id: id(), revision: 0, geometry: { preset: "rect" }, widthPx: 100, heightPx: 50, align: "left", wrap: "square" } satisfies ShapeBlock]) {
      const p = para("beside");
      const [float, text] = layout([block, p]).pages[0]!.blocks;
      expect([float!.y, text!.y]).toEqual([96, 96]);
    }
  });

  it("fits on a page where only its line spacing doesn't", () => {
    const pages = layout(Array.from({ length: 40 }, () => [para("x"), picture(spacing(0, 0, { lineHeight: 3 }))]).flat()).pages;
    expect(pages[0]!.blocks.length).toBe(16);
    const after = layout(Array.from({ length: 40 }, () => [para("x"), picture(spacing(0, 30))]).flat()).pages;
    expect([after[0]!.blocks.length, after[1]!.blocks[0]!.image !== undefined]).toEqual([15, true]);
  });

  it("gets the spacing of the paragraph that it is put in at, but isn't cut off by it", () => {
    const at = (style: Partial<ParaStyle>): ObjectSpacing | undefined => insertedSpacing(para("p", 0, 0, style)).spacing;
    expect(at({})).toBeUndefined();
    expect(at({ spaceAfterPx: 8, lineHeight: 1.5 })).toEqual({ spaceBeforePx: 0, spaceAfterPx: 8, lineHeight: 1.5, fontFamily: CHAR.fontFamily, fontSizePx: CHAR.fontSizePx });
    expect(at({ lineRule: "atLeast", lineHeightPx: 30 })).toMatchObject({ lineRule: "atLeast", lineHeightPx: 30 });
    expect(at({ lineRule: "exact", lineHeightPx: 14 })).toBeUndefined();
  });
});

describe("other objects", () => {
  const equation = (more: Partial<EquationBlock> = {}): EquationBlock => ({ kind: "equation", id: id(), revision: 0, equation: { ...parseMathml("<math><mi>x</mi><mo>=</mo><mn>1</mn></math>"), display: true }, scale: 8 / 11, ...more });

  it("an equation has a line as high as Word's, and its paragraph's spacing", () => {
    near(height(equation()), 14.08, 0.25);
    near(height(equation(spacing(6, 8))), 28, 0.3);
    near(height(equation(spacing(0, 0, { lineHeight: 1.5 }))), 21.04, 0.4);
  });

  it("a chart that is kept has the spacing of a picture, and a block of the host a fixed one", () => {
    const custom = (customType: string, more = {}): number => height({ kind: "custom", id: id(), revision: 0, customType, data: {}, ...more });
    near(custom(CARRIED_OBJECT, spacing(6, 6)), custom(CARRIED_OBJECT) + 12);
    near(custom("host:unknown", spacing(6, 6)), custom("host:unknown"));
    near(custom("host:unknown"), 21 + 18);
  });
});
