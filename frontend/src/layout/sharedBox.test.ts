// Neighbouring paragraphs with the same borders or a fill, as Word 365 draws them: one box.
import "./test-canvas-setup";

import { describe, expect, it } from "vitest";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type Block, type Document, type Paragraph, type ParaStyle, type SectionProps } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import type { Page, PlacedBlock } from "./layoutTree";
import { paraDecorBox } from "../paint/paintStyle";

let n = 0;
const para = (style: Partial<ParaStyle> = {}, text = "text", id = `p${n++}`): Paragraph => ({
  kind: "paragraph", id, revision: 0, runs: [{ text, style: { ...DEFAULT_CHAR_STYLE } }],
  style: { ...DEFAULT_PARA_STYLE, lineHeight: 1, lineHeightPx: 20, lineRule: "exact", spaceBeforePx: 0, spaceAfterPx: 0, ...style },
});
const SECTION: SectionProps = { pageWidthPx: 600, pageHeightPx: 500, marginPx: { top: 50, right: 50, bottom: 50, left: 50 } };
const pagesOf = (blocks: Block[], section: Partial<SectionProps> = {}): Page[] =>
  createLayoutEngine().layout({ version: 1, id: "d", section: { ...SECTION, ...section }, blocks } as unknown as Document).pages;
const line = { color: "#ff0000", widthPx: 1, spacePx: 2 };
const all = { top: line, right: line, bottom: line, left: line };
const spaced = { spaceBeforePx: 12, spaceAfterPx: 8 };
/** Which horizontal lines a paragraph has, and where its box begins and ends. */
const boxOf = (b: PlacedBlock): [string, number, number] => {
  const { borders } = b.paraDecor!;
  const { y, height } = paraDecorBox(b.x, b.y, b.paraDecor!);
  return [`${borders?.top ? "top " : ""}${borders?.bottom ? "bottom" : ""}`.trim(), y - 50, y + height - 50];
};
const boxes = (blocks: Block[]): [string, number, number][] => pagesOf(blocks)[0]!.blocks.filter((b) => b.paraDecor).map(boxOf);

describe("neighbours with the same borders", () => {
  it("are in one box, with the space between them", () => {
    expect(boxes([para({ borders: all, ...spaced }), para({ borders: all, ...spaced }), para({ borders: all, ...spaced })])).toEqual([
      ["top", 12, 12 + 3 + 20 + 8], ["", 43, 43 + 12 + 20 + 8], ["bottom", 83, 83 + 12 + 20 + 3],
    ]);
  });

  it("have the line for between them, if there is one", () => {
    const borders = { ...all, between: { ...line, color: "#0000ff" } };
    const [first, second] = pagesOf([para({ borders }), para({ borders })])[0]!.blocks;
    expect([boxOf(first!), boxOf(second!)]).toEqual([["top", 0, 3 + 20 + 2], ["top bottom", 25, 25 + 3 + 20 + 3]]);
    expect(second!.paraDecor!.borders!.top!.color).toBe("#0000ff");
    expect(boxes([para({ borders })])).toEqual([["top bottom", 0, 26]]);
  });

  it("have a box each when a border or an edge differs, but not for another first line", () => {
    const apart = [["top bottom", 0, 26], ["top bottom", 26, 52]];
    expect(boxes([para({ borders: all }), para({ borders: { ...all, top: { ...line, color: "#00aa00" } } })])).toEqual(apart);
    expect(boxes([para({ borders: all }), para({ borders: all, indentLeftPx: 30 })])).toEqual(apart);
    expect(boxes([para({ borders: all }), para({ borders: all, indentRightPx: 30 })])).toEqual(apart);
    expect(boxes([para({ borders: all }), para(), para({ borders: all })])).toEqual([apart[0], ["top bottom", 46, 72]]);
    const joined = [["top", 0, 23], ["bottom", 23, 46]];
    expect(boxes([para({ borders: all }), para({ borders: all, indentFirstLinePx: 30 })])).toEqual(joined);
    expect(boxes([para({ borders: all }), para({ borders: all, indentLeftPx: 30, indentFirstLinePx: -30 })])).toEqual(joined);
  });

  it("keep a fill of their own, which has no gaps", () => {
    const blocks = pagesOf([para({ shading: "#ffff00", ...spaced }), para({ shading: "#00ffff", ...spaced }), para({ shading: "#00ffff", indentLeftPx: 30, ...spaced })])[0]!.blocks;
    expect(blocks.map((b) => b.paraDecor!.shading)).toEqual(["#ffff00", "#00ffff", "#00ffff"]);
    expect(blocks.map(boxOf)).toEqual([["", 12, 40], ["", 40, 72], ["", 92, 112]]);
  });

  it("leave the box open where it goes on, on the next page", () => {
    const filler = para({ lineHeightPx: 370 });
    const [one, two] = pagesOf([filler, para({ borders: all, ...spaced, spaceBeforePx: 0 }), para({ borders: all, ...spaced })]);
    expect(boxOf(one!.blocks[1]!)).toEqual(["top", 370, 370 + 3 + 20 + 8]);
    expect(boxOf(two!.blocks[0]!)).toEqual(["bottom", 0, 23]);
    const long = pagesOf([para({ borders: all }, "word ".repeat(1200))]);
    expect(long.length).toBeGreaterThan(2);
    expect(long.map((p) => boxOf(p.blocks[0]!)[0])).toEqual(["top", ...long.slice(2).map(() => ""), "bottom"]);
  });

  it("are in one box in cells and headers too, and the row is as tall as that", () => {
    const boxed = () => [para({ borders: all, ...spaced }), para({ borders: all, ...spaced })];
    const cell = { colSpan: 1, blocks: boxed(), margin: { top: 0, right: 0, bottom: 0, left: 0 } };
    const table = { kind: "table", id: "t", revision: 0, colFractions: [1], rows: [{ cells: [cell] }] } as unknown as Block;
    const [page] = pagesOf([table], { header: boxed() });
    const placed = page!.blocks[0]!.table!;
    expect(placed.rows[0]!.cells[0]!.blocks.map((b) => boxOf(b)[0])).toEqual(["top", "bottom"]);
    expect(placed.height).toBe(12 + 3 + 20 + 8 + 12 + 20 + 3 + 8);
    expect(page!.header!.map((b) => boxOf(b)[0])).toEqual(["top", "bottom"]);
  });
});

describe("a paragraph of a header", () => {
  it("wraps within its indents", () => {
    const [page] = pagesOf([para()], { header: [para({ indentLeftPx: 100, indentRightPx: 150 }, "word ".repeat(40))] });
    const b = page!.header![0]!;
    expect(b.x).toBe(150);
    expect(b.lines.length).toBeGreaterThan(1);
    for (const l of b.lines) for (const f of l.fragments) expect(b.x + f.x + f.width).toBeLessThanOrEqual(600 - 50 - 150 + 8);
  });
});
