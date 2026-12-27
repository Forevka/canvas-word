// The space between paragraphs, as measured in Word 365 (modes 11 to 15).
import "./test-canvas-setup";

import { describe, expect, it } from "vitest";
import { AUTO_PARA_SPACING_PX, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type Block, type Document, type Paragraph, type ParaStyle, type SectionProps } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import type { Page } from "./layoutTree";

const LINE = 20;
let n = 0;
const para = (before = 0, after = 0, style: Partial<ParaStyle> = {}): Paragraph => ({
  kind: "paragraph", id: `p${n++}`, revision: 0, runs: [{ text: "text", style: { ...DEFAULT_CHAR_STYLE } }],
  style: { ...DEFAULT_PARA_STYLE, lineHeight: 1, lineHeightPx: LINE, lineRule: "exact", spaceBeforePx: before, spaceAfterPx: after, ...style },
});
const auto = (style: Partial<ParaStyle> = {}): Paragraph =>
  para(AUTO_PARA_SPACING_PX, AUTO_PARA_SPACING_PX, { spaceBeforeAuto: true, spaceAfterAuto: true, ...style });
const SECTION: SectionProps = { pageWidthPx: 600, pageHeightPx: 500, marginPx: { top: 50, right: 50, bottom: 50, left: 50 } };
const pagesOf = (blocks: Block[], more: Partial<Document> = {}): Page[] =>
  createLayoutEngine().layout({ section: SECTION, blocks, ...more } as Document).pages;
/** The space over each paragraph: from the top of the page, or from the line above. */
const over = (blocks: { y: number }[], top: number): number[] =>
  blocks.map((b, i) => Math.round((b.y - (i > 0 ? blocks[i - 1]!.y + LINE : top)) * 100) / 100);
const spaces = (blocks: Block[], more: Partial<Document> = {}): number[][] => pagesOf(blocks, more).map((p) => over(p.blocks, 50));
const cell = (blocks: Block[]): Block =>
  ({ kind: "table", id: `t${n++}`, revision: 0, colFractions: [1], rows: [{ cells: [{ colSpan: 1, blocks, margin: { top: 0, right: 0, bottom: 0, left: 0 } }] }] }) as unknown as Block;
const inCell = (blocks: Block[]): { over: number[]; height: number } => {
  const { table, y } = pagesOf([cell(blocks)])[0]!.blocks[0]!;
  return { over: over(table!.rows[0]!.cells[0]!.blocks, y), height: table!.height };
};
const mode = (val: string): Partial<Document> => ({ compatSettings: [{ name: "compatibilityMode", uri: "", val }] });
const AUTO = 18.67; // 14 pt

describe("the space between two paragraphs", () => {
  it("is the larger of the two", () => {
    expect(spaces([para(10, 12), para(20, 12), para(8, 30), para(0, 0), para(40)])).toEqual([[10, 20, 12, 30, 40]]);
  });

  it("is both where the document says so", () => {
    expect(spaces([para(10, 12), para(20, 12), para(8)], { sumParagraphSpacing: true })).toEqual([[10, 32, 20]]);
  });

  it("is the same in cells, headers and notes, and nothing is left out beside a table", () => {
    expect(inCell([para(10, 12), para(20, 5), para(3, 8)])).toEqual({ over: [10, 20, 5], height: 10 + 20 + 5 + 8 + 3 * LINE });
    const [page] = pagesOf([para()], { section: { ...SECTION, header: [para(0, 12), para(20, 5)] } });
    expect(over(page!.header!, page!.header![0]!.y)).toEqual([0, 20]);
    const note = (id: string): Paragraph => ({ ...para(), runs: [{ text: "1", style: { ...DEFAULT_CHAR_STYLE, footnoteRef: id } }] });
    const [noted] = pagesOf([note("a"), note("b")], { footnotes: { a: [para(0, 12), para(20, 12)], b: [para(20, 6)] } });
    const notes = noted!.blocks.slice(2);
    expect(over(notes, notes[0]!.y)).toEqual([0, 20, 20]);
    expect(notes[2]!.y + LINE + 6).toBeCloseTo(450);
    const table = cell([para()]);
    const [a, t, b] = pagesOf([para(0, 12), table, para(20)])[0]!.blocks;
    const [a0, t0, b0] = pagesOf([para(), { ...table, id: "u" } as Block, para()])[0]!.blocks;
    expect([t!.y - a!.y - (t0!.y - a0!.y), b!.y - t!.y - (b0!.y - t0!.y)]).toEqual([12, 20]);
  });

  it("goes past a picture that floats", () => {
    const picture = { kind: "image", id: "i", revision: 0, src: "", widthPx: 10, heightPx: 10, align: "left", anchor: { offsetXPx: 0, offsetYPx: 0, behind: true } } as unknown as Block;
    const { blocks } = pagesOf([para(0, 12), picture, para(20)])[0]!;
    const text = blocks.filter((b) => !b.image);
    expect(over(text, 50)).toEqual([0, 20]);
  });

  it("lets a paragraph stay on the page that the sum would not", () => {
    const filler = (): Paragraph => para(0, 0, { lineHeightPx: 340 });
    expect(pagesOf([filler(), para(0, 20), para(20)])).toHaveLength(1);
    expect(pagesOf([filler(), para(0, 20), para(20)], { sumParagraphSpacing: true })).toHaveLength(2);
  });
});

describe("contextual spacing", () => {
  it("takes away a paragraph's own side only, and what is above still covers the space before", () => {
    const tight = { contextualSpacing: true };
    expect(spaces([para(0, 12), para(10, 20, tight), para(30, 0)])).toEqual([[0, 12, 10]]);
    expect(spaces([para(0, 12), para(10, 20, tight)])).toEqual([[0, 12]]);
    expect(inCell([para(9, 9, tight), para(9, 9, tight)])).toEqual({ over: [9, 0], height: 2 * LINE + 18 });
  });
});

describe("a paragraph that begins a page", () => {
  const breaks = { pageBreakBefore: true };
  it("has no space above it in Word 2013 and later, and what the one before leaves in older ones", () => {
    expect(spaces([para(0, 12), para(40, 0, breaks)], mode("15"))).toEqual([[0], [0]]);
    for (const older of ["11", "12", "14"]) expect(spaces([para(0, 12), para(40, 0, breaks)], mode(older))).toEqual([[0], [28]]);
    expect(spaces([para(0, 12), para(40, 0, breaks)])).toEqual([[0], [28]]);
  });

  it("keeps it at the start of the document", () => {
    expect(spaces([para(40, 0, breaks)], mode("15"))).toEqual([[40]]);
  });
});

describe("automatic space", () => {
  it("is 14 pt, and nothing at the start of the document or a cell and at the end of a cell", () => {
    expect(spaces([auto(), auto(), para(30, 10), auto()])).toEqual([[0, AUTO, 30, AUTO]]);
    const { over: spaced, height } = inCell([auto(), auto()]);
    expect(spaced).toEqual([0, AUTO]);
    expect(height).toBeCloseTo(2 * LINE + (14 * 96) / 72);
  });

  it("is nothing between the items of a list", () => {
    const item = { list: { listId: "l", level: 0 } };
    expect(spaces([para(), auto(item), auto(item), para(5, 5, item), auto()])).toEqual([[0, AUTO, 0, 5, AUTO]]);
  });

  it("gives way to a space that was set since, and to the document's setting", () => {
    expect(spaces([para(), auto({ spaceBeforePx: 40 })])).toEqual([[0, 40]]);
    expect(spaces([para(), para(5, 7, { spaceBeforeAuto: true, spaceAfterAuto: true }), para()], { sumParagraphSpacing: true })).toEqual([[0, 5, 7]]);
  });
});
