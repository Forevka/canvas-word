// @vitest-environment node
// Where pages and columns end and begin: page breaks, headers and footers, the space at the top
// of a column. The numbers of lines and the places in pt are those of documents that Word
// printed (Word for Microsoft 365).
import { beforeAll, describe, expect, it } from "vitest";
import type { Block, CharStyle, Document, ImageBlock, Paragraph, ParaStyle, SectionProps, TableBlock } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import type { LayoutTree } from "./layoutTree";
import { installMeasureHost } from "../export/shared/measureHost";

beforeAll(() => installMeasureHost());

const PX = 96 / 72;
const CHAR: CharStyle = { fontFamily: "Calibri, serif", fontSizePx: 14.67, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
const PARA: ParaStyle = { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const A4: SectionProps = { pageWidthPx: 11906 / 15, pageHeightPx: 16838 / 15, marginPx: { top: 96, right: 96, bottom: 96, left: 96 }, headerDistancePx: 708 / 15, footerDistancePx: 708 / 15 };
let n = 0;
/** `before` and `after` in pt. */
const para = (text: string, before = 0, after = 0, style: Partial<ParaStyle> = {}): Paragraph => ({ kind: "paragraph", id: `b${n++}`, revision: 0, runs: [{ text, style: CHAR }], style: { ...PARA, spaceBeforePx: before * PX, spaceAfterPx: after * PX, ...style } });
const lines = (count: number, before = 0, after = 0): Paragraph[] => Array.from({ length: count }, () => para("L", before, after));
const pageBreak = (kind: "line" | "end" = "line", before = 0, after = 0): Paragraph => para("", before, after, { pageBreakBefore: true, pageBreakOnly: kind });
const layout = (blocks: Block[], more: Partial<SectionProps> = {}): LayoutTree => createLayoutEngine().layout({ section: { ...A4, ...more }, blocks, compatSettings: [{ name: "compatibilityMode", uri: "", val: "15" }] } as Document);
/** The lines of text on each page. */
const counts = (tree: LayoutTree): number[] => tree.pages.map((p) => p.blocks.flatMap((b) => b.lines).filter((l) => l.fragments.some((f) => f.text === "L")).length);
/** Where the first text of a page begins, in pt from the margin. */
const top = (tree: LayoutTree, page: number): number => (tree.pages[page]!.blocks.find((b) => b.lines.some((l) => l.fragments.length > 0))!.y - 96) / PX;

describe("an empty paragraph that ends a section", () => {
  const end = (text = "", type: "nextPage" | "continuous" = "nextPage"): Paragraph => para(text, 0, 0, { sectionBreak: { type, props: {} } });

  it("gets no page of its own when the page before it is full", () => {
    const table: TableBlock = { kind: "table", id: "t", revision: 0, defaultBorders: {}, colFractions: [1], rows: Array.from({ length: 51 }, (_, i) => ({ cells: [{ id: `c${i}`, blocks: lines(1) }] })) };
    for (const text of ["", " "]) {
      expect(counts(layout([...lines(51), end(text), ...lines(3)]))).toEqual([51, 3]);
      expect(layout([table, end(text), ...lines(3)]).pages.length).toBe(2);
    }
    expect(counts(layout([...lines(49), end(), ...lines(3)]))).toEqual([49, 3]);
  });

  it("gets one with text in it, or after another one", () => {
    expect(counts(layout([...lines(51), end("L"), ...lines(3)]))).toEqual([51, 1, 3]);
    expect(counts(layout([...lines(51), end(), end(), ...lines(3)]))).toEqual([51, 0, 3]);
  });

  it("leaves the page to the text that follows on it, or on the next one", () => {
    const section = { breakType: "continuous" } as Partial<SectionProps>;
    expect(counts(layout([...lines(51), end(), ...lines(3)], section))).toEqual([51, 3]);
  });

  it("is a paragraph like any other without the break", () => {
    expect(counts(layout([...lines(51), para(""), ...lines(3)]))).toEqual([51, 3]);
    expect(layout([...lines(51), para("")]).pages.length).toBe(2);
  });
});

describe("a page break in a paragraph of its own", () => {
  it("leaves its line on the page before, and what follows begins at the top", () => {
    const tree = layout([...lines(3), pageBreak(), ...lines(3)]);
    expect(counts(tree)).toEqual([3, 3]);
    expect(top(tree, 1)).toBeCloseTo(0, 5);
    expect(tree.pages[0]!.blocks.length).toBe(4);
  });

  it("leaves out the space before what follows, and its own", () => {
    for (const blocks of [[pageBreak("line", 20, 20), ...lines(3, 12)], [pageBreak(), ...lines(3, 12)]]) expect(top(layout([...lines(3), ...blocks]), 1)).toBeCloseTo(0, 5);
  });

  it("makes one new page with another start of a page after it, and an empty one between two", () => {
    expect(counts(layout([...lines(3), pageBreak(), para("L", 0, 0, { pageBreakBefore: true }), ...lines(2)]))).toEqual([3, 3]);
    expect(counts(layout([...lines(3), pageBreak(), pageBreak(), ...lines(3)]))).toEqual([3, 0, 3]);
    expect(counts(layout([...lines(3), pageBreak("line"), pageBreak("end"), ...lines(3)]))).toEqual([3, 0, 3]);
  });

  it("needs room for its line", () => {
    expect(counts(layout([...lines(50), pageBreak(), ...lines(3)]))).toEqual([50, 3]);
    expect(counts(layout([...lines(51), pageBreak(), ...lines(3)]))).toEqual([51, 0, 3]);
  });

  it("needs none at the end of a text", () => {
    expect(counts(layout([...lines(51), pageBreak("end"), ...lines(3)]))).toEqual([51, 3]);
  });

  it("makes no page when nothing follows, and one before a table or a picture", () => {
    expect(layout([...lines(3), pageBreak()]).pages.length).toBe(1);
    const table: TableBlock = { kind: "table", id: "t", revision: 0, defaultBorders: {}, colFractions: [1], rows: [{ cells: [{ id: "c", blocks: lines(1) }] }] };
    const picture: ImageBlock = { kind: "image", id: "i", revision: 0, src: "x", widthPx: 100, heightPx: 100, align: "left" };
    for (const block of [table, picture]) {
      const [first, second, ...rest] = layout([...lines(3), pageBreak(), block]).pages;
      expect([first!.blocks.length, second!.blocks.map((b) => b.blockId), rest.length]).toEqual([4, [block.id], 0]);
      expect(second!.blocks[0]!.y).toBeCloseTo(96, 5);
    }
  });

  it("makes no empty page before a section that begins one", () => {
    const broken = pageBreak();
    broken.style.sectionBreak = { type: "nextPage", props: {} };
    expect(counts(layout([...lines(3), broken, ...lines(2)]))).toEqual([3, 2]);
  });

  it("is a paragraph like any other as soon as it has text", () => {
    const written = pageBreak();
    written.runs = [{ text: "L", style: CHAR }];
    expect(counts(layout([...lines(3), written, ...lines(2)]))).toEqual([3, 3]);
  });
});

describe("a text that is hidden", () => {
  const hidden = (style: Partial<ParaStyle> = {}): Paragraph => ({ ...para("", 0, 0, style), runs: [{ text: "hid", style: { ...CHAR, hidden: true } }] });
  const after = (p: Paragraph): number => {
    const last = para("L");
    return (layout([...lines(3), p, last]).pages[0]!.blocks.find((b) => b.blockId === last.id)!.y - 96) / PX;
  };

  it("takes an empty line if its mark is shown, and else none", () => {
    expect(after(hidden({ markShown: true }))).toBeCloseTo(4 * 13.43, 1);
    expect(after(hidden())).toBeCloseTo(3 * 13.43, 1);
  });
});

describe("a header or footer that is higher than its margin", () => {
  const five = (first = 0, last = 0): Paragraph[] => [para("h", first), para("h"), para("h"), para("h"), para("h", 0, last)];
  const empty = (count: number): Paragraph[] => Array.from({ length: count }, () => para(""));

  it.each<[string, Partial<SectionProps>, number, number[]]>([
    ["a header of 5 lines", { header: five() }, 30.5, [49, 49, 32]],
    ["a header that ends with space", { header: five(0, 10) }, 40.58, [48, 48, 34]],
    ["a header that ends with empty lines", { header: [...five().slice(1), ...empty(2)] }, 43.94, [48, 48, 34]],
    ["a header that is lower than the margin", { header: [para("h"), para("h")] }, 0, [51, 51, 28]],
    ["a footer of 5 lines", { footer: five() }, 0, [49, 49, 32]],
    ["a footer with space", { footer: five(10) }, 0, [48, 48, 34]],
    ["a footer that begins with an empty line", { footer: [...empty(1), ...five().slice(1)] }, 0, [49, 49, 32]],
  ])("%s takes its whole height from the text, and no more", (_, bands, begins, perPage) => {
    const tree = layout(lines(130), bands);
    expect(counts(tree)).toEqual(perPage);
    expect(Math.abs(top(tree, 0) - begins)).toBeLessThan(0.15);
  });
});

describe("the space before the first line of a column", () => {
  const TWO: Partial<SectionProps> = { columns: { count: 2, gapPx: 30 } };
  /** From the top of the columns to the first line of the second one, in pt. */
  const second = (tree: LayoutTree, page: number): number => {
    const { blocks } = tree.pages[page]!;
    const right = Math.max(...blocks.map((b) => b.x));
    return (blocks.find((b) => b.x === right)!.y - Math.min(...blocks.filter((b) => b.x < right && b.lines.length > 0).map((b) => b.y))) / PX;
  };

  it("is left out where the columns begin at the top of the page", () => {
    const tree = layout(lines(150, 8, 6), TWO);
    expect((tree.pages[1]!.blocks[0]!.y - 96) / PX).toBeCloseTo(0, 5);
    expect(second(tree, 1)).toBeCloseTo(0, 5);
  });

  it.each([[8, 6, 2], [12, 0, 12], [6, 8, 0]])("is kept below something else: %d pt after one with %d pt under it leaves %d pt", (before, after, word) => {
    const title = para("L", 0, 0, { sectionBreak: { type: "continuous", props: {} } });
    const { blocks } = layout([title, ...lines(150, before, after)], { ...TWO, breakType: "continuous" }).pages[0]!;
    const right = Math.max(...blocks.map((b) => b.x));
    const under = blocks[0]!.y + blocks[0]!.lines[0]!.height;
    expect((blocks.find((b) => b.x === right)!.y - under) / PX).toBeCloseTo(word, 1);
  });
});
