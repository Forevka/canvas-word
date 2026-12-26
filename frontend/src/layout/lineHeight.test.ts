// @vitest-environment node
// How high lines are, and where they break over pages. All numbers in pt are measured from
// documents that Word printed (Word for Microsoft 365, compatibility modes 12 and 15).
import { beforeAll, describe, expect, it } from "vitest";
import type { CharStyle, Document, ListLevel, Paragraph, ParaStyle, Run } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import type { LayoutTree, LineBox } from "./layoutTree";
import { installMeasureHost } from "../export/shared/measureHost";

beforeAll(() => installMeasureHost());

const PX = 96 / 72;
const CHAR: CharStyle = { fontFamily: "Calibri, serif", fontSizePx: 11 * PX, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
const PARA: ParaStyle = { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const font = (family: string, pt = 11, more: Partial<CharStyle> = {}): Partial<CharStyle> => ({ fontFamily: `${family}, serif`, fontSizePx: pt * PX, ...more });
const run = (text: string, style: Partial<CharStyle> = {}): Run => ({ text, style: { ...CHAR, ...style } });
const para = (id: string, runs: Run[], style: Partial<ParaStyle> = {}): Paragraph => ({ kind: "paragraph", id, revision: 0, runs, style: { ...PARA, ...style } });
// A4 with margins of 1 inch
const layout = (blocks: Paragraph[], more: Partial<Document> = {}): LayoutTree =>
  createLayoutEngine(undefined, { cjkFallback: "NotoSansSC", arabicFallback: "NotoSansArabic" }).layout({ section: { pageWidthPx: 11906 / 15, pageHeightPx: 16838 / 15, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks, ...more });
/** A line's height and its baseline from the top, in pt. */
const lineOf = (runs: Run[], style: Partial<ParaStyle> = {}, more: Partial<Document> = {}): [height: number, baseline: number] => {
  const line = layout([para("p", runs, style)], more).pages[0]!.blocks[0]!.lines[0]!;
  return [line.height / PX, line.ascent / PX];
};
const expectLine = ([height, baseline]: [number, number], word: [height: number, baseline: number]): void => {
  expect(Math.abs(height - word[0]), `height ${height}, in Word ${word[0]}`).toBeLessThan(0.13);
  expect(Math.abs(baseline - word[1]), `baseline ${baseline}, in Word ${word[1]}`).toBeLessThan(0.13);
};

describe("a single-spaced line is as high as Word's for the font that is named", () => {
  it.each([
    ["Calibri", 11, 13.43, 10.44], ["Calibri", 24, 29.28, 22.82], ["Cambria", 11, 12.91, 10.44], ["Times New Roman", 12, 13.8, 11.16],
    ["Times New Roman", 24, 27.6, 22.46], ["Arial", 10, 11.5, 9.36], ["Courier New", 11, 12.49, 9.12], ["Georgia", 11, 12.49, 10.08],
    // drawn with another font here, which is less high
    ["Verdana", 11, 13.39, 11.04], ["Segoe UI", 11, 14.64, 11.9], ["Aptos", 11, 13.43, 10.32], ["Tahoma", 11, 13.27, 11.04], ["Consolas", 11, 12.91, 10.08],
    ["Garamond", 11, 12.37, 9.48], ["Some font that nobody has", 11, 13.43, 10.44],
  ])("%s, %d pt", (family, pt, height, baseline) => expectLine(lineOf([run("Ág", font(family, pt))]), [height, baseline]));

  it("with Cyrillic, from Calibri where the font has none", () => {
    expectLine(lineOf([run("Привіт", font("Times New Roman"))]), [12.67, 10.2]);
    expectLine(lineOf([run("text", font("Rockwell"))]), [12.91, 10.44]);
    expectLine(lineOf([run("Привіт", font("Rockwell"))]), [13.43, 10.44]);
  });

  it("with Arabic from the named font, and Chinese from its own", () => {
    expectLine(lineOf([run("مرحبا", font("Arial"))]), [12.67, 10.32]);
    expectLine(lineOf([run("Q 中文")]), [14.29, 11.16]);
    expectLine(lineOf([run("Q 中文", { fontFamilyEastAsia: "Microsoft YaHei, serif" })]), [18.84, 13.82]);
  });
});

describe("line spacing", () => {
  it.each([[0.5, 6.73, 5.28], [200 / 240, 11.17, 8.76], [0.9, 12.07, 9.48], [259 / 240, 14.49, 10.44], [1.15, 15.44, 10.44], [1.5, 20.14, 10.44], [2, 26.86, 10.44], [3, 40.28, 10.44]])(
    "times %d: what is more than single is below the text", (lineHeight, height, baseline) => expectLine(lineOf([run("Qy")], { lineHeight }), [height, baseline]));

  it.each([[8, 6.48], [14, 11.28], [30, 24.02]])("exactly %d pt, in any font and size", (pt, baseline) => {
    expectLine(lineOf([run("Qy")], { lineRule: "exact", lineHeightPx: pt * PX }), [pt, baseline]);
    expectLine(lineOf([run("Qy", font("Times New Roman", 24))], { lineRule: "exact", lineHeightPx: pt * PX }), [pt, baseline]);
  });

  it.each([[8, 13.43, 10.44], [14, 14, 11.04], [30, 30, 27.02]])("at least %d pt: what it lacks is above the text", (pt, height, baseline) =>
    expectLine(lineOf([run("Qy")], { lineRule: "atLeast", lineHeightPx: pt * PX }), [height, baseline]));
});

describe("a line of several things", () => {
  const Q = run("Q");
  it.each<[string, Run[], number, [number, number]]>([
    ["two sizes", [Q, run("Big", font("Calibri", 24))], 1, [29.28, 22.82]],
    ["two sizes", [Q, run("Big", font("Calibri", 24))], 1.5, [43.92, 22.82]],
    ["two fonts", [Q, run("Cy", font("Courier New"))], 1, [13.75, 10.44]],
    ["two fonts", [Q, run("Cy", font("Courier New"))], 1.5, [20.53, 10.44]],
    ["a superscript", [Q, run("2", { verticalAlign: "super" })], 1, [13.43, 10.44]],
    ["a large superscript", [Q, run("2", font("Calibri", 20, { verticalAlign: "super" }))], 1, [24.42, 18.98]],
    ["small caps", [run("text", { smallCaps: true })], 1, [13.43, 10.44]],
    ["raised by 6 pt", [Q, run("up", { positionPx: 6 * PX })], 1, [19.44, 16.46]],
    ["raised by 6 pt", [Q, run("up", { positionPx: 6 * PX })], 0.5, [12.73, 11.28]],
    ["raised by 6 pt", [Q, run("up", { positionPx: 6 * PX })], 1.5, [26.16, 16.46]],
    ["lowered by 6 pt", [Q, run("dn", { positionPx: -6 * PX })], 1, [19.45, 10.44]],
    ["a large space", [Q, run("  ", font("Calibri", 24)), run("x")], 1, [13.43, 10.44]],
    ["a large tab", [Q, run("\t", font("Calibri", 24)), run("x")], 1, [13.43, 10.44]],
    ["a large space that doesn't break", [Q, run("\u00a0", font("Calibri", 24))], 1, [29.28, 22.82]],
  ])("%s", (_, runs, lineHeight, word) => expectLine(lineOf(runs, { lineHeight }), word));

  it("an empty line is as high as its own font", () => {
    expectLine(lineOf([run("", font("Times New Roman", 24))], { lineHeight: 1.5 }), [41.4, 22.46]);
    const lines = layout([para("p", [Q, run("\v\v", font("Calibri", 24)), run("x")])]).pages[0]!.blocks[0]!.lines.map((l: LineBox) => l.height / PX);
    [13.43, 29.29, 13.43].forEach((pt, i) => expect(lines[i]).toBeCloseTo(pt, 1));
  });

  it("a bullet or a number counts with what is above the baseline", () => {
    const listed = (level: Partial<ListLevel>, family = "Calibri"): [number, number] =>
      lineOf([run("text", font(family))], { list: { listId: "l", level: 0 } }, { lists: { l: { id: "l", levels: [{ format: "bullet", text: "", bulletChar: "•", indentLeftPx: 48, hangingPx: 24, start: 1, ...level }] } } });
    expectLine(listed({ markerStyle: { fontFamily: "Symbol, serif" } }), [13.96, 11]);
    expectLine(listed({ markerStyle: { fontFamily: "Symbol, serif" } }, "Arial"), [13.36, 11]);
    expectLine(listed({ markerStyle: { fontFamily: "Courier New, serif" } }), [13.43, 10.4]);
    expectLine(listed({ format: "decimal", text: "%1.", markerStyle: { fontSizePx: 20 * PX } }), [22, 19.04]);
  });

  it("measures the lines again when the bullet changes", () => {
    const engine = createLayoutEngine();
    const heightWith = (family: string): number => engine.layout({
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      blocks: [para("p", [run("text")], { list: { listId: "l", level: 0 } })],
      lists: { l: { id: "l", levels: [{ format: "bullet", text: "", bulletChar: "•", indentLeftPx: 48, hangingPx: 24, start: 1, markerStyle: { fontFamily: family } }] } },
    }).pages[0]!.blocks[0]!.lines[0]!.height;
    expect(heightWith("Calibri")).toBeLessThan(heightWith("Symbol"));
  });
});

describe("how many lines a page has", () => {
  // The space that a line spacing adds may reach past the bottom, but not the one of "at least".
  it.each<[string, number, Partial<ParaStyle>, number]>([
    ["Calibri", 11, {}, 51], ["Calibri", 11, { lineHeight: 259 / 240 }, 48], ["Calibri", 11, { lineHeight: 1.15 }, 45], ["Calibri", 11, { lineHeight: 1.5 }, 34],
    ["Calibri", 11, { lineHeight: 2 }, 26], ["Calibri", 12, { lineHeight: 2 }, 24], ["Calibri", 11, { lineHeight: 200 / 240 }, 62], ["Calibri", 12, { lineHeight: 5 }, 10],
    ["Times New Roman", 12, {}, 50], ["Times New Roman", 12, { lineHeight: 1.15 }, 44], ["Times New Roman", 12, { lineHeight: 1.5 }, 34], ["Times New Roman", 12, { lineHeight: 2 }, 25],
    ["Arial", 10, {}, 60], ["Calibri", 11, { lineRule: "exact", lineHeightPx: 35 * PX }, 19], ["Calibri", 11, { lineRule: "atLeast", lineHeightPx: 35 * PX }, 19],
  ])("%s, %d pt, %j: %d", (family, pt, style, count) => {
    const tree = layout(Array.from({ length: 130 }, (_, i) => para(`p${i}`, [run("text", font(family, pt))], style)));
    expect(tree.pages[0]!.blocks.length).toBe(count);
    expect(tree.pages[1]!.blocks.length).toBe(Math.min(count, 130 - count));
    // the same within one paragraph
    const long = layout([para("p", [run(Array.from({ length: 130 }, () => "x").join("\v"), font(family, pt))], style)]);
    expect(long.pages[0]!.blocks[0]!.lines.length).toBe(count);
  });
});
