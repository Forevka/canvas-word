// Formulas take the room that they take in Word: read from its PDFs, in shares of the size.

import { beforeAll, expect, it } from "vitest";
import type { Block, CharStyle, Document, MathNode, Paragraph, ParaStyle, Run } from "@cw/shared";
import { latexToMath } from "../../mathml/latex";
import { insertEquation } from "../../editor/commands";
import { installMeasureHost } from "../../export/shared/measureHost";
import { createLayoutEngine } from "../engine";
import { equationBox } from "./equationLayout";
import { WORD_MATH as W } from "./wordMath";

beforeAll(async () => {
  await installMeasureHost();
});

const SIZE = 16; // 12 pt, as smaller letters come in half points
type Room = [above: number, below: number, wider?: number];
/** Behind "z =": above and below the baseline, in a line of its own and in the text, and there
 *  how much wider than "z = x". */
const IN_WORD: [latex: string, own: Room, inline: Room][] = [
  ["x", [0.95, 0.22], [0.95, 0.22, 0]],
  ["\\frac{a}{b}", [1.38, 0.68], [1.08, 0.51, -0.11]],
  ["\\frac{a+b}{c-d}", [1.6, 0.68], [1.2, 0.51, 0.85]],
  ["\\frac{\\frac{a}{b}}{c}", [2.17, 0.68], [1.61, 0.51, 0.03]],
  ["x^2", [0.97, 0.22], [0.96, 0.22, 0.47]],
  ["x_i^2", [1.01, 0.25], [1, 0.24, 0.47]],
  ["\\left(\\frac{a}{b}\\right)^2", [1.61, 0.68], [1.48, 0.54, 1.32]],
  ["\\sqrt{x}", [1.06, 0.23], [1.06, 0.22, 0.65]],
  ["\\sqrt{x^2+1}", [1.26, 0.22], [1.12, 0.22, 2.87]],
  ["\\sqrt{\\frac{a}{b}}", [1.68, 0.77], [1.61, 0.83, 0.64]],
  ["\\sqrt[3]{x}", [1.06, 0.22], [1.06, 0.22, 0.75]],
  ["\\sum_{i=1}^{n} x_i", [2, 1.28], [0.94, 0.25, 2.34]],
  ["\\int_0^1 f", [1.74, 0.96], [1.19, 0.42, 1.18]],
  ["\\left(x\\right)", [0.95, 0.22], [0.95, 0.22, 0.83]],
  ["\\left(\\frac{\\frac{a}{b}}{c}\\right)", [2.29, 1.58], [1.61, 0.7, 1.02]],
  ["\\begin{pmatrix}a&b\\\\c&d\\end{pmatrix}", [1.37, 0.66], [1.38, 0.65, 2.61]],
  ["\\begin{bmatrix}1&0&0\\\\0&1&0\\\\0&0&1\\end{bmatrix}", [1.94, 1.23], [1.94, 1.23, 3.89]],
  ["\\overline{x}", [0.95, 0.22], [0.95, 0.23, 0]],
];

it("formulas are as high as in Word, and as wide", () => {
  const box = (latex: string, display: boolean) => equationBox({ root: latexToMath(`z=${latex}`) as Extract<MathNode, { type: "row" }>, display }, "StixTwoMath", SIZE);
  const plain = box("x", false).width;
  for (const [latex, own, inline] of IN_WORD) {
    for (const [display, [above, below, wider]] of [[true, own], [false, inline]] as const) {
      const b = box(latex, display);
      const where = `${latex}, ${display ? "own line" : "in the text"}`;
      expect(Math.abs(Math.max(W.lineAscent, b.ascent / SIZE + W.leading) - above), `${where}: above`).toBeLessThan(0.03);
      expect(Math.abs(Math.max(W.lineDescent, b.descent / SIZE) - below), `${where}: below`).toBeLessThan(0.03);
      if (wider !== undefined) expect(Math.abs((b.width - plain) / SIZE - wider), `${where}: width`).toBeLessThan(0.06);
    }
  }
});

const CHAR: CharStyle = { fontFamily: "Calibri", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
const PARA: ParaStyle = { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const formula = (latex: string): CharStyle => ({ ...CHAR, equation: { root: latexToMath(latex) as Extract<MathNode, { type: "row" }>, display: false } });
const paragraph = (runs: Run[], style: Partial<ParaStyle> = {}): Paragraph => ({ kind: "paragraph", id: "p", revision: 0, runs, style: { ...PARA, ...style } });
/** Text 600 px wide, from 96 px on. */
const layout = (...blocks: Block[]) => createLayoutEngine().layout({ section: { pageWidthPx: 792, pageHeightPx: 1000, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks }).pages[0]!.blocks;

it("a formula with nothing beside it on its line is large, and in the middle", () => {
  const eq: Run = { text: "\ufffc", style: formula("E=\\frac{a}{b}") };
  const lines = (runs: Run[], style: Partial<ParaStyle> = {}) => layout(paragraph(runs, style))[0]!.lines.map((l) => l.fragments.find((f) => f.equation)).map((f) => f && { large: Math.min(...f.equation!.glyphs.map((g) => g.sizePx)) === 16, middle: Math.round(f.x + f.width / 2) });
  expect(lines([eq])).toEqual([{ large: true, middle: 300 }]);
  expect(lines([eq], { align: "right", indentFirstLinePx: 50 })).toEqual([{ large: true, middle: 300 }]);
  expect(lines([{ text: "Text\v", style: CHAR }, eq])).toEqual([undefined, { large: true, middle: 300 }]);
  // Even a space makes it a part of the text.
  for (const beside of [".", " "]) expect(lines([eq, { text: beside, style: CHAR }])).toMatchObject([{ large: false }]);
});

it("the number of an equation stands at the margin, and the equation in the middle", () => {
  const cell = (text: string): MathNode => ({ type: "row", children: [{ type: "ident", text }] });
  const block = (rows: MathNode[][], align: "left" | "center" = "center"): Block => ({ kind: "equation", id: "e", revision: 0, align, scale: 8 / 11, equation: { display: true, root: { type: "row", children: [{ type: "matrix", equations: "numbered", colAlign: ["center", "right"], rows }] } } });
  for (const align of ["left", "center"] as const) {
    const [placed] = layout(block([[cell("a"), cell("x")], [cell("b"), cell("yy")]], align));
    const [a, x, , yy] = placed!.equation!.box.glyphs;
    expect(placed!.x).toBeCloseTo(96);
    expect(placed!.equation!.width).toBeCloseTo(600);
    expect(Math.abs(a!.x + 4 - 300)).toBeLessThan(3);
    // One below the other, the widest ends at the margin.
    expect(x!.x).toBeGreaterThan(570);
    expect(yy!.x).toBeGreaterThan(570);
  }
});

it("a new equation is as large as the text at the caret", () => {
  const doc: Document = { section: { pageWidthPx: 792, pageHeightPx: 1000, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks: [paragraph([{ text: "ab", style: { ...CHAR, fontSizePx: 32 } }])] };
  const caret = { blockId: "p", offset: 2 };
  const ops = insertEquation({ root: latexToMath("x") as Extract<MathNode, { type: "row" }>, display: true })({ doc, selection: { anchor: caret, focus: caret } } as never)!.ops;
  const block = ops.flatMap((op) => (op.type === "insertBlock" && op.block.kind === "equation" ? [op.block] : []))[0]!;
  expect(layout({ ...block, id: "e" })[0]!.equation!.box.glyphs[0]!.sizePx).toBeCloseTo(32);
});
