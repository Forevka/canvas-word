// @vitest-environment node
// Character scaling (w:w) with letter spacing (w:spacing), as Word measured them: the letters are
// widened or narrowed, the space after each is not, and lines are broken at the widths so made.
import { beforeAll, describe, expect, it } from "vitest";
import type { CharStyle, Document, Paragraph, ParaStyle, Run } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import type { LayoutTree } from "./layoutTree";
import { installMeasureHost } from "../export/shared/measureHost";

let xWithinFrag: typeof import("./geometry").xWithinFrag;
beforeAll(async () => {
  await installMeasureHost();
  ({ xWithinFrag } = await import("./geometry")); // it makes a canvas when loaded
});

const CHAR: CharStyle = { fontFamily: "Calibri, serif", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
const PARA: ParaStyle = { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const run = (text: string, style: Partial<CharStyle> = {}): Run => ({ text, style: { ...CHAR, ...style } });
const linesOf = (runs: Run[], style: Partial<ParaStyle> = {}): LayoutTree["pages"][number]["blocks"][number]["lines"] => {
  const p: Paragraph = { kind: "paragraph", id: "p", revision: 0, runs, style: { ...PARA, ...style } };
  const doc: Document = { section: { pageWidthPx: 600, pageHeightPx: 800, marginPx: { top: 50, right: 50, bottom: 50, left: 50 } }, blocks: [p] };
  return createLayoutEngine().layout(doc).pages[0]!.blocks[0]!.lines;
};
const widthOf = (text: string, style: Partial<CharStyle> = {}): number => linesOf([run(text, style)])[0]!.fragments.reduce((end, f) => Math.max(end, f.x + f.width), 0);

const WORDS = "one two three four five six seven eight nine ten eleven twelve ".repeat(3).trim();

describe("scaled characters", () => {
  it.each([50, 120, 200])("at %d%% are that much wider, the letter spacing is not", (widthScalePct) => {
    const text = "nnnn nnnn";
    const plain = widthOf(text);
    expect(widthOf(text, { widthScalePct })).toBeCloseTo((plain * widthScalePct) / 100, 1);
    expect(widthOf(text, { widthScalePct, letterSpacingPx: 5 })).toBeCloseTo((plain * widthScalePct) / 100 + 5 * text.length, 1);
  });

  it.each([66, 80, 120, 200])("break lines at %d%% where the margin is", (widthScalePct) => {
    for (const align of ["left", "justify"] as const) {
      const lines = linesOf([run(WORDS, { widthScalePct })], { align });
      const ends = lines.map((l) => l.fragments.reduce((end, f) => Math.max(end, f.x + f.width), 0));
      expect(Math.max(...ends)).toBeLessThanOrEqual(500.5);
      // No line is left short: the first word of the next one would not have fitted.
      const word = Math.max(...WORDS.split(" ").map((w) => widthOf(`x ${w}`, { widthScalePct }) - widthOf("x", { widthScalePct })));
      for (const end of ends.slice(0, -1)) expect(end).toBeGreaterThan(500 - word - 1);
    }
  });

  it("break lines of several scales at the margin", () => {
    const lines = linesOf([run(`${WORDS} `), run(`${WORDS} `, { widthScalePct: 200 }), run(WORDS, { widthScalePct: 50 })], { align: "justify" });
    const ends = lines.slice(0, -1).map((l) => l.fragments.reduce((end, f) => Math.max(end, f.x + f.width), 0));
    for (const end of ends) expect(end).toBeCloseTo(500, 0);
  });

  it.each([1e-300, 5000])("of %s %% are kept within what Word takes", (widthScalePct) => {
    const frag = linesOf([run("nnnn", { widthScalePct, letterSpacingPx: 1 })])[0]!.fragments[0]!;
    expect(frag.width).toBeCloseTo((widthOf("nnnn") * Math.min(600, Math.max(1, widthScalePct))) / 100 + 4, 1);
  });

  it("make a page number in a header as wide as it is drawn", () => {
    const header: Paragraph = { kind: "paragraph", id: "h", revision: 0, style: PARA, runs: [run("{page}", { fieldId: "pg", widthScalePct: 200, letterSpacingPx: 3 }), run("of")] };
    const doc: Document = {
      section: { pageWidthPx: 600, pageHeightPx: 800, marginPx: { top: 50, right: 50, bottom: 50, left: 50 }, header: [header] },
      blocks: [{ kind: "paragraph", id: "p", revision: 0, runs: [run("body")], style: PARA }],
      fields: { pg: { id: "pg", name: "Page", kind: "builtin", instruction: "PAGE" } },
    };
    const [number, after] = createLayoutEngine().layout(doc).pages[0]!.header![0]!.lines[0]!.fragments;
    expect(number!.text).toBe("1");
    expect(number!.width).toBeCloseTo(widthOf("1") * 2 + 3, 1);
    expect(after!.x).toBeCloseTo(number!.x + number!.width, 1);
  });

  it("take their scaled room before a decimal tab", () => {
    const before = (style: Partial<CharStyle>): number => {
      const line = linesOf([run("\t12.5", style)], { tabStops: [{ posPx: 300, align: "decimal" }] })[0]!;
      return 300 - line.fragments.find((f) => f.text.includes("12"))!.x;
    };
    expect(before({ widthScalePct: 200 })).toBeCloseTo(2 * before({}), 1);
  });

  it("put the left edge of the decimal point at the tab, as Word does", () => {
    const number = linesOf([run("\t12.5")], { tabStops: [{ posPx: 300, align: "decimal" }] })[0]!.fragments.find((f) => f.text.includes("12"))!;
    expect(number.x + widthOf("12")).toBeCloseTo(300, 1);
  });

  // Without letter spacing: the canvas of the tests does not have it.
  it("have the caret after the last letter where the text ends", () => {
    const frag = linesOf([run("nnnn nnnn", { widthScalePct: 150 })])[0]!.fragments[0]!;
    expect(xWithinFrag(frag, frag.endOffset)).toBeCloseTo(frag.x + frag.width, 1);
  });
});
