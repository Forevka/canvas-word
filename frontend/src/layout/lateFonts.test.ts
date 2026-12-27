// A font can arrive when text was already measured, with whatever the browser had in its place.
import type { CharStyle, Document, MathEquation } from "@cw/shared";
import { afterAll, beforeEach, expect, it, vi } from "vitest";
import { createFontRegistry } from "../fonts/customRegistry";
import { createLayoutEngine } from "./engine";
import { equationBox } from "./math/equationLayout";
import { setMeasureContext, type MeasureContext } from "./metrics";
import { forgetWidths } from "./prepareCache";

/** How wide a letter is in each family; 10 in all others. */
let widths: Record<string, number> = {};
const context = (): MeasureContext => ({
  font: "",
  measureText(text) {
    return { width: text.length * (widths[this.font.split("px ")[1]!.split(",")[0]!] ?? 10), fontBoundingBoxAscent: 10, fontBoundingBoxDescent: 2 };
  },
});
vi.stubGlobal("OffscreenCanvas", class { getContext = context; });
setMeasureContext(context());
afterAll(() => vi.unstubAllGlobals());
beforeEach(() => {
  widths = {};
  forgetWidths();
});

const fallbacks = { cjkFallback: "NotoSansSC", arabicFallback: "NotoSansArabic", hebrewFallback: "NotoSansHebrew" };
const open = (text: string, more: Partial<CharStyle> = {}) => {
  const style: CharStyle = { fontFamily: "Calibri", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000", ...more };
  const doc: Document = {
    section: { pageWidthPx: 300, pageHeightPx: 1000, marginPx: { top: 50, right: 50, bottom: 50, left: 50 } },
    blocks: [{ kind: "paragraph", id: "p", revision: 0, runs: [{ text, style }], style: { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } }],
  };
  const registry = createFontRegistry();
  const engine = createLayoutEngine(registry, fallbacks);
  /** How wide the text of each line is. */
  const lines = (): number[] => engine.layout(doc).pages[0]!.blocks[0]!.lines.map((l) => l.fragments.reduce((w, f) => w + f.width, 0));
  return { engine, registry, lines };
};

it.each([
  ["Chinese", "NotoSansSC", "\u4e2d\u6587\u6587\u6863\u4e2d\u6587\u6587\u6863\u4e2d\u6587\u6587\u6863\u4e2d\u6587\u6587\u6863"],
  ["Arabic", "NotoSansArabic", "\u0645\u0631\u062d\u0628\u0627 \u0645\u0631\u062d\u0628\u0627 \u0645\u0631\u062d\u0628\u0627"],
  ["Hebrew", "NotoSansHebrew", "\u05e9\u05dc\u05d5\u05dd \u05e9\u05dc\u05d5\u05dd \u05e9\u05dc\u05d5\u05dd"],
])("%s is measured and broken anew with its own font", (_, family, text) => {
  const { engine, registry, lines } = open(text);
  const before = lines();
  expect(before).toHaveLength(1);
  expect(registry.used).toContain(family);
  widths[family] = 20;
  engine.reset();
  expect(lines()).toEqual(before); // on its own that isn't enough
  forgetWidths();
  engine.reset();
  const after = lines();
  expect(after.length).toBeGreaterThan(1);
  // As if the font had been there from the beginning.
  forgetWidths();
  expect(open(text).lines()).toEqual(after);
});

it("a document that doesn't use the font isn't said to", () => {
  const { registry, lines } = open("Hello");
  lines();
  expect([...registry.used]).toEqual(["Carlito"]);
});

it("of kerned text, whose faces have another name, the font itself is noted", () => {
  const { registry, lines } = open("Hello \u4e2d\u6587", { kerningMinPx: 1 });
  lines();
  expect([...registry.used].sort()).toEqual(["Carlito", "NotoSansSC"]);
});

it("equations are typeset anew", () => {
  const equation: MathEquation = { display: false, root: { type: "row", children: [{ type: "ident", text: "\u0436" }] } }; // Word's widths aren't kept of all letters
  const width = (): number => equationBox(equation, "StixTwoMath", 20).width;
  const before = width();
  widths["StixTwoMath"] = 20;
  expect(width()).toBe(before);
  forgetWidths();
  expect(width()).toBeGreaterThan(before);
});
