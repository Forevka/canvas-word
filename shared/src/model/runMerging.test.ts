// Which neighbouring runs may become one. Whatever two runs differ in is lost for one of them when
// they are merged, so every property of a run keeps them apart.
import { describe, expect, it } from "vitest";
import { DEFAULT_CHAR_STYLE } from "./defaults";
import type { CharStyle } from "./document";
import { normalizeRuns } from "./ops";

const border = { color: "#000000", widthPx: 1, style: "single" } as const;
/** A value for every property that differs from the default. A new one has to be given here. */
const OTHER: Required<CharStyle> = {
  fontFamily: "Arial", fontFamilyComplexScript: "Arial", fontFamilyEastAsia: "SimSun", lang: { bidi: "he-IL" }, noProof: true, fontSizePx: 30, bold: true, italic: true, underline: true,
  underlineStyle: "wave", underlineColor: "#ff0000", strikethrough: true, color: "#ff0000", hidden: true, letterSpacingPx: 1, highlightColor: "#ffff00", highlightCleared: true, verticalAlign: "super",
  link: "https://example.com", footnoteRef: "f", endnoteRef: "e", noteMark: true, sdtPath: ["c"], fieldId: "x", charStyleId: "Strong", equation: { root: { type: "row", children: [] }, display: false }, rtl: true,
  doubleStrikethrough: true, positionPx: 2, kerningMinPx: 8, widthScalePct: 90, emphasisMark: "dot", outline: true, shadow: true, emboss: true, imprint: true, runBorder: border, fitTextPx: 80, caps: true,
  smallCaps: true, snapToGrid: false, symbol: { font: "Wingdings", char: "F0FC" }, carried: { "w:rFonts": "<w:rFonts/>", fonts: "Arial|Arial|SimSun", theme: "1" },
};

const merged = (a: Partial<CharStyle>, b: Partial<CharStyle>): number =>
  normalizeRuns([{ text: "a", style: { ...DEFAULT_CHAR_STYLE, ...a } }, { text: "b", style: { ...DEFAULT_CHAR_STYLE, ...b } }], DEFAULT_CHAR_STYLE).length;

describe("merging neighbouring runs", () => {
  it.each(Object.keys(OTHER) as (keyof CharStyle)[])("keeps runs that differ in %s apart, either way round", (key) => {
    const other = { [key]: OTHER[key] } as Partial<CharStyle>;
    expect([merged({}, other), merged(other, {})]).toEqual([2, 2]);
    expect(merged(other, other)).toBe(1);
  });

  it("keeps an explicit left-to-right apart from both right-to-left and no word on it", () => {
    expect([merged({ rtl: false }, {}), merged({}, { rtl: false }), merged({ rtl: false }, { rtl: true })]).toEqual([2, 2, 2]);
  });
});
