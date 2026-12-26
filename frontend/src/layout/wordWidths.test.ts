// @vitest-environment node
// How wide text is and where its lines end: kerning, ligatures and non-breaking spaces. The
// widths in pt and the breaks are those of documents that Word printed (Word for Microsoft 365).
import { beforeAll, describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import type { CharStyle, Document, Paragraph, Run } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import { charStyleToFont, measureTextWidth } from "./metrics";
import { installMeasureHost } from "../export/shared/measureHost";
import { renderPdf } from "../export/pdf/renderPdf";
import { PLAIN, withoutFeatures } from "../fonts/features";

beforeAll(() => installMeasureHost());

const PX = 96 / 72;
const char = (fontFamily: string, pt: number, more: Partial<CharStyle> = {}): CharStyle => ({ fontFamily, fontSizePx: pt * PX, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000", ...more });
/** From the first letter to the left edge of the last, in pt: what a PDF tells. */
const span = (text: string, style: CharStyle): number => (measureTextWidth(text, charStyleToFont(style)) - measureTextWidth(text.at(-1)!, charStyleToFont(style))) / PX;

const PAIRS = "AVAVA To We Ty Yo LT P. AWAY Te VA";
const CYRILLIC = "ГА ТА УД АУ Гд Та Ро Ту";
const LIGATURES = "fi fl ffi tt ti office affine";

describe("kerning", () => {
  // Word's widths at 11 pt: without w:kern, and with it.
  const word: [font: string, text: string, plain: number, kerned: number][] = [
    ["Calibri", PAIRS, 165.31, 155.24], ["Times New Roman", PAIRS, 193.65, 173.89], ["Arial", PAIRS, 195.05, 180.46], ["Cambria", PAIRS, 177.32, 164.99],
    ["Georgia", PAIRS, 189.16, 189.18], ["Courier New", PAIRS, 217.8, 217.8],
    ["Calibri", CYRILLIC, 103.62, 98.01], ["Times New Roman", CYRILLIC, 121.2, 115.43], ["Arial", CYRILLIC, 122.88, 118.37],
    ["Calibri", LIGATURES, 95.01, 94.4], ["Times New Roman", LIGATURES, 98.89, 98.29], ["Arial", LIGATURES, 96.64, 96.05],
  ];
  it.each(word)("%s, %s: only where it is asked for", (font, text, plain, kerned) => {
    expect(Math.abs(span(text, char(font, 11)) - plain)).toBeLessThan(0.25);
    expect(Math.abs(span(text, char(font, 11, { kerningMinPx: 1 * PX })) - kerned)).toBeLessThan(0.25);
  });

  it("begins at the size that is given", () => {
    const from14 = { kerningMinPx: 18.67 }; // as it is read from a file: 14 pt
    expect(charStyleToFont(char("Calibri", 11, from14))).toBe(charStyleToFont(char("Calibri", 11)));
    expect(charStyleToFont(char("Calibri", 14, from14))).not.toBe(charStyleToFont(char("Calibri", 14)));
    expect(charStyleToFont(char("Calibri", 14, { kerningMinPx: 0 }))).toBe(charStyleToFont(char("Calibri", 14)));
  });

  it("is the same in a PDF, which holds a font of its own for it", async () => {
    const fonts = async (...runs: Run[]): Promise<number> => {
      const { bytes, warnings } = await renderPdf({ section: { pageWidthPx: 800, pageHeightPx: 1000, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks: [{ kind: "paragraph", id: "p", revision: 0, runs, style: { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } }] } as Document);
      expect(warnings).toEqual([]);
      return Buffer.from(bytes).toString("latin1").split("/Type /FontDescriptor").length - 1;
    };
    const plain: Run = { text: PAIRS, style: char("Calibri", 11) };
    expect(await fonts(plain)).toBe(1);
    expect(await fonts(plain, { text: PAIRS, style: char("Calibri", 11, { kerningMinPx: 1 }) })).toBe(2);
  });
});

describe("taking features from a font", () => {
  const font = new Uint8Array(readFileSync(new URL("../export/shared/fonts/Carlito-Regular.ttf", import.meta.url)));
  it("changes a copy, by a few bytes", () => {
    const before = font.slice();
    const changed = withoutFeatures(font, PLAIN);
    expect(Buffer.compare(font, before)).toBe(0);
    expect(changed.length).toBe(font.length);
    expect(changed.filter((b, i) => b !== font[i]).length).toBeLessThan(40); // and its checksum
  });
  it("leaves alone what it can't read", () => {
    for (const bytes of [new Uint8Array(0), font.slice(0, 9000), Uint8Array.from([0x77, 0x4f, 0x46, 0x32, 1, 2, 3, 4])]) expect(Buffer.compare(withoutFeatures(bytes, PLAIN), bytes)).toBe(0);
  });
});

describe("a non-breaking space", () => {
  const N = "nnnnnnnnnn";
  const THREE = `${N} ${N} ${N}`; // 186 pt wide
  const NBSP = "\u00a0";
  /** The letters on each line, with so much more room in pt than THREE needs. */
  const breaks = (room: number, ...texts: string[]): number[] => {
    const style = char("Times New Roman", 12);
    const p = { kind: "paragraph", id: "p", revision: 0, runs: texts.map((text, i) => ({ text, style: { ...style, italic: false, color: i % 2 ? "#ff0000" : "#000000" } })), style: { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } } as Paragraph;
    const width = (186 + room) * PX;
    const tree = createLayoutEngine().layout({ section: { pageWidthPx: width + 192, pageHeightPx: 1000, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks: [p] } as Document);
    return tree.pages[0]!.blocks[0]!.lines.map((l) => l.fragments.map((f) => f.text).join("").replace(/\s/g, "").length);
  };

  it("takes its room at the end of a line, where a space takes none", () => {
    expect(breaks(0, THREE + " ")).toEqual([30]);
    expect(breaks(-0.05, THREE)).toEqual([20, 10]);
    expect(breaks(3.05, THREE + NBSP)).toEqual([30]);
    expect(breaks(2.8, THREE + NBSP)).toEqual([20, 10]);
  });

  it("holds on to a space beside it", () => {
    for (const between of [NBSP + " ", " " + NBSP]) {
      expect(breaks(22, THREE + between + "nnn")).toEqual([20, 13]);
      expect(breaks(24.2, THREE + between + "nnn")).toEqual([33]);
      // Also where the formatting changes.
      expect(breaks(22, THREE + between, "nnn")).toEqual([20, 13]);
      expect(breaks(22, THREE + between[0], between[1] + "nnn")).toEqual([20, 13]);
      expect(breaks(22, THREE, between, "nnn")).toEqual([20, 13]);
    }
    expect(breaks(20, THREE + " nnn")).toEqual([30, 3]);
    expect(breaks(20, THREE, " ", "nnn")).toEqual([30, 3]);
  });

  it("doesn't keep a line from ending when nothing else does", () => {
    expect(breaks(-120, `${N}${NBSP} ${N}${NBSP} ${N}`)).toEqual([10, 10, 10]);
  });
});
