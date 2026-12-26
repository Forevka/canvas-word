// @vitest-environment node
// How wide text is and where its lines end: kerning, ligatures, spaces and justified text. The
// widths in pt and the breaks are those of documents that Word printed (Word for Microsoft 365).
import { beforeAll, describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { inflateSync } from "node:zlib";
import type { CharStyle, Document, Paragraph, Run } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import { charStyleToFont, measureTextWidth } from "./metrics";
import { installMeasureHost } from "../export/shared/measureHost";
import { renderPdf } from "../export/pdf/renderPdf";
import { PLAIN, withoutFeatures } from "../fonts/features";

beforeAll(() => installMeasureHost());

const PX = 96 / 72;
const A4 = { pageWidthPx: 794, pageHeightPx: 1123, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } };
const char = (fontFamily: string, pt: number, more: Partial<CharStyle> = {}): CharStyle => ({ fontFamily, fontSizePx: pt * PX, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000", ...more });
/** From the first letter to the left edge of the last, in pt: what a PDF tells. */
const span = (text: string, style: CharStyle): number => (measureTextWidth(text, charStyleToFont(style)) - measureTextWidth(text.at(-1)!, charStyleToFont(style))) / PX;

/** What is written on the pages of its PDF. */
async function contentOf(doc: Document): Promise<string> {
  const pdf = Buffer.from((await renderPdf(doc)).bytes);
  let content = "";
  for (let i = pdf.indexOf("stream\n"); i >= 0; i = pdf.indexOf("stream\n", i + 1)) {
    if (pdf.subarray(i - 3, i).toString() === "end") continue;
    try { content += inflateSync(pdf.subarray(i + 7)).toString("latin1"); } catch { /* not a compressed stream */ }
  }
  return content;
}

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

  // Word's distance between the letters, with a space, in 11 pt: the space alone is 3.06 in Arial, 2.75 in Times New Roman.
  it.each([["Arial", "yesterday. All", 0.61], ["Arial", "elsewhere. The", 0.2], ["Times New Roman", "yesterday. All", 0.6]])("goes on across a space: %s, %s", async (font, text, closer) => {
    const style = char(font, 11, { kerningMinPx: 1.33 });
    const doc: Document = { section: A4, blocks: [{ kind: "paragraph", id: "p", revision: 0, runs: [{ text, style }], style: { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } }] };
    const [before, after] = text.split(" ") as [string, string];
    const width = (s: string): number => measureTextWidth(s, charStyleToFont(style));
    const apart = width(before) + width(" ") + width(after);
    const [line] = createLayoutEngine().layout(doc).pages[0]!.blocks[0]!.lines;
    expect(line!.fragments.at(-1)!.x + line!.fragments.at(-1)!.width).toBeCloseTo(width(text), 2);
    expect((apart - width(text)) / PX).toBeGreaterThan(closer - 0.1);
    // Nothing of it where the line ends.
    const narrow = createLayoutEngine().layout({ ...doc, section: { ...A4, pageWidthPx: 192 + width(before) + 2 } }).pages[0]!.blocks[0]!.lines;
    expect(narrow.map((l) => l.fragments.map((f) => f.text).join("").trim())).toEqual([before, after]);
    expect(narrow[0]!.fragments[0]!.width).toBeCloseTo(width(before), 2);

    const at = [...(await contentOf(doc)).matchAll(/1 0 0 1 ([\d.]+) [\d.]+ Tm/g)].map(([, x]) => Number(x));
    expect(at.at(-1)! - at[0]!).toBeCloseTo(width(text) - width(after), 2);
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

  // Widths, shaped words and fonts are remembered: none of them for the other kind of text. Each
  // order has a word of its own, which nothing has measured before.
  it.each([["AVATAWA", [true, false, true]], ["TAVAWAT", [false, true, false]]])("of one word, both ways in one paragraph: %s", async (text, order) => {
    const runs = order.map((kerned, i): Run => ({ text, style: char("Calibri", 11, { color: `#00000${i}`, ...(kerned ? { kerningMinPx: 1.33 } : {}) }) }));
    const doc = { section: A4, blocks: [{ kind: "paragraph", id: "p", revision: 0, runs, style: { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } }] } as Document;
    const [line] = createLayoutEngine().layout(doc).pages[0]!.blocks[0]!.lines;
    const at = line!.fragments.map((f) => f.x);
    const widths = [at[1]! - at[0]!, at[2]! - at[1]!, line!.fragments[2]!.width];
    const [kerned, plain] = [widths[order.indexOf(true)]!, widths[order.indexOf(false)]!];
    expect(plain - kerned).toBeGreaterThan(4);
    order.forEach((k, i) => expect(widths[i]).toBeCloseTo(k ? kerned : plain, 3));

    // The same in the PDF, where kerned letters are moved closer together.
    const moved = [...(await contentOf(doc)).matchAll(/\[(<[^\]]*)\] TJ/g)].map(([, shown]) => shown!.replace(/<[^>]*>/g, "").trim().split(/\s+/).some((n) => Number(n) !== 0));
    expect(moved).toEqual(order);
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

/** The words of a paragraph in Times New Roman, by line: where they begin and end, in pt. */
type Words = [line: number, from: number, to: number][];
const N5 = "nnnnn"; // 30 pt at 12 pt, and a space 3 pt
const P0 = { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } as const;
function words(text: string | Run[], align: Paragraph["style"]["align"], width: number, mode = "15"): Words {
  const runs = typeof text === "string" ? [{ text, style: char("Times New Roman", 12) }] : text;
  const p: Paragraph = { kind: "paragraph", id: "p", revision: 0, runs, style: { ...P0, align } };
  const tree = createLayoutEngine().layout({ section: { pageWidthPx: width * PX + 192, pageHeightPx: 1000, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks: [p], compatSettings: [{ name: "compatibilityMode", uri: "", val: mode }] } as Document);
  const out: Words = [];
  tree.pages[0]!.blocks[0]!.lines.forEach((l, line) => {
    let word: Words[number] | undefined;
    let end = -1;
    for (const f of l.fragments) {
      let x = f.x;
      if (Math.abs(x - end) > 0.01) word = undefined;
      for (const part of f.text.split(/([ \u00a0])/).filter((t) => t.length > 0)) {
        const space = /[ \u00a0]/.test(part);
        const to = x + measureTextWidth(part, charStyleToFont(f.style)) + (part === " " ? (f.wordSpacingPx ?? 0) : 0);
        if (space) word = undefined;
        else if (word) word[2] = to / PX;
        else out.push((word = [line, x / PX, to / PX]));
        x = to;
      }
      end = x;
    }
  });
  return out.map(([line, from, to]) => [line, Math.round(from * 10) / 10, Math.round(to * 10) / 10]);
}
const from = (w: Words): number[][] => w.map(([line, x]) => [line, x]);
const wide = 451.3;

describe("spaces", () => {
  it("each take their room between words and before them", () => {
    for (const [n, x] of [[1, 13.7], [2, 16.7], [3, 19.7], [6, 28.7]] as const) expect(from(words(`aa${" ".repeat(n)}bb`, "left", wide))).toEqual([[0, 0], [0, x]]);
    for (const n of [1, 2, 5]) expect(words(`${" ".repeat(n)}aa`, "left", wide)[0]![1]).toBeCloseTo(3 * n, 5);
    expect(from(words("aa\v  bb", "left", wide))).toEqual([[0, 0], [1, 6]]);
  });

  it("take it as well where they are in several runs", () => {
    const run = (text: string, bold = false): Run => ({ text, style: char("Times New Roman", 12, { bold }) });
    expect(words([run("aa "), run(" bb", true)], "left", wide)[1]![1]).toBeCloseTo(16.7, 5);
    expect(words([run("aa"), run("  ", true), run("bb")], "left", wide)[1]![1]).toBeCloseTo(16.7, 5);
    expect(words([run("aa "), run("  ", true), run(" bb")], "left", wide)[1]![1]).toBeCloseTo(22.7, 5);
  });

  it("count before a tab and after it", () => {
    expect(from(words("aa  \tbb", "left", wide))).toEqual([[0, 0], [0, 36]]);
    expect(from(words(`aa${" ".repeat(12)}\tbb`, "left", wide))).toEqual([[0, 0], [0, 72]]);
    expect(from(words("aa\t  bb", "left", wide))).toEqual([[0, 0], [0, 42]]);
  });

  it("don't count at the end of a line", () => {
    for (const n of [1, 2, 5]) {
      expect(words(`aa${" ".repeat(n)}`, "right", wide)[0]![2]).toBeCloseTo(451.3, 5);
      expect(words(`aa${" ".repeat(n)}`, "center", wide)[0]![1]).toBeCloseTo(220.3, 5);
    }
    expect(words("     aa", "center", wide)[0]![1]).toBeCloseTo(227.8, 5);
    const three = [N5, N5, N5].join(" "); // 96 pt
    for (const room of [0.2, 6.2, 23.8]) expect(from(words(`${three}  nnn`, "left", 96 + room))).toEqual([[0, 0], [0, 33], [0, 66], [1, 0]]);
    expect(from(words(`${three}  nnn`, "left", 96 + 24.2))).toEqual([[0, 0], [0, 33], [0, 66], [0, 102]]);
    expect(from(words(`${three}  nnn`, "left", 96 - 0.2))).toEqual([[0, 0], [0, 33], [1, 0], [1, 36]]);
  });

  it("belong to the text of the line, for the caret and an underline", () => {
    const p: Paragraph = { kind: "paragraph", id: "p", revision: 0, runs: [{ text: "  aa   bb cc", style: char("Times New Roman", 12) }], style: P0 };
    const { fragments } = createLayoutEngine().layout({ section: A4, blocks: [p] } as Document).pages[0]!.blocks[0]!.lines[0]!;
    expect(fragments.map((f) => f.text).join("")).toBe("  aa   bb cc");
    let [offset, x] = [0, 0];
    for (const f of fragments) {
      expect([f.startOffset, f.endOffset]).toEqual([offset, offset + f.text.length]);
      expect(f.x).toBeCloseTo(x, 3);
      expect(f.offsetMap).toBeUndefined();
      offset = f.endOffset;
      x = f.x + f.width;
    }
  });
});

describe("justified text", () => {
  const nine = Array<string>(9).fill(N5).join(" "); // 294 pt with 8 spaces
  const five = Array<string>(5).fill(N5).join(" "); // 162 pt with 4 spaces
  /** The words on the first line. */
  const first = (text: string, width: number, mode?: string): number => words(text, "justify", width, mode).filter(([line]) => line === 0).length;

  it("reaches the right edge, with the same room for every space", () => {
    const w = words(`${N5}  ${N5} ${N5} ${N5} ${N5}`, "justify", 119, "14");
    expect(w.map(([line]) => line)).toEqual([0, 0, 0, 1, 1]);
    expect(w[2]![2]).toBeCloseTo(119, 1);
    const [a, b] = [w[1]![1] - w[0]![2], w[2]![1] - w[1]![2]]; // of two spaces and of one
    expect(Math.abs(a - 2 * b)).toBeLessThan(0.15); // each is rounded
    expect(words(`   ${N5} ${N5} ${N5} ${N5}`, "justify", 119, "14")[0]![1]).toBeCloseTo(9, 5);
  });

  it("gets one more word when its spaces give up to a quarter", () => {
    const text = `${nine} nnnnnnnnnn nnnnnnnn`;
    expect(first(text, 294 - 5.9)).toBe(9);
    expect(first(text, 294 - 6.1)).toBe(8);
    expect(first(`${five} nnnnnnnnnn`, 162 - 2.9)).toBe(5);
    expect(first(`${five} nnnnnnnnnn`, 162 - 3.1)).toBe(4);
    const w = words(text, "justify", 294 - 5.9);
    expect(w[8]![2]).toBeCloseTo(294 - 5.9, 1);
    expect(w[1]![1] - w[0]![2]).toBeCloseTo(3 - 5.9 / 8, 1);
    // The last line as well.
    expect(first(nine, 294 - 5.9)).toBe(9);
    expect(words(nine, "justify", 294 - 5.9)[8]![2]).toBeCloseTo(294 - 5.9, 1);
  });

  it("doesn't in files of older versions of Word, nor in text that isn't justified", () => {
    expect(first(nine, 294 - 0.1, "14")).toBe(8);
    expect(words(nine, "left", 294 - 0.1).filter(([line]) => line === 0).length).toBe(8);
  });

  it("doesn't when its spaces would change less without the word", () => {
    // By the number of spaces before the last word, "i": the part of its room that may be missing.
    for (const [n, part] of [[4, 0.4], [6, 0.375], [8, 0.3636], [12, 0.3529], [16, 0.3478]] as const) {
      const text = `${Array<string>(n).fill("nn").join(" ")} i nnnnnnnnnn`;
      const [width, room] = [15 * n + 3.334, 6.334];
      expect(first(text, width - (part - 0.01) * room)).toBe(n + 1);
      expect(first(text, width - (part + 0.01) * room)).toBe(n);
    }
  });

  it("counts no spaces at the start and no non-breaking ones", () => {
    for (const text of [`   ${N5} ${N5} ${N5} ${N5}`, `${N5}\u00a0${N5} ${N5} ${N5} ${N5}`]) {
      const width = text.startsWith(" ") ? 138 : 162;
      const count = text.startsWith(" ") ? 4 : 5;
      expect(first(`${text} nnnnnnnnnn`, width - 2.2)).toBe(count);
      expect(first(`${text} nnnnnnnnnn`, width - 2.4)).toBe(count - 1);
    }
  });
});
