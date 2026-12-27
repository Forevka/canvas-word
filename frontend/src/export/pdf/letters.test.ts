// Every character of the text is drawn, in each of our fonts, and nothing overlaps.
import type { CharStyle, Document, Paragraph, Run } from "@cw/shared";
import { beforeAll, describe, expect, it } from "vitest";
import { CLONE_FAMILIES, metricsFor, standInsFor } from "../../fonts/clones";
import { charStyleToFont, fontMetrics } from "../../layout/metrics";
import { FontkitMeasureContext } from "../shared/fontkitContext";
import { resolveFont } from "../shared/fontRegistry";
import { segmentByFace, segmentWidth } from "../shared/glyphFallback";
import { installMeasureHost } from "../shared/measureHost";
import { renderPdf } from "./renderPdf";

beforeAll(() => installMeasureHost());

const FONTS = ["Calibri", "Cambria", "Georgia", "Arial", "Times New Roman", "Courier New"];
const STYLES = [[false, false], [true, false], [false, true], [true, true]] as const;
const range = (from: number, to: number): string => Array.from({ length: to - from + 1 }, (_, i) => String.fromCodePoint(from + i)).join("");
const TEXT: Record<string, string> = {
  // The bitcoin and later signs, and those of Bengal and Cambodia, are in none.
  currencies: "$\u00a2\u00a3\u00a4\u00a5\u0192\u0e3f" + range(0x20a0, 0x20be),
  arrows: range(0x2190, 0x21f3) + range(0x27f5, 0x27ff) + range(0x2b05, 0x2b0d),
  "ticks and bullets": range(0x2713, 0x2718) + "\u2705\u274c\u2756\u2764\u27a2\u27a4\u2610\u2611\u2612\u2605\u2606\u25a0\u25a1\u25aa\u25cf\u25cb\u25c6\u25b2\u25ba\u25bc\u2022\u25e6\u2023",
  "numbers and lines": range(0x2150, 0x2182) + range(0x2500, 0x259f),
  quotes: range(0x2018, 0x201f) + "\u2039\u203a\u00ab\u00bb\u2032\u2033\u2034",
  dashes: range(0x2010, 0x2015) + "\u2212",
  maths: range(0x2200, 0x22ff) + "\u00b1\u00d7\u00f7\u00ac\u00b5\u2030\u2031\u00b0\u2116\u2122\u2103\u2109\u2126\u00bc\u00bd\u00be\u2153\u2154" + range(0x2074, 0x208e),
  Ukrainian: range(0x410, 0x44f) + "\u0404\u0406\u0407\u0490\u0454\u0456\u0457\u0491\u02bc\u0451\u0401",
  Polish: "\u0104\u0106\u0118\u0141\u0143\u00d3\u015a\u0179\u017b\u0105\u0107\u0119\u0142\u0144\u00f3\u015b\u017a\u017c",
  Turkish: "\u00c7\u011e\u0130\u00d6\u015e\u00dc\u00e7\u011f\u0131\u00f6\u015f\u00fc",
  Vietnamese: range(0x1ea0, 0x1ef9) + "\u0102\u0103\u00c2\u00e2\u0110\u0111\u00ca\u00ea\u00d4\u00f4\u01a0\u01a1\u01af\u01b0",
  Greek: range(0x386, 0x38a) + "\u038c" + range(0x38e, 0x3a1) + range(0x3a3, 0x3ce) + range(0x1f00, 0x1f07),
};
const letters = (text: string): string[] => [...text].filter((c) => /\p{Assigned}/u.test(c));

const style = (fontFamily: string, bold = false, italic = false): CharStyle => ({ fontFamily, fontSizePx: 20, bold, italic, underline: false, strikethrough: false, color: "#000000" });
const docOf = (...lines: Run[][]): Document => ({
  section: { pageWidthPx: 3000, pageHeightPx: 3000, marginPx: { top: 50, right: 50, bottom: 50, left: 50 } },
  blocks: lines.map((runs, i) => ({ kind: "paragraph" as const, id: `p${i}`, revision: 0, runs, style: { align: "left" as const, lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } })),
});

describe.each(FONTS)("%s", (family) => {
  it.each(Object.entries(TEXT))("has all %s, itself or by a font that stands in", (_, text) => {
    for (const [bold, italic] of STYLES) {
      const face = resolveFont(family, bold, italic);
      const segs = segmentByFace(letters(text).join(""), face);
      expect(segs.filter((s) => s.missing).map((s) => s.missing)).toEqual([]);
      for (const s of segs) {
        // Nothing falls back to the box of the font, and nothing is drawn on top of what is before it.
        for (const g of s.face.font.layout(s.text).glyphs) expect(g.id, s.text).not.toBe(0);
        expect(segmentWidth(s, 20), s.text).toBeGreaterThan(0);
      }
      expect(segs.map((s) => s.text).join("").normalize("NFC")).toBe(letters(text).join("").normalize("NFC"));
    }
  });

  it("keeps its own line height", () => {
    const face = resolveFont(family, false, false).family;
    const { ascent, descent } = metricsFor(face);
    expect(fontMetrics(charStyleToFont(style(family)))).toEqual({ ascent: Math.round(ascent * 20), descent: Math.round(descent * 20) });
  });

  it("Ukrainian stays bold and italic", () => {
    for (const s of segmentByFace("\u0407\u0436\u0430\u043a \u20b4", resolveFont(family, true, true))) expect(s.face.file).toMatch(/-BoldItalic\.ttf$/);
  });
});

it("the screen is given the same fonts in the same order", () => {
  for (const face of CLONE_FAMILIES) {
    expect(charStyleToFont(style(face))).toBe(`400 20px ${[face, ...standInsFor(face)].join(", ")}`);
    expect(charStyleToFont({ ...style(face), kerningMinPx: 1 })).toBe(`400 20px ${[`${face} Kerned`, ...standInsFor(`${face} Kerned`)].join(", ")}`);
  }
});

describe("as the browser draws it", () => {
  const width = (text: string, family = "Calibri"): number => {
    const ctx = new FontkitMeasureContext();
    ctx.font = `100px ${family}`;
    return ctx.measureText(text).width;
  };
  const drawn = (text: string, family = "Calibri"): string[] => segmentByFace(text, resolveFont(family, false, false)).map((s) => `${s.text}|${s.face.family}`);

  it("a letter and its accent are of one font", () => {
    expect(drawn("e\u0301")).toEqual(["\u00e9|Carlito"]); // it has the letter with the accent, but not the accent
    expect(drawn("\u0430\u0301")).toEqual(["\u0430\u0301|Arimo"]);
    expect(drawn("\u01f5", "Times New Roman")).toEqual(["g\u0301|TimesNewRoman"]);
  });
  it("soft hyphens, joiners and selectors aren't drawn", () => {
    for (const c of ["\u00ad", "\u200b", "\u2060", "\ufeff", "\ufe0f"]) for (const f of FONTS) expect(width(`a${c}b`, f), f).toBeCloseTo(width("ab", f), 5);
  });
  it("emoji ticks look like the others, but are copied from the PDF as themselves", () => {
    const [tick, emoji] = [..."\u2714\u2705"].map((c) => resolveFont("DejaVuSymbols", false, false).font.layout(c).glyphs[0]!);
    expect(emoji!.path.toSVG()).toBe(tick!.path.toSVG());
    expect(emoji!.id).not.toBe(tick!.id);
  });
  it("spaces are as wide as there", () => {
    expect(width("\u00a0")).toBe(width(" "));
    expect(width("\u2009", "Times New Roman")).toBeCloseTo(20, 5);
    expect(width("\u202f", "Times New Roman")).toBeCloseTo(12.5, 5);
  });
});

describe("in the PDF", () => {
  /** Where pdfkit was told to put each piece of text, and how wide it is there. */
  const pieces = async (doc: Document): Promise<{ text: string; from: number; to: number; seen: number }[]> => {
    const { default: PDFDocument } = await import("pdfkit");
    const out: { text: string; from: number; to: number; seen: number }[] = [];
    const proto = PDFDocument.prototype as unknown as { text: (this: PDFKit.PDFDocument, text: string, x: number, y: number, options?: { wordSpacing?: number }) => unknown };
    const original = proto.text;
    proto.text = function (text, x, y, options) {
      const wordSpacing = options?.wordSpacing ?? 0;
      const end = (t: string): number => x + this.widthOfString(t) + (t.split(" ").length - 1) * wordSpacing;
      out.push({ text, from: x, to: end(text), seen: end(text.trimEnd()) });
      return original.call(this, text, x, y, options);
    };
    try {
      await renderPdf(doc);
    } finally {
      proto.text = original;
    }
    return out;
  };

  it.each(FONTS)("%s: nothing overlaps", async (family) => {
    const text = "\u20b4 100 \u20bf \u2192 \u2713 \u0407\u0436\u0430\u043a \u2611 \u2153 end";
    const line = await pieces(docOf([{ text, style: style(family) }]));
    for (let i = 1; i < line.length; i++) expect(Math.abs(line[i]!.from - line[i - 1]!.to), line[i]!.text).toBeLessThan(0.01);
    expect(line.map((p) => p.text).join("")).toBe(text.replace("\u20bf", "\u25a1"));
  });

  const LINES: (string | { kerned: string })[] = [
    "\u2705 12\u202f500 \u20b4, 30% \u2192 two  spaces \u274c and words ",
    // Not widened, also where the font has none of its own, as Calibri.
    "\u2705\u00a0a tick, 5\u00a0kg \u274c\u00a0and\u2003words ",
    { kerned: "To Vera, 5 of 7 Tables. A V, Your Text " },
    { kerned: "word \u2705 AV To \u274c\u00a0Your 7 " },
  ];
  it.each(FONTS.flatMap((family) => LINES.map((part) => ({ family, part }))))("$family: a justified line ends at the margin, whatever spaces are in it: $part", async ({ family, part }) => {
    const text = (typeof part === "string" ? part : part.kerned).repeat(40).trim();
    const doc = docOf([{ text, style: { ...style(family), ...(typeof part === "string" ? {} : { kerningMinPx: 1 }) } }]);
    (doc.blocks[0] as Paragraph).style.align = "justify";
    const drawn = (await pieces(doc)).filter((p) => p.text.trim() !== "");
    expect(drawn.map((p) => p.text).join("").replace(/\s/g, "")).toBe(text.replace(/\s/g, ""));
    const ends = drawn.filter((p, i) => drawn[i + 1] && drawn[i + 1]!.from < p.from).map((p) => p.seen);
    expect(ends.length).toBeGreaterThan(1);
    for (const end of ends) expect(Math.abs(end - 2950)).toBeLessThan(0.05);
  });

  it("says which characters no font has, once each", async () => {
    const { warnings } = await renderPdf(docOf([{ text: "\u20bf \u20bf \u{1f600}\ufe0f", style: style("Calibri") }], [{ text: "\u20bf", style: style("Arial") }]));
    expect(warnings).toEqual([{ code: "character-missing", detail: "\u20bf \u{1f600}\ufe0f", count: 2 }]);
    expect((await renderPdf(docOf([{ text: "\u20b4", style: style("Cambria") }]))).warnings).toEqual([]);
  });
});
