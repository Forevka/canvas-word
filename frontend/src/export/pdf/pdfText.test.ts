// Text read back from the PDF: every word where the layout put it, the spaces between
// them, and, in right-to-left text, the glyphs of each word in the order they are seen.
import { inflateSync } from "node:zlib";
import { defaultListDefinition, type CharStyle, type Document, type Paragraph, type ParaStyle, type Run, type TableBlock } from "@cw/shared";
import { beforeAll, describe, expect, it } from "vitest";
import { DocumentBuilder } from "../../builder";
import { installMeasureHost } from "../shared/measureHost";
import { renderPdf } from "./renderPdf";

beforeAll(() => installMeasureHost());

interface Piece { x: number; end: number; y: number; text: string; glyphs: { x: number; end: number }[] }

/** The text operations of a PDF from pdfkit: where each starts and ends, and what it shows. */
function piecesOf(bytes: Uint8Array): Piece[] {
  const file = Buffer.from(bytes).toString("latin1");
  const objects = new Map<string, { dict: string; data: string }>();
  for (const [, id, body] of file.matchAll(/(\d+) 0 obj\n([\s\S]*?)\nendobj/g)) {
    const at = body!.indexOf("stream\n");
    const dict = at < 0 ? body! : body!.slice(0, at);
    let data = at < 0 ? "" : body!.slice(at + 7, body!.lastIndexOf("\nendstream"));
    if (dict.includes("FlateDecode")) data = inflateSync(Buffer.from(data, "latin1")).toString("latin1");
    objects.set(id!, { dict, data });
  }
  const ref = (dict: string, key: string): string => new RegExp(`/${key} \\[?(\\d+) 0 R`).exec(dict)![1]!;
  const fonts = new Map<string, { text: Map<number, string>; width: number[] }>();
  for (const { dict } of objects.values()) {
    for (const [, name, id] of dict.matchAll(/\/(F\d+) (\d+) 0 R/g)) {
      const font = objects.get(id!)!.dict;
      const cmap = objects.get(ref(font, "ToUnicode"))!.data;
      const text = new Map<number, string>();
      // One range from glyph 0, with a list of what each glyph stands for.
      const list = /<0000> <[0-9a-f]+> \[([\s\S]*?)\]\n/.exec(cmap)![1]!;
      [...list.matchAll(/<([0-9a-f ]*)>/g)].forEach(([, hex], gid) => {
        text.set(gid, hex!.split(" ").filter(Boolean).map((u) => String.fromCharCode(...u.match(/.{4}/g)!.map((h) => parseInt(h, 16)))).join(""));
      });
      const descendant = objects.get(ref(font, "DescendantFonts"))!.dict;
      const width = /\/W \[0 \[([^\]]*)\]/.exec(descendant)![1]!.trim().split(/\s+/).map(Number);
      fonts.set(name!, { text, width });
    }
  }
  const pieces: Piece[] = [];
  for (const { data } of objects.values()) {
    // Text stretched to a width is drawn under a transformation of its own, saved around it.
    let stretch = [1, 0];
    const saved: number[][] = [];
    for (const [, operator, block] of data.matchAll(/(?<=\n)(?:(q|Q|\S+ 0 0 1\.?0* \S+ \S+ cm)|BT\n([\s\S]*?)\nET)(?=\n)/g)) {
      if (operator === "q") saved.push(stretch);
      else if (operator === "Q") stretch = saved.pop()!;
      else if (operator) {
        const [a, , , , e] = operator.split(" ").map(Number);
        if (a !== 1) stretch = [a!, e!];
      }
      if (block === undefined) continue;
      let [x, y, size, spacing] = [0, 0, 0, 0];
      let font = fonts.get("F1")!;
      let piece: Piece | undefined;
      for (const line of block!.split("\n")) {
        let m: RegExpExecArray | null;
        if ((m = /^1 0 0 1 (\S+) (\S+) Tm$/.exec(line))) x = Number(m[1]), (y ||= Number(m[2]));
        else if ((m = /^\/(F\d+) (\S+) Tf$/.exec(line))) (font = fonts.get(m[1]!)!), (size = Number(m[2]));
        else if ((m = /^(\S+) Tc$/.exec(line))) spacing = Number(m[1]);
        else if ((m = /^\[(.*)\] TJ$/.exec(line))) {
          piece ??= { x, end: x, y, text: "", glyphs: [] };
          for (const [, hex, adjust] of m[1]!.matchAll(/<([0-9a-f]*)>|(-?[\d.]+)/g)) {
            if (adjust !== undefined) x -= (Number(adjust) / 1000) * size;
            else for (const g of hex!.match(/.{4}/g) ?? []) {
              const gid = parseInt(g, 16);
              // A glyph of several letters of a right-to-left script has them in reading order.
              piece.text += [...font.text.get(gid)!].reverse().join("");
              const from = x;
              x += (font.width[gid]! / 1000) * size + spacing;
              piece.glyphs.push({ x: from, end: x });
              piece.end = Math.max(piece.end, x);
            }
          }
        }
      }
      if (piece) pieces.push({ ...piece, x: stretch[0]! * piece.x + stretch[1]!, end: stretch[0]! * piece.end + stretch[1]! });
    }
  }
  return pieces;
}

/** The text of a PDF as it is seen: a string per line, from the left. */
function seen(bytes: Uint8Array): string[] {
  const lines: { y: number; pieces: Piece[] }[] = [];
  for (const piece of piecesOf(bytes)) {
    let line = lines.find((l) => Math.abs(l.y - piece.y) < 2);
    if (!line) lines.push((line = { y: piece.y, pieces: [] }));
    line.pieces.push(piece);
  }
  return lines.sort((a, b) => b.y - a.y).map((line) => {
    let text = "";
    let end: number | undefined;
    for (const p of line.pieces.sort((a, b) => a.x - b.x)) {
      // Words that touch read as one.
      if (end !== undefined && p.x - end > 2 && !text.endsWith(" ") && !p.text.startsWith(" ")) text += " ";
      text += p.text;
      end = p.end;
    }
    return text.replace(/ +/g, " ").trim();
  });
}

const CHAR: CharStyle = { fontFamily: "Times New Roman", fontSizePx: 20, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
const PARA: ParaStyle = { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const run = (text: string, style: Partial<CharStyle> = {}): Run => ({ text, style: { ...CHAR, ...style } });
let ids = 0;
const para = (runs: string | Run[], style: Partial<ParaStyle> = {}): Paragraph => ({ kind: "paragraph", id: `p${ids++}`, revision: 0, runs: typeof runs === "string" ? [run(runs)] : runs, style: { ...PARA, ...style } });
const rtl = (runs: string | Run[], style: Partial<ParaStyle> = {}): Paragraph => para(runs, { direction: "rtl", ...style });
const docOf = (blocks: Document["blocks"], width = 700): Document => ({ section: { pageWidthPx: width, pageHeightPx: 900, marginPx: { top: 50, right: 50, bottom: 50, left: 50 } }, blocks });
const read = async (...blocks: Document["blocks"]): Promise<string[]> => seen((await renderPdf(docOf(blocks))).bytes);
/** As it is seen, for text that is read from the right throughout. */
const back = (text: string): string => [...text].reverse().join("");

const HEBREW = "בית ספר מקיף עירוני";
const ARABIC = "سلسلة زاد في الدنيا";

describe("right-to-left text in the PDF", () => {
  it.each([["Hebrew", HEBREW], ["Arabic", ARABIC]])("keeps %s words apart and in their places", async (_, text) => {
    expect(await read(rtl(text))).toEqual([back(text)]);
    expect(await read(para(text))).toEqual([back(text)]);
  });

  it("keeps them apart in a fragment of several words, in a font that has the letters", async () => {
    expect(await read(rtl([run(HEBREW, { fontFamily: "NotoSansHebrew" })]))).toEqual([back(HEBREW)]);
  });

  it("keeps the space on both sides of a change of direction", async () => {
    expect(await read(rtl("אב Word גד"))).toEqual(["דג Word בא"]);
    expect(await read(para("one אב גד two"))).toEqual(["one דג בא two"]);
  });

  it("reads numbers from the left", async () => {
    expect(await read(rtl("אב 12.5 גד"))).toEqual(["דג 12.5 בא"]);
    expect(await read(rtl("שנה 2024"))).toEqual(["2024 הנש"]);
    expect(await read(rtl("عام ١٢٣"))).toEqual(["١٢٣ ماع"]);
  });

  it("mirrors brackets, and puts them and the stops where they are seen", async () => {
    expect(await read(rtl("אב (גד) הו."))).toEqual([".וה (דג) בא"]);
    expect(await read(rtl("(אב גד)"))).toEqual(["(דג בא)"]);
  });

  it("leaves Latin text of a run marked right-to-left as it is", async () => {
    expect(await read(para([run("Cs > Ba", { rtl: true })]))).toEqual(["Cs > Ba"]);
  });

  it("keeps vowel marks with the text", async () => {
    const [line] = await read(rtl("שָׁלוֹם רָב"));
    expect(line!.replace(/\p{M}/gu, "")).toBe("בר םולש");
    expect(line!.match(/\p{M}/gu)).toHaveLength(4);
  });

  it("keeps the words apart on justified lines", async () => {
    const words = Array.from({ length: 30 }, () => HEBREW).join(" ");
    for (const family of ["Times New Roman", "NotoSansHebrew"]) {
      const lines = await read(rtl([run(words, { fontFamily: family })], { align: "justify" }));
      expect(lines.length).toBeGreaterThan(2);
      expect(lines.map(back).join(" ")).toBe(words);
    }
  });

  it("does so in table cells and footnotes", async () => {
    const table: TableBlock = { kind: "table", id: "t", revision: 0, rows: [{ cells: [{ id: "c", blocks: [rtl(HEBREW)] }, { id: "d", blocks: [rtl(ARABIC)] }] }] };
    expect((await read(table))[0]).toBe(`${back(HEBREW)} ${back(ARABIC)}`);
    const noted: Document = { ...docOf([rtl([run("אב"), run("1", { footnoteRef: "n", verticalAlign: "super" })])]), footnotes: { n: [rtl(HEBREW)] } };
    expect(seen((await renderPdf(noted)).bytes).join("|")).toContain(back(HEBREW));
  });

  it("does not move the words of a left-to-right justified line", async () => {
    const lines = await read(para([run("one two three "), run("four five "), run("six seven eight nine ten ".repeat(8))], { align: "justify" }));
    expect(lines.join(" ")).toBe("one two three four five " + "six seven eight nine ten ".repeat(8).trim());
  });
});

// Text that no line reordering has touched: it can hold both directions in one piece.
describe("right-to-left text that is drawn in one piece", () => {
  const labelled = async (label: string): Promise<string[]> => {
    const list = defaultListDefinition("decimal");
    const lists = { l: { ...list, levels: list.levels.map((l) => ({ ...l, text: label })) } };
    return seen((await renderPdf({ ...docOf([para("text", { list: { listId: "l", level: 0 } })]), lists })).bytes);
  };

  it.each([["Hebrew", "פרק"], ["Arabic", "فصل"]])("reads a %s list label from the right and its number from the left", async (_, word) => {
    // The number belongs to the word before it: it is seen on its left.
    expect(await labelled(`${word} %1`)).toEqual([`1 ${back(word)} text`]);
  });

  it("does so behind a tab in a left-to-right paragraph", async () => {
    expect((await read(para("one\tאבג דהו 12")))[0]!.replace(/\s+/g, " ")).toBe("one 12 והד גבא");
  });

  it("does not turn the number of a field result around", async () => {
    const field = run("עמוד 12 מתוך", { fieldId: "f" });
    expect(await read(rtl([run("אבג "), field, run(" דהו")]))).toEqual(["והד ךותמ 12 דומע גבא"]);
  });
});

describe("letter spacing in the PDF", () => {
  const SPACED = { letterSpacingPx: 5 };

  // Noto Sans Hebrew shifts glyphs, after which pdfkit places the next one without the spacing.
  it.each(["Times New Roman", "NotoSansHebrew"])("moves every Hebrew letter on by the spacing (%s)", async (fontFamily) => {
    const word = "ספרים";
    const style: Partial<CharStyle> = { fontFamily, letterSpacingPx: 4 };
    const pieces = piecesOf((await renderPdf(docOf([para([run(word, style)])]))).bytes).sort((a, b) => a.x - b.x);
    expect(pieces.map((p) => p.text).join("")).toBe(back(word));
    // Each starts where the one before ends, spacing and all: none lies on another.
    const letters = pieces.flatMap((p) => p.glyphs);
    for (const [i, next] of letters.slice(1).entries()) expect(Math.abs(next.x - letters[i]!.end)).toBeLessThan(0.7);
  });

  // The space a line wraps at hangs beyond its end: stretched with the text, it would narrow it.
  it("does not squeeze joined letters on a line that wraps", async () => {
    const text = `${ARABIC} `.repeat(12).trim();
    const pieces = piecesOf((await renderPdf(docOf([rtl([run(text, { letterSpacingPx: 2 })])], 400))).bytes);
    const rows = new Map<number, Piece[]>();
    for (const p of pieces) rows.set(Math.round(p.y), [...(rows.get(Math.round(p.y)) ?? []), p]);
    expect(rows.size).toBeGreaterThan(2);
    for (const row of rows.values()) {
      expect(row.sort((a, b) => a.x - b.x)[0]!.text).not.toMatch(/^ /);
      // The right margin, within what shaping differs by.
      expect(Math.abs(Math.max(...row.map((p) => p.end)) - (400 - 50))).toBeLessThan(3.5);
    }
  });

  // What follows starts where the spaced text ends, so that was drawn as wide as it was laid out.
  const gap = async (runs: Run[]): Promise<number> => {
    const pieces = piecesOf((await renderPdf(docOf([para(runs)]))).bytes);
    const next = pieces.find((p) => p.text === "x")!;
    return next.x - Math.max(...pieces.filter((p) => p !== next).map((p) => p.end));
  };

  it.each([
    ["expanded", "abcdef", SPACED],
    ["condensed", "abcdefabcdefabcdef", { letterSpacingPx: -1 }],
    ["with a ligature", "office", { ...SPACED, fontFamily: "Calibri" }],
    ["with accents written apart", "e\u0301e\u0301e\u0301", SPACED],
  ])("draws %s text as wide as it was laid out", async (_, text, style) => {
    expect(Math.abs(await gap([run(text, style), run("x", { bold: true })]))).toBeLessThan(1);
  });

  it("can still be read, without spaces between the letters", async () => {
    expect(await read(para([run("office fit", SPACED), run(" end")]))).toEqual(["office fit end"]);
  });

  it("keeps vowel marks with their letters", async () => {
    const [line] = await read(rtl([run("שָׁלוֹם", SPACED)]));
    expect(line!.replace(/\p{M}/gu, "")).toBe("םולש");
  });

  it("keeps Arabic letters joined: the text is stretched, not spaced", async () => {
    const plain = piecesOf((await renderPdf(docOf([rtl([run(ARABIC)])]))).bytes);
    const spaced = piecesOf((await renderPdf(docOf([rtl([run(ARABIC, SPACED)])]))).bytes);
    expect(spaced.map((p) => p.text).join("")).toBe(plain.map((p) => p.text).join(""));
  });
});

describe("sources in the PDF", () => {
  it("are numbered by the alphabet where the document says so, in the text and in the list", async () => {
    const doc = DocumentBuilder.create()
      .sources(["Їжак", "Ґудзь", "Гущак"].map((family) => ({ tag: family, type: "book" as const, title: "Річки", author: [{ family }] })))
      .citationStyle("dstu", { order: "alphabet" })
      .paragraph("A ").citation("Їжак").text(" b ").citation("Гущак")
      .end().bibliography({ heading: false, all: true })
      .build();
    expect(seen((await renderPdf(doc)).bytes).slice(0, 4)).toEqual(["A [3] b [1]", "1. Гущак Річки.", "2. Ґудзь Річки.", "3. Їжак Річки."]);
  });
});
