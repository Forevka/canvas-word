// Where a paragraph's number stands: before its text wherever that is, and without a tab behind it (w:suff) the text
// goes on right after it, as in Word.
import "./test-canvas-setup";

import { beforeEach, describe, expect, it } from "vitest";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type Block, type Document, type ListLevel, type Paragraph, type ParaStyle, type TableBlock } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import { caretRect } from "./geometry";
import { charStyleToFont, measureTextWidth } from "./metrics";
import type { PlacedBlock } from "./layoutTree";

const SPACE = { "w:suff": '<w:suff w:val="space"/>' };
const TEXT = "Theory";
const wide = (text: string): number => measureTextWidth(text, charStyleToFont(DEFAULT_CHAR_STYLE));
const para = (text: string, style: Partial<ParaStyle> = {}, id = "p"): Paragraph =>
  ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: { ...DEFAULT_CHAR_STYLE } }], style: { ...DEFAULT_PARA_STYLE, list: { listId: "l", level: 0 }, ...style } });
const WIDTH = 400;
const LEFT = 50;
const doc = (level: Partial<ListLevel>, ...blocks: Block[]): Document => ({
  blocks,
  section: { pageWidthPx: WIDTH + 2 * LEFT, pageHeightPx: 1000, marginPx: { top: 50, right: LEFT, bottom: 50, left: LEFT } },
  lists: { l: { id: "l", levels: [{ format: "decimal", text: "CHAPTER %1.", indentLeftPx: 0, hangingPx: 0, start: 1, ...level }] } },
});
let engine = createLayoutEngine();
beforeEach(() => { engine = createLayoutEngine(); });
/** Where the number starts, where the text of each line starts, and where the first ends, from the margin. */
const places = (d: Document): { number: number; lines: number[]; end: number } => {
  const placed = engine.layout(d).pages[0]!.blocks.find((b): b is PlacedBlock => "lines" in b && b.blockId === "p")!;
  const first = placed.lines[0]!.fragments;
  return {
    number: placed.marker!.x - LEFT,
    lines: placed.lines.map((l) => placed.x + Math.min(...l.fragments.map((f) => f.x)) - LEFT),
    end: placed.x + Math.max(...first.map((f) => f.x + f.width)) - LEFT,
  };
};

describe("the number of a centred paragraph", () => {
  it("is in the middle together with the text", () => {
    const { number, lines, end } = places(doc({ carried: SPACE }, para(TEXT, { align: "center" })));
    expect(lines[0]).toBeCloseTo(number + wide("CHAPTER 1. "), 1);
    expect(number).toBeCloseTo(WIDTH - end, 1);
  });

  it("stands as far before the text as its level says where a tab is between them", () => {
    for (const align of ["center", "right"] as const) {
      const { number, lines } = places(doc({ indentLeftPx: 100, hangingPx: 100 }, para(TEXT, { align })));
      expect(lines[0]! - number).toBeCloseTo(100, 1);
      expect(number).toBeGreaterThan(20);
    }
  });

  it("isn't under the text where it is longer than its level has room for: the tab goes to the next stop", () => {
    for (const align of ["center", "right"] as const) {
      const style = { align, tabStops: [{ posPx: 120, align: "left" as const, leader: "none" as const }] };
      for (const [own, gap] of [[{}, 96], [style, 120]] as const) {
        const { number, lines, end } = places(doc({}, para(TEXT, { align, ...own })));
        expect(lines[0]! - number).toBeCloseTo(gap, 1);
        expect(gap).toBeGreaterThan(wide("CHAPTER 1."));
        expect(align === "center" ? number : 0).toBeCloseTo(WIDTH - end, 1);
      }
    }
  });

  it("has its text a space behind it where the next tab stop is far away", () => {
    for (const align of ["left", "right"] as const) {
      const { number, lines } = places(doc({}, para("Theory of bridges", { align: "center", tabStops: [{ posPx: WIDTH, align, leader: "none" }] })));
      expect(lines).toHaveLength(1);
      expect(lines[0]! - number).toBeCloseTo(wide("CHAPTER 1. "), 1);
    }
  });

  it("is in the middle alone while there is no text", () => {
    const placed = engine.layout(doc({ carried: SPACE }, para("", { align: "center" }))).pages[0]!.blocks[0] as PlacedBlock;
    expect(placed.marker!.x - LEFT + wide("CHAPTER 1. ") / 2).toBeCloseTo(WIDTH / 2, 1);
  });

  it("doesn't move the lines after the first", () => {
    const { lines } = places(doc({ carried: SPACE }, para("word ".repeat(30).trim(), { align: "center" })));
    const alone = places({ ...doc({ text: " ", carried: SPACE }, para("word ".repeat(30).trim(), { align: "center" })) });
    expect(lines.length).toBeGreaterThan(2);
    expect(lines[1]).toBeCloseTo(alone.lines[1]!, 1);
  });
});

describe("a number with a tab behind it, as measured in Word with Times New Roman 14", () => {
  // In points from the margin: the number, and the title "BRIDGES". Letters are narrower in these tests, hence two more.
  const style = { ...DEFAULT_CHAR_STYLE, fontFamily: "Times New Roman, serif", fontSizePx: 18.67 };
  const title = (align: ParaStyle["align"]): Paragraph => ({ ...para("", { align }), runs: [{ text: "BRIDGES", style }] });
  it.each([
    ["0/0", { indentLeftPx: 0, hangingPx: 0 }, 0, 108],
    ["720/360", { indentLeftPx: 48, hangingPx: 24 }, 18, 108],
  ])("left and hanging %s", (_, level, number, text) => {
    const left = places(doc({ text: "CHAPTER %1...", ...level }, title("left")));
    expect(left.number * 0.75).toBeCloseTo(number, 1);
    expect(left.lines[0]! * 0.75).toBeCloseTo(text, 1);
    const centre = places(doc({ text: "CHAPTER %1...", ...level }, title("center")));
    expect((centre.lines[0]! - centre.number) * 0.75).toBeCloseTo(text - number, 1);
  });

  it("hangs where it fits, and the lines after the first start where the level says", () => {
    const text = "word ".repeat(40).trim();
    const fits = places(doc({ text: "%1.", indentLeftPx: 48, hangingPx: 24 }, para(text)));
    expect([fits.number, fits.lines[0], fits.lines[1]]).toEqual([24, 48, 48]);
    const long = places(doc({ indentLeftPx: 48, hangingPx: 24 }, para(text)));
    expect([long.number, long.lines[0], long.lines[1]]).toEqual([24, 144, 48]);
  });

  it("of our own lists may be a little longer, so that the text after \"10.\" stays below that after \"9.\"", () => {
    const level = { text: "%1.", indentLeftPx: 40, hangingPx: wide("10.") - 3 };
    const nine = Array.from({ length: 9 }, (_, i) => para("x", {}, `b${i}`));
    expect(places(doc(level, ...nine, para(TEXT))).lines[0]).toBeCloseTo(40, 1);
    expect(places(doc({ ...level, carried: { "w:lvlJc": '<w:lvlJc w:val="left"/>' } }, ...nine, para(TEXT))).lines[0]).toBeCloseTo(48, 1);
  });

  it("comes with a space where the first word would be broken behind the stop", () => {
    const narrow = { ...doc({ text: "%1." }, para(TEXT)), section: { pageWidthPx: wide(`1. ${TEXT}`) + 1 + 2 * LEFT, pageHeightPx: 1000, marginPx: { top: 50, right: LEFT, bottom: 50, left: LEFT } } };
    for (let again = 0; again < 2; again++) {
      const { number, lines } = places(narrow);
      expect([number, lines.length]).toEqual([0, 1]);
      expect(lines[0]).toBeCloseTo(wide("1. "), 1);
    }
  });

  it("has a line to itself where the first word fits only below it", () => {
    const narrow = { ...doc({ text: "%1." }, para(TEXT)), section: { pageWidthPx: wide(TEXT) + 1 + 2 * LEFT, pageHeightPx: 1000, marginPx: { top: 50, right: LEFT, bottom: 50, left: LEFT } } };
    const tree = engine.layout(narrow);
    const { lines } = tree.pages[0]!.blocks[0] as PlacedBlock;
    expect(lines.map((l) => l.fragments.map((f) => f.text).join(""))).toEqual(["", TEXT]);
    expect(places(narrow).number).toBe(0);
    expect(caretRect(tree, { blockId: "p", offset: 0 })!.y).toBeCloseTo(50 + lines[1]!.y, 1);
  });

  it("has one line to itself and not one in every column where they are of unequal width and a line high", () => {
    const narrow = doc({ text: "%1." }, para(TEXT, { widowControl: false }));
    const room = wide(TEXT) + 1;
    narrow.section = { pageWidthPx: 2 * room + 5 + 10 + 2 * LEFT, pageHeightPx: 125, marginPx: { top: 50, right: LEFT, bottom: 50, left: LEFT }, columns: { count: 2, gapPx: 10, cols: [{ widthPx: room, spaceAfterPx: 10 }, { widthPx: room + 5, spaceAfterPx: 0 }] } };
    const pages = engine.layout(narrow).pages.map((page) => page.blocks.map((b) => ("lines" in b ? b.lines.map((l) => l.fragments.map((f) => f.text).join("")) : [])));
    expect(pages).toEqual([[[""], [TEXT]]]);
  });

  it("has a line to itself also where the first word is of two sizes", () => {
    const both = para(TEXT);
    both.runs = [{ text: "T", style: { ...DEFAULT_CHAR_STYLE, fontSizePx: 8 } }, { text: "heory", style: { ...DEFAULT_CHAR_STYLE, fontSizePx: 20 } }];
    const room = both.runs.reduce((sum, r) => sum + measureTextWidth(r.text, charStyleToFont(r.style)), 0) + 1;
    const narrow = { ...doc({ text: "%1." }, both), section: { pageWidthPx: room + 2 * LEFT, pageHeightPx: 1000, marginPx: { top: 50, right: LEFT, bottom: 50, left: LEFT } } };
    const { lines } = engine.layout(narrow).pages[0]!.blocks[0] as PlacedBlock;
    expect(lines.map((l) => l.fragments.map((f) => f.text).join(""))).toEqual(["", TEXT]);
  });

  it("is laid out afresh in a table when it gets longer and ends at the same stop", () => {
    const cell = (inside: Paragraph, width: number): TableBlock => ({ kind: "table", id: "t", revision: 0, rows: [{ cells: [{ id: "c", blocks: [inside] }] }], preferredWidth: { type: "px", value: width } });
    const base = doc({ text: "%1." });
    for (let width = 70; width < 130; width += 5) {
      const table = cell(para(TEXT, {}, "inside"), width);
      const before = (n: number): Document => ({ ...base, blocks: [...Array.from({ length: n }, (_, i) => para("x", {}, `b${i}`)), table] });
      const engine = createLayoutEngine();
      engine.layout(before(8));
      expect(engine.layout(before(9)).pages[0]!.blocks.at(-1)).toEqual(createLayoutEngine().layout(before(9)).pages[0]!.blocks.at(-1));
    }
  });

  it("has the place that its paragraph gives it where its level gives none", () => {
    const own = { "w:ind": '<w:ind w:left="450" w:hanging="450"/>', "w:numPr": '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="l"/></w:numPr>' };
    const { number, lines } = places(doc({ text: "%1." }, para(TEXT, { indentLeftPx: 30, carried: own })));
    expect([number, lines[0]]).toEqual([0, 30]);
  });

  it("has the title at the stop that the level brings", () => {
    const tabs = '<w:pPr><w:tabs><w:tab w:val="num" w:pos="1800"/></w:tabs><w:ind w:left="0" w:firstLine="0"/></w:pPr>';
    expect(places(doc({ carried: { "w:pPr": tabs } }, para(TEXT))).lines[0]).toBeCloseTo(120, 1);
    const cleared = para(TEXT, { tabStops: [{ posPx: 120, align: "left", leader: "none", cleared: true }] });
    expect(places(doc({ carried: { "w:pPr": tabs } }, cleared)).lines[0]).toBeCloseTo(96, 1);
  });
});

describe("a number without a tab behind it", () => {
  it("has the text right after it, however long it is", () => {
    for (const text of ["%1.", "A very long number %1."]) {
      const { number, lines } = places(doc({ text, indentLeftPx: 30, hangingPx: 30, carried: SPACE }, para(TEXT)));
      expect(number).toBeCloseTo(0, 1);
      expect(lines[0]).toBeCloseTo(wide(`${text.replace("%1", "1")} `), 1);
    }
    expect(places(doc({ text: "%1.", carried: { "w:suff": '<w:suff w:val="nothing"/>' } }, para(TEXT))).lines[0]).toBeCloseTo(wide("1."), 1);
  });

  it("is where the line begins if the text has a tab of its own", () => {
    const { number, lines } = places(doc({ text: "%1.", carried: { "w:suff": '<w:suff w:val="nothing"/>' } }, para(`\t${TEXT}`)));
    expect(number).toBeCloseTo(0, 1);
    expect(lines[0]).toBeCloseTo(48, 1);
  });

  it("is beside its text from right to left, also in a cell, and on the page while it is empty beside a picture", () => {
    const p = para("שלום", { direction: "rtl", align: "right" });
    const table = { kind: "table", id: "t", revision: 0, rows: [{ cells: [{ blocks: [p] }] }] } as unknown as Block;
    for (const b of [p, table]) {
      const placed = JSON.parse(JSON.stringify(engine.layout(doc({ carried: SPACE }, b)))) as unknown;
      const found: PlacedBlock[] = [];
      const walk = (v: unknown): void => { if (v && typeof v === "object") { if ((v as PlacedBlock).blockId === "p" && "lines" in v) found.push(v as PlacedBlock); else Object.values(v).forEach(walk); } };
      walk(placed);
      const [text] = found[0]!.lines[0]!.fragments;
      expect(found[0]!.marker!.x).toBeGreaterThanOrEqual(found[0]!.x + text!.x + text!.width - 0.1);
      expect(found[0]!.marker!.x + wide("CHAPTER 1.")).toBeLessThanOrEqual(LEFT + WIDTH + 1);
    }
    const picture = { kind: "image", id: "pic", revision: 0, src: "x", widthPx: 100, heightPx: 100, align: "left", wrap: "square" } as unknown as Block;
    for (const align of ["left", "center", "right"] as const) {
      const placed = engine.layout(doc({ carried: SPACE }, picture, para("", { align }))).pages[0]!.blocks.find((b): b is PlacedBlock => "lines" in b && b.blockId === "p")!;
      expect(placed.marker!.x).toBeGreaterThanOrEqual(LEFT - 0.1);
      expect(placed.marker!.x + wide("CHAPTER 1. ")).toBeLessThanOrEqual(LEFT + WIDTH + 0.1);
    }
  });

  it("starts further in where its level says so, and the other lines don't", () => {
    const { number, lines } = places(doc({ hangingPx: -40, carried: SPACE }, para("word ".repeat(30).trim())));
    expect(number).toBeCloseTo(40, 1);
    expect(lines[1]).toBeCloseTo(0, 1);
  });

  it("is measured again when it gets longer, also in a table", () => {
    const level = { text: "%1.", carried: SPACE };
    const cell = (b: Block): Block => ({ kind: "table", id: "t", revision: 0, rows: [{ cells: [{ blocks: [b] }] }] }) as unknown as Block;
    const textX = (d: Document): number => {
      let at = NaN;
      const walk = (v: unknown): void => {
        if (Array.isArray(v)) v.forEach(walk);
        else if (v && typeof v === "object") {
          const b = v as Partial<PlacedBlock>;
          if (b.blockId === "p" && b.lines) at = b.lines[0]!.fragments[0]!.x;
          else Object.values(v).forEach(walk);
        }
      };
      walk(engine.layout(d));
      return at;
    };
    const nine = Array.from({ length: 9 }, (_, i) => para("x", {}, `b${i}`));
    for (const wrap of [(b: Block): Block => b, cell]) {
      const item = wrap(para(TEXT));
      expect(textX(doc(level, item))).toBeCloseTo(wide("1. "), 1);
      expect(textX(doc(level, ...nine, item))).toBeCloseTo(wide("10. "), 1);
    }
  });
});
