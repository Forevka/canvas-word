// Where a paragraph's number stands: before its text wherever that is, and without a tab behind it (w:suff) the text
// goes on right after it, as in Word.
import "./test-canvas-setup";

import { beforeEach, describe, expect, it } from "vitest";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type Block, type Document, type ListLevel, type Paragraph, type ParaStyle } from "@cw/shared";
import { createLayoutEngine } from "./engine";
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

describe("a number without a tab behind it", () => {
  it("has the text right after it, however long it is", () => {
    for (const text of ["%1.", "A very long number %1."]) {
      const { number, lines } = places(doc({ text, indentLeftPx: 30, hangingPx: 30, carried: SPACE }, para(TEXT)));
      expect(number).toBeCloseTo(0, 1);
      expect(lines[0]).toBeCloseTo(wide(`${text.replace("%1", "1")} `), 1);
    }
    expect(places(doc({ text: "%1.", carried: { "w:suff": '<w:suff w:val="nothing"/>' } }, para(TEXT))).lines[0]).toBeCloseTo(wide("1."), 1);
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
