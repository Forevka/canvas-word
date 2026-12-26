// What Word does with text that finds no room: beside pictures, in rows taller than a page, after tabs.
import "./test-canvas-setup";

import { describe, expect, it } from "vitest";
import type { Block, CharStyle, Document, ImageBlock, Paragraph, ParaStyle } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import type { LayoutTree, Page, PlacedBlock } from "./layoutTree";

const CHAR: CharStyle = { fontFamily: "Georgia, serif", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
const PARA: ParaStyle = { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };

const words = (n: number, word = "word"): string => Array.from({ length: n }, (_, i) => `${word}${i}`).join(" ");
const para = (id: string, runs: string | [string, Partial<CharStyle>?][], style: Partial<ParaStyle> = {}): Paragraph => ({
  kind: "paragraph", id, revision: 0, style: { ...PARA, ...style },
  runs: (typeof runs === "string" ? [[runs] as [string]] : runs).map(([text, s]) => ({ text, style: { ...CHAR, ...s } })),
});
const picture = (id: string, widthPx: number, heightPx: number): ImageBlock => ({ kind: "image", id, revision: 0, src: "x", widthPx, heightPx, align: "left", wrap: "square" });
const doc = (blocks: Block[], more: Partial<Document> = {}, section: Partial<Document["section"]> = {}): Document => ({
  section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 }, ...section }, blocks, ...more,
});
const layout = (d: Document): LayoutTree => createLayoutEngine().layout(d);

const textOf = (b: PlacedBlock): string => b.lines.map((l) => l.fragments.map((f) => f.text).join("")).join("|");
const bottomOf = (b: PlacedBlock): number => b.y + b.lines.at(-1)!.y + b.lines.at(-1)!.height;
const placed = (page: Page, id: string): PlacedBlock[] => page.blocks.filter((b) => b.blockId === id);

describe("a note whose number stands beside a picture", () => {
  const noted = (id: string, note: string, before: number): Paragraph => para(id, [[words(before)], ["1", { footnoteRef: note }], [" and after"]]);
  const footnotes = { n1: [para("note1", "the first note")], n2: [para("note2", "the second note")] };

  it("is at the bottom of its page", () => {
    const tree = layout(doc([picture("pic", 200, 200), noted("p", "n1", 10)], { footnotes }));
    const page = tree.pages[0]!;
    expect(page.footnoteRuleY).toBeGreaterThan(bottomOf(placed(page, "p")[0]!));
    expect(bottomOf(placed(page, "note1")[0]!)).toBeCloseTo(page.contentBottomPx, 0);
  });

  it("has room there: the text goes on on the next page", () => {
    const filler = Array.from({ length: 36 }, (_, i) => para(`f${i}`, "a line"));
    const tree = layout(doc([...filler, picture("pic", 200, 60), para("p", [[words(60)], ["1", { footnoteRef: "n1" }], [` ${words(60)}`]])], { footnotes }));
    const all = tree.pages.flatMap((page) => placed(page, "note1").map(() => page));
    expect(all).toHaveLength(1);
    for (const page of tree.pages) for (const b of placed(page, "p")) expect(bottomOf(b)).toBeLessThanOrEqual((page.footnoteRuleY ?? page.contentBottomPx) + 0.5);
    expect(tree.pages.flatMap((page) => placed(page, "p")).length).toBeGreaterThan(1);
  });

  it("is placed once with several numbers, and in columns", () => {
    const blocks = [picture("pic", 100, 200), noted("p", "n1", 8), noted("q", "n2", 8)];
    const tree = layout(doc(blocks, { footnotes }, { columns: { count: 2, gapPx: 24 } }));
    expect(tree.pages).toHaveLength(1);
    const page = tree.pages[0]!;
    expect(["note1", "note2"].map((id) => placed(page, id).map(textOf))).toEqual([["the first note"], ["the second note"]]);
    expect(page.footnoteRuleY).toBeLessThan(placed(page, "note1")[0]!.y);
  });
});
