// Where Word puts notes that find no room at the end of a page, and what they leave for the text.
import "./test-canvas-setup";

import { describe, expect, it } from "vitest";
import type { Block, CharStyle, Document, Paragraph, ParaStyle } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import type { LayoutTree } from "./layoutTree";

const CHAR: CharStyle = { fontFamily: "Georgia, serif", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
const PARA: ParaStyle = { align: "left", lineHeight: 1, lineRule: "exact", lineHeightPx: 20, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const para = (id: string, text: string, style: Partial<ParaStyle> = {}, more: Partial<CharStyle> = {}): Paragraph => ({
  kind: "paragraph", id, revision: 0, style: { ...PARA, ...style }, runs: [{ text, style: { ...CHAR } }, ...(Object.keys(more).length ? [{ text: "1", style: { ...CHAR, ...more } }] : [])],
});
/** Paragraphs of a line each. `noted` has a number. */
const text = (n: number, noted: number, kind: "footnoteRef" | "endnoteRef" = "footnoteRef"): Paragraph[] => Array.from({ length: n }, (_, i) => para(`p${i}`, "x", {}, i === noted ? { [kind]: "n" } : {}));
/** A note of so many lines. */
const note = (lines: number, style: Partial<ParaStyle> = {}): Paragraph[] => [para("note", Array.from({ length: lines }, () => "w".repeat(70)).join(" "), style)];
// The page has room for 864 px: 43 lines.
const layout = (blocks: Block[], more: Partial<Document>): LayoutTree =>
  createLayoutEngine().layout({ section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks, ...more });
const noteLines = (tree: LayoutTree): number[] => tree.pages.map((p) => p.blocks.filter((b) => b.blockId === "note").reduce((n, b) => n + b.lines.length, 0));
const textLines = (tree: LayoutTree): number[] => tree.pages.map((p) => p.blocks.filter((b) => b.blockId !== "note").length);

describe("a footnote", () => {
  it("goes on at the bottom of the next page if it finds no room below its number", () => {
    const tree = layout(text(50, 38), { footnotes: { n: note(10) } });
    expect(noteLines(tree)).toEqual([3, 7]);
    expect(textLines(tree)).toEqual([39, 11]);
    for (const page of tree.pages) {
      const last = page.blocks.filter((b) => b.blockId === "note").at(-1)!;
      expect(last.y + last.lines.at(-1)!.y + 20).toBeCloseTo(page.contentBottomPx, 0);
      expect(page.footnoteRuleY).toBeLessThan(page.blocks.find((b) => b.blockId === "note")!.y);
    }
    expect(tree.pages[1]!.blocks.find((b) => b.blockId === "note")!.marker).toBeUndefined();
  });

  it("keeps two lines together on both pages, or moves with its number", () => {
    expect(noteLines(layout(text(50, 38), { footnotes: { n: note(4) } }))).toEqual([2, 2]);
    expect(noteLines(layout(text(50, 38), { footnotes: { n: note(4, { widowControl: false }) } }))).toEqual([3, 1]);
    const tree = layout(text(50, 40), { footnotes: { n: note(4) } });
    expect([noteLines(tree), textLines(tree)]).toEqual([[0, 4], [40, 10]]);
  });

  it("has a space behind its number if it was made here, and what the file has there if not", () => {
    const gap = (id: string, text: string): number => {
      const placed = layout([para("p", "1", {}, { footnoteRef: id })], { footnotes: { [id]: [para("note", text)] } }).pages[0]!.blocks.find((b) => b.blockId === "note")!;
      return Math.min(...placed.lines[0]!.fragments.map((f) => f.x)) + placed.x - placed.marker!.x;
    };
    const none = gap("fn2", "Note");
    expect(none).toBeGreaterThan(0);
    expect(gap("fn_a", "Note")).toBeGreaterThan(none);
    for (const text of [" Note", ". Note"]) expect(gap("fn2", text)).toBe(none);
    expect(gap("fn_a", " Note")).toBe(none);
  });

  it("or an endnote has its number behind what stands before it, such as a bracket", () => {
    for (const [ref, all] of [["footnoteRef", "footnotes"], ["endnoteRef", "endnotes"]] as const) {
      const before = (text: string): Paragraph => ({ ...para("note", ""), runs: [{ text, style: { ...CHAR, noteMark: true } }, { text: ") Note", style: { ...CHAR } }] });
      const placed = (note: Paragraph[]) => layout([para("p", "x", {}, { [ref]: "fn2" })], { [all]: { fn2: note } }).pages[0]!.blocks.filter((b) => b.blockId === "note").at(-1)!;
      for (const note of [[before("(")], [para("empty", ""), before("(")]]) {
        const { x, marker, lines } = placed(note);
        const [bracket, ...rest] = lines[0]!.fragments;
        expect(bracket!.text).toBe("(");
        expect(bracket!.x).toBeCloseTo(0, 3);
        expect(marker!.x).toBeCloseTo(x + bracket!.x + bracket!.width, 3);
        expect(Math.min(...rest.map((f) => f.x)) + x).toBeGreaterThan(marker!.x + 1);
      }
      // From right to left all of it is the other way round.
      const rtl = placed([{ ...before("("), style: { ...PARA, direction: "rtl" }, runs: [{ text: "(", style: { ...CHAR, noteMark: true } }, { text: ") \u05e9\u05dc\u05d5\u05dd", style: { ...CHAR } }] }]);
      const [first, ...after] = [...rtl.lines[0]!.fragments].sort((a, b) => b.x - a.x);
      expect(first!.style.noteMark).toBe(true);
      expect(first!.x + first!.width).toBeCloseTo(624, 0);
      expect(rtl.marker!.x).toBeLessThan(rtl.x + first!.x);
      expect(rtl.marker!.x).toBeGreaterThanOrEqual(rtl.x + Math.max(...after.map((f) => f.x + f.width)) - 0.01);
      // With a tab before it, it comes first.
      const tabbed = placed([before("(\t")]);
      expect(tabbed.marker!.x).toBeLessThanOrEqual(tabbed.x + tabbed.lines[0]!.fragments[0]!.x);
    }
  });

  it("or an endnote with a mark of its own has no number, and no space in its place", () => {
    for (const [ref, all] of [["footnoteRef", "footnotes"], ["endnoteRef", "endnotes"]] as const) {
      const at = (more: Partial<CharStyle>): { x: number; marker: boolean } => {
        const placed = layout([para("p", "x", {}, { [ref]: "n", ...more })], { [all]: { n: [para("note", "* Note")] } }).pages[0]!.blocks.find((b) => b.blockId === "note")!;
        return { x: placed.x + placed.lines[0]!.fragments[0]!.x, marker: placed.marker !== undefined };
      };
      expect(at({ noteMark: true })).toEqual({ x: 96, marker: false });
      expect(at({}).marker).toBe(true);
      expect(at({}).x).toBeGreaterThan(96);
    }
  });

  it("has its number where the line begins if a tab comes after it, and else right before the text", () => {
    const marked = (text: string, style: Partial<ParaStyle>): { mark: number; first: number } => {
      const placed = layout([para("p", "x", {}, { footnoteRef: "n" })], { footnotes: { n: [para("note", text, style)] } }).pages[0]!.blocks.find((b) => b.blockId === "note")!;
      return { mark: placed.marker!.x, first: Math.min(...placed.lines[0]!.fragments.map((f) => f.x)) + placed.x };
    };
    const hanging = { indentLeftPx: 24, indentFirstLinePx: -24 };
    expect(marked("\tNote", hanging)).toEqual({ mark: 96, first: 120 });
    expect(marked(" Note", hanging).mark).toBe(96);
    expect(marked("\tNote", {})).toEqual({ mark: 96, first: 144 });
  });

  it("that is longer than a page fills the ones it needs, and the text goes on above its end", () => {
    const tree = layout(text(60, 19), { footnotes: { n: note(120) } });
    expect(noteLines(tree).reduce((a, b) => a + b)).toBe(120);
    expect(textLines(tree).slice(0, 3)).toEqual([20, 0, 0]);
    expect(textLines(tree).reduce((a, b) => a + b)).toBe(60);
  });

  // Every line of each note, in order, inside its page and below its rule.
  const expectWhole = (tree: LayoutTree, ids: string[], lines: number[]): void => {
    const seen = ids.map(() => 0);
    for (const page of tree.pages) {
      for (const b of page.blocks) {
        const i = ids.indexOf(b.blockId);
        if (i < 0) continue;
        expect(b.firstLineIndex).toBe(seen[i]);
        seen[i]! += b.lines.length;
        expect(b.y).toBeGreaterThan(page.footnoteRuleY!);
        expect(page.footnoteRuleY).toBeGreaterThanOrEqual(page.contentTopPx);
        const last = b.lines.at(-1)!;
        expect(b.y + last.y + last.height - (last.leading ?? 0)).toBeLessThanOrEqual(page.contentBottomPx + 1);
      }
    }
    expect(seen).toEqual(lines);
  };

  it("that is longer than a page begins below its number, whatever its line spacing and the height of the page", () => {
    const { lineRule: _, lineHeightPx: __, ...single } = PARA;
    for (const lineHeight of [1, 1.08, 1.15, 1.5, 2]) {
      const n = [{ ...note(80)[0]!, style: { ...single, lineHeight } }];
      for (let height = 1000; height < 1060; height += 4) {
        const tree = layout([para("p", "x", {}, { footnoteRef: "n" }), para("q", "x")], { footnotes: { n }, section: { pageWidthPx: 816, pageHeightPx: height, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } } });
        expectWhole(tree, ["note"], [80]);
        expect(tree.pages[0]!.blocks.map((b) => b.blockId)).toEqual(expect.arrayContaining(["p", "note"]));
      }
    }
  });

  it("goes on, and those after it follow, if a line or a row has more than the page has room for", () => {
    const footnotes = { a: [{ ...note(60)[0]!, id: "a" }], b: [{ ...note(50)[0]!, id: "b" }], c: [{ ...note(3)[0]!, id: "c" }] };
    const number = (ref: string): Paragraph["runs"][number] => ({ text: "1", style: { ...CHAR, footnoteRef: ref } });
    const line = (id: string, ...refs: string[]): Paragraph => ({ ...para(id, "x"), runs: [{ text: "x", style: CHAR }, ...refs.map(number)] });
    const row: Block = { kind: "table", id: "t", revision: 0, colFractions: [0.5, 0.5], rows: [{ cells: [{ id: "c1", blocks: [line("p", "a")] }, { id: "c2", blocks: [line("q", "b", "c")] }] }] };
    for (const blocks of [[line("p", "a", "b", "c")], [row], [...text(30, -1), row]]) {
      const tree = layout([...blocks, para("end", "x")], { footnotes });
      expectWhole(tree, ["a", "b", "c"], [60, 50, 3]);
      expect(tree.pages.flatMap((p) => p.blocks).filter((b) => b.blockId === "end")).toHaveLength(1);
    }
  });

  it("leaves room for a part of the next row", () => {
    // Measured in Word: rows of 6 lines, the first with a note that takes the room of the last ones.
    const rows = Array.from({ length: 12 }, (_, r) => ({ cells: [{ id: `c${r}`, blocks: Array.from({ length: 6 }, (_, i): Block => para(`r${r}-${i}`, "x", {}, r === 0 && i === 0 ? { footnoteRef: "n" } : {})) }] }));
    const tree = layout([{ kind: "table", id: "t", revision: 0, colFractions: [1], rows }], { footnotes: { n: note(10) } });
    const lines = tree.pages.map((p) => p.blocks.flatMap((b) => b.table?.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks)) ?? []).length);
    expect(lines).toEqual([32, 40]);
    expectWhole(tree, ["note"], [10]);
  });

  it("makes the space after a paragraph and between its lines count at the end of the page", () => {
    const after = (n: number, style: Partial<ParaStyle>, noted: number): number => {
      const blocks = text(n + 5, noted);
      blocks[n] = { ...blocks[n]!, style: { ...PARA, ...style } };
      return textLines(layout(blocks, { footnotes: { n: note(1) } }))[0]!;
    };
    // The last of 41 lines ends 6 px above the note, and the last of 43 on a page without one 4 px above its end.
    expect([after(40, {}, 0), after(40, { spaceAfterPx: 12 }, 0)]).toEqual([41, 40]);
    expect([after(42, {}, -1), after(42, { spaceAfterPx: 12 }, -1)]).toEqual([43, 43]);
    const lineHeight = (n: number): Paragraph["style"] => {
      const { lineRule: _, lineHeightPx: __, ...style } = PARA;
      return { ...style, lineHeight: n };
    };
    const spaced = (n: number, height: number, noted: number): number => {
      const blocks = text(n + 5, noted);
      blocks[n] = { ...blocks[n]!, style: lineHeight(height) };
      return textLines(layout(blocks, { footnotes: { n: note(1) } }))[0]!;
    };
    expect([spaced(40, 1, 0), spaced(40, 1.5, 0)]).toEqual([41, 40]);
    expect([spaced(42, 1, -1), spaced(42, 1.5, -1)]).toEqual([43, 43]);
  });
});

describe("an endnote", () => {
  it("begins right below the text", () => {
    const [page] = layout(text(5, 0, "endnoteRef"), { endnotes: { n: note(3) } }).pages;
    const first = page!.blocks.find((b) => b.blockId === "note")!;
    expect(first.y - (96 + 5 * 20)).toBeGreaterThan(12);
    expect(first.y - (96 + 5 * 20)).toBeLessThan(24);
  });

  it("goes on on the next page, with two lines on both", () => {
    expect(noteLines(layout(text(39, 0, "endnoteRef"), { endnotes: { n: note(10) } }))).toEqual([3, 7]);
    expect(noteLines(layout(text(39, 0, "endnoteRef"), { endnotes: { n: note(4) } }))).toEqual([2, 2]);
    const moved = layout(text(41, 0, "endnoteRef"), { endnotes: { n: note(4) } });
    expect(noteLines(moved)).toEqual([0, 4]);
    expect(moved.pages.map((p) => p.endnoteRuleY !== undefined)).toEqual([false, true]);
  });
});
