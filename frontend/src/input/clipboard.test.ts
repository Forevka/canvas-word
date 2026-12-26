// What copying gives to other programs.
import { describe, it, expect } from "vitest";
import { blankDocument, defaultListDefinition, defaultStylesheet, type Block, type CharStyle, type Document, type ParaStyle, type Paragraph, type TableBlock, type TableCell } from "@cw/shared";
import { deleteBackward, insertText } from "../editor/commands";
import type { Command } from "../editor/state";
import { Suggesting } from "../review/test-suggesting";
import { copyCells, copyRange, rangeToClipboard, tableRectToClipboard } from "./clipboard";

const CHAR: CharStyle = {
  fontFamily: "Georgia, serif",
  fontSizePx: 16,
  bold: false,
  italic: false,
  underline: false,
  strikethrough: false,
  color: "#000000",
};
const PARA: ParaStyle = { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };

let n = 0;
const fresh = (): string => `t${n++}`;
const para = (text: string): Paragraph => ({ kind: "paragraph", id: fresh(), revision: 0, runs: [{ text, style: CHAR }], style: PARA });
const cell = (text: string, extra: Partial<TableCell> = {}): TableCell => ({ id: fresh(), blocks: [para(text)], ...extra });
const table = (rows: TableCell[][]): TableBlock => ({ kind: "table", id: "tbl", revision: 0, rows: rows.map((cells) => ({ cells })) });

describe("tableRectToClipboard", () => {
  it("serializes a 2x2 rectangle to tab/newline text and an HTML table", () => {
    const t = table([[cell("A"), cell("B")], [cell("C"), cell("D")]]);
    const { html, text } = tableRectToClipboard(t, { r0: 0, c0: 0, r1: 1, c1: 1 });
    expect(text).toBe("A\tB\nC\tD");
    expect(html.startsWith("<table>")).toBe(true);
    expect((html.match(/<tr>/g) ?? []).length).toBe(2);
    expect((html.match(/<td/g) ?? []).length).toBe(4);
    expect(html).toContain("A");
    expect(html).toContain("D");
  });

  it("normalizes a partial rectangle to whole merged cells and emits colspan", () => {
    // A full-width title (colSpan 3) above a normal 3-column row. Selecting only a
    // sub-column of the title must pull in the whole merged cell.
    const t = table([[cell("Title", { colSpan: 3 })], [cell("a"), cell("b"), cell("c")]]);
    const { html, text } = tableRectToClipboard(t, { r0: 0, c0: 1, r1: 1, c1: 1 });
    expect(text.split("\n")[0]).toContain("Title");
    expect(text.split("\n")[1]).toBe("a\tb\tc");
    expect(html).toContain('colspan="3"');
    expect((html.match(/Title/g) ?? []).length).toBe(1); // merged cell emitted once
  });

  it("blanks continuation columns in plain text to keep tab alignment", () => {
    const t = table([[cell("Title", { colSpan: 2 }), cell("X")], [cell("a"), cell("b"), cell("c")]]);
    const { text } = tableRectToClipboard(t, { r0: 0, c0: 0, r1: 1, c1: 2 });
    expect(text.split("\n")[0]).toBe("Title\t\tX"); // colspan-2 cell, blank continuation, then X
    expect(text.split("\n")[1]).toBe("a\tb\tc");
  });
});

describe("rangeToClipboard", () => {
  const styled = (text: string, style: Partial<ParaStyle>): Paragraph => ({ ...para(text), style: { ...PARA, ...style } });
  const item = (text: string, level: number): Paragraph => styled(text, { list: { listId: "bullets", level } });
  const blocks = [styled("Top", { namedStyle: "Heading1" }), item("a", 0), item("b", 2), item("c", 0), table([[cell("x"), cell("y")]]), para("The end")];
  const doc = { blocks, section: {}, stylesheet: defaultStylesheet(), lists: { bullets: defaultListDefinition("bullet") } } as unknown as Document;
  const paras = blocks.filter((b): b is Paragraph => b.kind === "paragraph");

  it("keeps headings, nested lists and tables", () => {
    const { html, text } = rangeToClipboard(doc, paras, { blockId: paras[0]!.id, offset: 1 }, { blockId: paras.at(-1)!.id, offset: 3 });
    const bare = html.replace(/ style="[^"]*"/g, "").replace(/<\/?span>/g, "");
    expect(bare).toBe("<h1>op</h1><ul><li>a<ul><li><ul><li>b</li></ul></li></ul></li><li>c</li></ul><table><tr><td><p>x</p></td><td><p>y</p></td></tr></table><p>The</p>");
    expect(text).toBe("op\na\nb\nc\nx\ty\nThe");
  });

  it("is a piece of a line within one paragraph, also in a heading", () => {
    const at = (offset: number) => ({ blockId: paras[0]!.id, offset });
    expect(rangeToClipboard(doc, paras, at(0), at(2)).html).toMatch(/^<p /);
  });
});

describe("suggestions", () => {
  const suggest = (blocks: Block[], from: [Paragraph, number], to: [Paragraph, number], ...commands: Command[]): Suggesting => {
    const e = new Suggesting({ ...blankDocument(), blocks });
    e.selection = { anchor: { blockId: from[0].id, offset: from[1] }, focus: { blockId: to[0].id, offset: to[1] } };
    for (const c of commands) expect(e.run(c)).toBe(true);
    return e;
  };
  const shown = (html: string): string => html.replace(/<[^>]*>/g, "");

  it("count as made: 1800, never both numbers", () => {
    const [price, end] = [para("It costs 1500 euros."), para("The end")];
    const e = suggest([price, end], [price, 9], [price, 13], deleteBackward(), insertText("1800"));
    expect(shown(e.doc.blocks.flatMap((b) => (b.kind === "paragraph" ? b.runs.map((r) => r.text) : [])).join(""))).toContain("18001500");
    for (const to of [{ blockId: price.id, offset: 24 }, { blockId: end.id, offset: 7 }]) {
      const { html, text } = copyRange(e.doc, e.review, { blockId: price.id, offset: 3 }, to);
      expect(text).toMatch(/^costs 1800 euros\./);
      expect(shown(html)).toMatch(/^costs 1800 euros\./);
    }
  });

  it("also in cells, and over several paragraphs", () => {
    const [a, b, c] = [para("Old one"), para("Old two"), para("Kept")];
    const fee = cell("1500");
    const inside = fee.blocks[0] as Paragraph;
    const e = suggest([table([[cell("Fee"), fee]]), a, b, c], [inside, 0], [inside, 4], deleteBackward(), insertText("1800"));
    expect(copyCells(e.doc, e.review, "tbl", { r0: 0, c0: 0, r1: 0, c1: 1 })?.text).toBe("Fee\t1800");
    e.selection = { anchor: { blockId: a.id, offset: 0 }, focus: { blockId: c.id, offset: 0 } };
    expect(e.run(deleteBackward())).toBe(true);
    const last = e.doc.blocks.at(-1)!;
    expect(copyRange(e.doc, e.review, { blockId: inside.id, offset: 0 }, { blockId: last.id, offset: last.kind === "paragraph" ? last.runs.map((r) => r.text).join("").length : 0 }).text).not.toContain("Old");
  });

  it("gives struck words when nothing else is selected", () => {
    const price = para("It costs 1500 euros.");
    const e = suggest([price], [price, 9], [price, 13], deleteBackward());
    expect(copyRange(e.doc, e.review, { blockId: price.id, offset: 9 }, { blockId: price.id, offset: 13 }).text).toBe("1500");
  });
});
