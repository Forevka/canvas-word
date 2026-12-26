import { describe, expect, it } from "vitest";
import {
  applyOp,
  blankDocument,
  isInCell,
  paragraphsOf,
  textOfRuns,
  type Block,
  type DocSelection,
  type Document,
  type Paragraph,
  type TableBlock,
} from "@cw/shared";
import { rangeToClipboard } from "../input/clipboard";
import { readPasted, type Pasted, type PastedBlock, type PastedTable, type PastedText } from "../input/pasteHtml";
import { dom } from "../input/test-dom";
import { insertPasted, plainLines, plainTable, type PasteOptions } from "./paste";
import { insertTable, toggleList } from "./commands";
import type { Command } from "./state";

interface State {
  doc: Document;
  selection: DocSelection | null;
}
const run = (s: State, cmd: Command): State => {
  const t = cmd(s);
  if (!t) throw new Error("nothing happened");
  // One transaction is one step of undo, so its inverses must give the old document back.
  let doc = s.doc;
  const inverses = t.ops.map((op) => {
    const r = applyOp(doc, op);
    doc = r.doc;
    return r.inverse;
  });
  const undone = inverses.reverse().reduce((d, op) => applyOp(d, op).doc, doc);
  expect(outline(undone)).toEqual(outline(s.doc));
  return { doc, selection: t.selectionAfter };
};
const text = (b: Paragraph): string => textOfRuns(b.runs);
const outline = (doc: Document): string[] => doc.blocks.map((b) => (b.kind === "paragraph" ? text(b) : `[${b.kind}]`));
const caret = (id: string, offset: number): DocSelection => ({ anchor: { blockId: id, offset }, focus: { blockId: id, offset } });

const start = (content: string, offset = content.length): State => {
  const doc = blankDocument();
  const p = doc.blocks[0] as Paragraph;
  const next: Document = { ...doc, blocks: [{ ...p, runs: [{ text: content, style: p.runs[0]!.style }] }] };
  return { doc: next, selection: caret(p.id, offset) };
};
const t = (s: string, more: Partial<PastedText> = {}): PastedText => ({ kind: "text", runs: [{ text: s, style: {} }], para: {}, ...more });
const pasted = (blocks: PastedBlock[], more: Partial<Pasted> = {}): Pasted => ({ blocks, lists: [], inline: false, missingImages: 0, ...more });
const paste = (s: State, blocks: PastedBlock[], more: Partial<Pasted> = {}, options: PasteOptions = {}): State => run(s, insertPasted(pasted(blocks, more), options));
const para = (s: State, i: number): Paragraph => s.doc.blocks[i] as Paragraph;
const cells = (b: Block): string[][] => (b as TableBlock).rows.map((r) => r.cells.map((c) => c.blocks.map((x) => (x.kind === "paragraph" ? text(x) : `[${x.kind}]`)).join("|")));

describe("insertPasted", () => {
  it("puts a piece of a line at the caret, with what it says about itself", () => {
    const s = paste(start("ab", 1), [{ kind: "text", para: {}, runs: [{ text: "X", style: { bold: true } }] }], { inline: true });
    expect(outline(s.doc)).toEqual(["aXb"]);
    expect(para(s, 0).runs.map((r) => r.style.bold)).toEqual([false, true, false]);
    expect(s.selection!.focus.offset).toBe(2);
  });

  it("joins the first and last line with the text around the caret", () => {
    const s = paste(start("before after", 7), [t("one"), t("two"), t("three")]);
    expect(outline(s.doc)).toEqual(["before one", "two", "threeafter"]);
    expect(s.selection!.focus).toEqual({ blockId: s.doc.blocks[2]!.id, offset: 5 });
  });

  it("gives headings the document's style, adding one it lacks", () => {
    const s = paste(start(""), [t("Top", { named: "heading 1" }), t("Low", { named: "heading 5" }), t("Text")]);
    expect(outline(s.doc)).toEqual(["Top", "Low", "Text"]);
    expect(s.doc.blocks.map((b) => (b as Paragraph).style.namedStyle)).toEqual(["Heading1", "Heading5", s.doc.stylesheet!.defaultStyleId]);
    expect(para(s, 1).runs[0]!.style.bold).toBe(true);
  });

  it("puts a heading before text in a paragraph of its own", () => {
    const s = paste(start("text", 0), [t("Top", { named: "heading 1" })]);
    expect(outline(s.doc)).toEqual(["Top", "text"]);
    expect(para(s, 1).style.namedStyle).not.toBe("Heading1");
  });

  it("starts numbering anew and shares the bullets", () => {
    const list = (n: number): Partial<PastedText> => ({ list: { list: n, level: 0 } });
    const more = { lists: [[{ format: "bullet" as const }], [{ format: "decimal" as const, start: 4 }]] };
    const s = paste(start(""), [t("a", list(0)), t("b", list(1)), t("end")], more);
    expect(para(s, 0).style.list?.listId).toBe("bullets");
    const numbers = para(s, 1).style.list!.listId;
    expect(numbers).not.toBe("numbers");
    expect(s.doc.lists![numbers]!.levels[0]).toMatchObject({ format: "decimal", start: 4 });
    expect(para(s, 2).style.list).toBeUndefined();
  });

  it("keeps the item that text is pasted into", () => {
    const s = paste(run(start(""), toggleList("bullet")), [t("a"), t("b")]);
    expect(para(s, 0).style.list?.listId).toBe("bullets");
  });

  it("makes a table, with cells for the ones that are missing and widths that fit", () => {
    const table: PastedTable = { kind: "table", widthsPx: [50, 150], rows: [[{ blocks: [t("A")], shading: "#ff0000" }, { blocks: [] }], [{ blocks: [t("B")] }]] };
    const s = paste(start("x"), [t("Intro"), table], {}, { maxImageWidthPx: 600 });
    expect(outline(s.doc)).toEqual(["xIntro", "[table]", ""]);
    expect(cells(s.doc.blocks[1]!)).toEqual([["A", ""], ["B", ""]]);
    expect(s.doc.blocks[1]).toMatchObject({ colFractions: [0.25, 0.75], preferredWidth: { type: "px", value: 200 } });
  });

  it("scales a picture to the page and leaves out one that was not read", () => {
    const s = paste(start("x"), [{ kind: "image", src: "blob:1", mediaId: "m", widthPx: 1000, heightPx: 500 }, { kind: "image", src: "data:x" }], {}, { maxImageWidthPx: 500 });
    expect(outline(s.doc)).toEqual(["x", "[image]", ""]);
    expect(s.doc.blocks[1]).toMatchObject({ widthPx: 500, heightPx: 250 });
  });

  it("repeats the paragraph at the caret for text without formatting", () => {
    const s = paste(run(start(""), toggleList("bullet")), plainLines("a\r\nb\n"), {}, { plain: true });
    expect(outline(s.doc)).toEqual(["a", "b", ""]);
    expect(s.doc.blocks.every((b) => (b as Paragraph).style.list?.listId === "bullets")).toBe(true);
  });
});

describe("in a table", () => {
  const inTable = (rows: number, cols: number): State => {
    const s = run(start(""), insertTable(rows, cols));
    const first = paragraphsOf(s.doc).find((p) => isInCell(s.doc, p.id))!;
    return { doc: s.doc, selection: caret(first.id, 0) };
  };
  const tableOf = (s: State): Block => s.doc.blocks.find((b) => b.kind === "table")!;

  it("fills the cells from the caret on, adding rows", () => {
    const s = run(inTable(2, 2), insertPasted(pasted([plainTable("a\tb\nc\td\ne\tf\n")!])));
    expect(cells(tableOf(s))).toEqual([["a", "b"], ["c", "d"], ["e", "f"]]);
  });

  it("writes lines into the cell when the columns don't fit", () => {
    const s = run(inTable(1, 1), insertPasted(pasted([plainTable("a\tb\nc\td")!])));
    expect(cells(tableOf(s))).toEqual([["a\tb|c\td"]]);
  });

  it("takes several paragraphs and pictures", () => {
    const s = paste(inTable(1, 2), [t("one"), t("two"), t("three"), { kind: "image", src: "blob:1", mediaId: "m", widthPx: 100, heightPx: 50 }]);
    expect(cells(tableOf(s))[0]).toEqual(["one|two|three|[image]", ""]);
  });

  it("is only a table if every line has a tab", () => {
    expect(plainTable("a\tb\nc")).toBeNull();
  });
});

describe("in the paragraph that ends a section", () => {
  const sectionBreak = { type: "continuous" as const, props: { columns: { count: 2, gapPx: 48 } } };
  const ending = (content: string, offset: number): State => {
    const s = start(content, offset);
    const [p] = s.doc.blocks as [Paragraph];
    return { ...s, doc: { ...s.doc, blocks: [{ ...p, style: { ...p.style, sectionBreak } }, { ...p, id: "below" }] } };
  };
  const breaks = (s: State): unknown[] => s.doc.blocks.map((b) => (b as Paragraph).style.sectionBreak);

  it.each([{}, { plain: true }])("leaves one break, at the end of what was pasted", (options) => {
    for (const [content, at] of [["before after", 7], ["", 0], ["text", 4]] as const) {
      const s = paste(ending(content, at), [t("one"), t("two"), t("three")], {}, options);
      expect(breaks(s).filter(Boolean)).toEqual([sectionBreak]);
      expect(breaks(s).at(-2)).toEqual(sectionBreak);
    }
  });

  it("doesn't take it along when the paragraph is copied", () => {
    const from = ending("text", 0).doc;
    const [a, b] = from.blocks as [Paragraph, Paragraph];
    const { html } = rangeToClipboard(from, [a, b], { blockId: a.id, offset: 0 }, { blockId: b.id, offset: 4 });
    const s = run(start("here", 2), insertPasted(readPasted(dom(html), html)!));
    expect(outline(s.doc)).toEqual(["hetext", "textre"]);
    expect(breaks(s)).toEqual([undefined, undefined]);
  });
});
