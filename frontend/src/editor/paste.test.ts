import { describe, expect, it } from "vitest";
import {
  applyOp,
  blankDocument,
  isInCell,
  paragraphsOf,
  textOfRuns,
  type Block,
  type CellBorder,
  type DocSelection,
  type Document,
  type Paragraph,
  type TableBlock,
  type TableCell,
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

  it("finds the widths of columns under cells that cover several", () => {
    const c = (width: number, more = {}): PastedTable["rows"][number][number] => ({ blocks: [t("x")], ...(width ? { widthPx: width } : {}), ...more });
    const widths = (rows: PastedTable["rows"], percent?: number): TableBlock => paste(start(""), [{ kind: "table", rows, ...(percent ? { percent } : {}) }], {}, { maxImageWidthPx: 600 }).doc.blocks.find((b) => b.kind === "table") as TableBlock;
    expect(widths([[c(150, { colSpan: 2 }), c(250, { colSpan: 2 })], [c(50, { rowSpan: 2 }), c(200, { colSpan: 2 }), c(150)], [c(0), c(100), c(150)]])).toMatchObject({ colFractions: [0.125, 0.25, 0.25, 0.375], preferredWidth: { value: 400 } });
    expect(widths([[c(0, { widthPercent: 30 }), c(0, { widthPercent: 70 })]], 80)).toMatchObject({ colFractions: [0.3, 0.7], preferredWidth: { type: "pct", value: 80 } });
    expect(widths([[c(0, { widthPercent: 30 }), c(0, { widthPercent: 70 })], [c(0, { colSpan: 2 })]], 80)).toMatchObject({ colFractions: [0.3, 0.7], preferredWidth: { type: "pct", value: 80 } });
    expect(widths([[c(0, { widthPercent: 30 }), c(0)]], 80).preferredWidth).toEqual({ type: "pct", value: 80 });
    expect(widths([[c(0.1), c(0.1)]]).preferredWidth).toEqual({ type: "px", value: 1 });
    for (const open of [[[c(150, { colSpan: 2 })], [c(0), c(0)]], [[c(50, { colSpan: 2 })], [c(80), c(0)]]]) expect(widths(open).colFractions).toBeUndefined();
  });

  it("has the padding, heights and direction of the source, and its indent where there is room", () => {
    const cell = { blocks: [t("x")] };
    const made = (more: Partial<PastedTable>): TableBlock =>
      paste(start(""), [{ kind: "table", rows: [[cell, { ...cell, padding: { top: 3, left: 10 } }], [cell, cell]], ...more }], {}, { maxImageWidthPx: 600 }).doc.blocks.find((b) => b.kind === "table") as TableBlock;
    const t1 = made({ heights: [undefined, { value: 40, rule: "exact" }], rightToLeft: true });
    expect(t1.rows.map((r) => r.props)).toEqual([undefined, { height: { value: 40, rule: "exact" } }]);
    expect(t1.rows[0]!.cells.map((c) => c.margin)).toEqual([undefined, { top: 3, right: 7.2, bottom: 0, left: 10 }]);
    expect(t1.bidiVisual).toBe(true);
    const indent = (indentPx: number, more: Partial<PastedTable> = { widthsPx: [200, 300] }): number | undefined => made({ indentPx, ...more }).indentPx;
    expect([indent(48), indent(300), indent(-7.2), indent(-90)]).toEqual([48, 100, -7.2, -7.2]);
    expect(indent(48, {})).toBeUndefined();
  });

  it("leaves room for the text where padding is wider than the column", () => {
    const cell = { blocks: [t("x")], padding: { top: 8, right: 12, bottom: 8, left: 24 } };
    const margins = (rows: PastedTable["rows"], widthsPx?: number[]): unknown[] =>
      (paste(start(""), [{ kind: "table", rows, ...(widthsPx ? { widthsPx } : {}) }], {}, { maxImageWidthPx: 600 }).doc.blocks.find((b) => b.kind === "table") as TableBlock).rows.map((r) => r.cells.map((c) => [c.margin!.left, c.margin!.right].map(Math.round)));
    expect(margins([[cell, cell], [{ ...cell, colSpan: 2 }]], [40, 1160])).toEqual([[[0, 0], [24, 12]], [[24, 12]]]);
    expect(margins([[cell, cell]], [42, 100])).toEqual([[[12, 6], [24, 12]]]);
    expect(margins([Array(20).fill(cell)])[0]).toEqual(Array(20).fill([4, 2]));
  });

  it("keeps no light text of a coloured cell where the table becomes lines", () => {
    const white = { blocks: [{ ...t("a"), runs: [{ text: "a", style: { color: "#ffffff" } }] }], shading: "#1f3864" };
    const s = run(start(""), insertTable(1, 1));
    const { doc } = paste(s, [{ kind: "table", rows: [[white, white]] }]);
    const cell = (doc.blocks.find((b) => b.kind === "table") as TableBlock).rows[0]!.cells[0]!.blocks[0] as Paragraph;
    expect(text(cell)).toBe("a\ta");
    expect(cell.runs.filter((r) => r.style.color === "#ffffff")).toEqual([]);
  });

  it("gives a table from here back with its lines, shading, widths and place", () => {
    const line = (widthPx: number, style?: "double" | "dashed" | "dotted"): CellBorder => ({ color: "#0f5661", widthPx, ...(style ? { style } : {}) });
    const s = run(start("end", 0), insertTable(3, 3));
    const at = s.doc.blocks.findIndex((b) => b.kind === "table");
    const made = s.doc.blocks[at] as TableBlock;
    const looks: Partial<TableCell>[] = [
      { borders: { top: line(1), right: line(2 / 3, "double"), bottom: line(3, "dashed"), left: line(4, "dotted") }, shading: "#ffdd00" },
      { borders: {} },
      { borders: { bottom: line(8) }, vAlign: "center", margin: { top: 4, right: 12, bottom: 6, left: 0 } },
    ];
    const rows = made.rows.map((r, ri) => ({ ...r, cells: r.cells.map((c, ci) => ({ ...c, ...looks[(ri + ci) % 3] })) }));
    rows[0]!.cells = [{ ...rows[0]!.cells[0]!, colSpan: 2 }, rows[0]!.cells[2]!];
    rows[1] = { ...rows[1]!, props: { height: { value: 40, rule: "atLeast" } } };
    rows[2] = { ...rows[2]!, props: { height: { value: 60, rule: "exact" } } };
    const table: TableBlock = { ...made, rows, colFractions: [0.2, 0.3, 0.5], preferredWidth: { type: "px", value: 400 }, align: "center" };
    const from: Document = { ...s.doc, blocks: s.doc.blocks.map((b, i) => (i === at ? table : b)) };
    const [a, b] = [from.blocks[at - 1] ?? table.rows[0]!.cells[0]!.blocks[0]!, from.blocks[at + 1]!] as [Paragraph, Paragraph];
    const { html } = rangeToClipboard(from, paragraphsOf(from), { blockId: a.id, offset: 0 }, { blockId: b.id, offset: 0 });
    const got = run(start(""), insertPasted(readPasted(dom(html), html)!, { maxImageWidthPx: 600 })).doc.blocks.find((x): x is TableBlock => x.kind === "table")!;
    const look = (x: TableBlock): unknown =>
      x.rows.map((r) => r.cells.map((c) => [c.shading, c.vAlign, c.colSpan, c.margin, ...(["top", "right", "bottom", "left"] as const).map((side) => c.borders?.[side] && { ...c.borders[side], widthPx: c.borders[side].widthPx.toFixed(1) })]));
    expect(look(got)).toEqual(look(table));
    expect(got.rows.map((r) => r.props)).toEqual(table.rows.map((r) => r.props));
    expect(got.colFractions!.map((f) => f.toFixed(2))).toEqual(["0.20", "0.30", "0.50"]);
    expect(got.align).toBe("center");
    expect(got.defaultBorders).toBeUndefined();
  });

  it("knows a table without lines on purpose from one that says nothing of them", () => {
    const made = (borders?: TableCell["borders"]): TableBlock => {
      const cell = { blocks: [t("x")], ...(borders ? { borders } : {}) };
      return paste(start(""), [{ kind: "table", rows: [[cell, cell], [cell]] }]).doc.blocks.find((b) => b.kind === "table") as TableBlock;
    };
    expect(made({})).toMatchObject({ defaultBorders: {}, rows: [{ cells: [{ borders: {} }, { borders: {} }] }, { cells: [{ borders: {} }, { borders: {} }] }] });
    // Nothing said: the grid, as for any table made here.
    expect(made().defaultBorders).toMatchObject({ insideV: { color: "#000000" } });
    expect(made({ top: { color: "#000000", widthPx: 1 } }).defaultBorders).toBeUndefined();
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

describe("notes that are pasted", () => {
  const html = '<p>One<a href="#_ftn1" name="_ftnref1">[1]</a> two<a href="#_edn1" name="_ednref1">[i]</a></p><p>End</p><div style="mso-element:footnote-list"><hr><div style="mso-element:footnote" id="ftn1"><p><a href="#_ftnref1" name="_ftn1">[1]</a> A <b>note</b></p><p>Its second line</p></div></div><div style="mso-element:endnote-list"><hr><div style="mso-element:endnote" id="edn1"><p><a href="#_ednref1" name="_edn1">[i]</a> At the end</p></div></div>';
  const read = (from = html): Pasted => readPasted(dom(from), from)!;
  const noted = (doc: Document): unknown => [doc.footnotes, doc.endnotes].map((all) => Object.values(all ?? {}).map((paras) => paras.map(text)));

  it("are notes of the document, with ids of their own each time", () => {
    const once = run(start("ab", 1), insertPasted(read()));
    expect(outline(once.doc)).toEqual(["aOne1 twoi", "Endb"]);
    expect(noted(once.doc)).toEqual([[["A note", "Its second line"]], [["At the end"]]]);
    const twice = run(once, insertPasted(read()));
    expect(noted(twice.doc)).toEqual([[["A note", "Its second line"], ["A note", "Its second line"]], [["At the end"], ["At the end"]]]);
    const refs = paragraphsOf(twice.doc).flatMap((p) => p.runs.flatMap((r) => r.style.footnoteRef ?? []));
    expect(new Set(refs)).toEqual(new Set(Object.keys(twice.doc.footnotes!)));
    expect(refs).toHaveLength(2);
  });

  it("also in a table and in the cells of one", () => {
    const grid = '<table><tr><td>x<a href="#_ftn1">[1]</a></td><td>y</td></tr></table><div id="ftn1"><p><a href="#_ftnref1">[1]</a> Of a cell</p></div>';
    const s = run(start(""), insertPasted(read(grid)));
    expect(noted(s.doc)).toEqual([[["Of a cell"]], []]);
    const first = (s.doc.blocks.find((b) => b.kind === "table") as TableBlock).rows[0]!.cells[0]!.blocks[0] as Paragraph;
    const again = run({ ...s, selection: caret(first.id, 0) }, insertPasted(read(grid)));
    expect(Object.values(again.doc.footnotes!)).toHaveLength(2);
    expect(((again.doc.blocks.find((b) => b.kind === "table") as TableBlock).rows[0]!.cells[0]!.blocks[0] as Paragraph).runs.some((r) => r.style.footnoteRef)).toBe(true);
  });

  it("are text at the end where there can be none", () => {
    const s = start("");
    const p = para(s, 0);
    const doc: Document = { ...s.doc, section: { ...s.doc.section, header: [{ ...p, id: "h" }] } };
    const after = run({ doc, selection: caret("h", 0) }, insertPasted(read())).doc;
    expect(after.section.header!.map((b) => text(b as Paragraph))).toEqual(["One[1] two[i]", "End", "", "[1] A note", "Its second line", "[i] At the end"]);
    expect(noted(after)).toEqual([[], []]);
    expect(JSON.stringify(after)).not.toContain("noteRef");
  });
});

describe("comments that are pasted", () => {
  const comments = { 1: { author: "Ada King", createdAt: 5, text: "Really?" }, 2: { author: "Bob", createdAt: 6, text: "Yes", parent: "1" }, 3: { author: "", createdAt: 0, text: "Nowhere" } };
  const blocks: PastedBlock[] = [t("One two", { comments: [{ key: "1", start: 4, end: 7 }] }), t("three", { comments: [{ key: "1", start: 0, end: 3 }, { key: "2", start: 5, end: 99 }] })];
  const threads = (s: State, b: PastedBlock[], options: PasteOptions = {}) =>
    (insertPasted(pasted(b, { comments }), options)(s)?.reviewOps ?? []).map((op) => (op.type === "addThread" ? op.t : null)!);

  it("are about the same words, with their answers", () => {
    const s = start("ab", 1);
    const all = threads(s, blocks);
    expect(all).toHaveLength(1);
    expect(all[0]!.anchor.start).toEqual({ blockId: para(s, 0).id, offset: 5 });
    expect(all[0]!.anchor.end).toMatchObject({ offset: 3 });
    expect(all[0]!.comments.map((c) => [c.author.id, c.body[0]!.text, c.createdAt])).toEqual([["word:Ada King", "Really?", 5], ["word:Bob", "Yes", 6]]);
  });

  it("are under the name of whoever pastes them where others see them, and say whose they were", () => {
    const me = { id: "me", firstName: "Me", lastName: "" };
    const [thread] = threads(start(""), blocks, { author: me });
    expect(thread!.comments.map((c) => [c.author, c.body[0]!.text])).toEqual([[me, "Ada King: Really?"], [me, "Bob: Yes"]]);
  });

  it("also of a table that becomes lines, where there can't be one", () => {
    const s = start("");
    const table = run(s, insertTable(1, 1));
    const cell = (table.doc.blocks.find((b) => b.kind === "table") as TableBlock).rows[0]!.cells[0]!.blocks[0] as Paragraph;
    const [thread] = threads({ ...table, selection: caret(cell.id, 0) }, [{ kind: "table", rows: [[{ blocks: [t("ab "), t("cd")] }, { blocks: [blocks[0]! as PastedText] }]] }]);
    expect([thread!.anchor.start.offset, thread!.anchor.end.offset]).toEqual([11, 14]);
  });

  it("also in a cell", () => {
    const s = start("");
    const table = run(s, insertTable(1, 2));
    const cell = (table.doc.blocks.find((b) => b.kind === "table") as TableBlock).rows[0]!.cells[0]!.blocks[0] as Paragraph;
    const [thread] = threads({ ...table, selection: caret(cell.id, 0) }, [{ kind: "table", rows: [[{ blocks: [blocks[0]! as PastedText] }, { blocks: [t("x")] }]] }]);
    expect([thread!.anchor.start.offset, thread!.anchor.end.offset]).toEqual([4, 7]);
  });
});

describe("a picture that is pasted at the start of a paragraph", () => {
  const picture: PastedBlock = { kind: "image", src: "blob:1", mediaId: "m", widthPx: 100, heightPx: 50 };

  it("has no empty line above it, also at the very start", () => {
    expect(outline(paste(start(""), [picture]).doc)).toEqual(["[image]", ""]);
    expect(outline(paste(start("text", 0), [picture]).doc)).toEqual(["[image]", "text"]);
    expect(outline(paste(start("text", 2), [picture]).doc)).toEqual(["te", "[image]", "xt"]);
    expect(outline(paste(start(""), [{ kind: "table", rows: [[{ blocks: [t("a")] }]] }]).doc)).toEqual(["", "[table]", ""]);
  });

  it("stays behind a page break before the paragraph", () => {
    const s = start("text", 0);
    const broken = { ...s, doc: { ...s.doc, blocks: [para(paste(start("above"), [t("x")]), 0), { ...para(s, 0), style: { ...para(s, 0).style, pageBreakBefore: true } }] } };
    const { doc } = paste(broken, [picture]);
    expect(doc.blocks.findIndex((b) => b.kind === "paragraph" && b.style.pageBreakBefore)).toBe(1);
    expect(doc.blocks[2]!.kind).toBe("image");
  });
});
