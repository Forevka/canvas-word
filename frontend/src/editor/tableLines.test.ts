import "../layout/test-canvas-setup";

import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { applyOp, blankDocument, type CellBorders, type Document, type DocSelection, type Paragraph, type TableBlock } from "@cw/shared";
import { DocumentBuilder } from "../builder";
import { emitBuilderCode } from "../codegen/emit";
import { writeDocx } from "../export/docx/writeDocx";
import { paintBlock, type PaintCtx } from "../export/pdf/paintBlock";
import { documentToHtml } from "../export/text/html";
import { simpleDocx } from "../import/docx/fixture";
import { runImport } from "../import/docx/pipeline";
import { rangeToClipboard } from "../input/clipboard";
import { readPasted } from "../input/pasteHtml";
import { dom } from "../input/test-dom";
import { createLayoutEngine } from "../layout/engine";
import { sampleDoc } from "../model/sampleDoc";
import { insertTable, insertTableColumnCmd, insertTableRowCmd, setCellsBordersCmd, setTablePropsAtSelectionCmd } from "./commands";
import { insertPasted, plainLines, plainTable } from "./paste";
import type { Command } from "./state";

const BLACK = { color: "#000000", widthPx: 2 / 3 };
const GRID = { top: BLACK, right: BLACK, bottom: BLACK, left: BLACK };

interface State {
  doc: Document;
  selection: DocSelection | null;
}
const run = (s: State, cmd: Command): State => {
  const t = cmd(s)!;
  return { doc: t.ops.reduce((d, op) => applyOp(d, op).doc, s.doc), selection: t.selectionAfter };
};
const start = (): State => {
  const doc = blankDocument();
  const { id } = doc.blocks[0] as Paragraph;
  return { doc, selection: { anchor: { blockId: id, offset: 0 }, focus: { blockId: id, offset: 0 } } };
};
const tableOf = (doc: Document): TableBlock => doc.blocks.find((b): b is TableBlock => b.kind === "table")!;
const lines = (t: TableBlock): (CellBorders | undefined)[] => t.rows.flatMap((r) => r.cells.map((c) => c.borders));
/** As a table was made before: nothing is said about lines, or about the room in a cell. */
const old = (): Document => {
  const doc = run(start(), insertTable(2, 2)).doc;
  const { defaultBorders: _, ...table } = tableOf(doc);
  const rows = table.rows.map((r) => ({ cells: r.cells.map(({ borders: _b, ...cell }) => cell) }));
  return { ...doc, blocks: doc.blocks.map((b) => (b.kind === "table" ? { ...table, rows } : b)) };
};
const inFirstCell = (doc: Document): State => {
  const { id } = tableOf(doc).rows[0]!.cells[0]!.blocks[0] as Paragraph;
  return { doc, selection: { anchor: { blockId: id, offset: 0 }, focus: { blockId: id, offset: 0 } } };
};
const xml = (doc: Document): string => strFromU8(unzipSync(writeDocx(doc).bytes)["word/document.xml"]!);
const shownLines = (doc: Document): (CellBorders | undefined)[] =>
  createLayoutEngine()
    .layout(doc)
    .pages.flatMap((p) => p.blocks.flatMap((b) => b.table?.rows.flatMap((r) => r.cells.map((c) => c.borders)) ?? []));
const without = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>`;
const SINGLE = '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>';
const hasLines = (doc: Document): boolean => /<w:tcBorders><w:top w:val="single" w:sz="4"/.test(xml(doc));

it("a new table has the caret in its first cell, also after a list of contents", () => {
  const { doc, selection } = start();
  const contents = { ...doc, tocAnchorBlockId: doc.blocks[0]!.id };
  for (const from of [doc, contents]) {
    const made = run({ doc: from, selection }, insertTable(3, 2));
    expect(made.selection).toEqual(inFirstCell(made.doc).selection);
  }
});

describe("the lines of a table made here", () => {
  it("a new table has Word's Table Grid, also in the file, and keeps it as it grows", () => {
    let s = run(start(), insertTable(2, 2));
    s = inFirstCell(s.doc);
    s = run(s, insertTableRowCmd("below"));
    s = run(inFirstCell(s.doc), insertTableColumnCmd("right"));
    expect(lines(tableOf(s.doc))).toEqual(Array(9).fill(GRID));
    expect(tableOf(s.doc).defaultBorders).toEqual({ ...GRID, insideH: BLACK, insideV: BLACK });
    expect(xml(s.doc)).toContain("<w:tblBorders>");
    const back = runImport(writeDocx(s.doc).bytes).doc;
    expect(lines(tableOf(back))[0]!.top).toMatchObject({ color: "#000000" });
    expect(lines(tableOf(back))[0]!.top!.widthPx).toBeCloseTo(2 / 3, 2);
  });

  it("one from before is shown, saved, copied and written as a web page with them", () => {
    const doc = old();
    expect(shownLines(doc)).toEqual(Array(4).fill(GRID));
    expect(hasLines(doc)).toBe(true);
    expect(documentToHtml(doc, { title: "t" })).toContain("border-top:0.67px solid #000000");
    const first = doc.blocks[0] as Paragraph;
    const last = doc.blocks.at(-1) as Paragraph;
    const html = rangeToClipboard(doc, [first, last], { blockId: first.id, offset: 0 }, { blockId: last.id, offset: 0 }).html;
    expect(html).toContain("solid #000000");
  });

  it("one from a Word file without lines gets none, anywhere", () => {
    const doc = runImport(simpleDocx(without)).doc;
    expect(shownLines(doc)).toEqual([undefined]);
    expect(xml(doc)).not.toContain("Borders");
    expect(xml(doc)).not.toContain(SINGLE);
    expect(documentToHtml(doc, { title: "t" }).split("<body")[1]).not.toContain("border");
    // The builder, which draws a grid where nothing is said, is told that there is none.
    expect(emitBuilderCode(doc).code).toContain("borders: {}");
  });

  it("lines that are taken off stay off", () => {
    const all = { top: true, right: true, bottom: true, left: true, insideH: true, insideV: true };
    const s = inFirstCell(old());
    const sel = { tableId: tableOf(s.doc).id, anchor: { row: 0, col: 0 }, focus: { row: 1, col: 1 } };
    for (const off of [run(s, setCellsBordersCmd(null, all, sel)), run(s, setTablePropsAtSelectionCmd({ defaultBorders: null }))]) {
      expect(lines(tableOf(off.doc))).toEqual(Array(4).fill({}));
      expect(shownLines(off.doc)).toEqual(Array(4).fill({}));
      expect(hasLines(off.doc)).toBe(false);
    }
  });

  it("lines for the whole table are those of its cells", () => {
    const red = { color: "#ff0000", widthPx: 2 };
    const s = run(inFirstCell(old()), setTablePropsAtSelectionCmd({ defaultBorders: { top: red, insideV: red } }));
    expect(lines(tableOf(s.doc))).toEqual([{ top: red, right: red }, { top: red, left: red }, { right: red }, { left: red }]);
  });

  it("pasted rows have them, unless what they come from says that they have none", () => {
    const pasted = (table: ReturnType<typeof plainTable>): TableBlock =>
      tableOf(run(start(), insertPasted({ blocks: [table!], lists: [], inline: false, missingImages: 0 }, {})).doc);
    expect(lines(pasted(plainTable("a\tb\nc\td")))).toEqual(Array(4).fill(GRID));
    const html = (css: string): string => `<table><tr><td style="${css}">a</td><td style="${css}">b</td></tr></table>`;
    const read = (css: string): TableBlock => tableOf(run(start(), insertPasted(readPasted(dom(html(css)), html(css))!, {})).doc);
    expect(lines(read("color:red"))).toEqual(Array(2).fill(GRID));
    expect(lines(read("border:none"))).toEqual([{}, {}]);
    expect(lines(read("border-top:none;border-right:none;border-bottom:none;border-left:none"))).toEqual([{}, {}]);
    expect(lines(read("border-top:none;border-right:none;border-bottom:1pt solid red;border-left:none")).map((c) => Object.keys(c!))).toEqual([["bottom"], ["bottom"]]);
    expect(plainLines("a")).toHaveLength(1);
  });

  it("the builder draws them where nothing is said", () => {
    const made = (opts?: { borders: object }): TableBlock => tableOf(DocumentBuilder.create().table((t) => t.row(["a", "b"]), opts).build());
    expect(lines(made())).toEqual([GRID, GRID]);
    expect(made().defaultBorders).toEqual({ ...GRID, insideH: BLACK, insideV: BLACK });
    expect(lines(made({ borders: {} }))).toEqual([undefined, undefined]);
    expect(shownLines(DocumentBuilder.create().table((t) => t.row(["a"]), { borders: {} }).build())).toEqual([undefined]);
  });

  it("the PDF draws nothing round a cell without lines", () => {
    const drawn: string[] = [];
    // Whatever pdfkit is asked for, by name.
    const pdf: PaintCtx["doc"] = new Proxy({} as PaintCtx["doc"], { get: (_, name) => (..._args: unknown[]) => (drawn.push(String(name)), pdf) });
    const paint = (doc: Document): string[] => {
      drawn.length = 0;
      for (const block of createLayoutEngine().layout(doc).pages[0]!.blocks.filter((b) => b.table)) {
        const cells = block.table!.rows.flatMap((r) => r.cells).map((c) => ({ ...c, blocks: [] }));
        paintBlock({ doc: pdf, font: () => "Arimo-Regular.ttf", image: () => new Uint8Array(), warn: () => {} }, { ...block, table: { ...block.table!, rows: [{ y: 0, height: 0, cells }] } });
      }
      return drawn.filter((op) => op === "stroke");
    };
    expect(paint(runImport(simpleDocx(without)).doc)).toEqual([]);
    expect(paint(old()).length).toBe(16);
  });

  it("every table of the example document says what lines it has", () => {
    const bare = sampleDoc().blocks.filter((b) => b.kind === "table" && b.styleId === undefined && b.defaultBorders === undefined && lines(b).includes(undefined));
    expect(bare).toEqual([]);
  });
});
