// What stands in a header or footer is the same whether it is being written or not, and its marks
// find their place beside a page number.
// @vitest-environment node
import { beforeAll, describe, expect, it } from "vitest";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type Block, type Document, type Paragraph, type TableBlock } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import type { InlineFragment, PlacedBlock } from "./layoutTree";
import { installMeasureHost } from "../export/shared/measureHost";

beforeAll(() => installMeasureHost());

const para = (id: string, text: string, more: Partial<Paragraph> = {}): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: DEFAULT_CHAR_STYLE }], style: DEFAULT_PARA_STYLE, ...more });
const docOf = (header: Block[], more: Partial<Document> = {}): Document => ({
  section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 }, header },
  blocks: Array.from({ length: 12 }, (_, i) => para(`b${i}`, "x", i ? { style: { ...DEFAULT_PARA_STYLE, pageBreakBefore: true } } : {})),
  ...more,
});
const headers = (doc: Document): PlacedBlock[][] => createLayoutEngine().layout(doc).pages.map((p) => p.header!);
/** By letter shown, where the caret before it is in the model; at last that after all. */
const places = (fragments: InlineFragment[]): number[] =>
  fragments.flatMap((f, n) => Array.from({ length: f.text.length + (n === fragments.length - 1 ? 1 : 0) }, (_, i) => f.startOffset + (f.offsetMap?.[i] ?? i)));

describe("a paragraph with a page number in a closed header", () => {
  it("has its own id, and places before, in and after each number", () => {
    const pages = headers(docOf([para("h", "Page {page} of {pages}, draft")]));
    expect(pages.map(([b]) => b!.blockId)).toEqual(pages.map(() => "h"));
    const fragments = pages[9]![0]!.lines.flatMap((l) => l.fragments);
    expect(fragments.map((f) => f.text).join("")).toBe("Page 10 of 12, draft");
    expect([...new Set(fragments.map((f) => f.blockId))]).toEqual(["h"]);
    //                                 P  a  g  e  _  1  0  _   o   f   _   1   2   ,   _   d   r   a   f   t
    expect(places(fragments)).toEqual([0, 1, 2, 3, 4, 5, 5, 11, 12, 13, 14, 15, 15, 22, 23, 24, 25, 26, 27, 28, 29]);
  });

  it("has them in a table and a text box too, and beside a chapter's name", () => {
    const field = { ...DEFAULT_CHAR_STYLE, fieldId: "f" };
    const named = para("n", "", { runs: [{ text: "?", style: field }, { text: " {page}.", style: DEFAULT_CHAR_STYLE }] });
    const table = { kind: "table", id: "t", revision: 0, rows: [{ cells: [{ id: "c", blocks: [para("in", "{page}!")] }] }] } as Block;
    const box = { kind: "shape", id: "s", revision: 0, geometry: { preset: "rect" }, widthPx: 200, heightPx: 60, align: "left", text: { blocks: [para("box", "{page}!")] } } as Block;
    const doc = docOf([named, table, box], { fields: { f: { id: "f", instruction: "STYLEREF 1", name: "STYLEREF", kind: "builtin", spec: { type: "STYLEREF", level: 1 } } } });
    doc.blocks[0] = para("b0", "Beginning", { style: { ...DEFAULT_PARA_STYLE, namedStyle: "Heading1" } });
    const [first, second, third] = headers(doc)[11]!;
    const of = (b: PlacedBlock): [string, string, number[]] => [b.blockId, b.lines[0]!.fragments.map((f) => f.text).join(""), places(b.lines[0]!.fragments)];
    expect(of(first!)).toEqual(["n", "Beginning12.", [...new Array<number>(9).fill(0), 2, 2, 8, 9]]); // the space is between two fragments
    expect([second!.table!.rows[0]!.cells[0]!.blocks[0]!, third!.shape!.text!.blocks[0]!].map(of)).toEqual([["in", "12!", [0, 0, 6, 7]], ["box", "12!", [0, 0, 6, 7]]]);
  });
});

describe("a table in a header", () => {
  it("is as high while it is written as it is otherwise", () => {
    const picture = { kind: "image", id: "i", revision: 0, src: "data:,", widthPx: 300, heightPx: 140, align: "left" } as Block;
    const cell = (id: string, blocks: Block[], more = {}): TableBlock["rows"][number]["cells"][number] => ({ id, blocks, ...more });
    const line = { widthPx: 2, color: "#123456", style: "single" as const };
    const table: TableBlock = {
      kind: "table", id: "t", revision: 0,
      rows: [
        { props: { height: { value: 80, rule: "atLeast" } }, cells: [cell("a", [picture], { rowSpan: 2 }), cell("b", [para("1", "one {page}")], { borders: { bottom: line } })] },
        { cells: [cell("c", [para("2", "two"), para("3", "three"), para("4", "four")], { borders: {} })] },
        { props: { height: { value: 30, rule: "exact" } }, cells: [cell("d", [para("5", "five")]), cell("e", [para("6", "six")])] },
      ],
    };
    const doc = docOf([table, para("last", "last")]);
    const shape = (b: PlacedBlock): unknown => [b.y, b.table?.rows.map((r) => [r.y, r.height, r.cells.map((c) => [c.height, c.borders, c.contentClip, c.blocks.map((x) => [x.y, x.image?.height, x.image?.clip, x.lines.length])])])];
    const open = createLayoutEngine().layout(doc, undefined, { rawBand: "header" }).pages[0]!.header!;
    expect(headers(doc)[0]!.map(shape)).toEqual(open.map(shape));
    expect(open[0]!.table!.rows.map((r) => Math.floor(r.height / 10))).toEqual([8, expect.any(Number), 3]);
  });
});
