// The text of text boxes in headers and footers: its page numbers are those of the page it is on.
// @vitest-environment node
import { beforeAll, describe, expect, it } from "vitest";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type Block, type Document, type Paragraph, type ShapeBlock } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import type { PlacedBlock, PlacedShape } from "./layoutTree";
import { installMeasureHost } from "../export/shared/measureHost";

beforeAll(() => installMeasureHost());

let ids = 0;
const para = (text: string, style: Partial<Paragraph["style"]> = {}): Paragraph => ({ kind: "paragraph", id: `p${ids++}`, revision: 0, runs: [{ text, style: DEFAULT_CHAR_STYLE }], style: { ...DEFAULT_PARA_STYLE, ...style } });
const box = (more: Partial<ShapeBlock>): ShapeBlock => ({ kind: "shape", id: `s${ids++}`, revision: 0, geometry: { preset: "rect" }, widthPx: 200, heightPx: 60, align: "left", ...more });
const written = (text: string): ShapeBlock => box({ text: { blocks: [para(text)] } });

const textsOf = (shape: PlacedShape): string[] => [
  ...(shape.text?.blocks.flatMap(blockTexts) ?? []),
  ...(shape.children?.flatMap((c) => textsOf(c.shape)) ?? []),
];
const blockTexts = (b: PlacedBlock): string[] => [
  ...b.lines.map((l) => l.fragments.map((f) => f.text).join("")),
  ...(b.shape ? textsOf(b.shape) : []),
  ...(b.table?.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.flatMap(blockTexts))) ?? []),
];

describe("text boxes in headers and footers", () => {
  it("show the number of their page, alone, in a group and in a table", () => {
    const group = box({ group: { childOffsetXPx: 0, childOffsetYPx: 0, childExtentXPx: 200, childExtentYPx: 60, children: [{ xPx: 0, yPx: 0, shape: written("group {page}") }] } });
    const table = { kind: "table", id: "t", revision: 0, rows: [{ cells: [{ id: "c", blocks: [written("cell {page} of {pages}")] }] }] } as unknown as Block;
    const tree = createLayoutEngine().layout({
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 }, header: [written("Page {page}"), group], footer: [table] },
      blocks: [para("one"), para("two", { pageBreakBefore: true })],
    } as Document);
    expect(tree.pages.map((p) => [...(p.header ?? []), ...(p.footer ?? [])].flatMap(blockTexts))).toEqual([
      ["Page 1", "group 1", "cell 1 of 2"],
      ["Page 2", "group 2", "cell 2 of 2"],
    ]);
  });
});
