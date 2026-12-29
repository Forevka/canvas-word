// What stands in a header or footer is the same whether it is being written or not.
// @vitest-environment node
import { beforeAll, describe, expect, it } from "vitest";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type Block, type Document, type Paragraph, type TableBlock } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import type { PlacedBlock } from "./layoutTree";
import { installMeasureHost } from "../export/shared/measureHost";

beforeAll(() => installMeasureHost());

const para = (id: string, text: string, more: Partial<Paragraph> = {}): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: DEFAULT_CHAR_STYLE }], style: DEFAULT_PARA_STYLE, ...more });
const docOf = (header: Block[], more: Partial<Document> = {}): Document => ({
  section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 }, header },
  blocks: Array.from({ length: 12 }, (_, i) => para(`b${i}`, "x", i ? { style: { ...DEFAULT_PARA_STYLE, pageBreakBefore: true } } : {})),
  ...more,
});
const headers = (doc: Document): PlacedBlock[][] => createLayoutEngine().layout(doc).pages.map((p) => p.header!);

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
