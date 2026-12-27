// Whatever sizes a file gives, its document is laid out, and all its text is on a page.
import "./test-canvas-setup";

import { describe, expect, it } from "vitest";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type Block, type Document, type Paragraph, type ParaStyle, type TableCell, type TableRow } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import type { LayoutTree, PlacedBlock } from "./layoutTree";

type Section = Document["section"];
interface Sizes { section?: Partial<Section>; para?: Partial<ParaStyle>; fontSizePx?: number; cell?: Partial<TableCell>; row?: TableRow["props"]; image?: number; note?: Partial<ParaStyle> }

const words = (n: number): string => Array.from({ length: n }, (_, i) => `word${i}`).join(" ");
/** Text, tables with a repeated header, merged cells and one in a cell, a picture, and notes for all of them. */
const document = (s: Sizes): Document => {
  const footnotes: Record<string, Paragraph[]> = {};
  const para = (id: string, n: number, notes = 0): Paragraph => {
    const refs = Array.from({ length: notes }, (_, i) => `${id}-note${i}`);
    for (const ref of refs) footnotes[ref] = [{ kind: "paragraph", id: ref, revision: 0, style: { ...DEFAULT_PARA_STYLE, ...s.note }, runs: [{ text: words(15), style: DEFAULT_CHAR_STYLE }] }];
    const char = { ...DEFAULT_CHAR_STYLE, ...(s.fontSizePx !== undefined ? { fontSizePx: s.fontSizePx } : {}) };
    return { kind: "paragraph", id, revision: 0, style: { ...DEFAULT_PARA_STYLE, ...s.para }, runs: [{ text: words(n), style: char }, ...refs.map((ref, i) => ({ text: String(i + 1), style: { ...char, footnoteRef: ref } }))] };
  };
  const cell = (blocks: Block[], more: Partial<TableCell> = {}): TableCell => ({ id: `c-${blocks[0]!.id}`, blocks, ...s.cell, ...more });
  const row = (cells: TableCell[], props: TableRow["props"] = {}): TableRow => ({ cells, props: { ...s.row, ...props } });
  const inner: Block = { kind: "table", id: "inner", revision: 0, colFractions: [1], rows: [row([cell([para("i1", 10)])]), row([cell([para("i2", 10, 1)])])] };
  const table: Block = {
    kind: "table", id: "t", revision: 0, colFractions: [0.5, 0.5],
    rows: [
      row([cell([para("h1", 2)]), cell([para("h2", 2)])], { repeatHeader: true }),
      row([cell([para("m", 40, 1)], { rowSpan: 2 }), cell([para("a", 25, 2)])]),
      row([cell([para("b", 25)])]),
      row([cell([inner, para("after", 1)]), cell([para("c", 5, 1)])], { cantSplit: true }),
    ],
  };
  const image: Block = { kind: "image", id: "pic", revision: 0, src: "x", widthPx: 50, heightPx: s.image ?? 50, align: "left" };
  return { section: { pageWidthPx: 600, pageHeightPx: 500, marginPx: { top: 50, right: 50, bottom: 50, left: 50 }, ...s.section }, blocks: [para("p", 40, 2), image, table, para("end", 5)], footnotes };
};
const idsOf = (tree: LayoutTree): Set<string> => {
  const ids = new Set<string>();
  const visit = (b: PlacedBlock): void => {
    ids.add(b.blockId);
    for (const r of b.table?.rows ?? []) for (const c of r.cells) c.blocks.forEach(visit);
  };
  for (const page of tree.pages) page.blocks.forEach(visit);
  return ids;
};
const ALL = ["p", "pic", "t", "h1", "h2", "m", "a", "b", "inner", "i1", "i2", "after", "c", "end", "p-note0", "p-note1", "m-note0", "a-note0", "a-note1", "i2-note0", "c-note0"];

const margins = (v: number): Record<string, Sizes> => ({
  "top margin of the page": { section: { marginPx: { top: v, right: 50, bottom: 50, left: 50 } } },
  "bottom margin of the page": { section: { marginPx: { top: 50, right: 50, bottom: v, left: 50 } } },
  "side margins of the page": { section: { marginPx: { top: 50, right: v, bottom: 50, left: v } } },
  "height of the page": { section: { pageHeightPx: v } },
  "space before a paragraph": { para: { spaceBeforePx: v } },
  "space after a paragraph": { para: { spaceAfterPx: v } },
  "exact line": { para: { lineRule: "exact", lineHeightPx: v } },
  "line of at least": { para: { lineRule: "atLeast", lineHeightPx: v } },
  "line spacing": { para: { lineHeight: v } },
  "indents": { para: { indentLeftPx: v, indentRightPx: v, indentFirstLinePx: -v } },
  "size of the letters": { fontSizePx: v },
  "top margin of the cells": { cell: { margin: { top: v, right: 5, bottom: 5, left: 5 } } },
  "bottom margin of the cells": { cell: { margin: { top: 5, right: 5, bottom: v, left: 5 } } },
  "side margins of the cells": { cell: { margin: { top: 5, right: v, bottom: 5, left: v } } },
  "line over the cells": { cell: { borders: { top: { style: "single", widthPx: v, color: "#000000" } } } },
  "line under the cells": { cell: { borders: { bottom: { style: "single", widthPx: v, color: "#000000" } } } },
  "least height of the rows": { row: { height: { value: v, rule: "atLeast" } } },
  "exact height of the rows": { row: { height: { value: v, rule: "exact" } } },
  "height of a picture": { image: v },
  "space before a note": { note: { spaceBeforePx: v } },
  "line of a note": { note: { lineRule: "exact", lineHeightPx: v } },
  "line spacing of a note": { note: { lineHeight: v } },
});

describe("a document with sizes that no page has room for", () => {
  for (const place of Object.keys(margins(0))) {
    it(`is laid out with all its text: ${place}`, () => {
      for (const v of [390, 700, 5_000, 1e7, -700, ...(place === "size of the letters" ? [] : [0])]) {
        for (const columns of [undefined, { count: 2, gapPx: 20 }]) {
          const sizes = margins(v)[place]!;
          const tree = createLayoutEngine().layout(document({ ...sizes, section: { ...sizes.section, ...(columns ? { columns } : {}) } }));
          const ids = idsOf(tree);
          expect(ALL.filter((id) => !ids.has(id)), `${v}, ${columns ? "two columns" : "one column"}`).toEqual([]);
          expect(tree.pages.length).toBeLessThan(1_500);
        }
      }
    });
  }
});
