// Rows and columns that come and go where a cell is merged over several: every merged cell that
// a table of four by four can have, from every cell, with undo, and as a suggestion.
import { describe, expect, it } from "vitest";
import {
  acceptSuggestion, applyOp, blankDocument, buildTableGrid, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, linesOf, locateParagraph, mergeRows, rejectSuggestion, textOfRuns,
  type Block, type Document, type Paragraph, type TableBlock, type TableCell, type TableRow,
} from "@cw/shared";
import { Suggesting } from "../review/test-suggesting";
import { deleteTableColumnCmd, deleteTableRowCmd, insertTableColumnCmd, insertTableRowCmd } from "./commands";
import type { Command } from "./state";

const N = 4;
const p = (id: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text: id, style: DEFAULT_CHAR_STYLE }], style: DEFAULT_PARA_STYLE });
const inner: TableBlock = { kind: "table", id: "inner", revision: 0, rows: [{ cells: [{ id: "i", blocks: [p("nested")] }] }] };
interface Rect { r0: number; c0: number; r1: number; c1: number }
const rects: Rect[] = [];
for (let r0 = 0; r0 < N; r0++) for (let r1 = r0; r1 < N; r1++) for (let c0 = 0; c0 < N; c0++) for (let c1 = c0; c1 < N; c1++) rects.push({ r0, c0, r1, c1 });
const docWith = ({ r0, c0, r1, c1 }: Rect): Document => {
  const rows: TableRow[] = Array.from({ length: N }, (_, r) => ({ cells: Array.from({ length: N }, (_, c) => ({ id: `${r}${c}`, blocks: [p(`t${r}${c}`)] })) }));
  const t: TableBlock = { kind: "table", id: "t", revision: 0, rows, colFractions: [0.1, 0.2, 0.3, 0.4] };
  const one: TableCell = { id: "M", blocks: [p("tM"), inner], ...(c1 > c0 ? { colSpan: c1 - c0 + 1 } : {}), ...(r1 > r0 ? { rowSpan: r1 - r0 + 1 } : {}) };
  return { ...blankDocument(), blocks: [p("before"), { ...t, rows: mergeRows(buildTableGrid(t), { r0, c0, r1, c1 }, one) }, p("after")] };
};
const tableOf = (d: Document): TableBlock => d.blocks[1] as TableBlock;
/** The cell in each place; a new one is "*". */
const places = (d: Document): string[][] => linesOf(tableOf(d).rows, "row").map((l) => l.map((c) => (!c ? "-" : /^(M|\d\d)$/.test(c.id) ? c.id : "*")));
const isWhole = (d: Document): boolean => {
  const { rows } = tableOf(d);
  const grid = linesOf(rows, "row");
  return grid.flat().every((c) => c) && rows.flatMap((r) => r.cells).reduce((n, c) => n + (c.colSpan ?? 1) * (c.rowSpan ?? 1), 0) === grid.length * grid[0]!.length;
};
const plain = (d: Document): unknown => JSON.parse(JSON.stringify({ ...d, blocks: d.blocks }, (k, v: unknown) => (k === "revision" ? undefined : v)));
const turned = (g: string[][]): string[][] => (g[0] ?? []).map((_, i) => g.map((l) => l[i]!));

/** What the table has to look like, on a grid that knows nothing of merged cells but their places. */
function expected(rect: Rect, id: string, what: string): string[][] {
  const grid = Array.from({ length: N }, (_, r) => Array.from({ length: N }, (_, c) => (r >= rect.r0 && r <= rect.r1 && c >= rect.c0 && c <= rect.c1 ? "M" : `${r}${c}`)));
  const isRow = /row/.test(what);
  const lines = isRow ? grid : turned(grid);
  const has = lines.map((l) => l.includes(id));
  const first = has.indexOf(true);
  const past = has.lastIndexOf(true) + 1;
  if (/delete/.test(what)) lines.splice(first, isRow ? 1 : past - first);
  else {
    let at = /above|left/.test(what) ? first : isRow ? first + 1 : past;
    while (/below/.test(what) && lines[at]?.every((c, i) => c === lines[at - 1]![i])) at++;
    lines.splice(at, 0, Array.from({ length: N }, (_, i) => (lines[at - 1]?.[i] === "M" && lines[at]?.[i] === "M" ? "M" : "*")));
  }
  return isRow ? lines : turned(lines);
}

const commands: [string, () => Command][] = [
  ["a row above", () => insertTableRowCmd("above")], ["a row below", () => insertTableRowCmd("below")], ["delete the row", deleteTableRowCmd],
  ["a column to the left", () => insertTableColumnCmd("left")], ["a column to the right", () => insertTableColumnCmd("right")], ["delete the column", deleteTableColumnCmd],
];
const cellsOf = (d: Document): string[] => tableOf(d).rows.flatMap((r) => r.cells.map((c) => c.id));

/** How many rows or columns go or come. */
const count = (rect: Rect, id: string, what: string): number => (what === "delete the column" && id === "M" ? rect.c1 - rect.c0 + 1 : 1);

it("deleting the column in a cell over all columns deletes the table", () => {
  const doc = docWith({ r0: 1, c0: 0, r1: 1, c1: N - 1 });
  const at = { blockId: "tM", offset: 0 };
  const done = deleteTableColumnCmd()({ doc, selection: { anchor: at, focus: at } })!;
  expect(done.ops.map((op) => op.type)).toEqual(["removeBlock"]);
});

it("a row for Tab in the last cell is the last one, with the caret in its first cell", () => {
  for (const rect of rects) {
    const doc = docWith(rect);
    const e = new Suggesting(doc);
    const at = { blockId: `t${cellsOf(doc).at(-1)}`, offset: 1 };
    e.selection = { anchor: at, focus: at };
    const done = insertTableRowCmd("below", "start")({ doc, selection: e.selection })!;
    e.run(insertTableRowCmd("below", "start"));
    for (const [d, caret] of [[done.ops.reduce((x, op) => applyOp(x, op).doc, doc), done.selectionAfter!], [e.doc, e.selection]] as const) {
      expect(tableOf(d).rows, JSON.stringify(rect)).toHaveLength(tableOf(doc).rows.length + 1);
      expect(locateParagraph(d, caret.focus.blockId), JSON.stringify(rect)).toMatchObject({ kind: "cell", ri: tableOf(doc).rows.length, ci: 0 });
    }
  }
});

describe.each(commands)("%s, beside or through a merged cell", (what, command) => {
  const each = (check: (name: string, rect: Rect, doc: Document, id: string) => void): void => {
    for (const rect of rects) {
      const doc = docWith(rect);
      for (const id of cellsOf(doc)) if (count(rect, id, what) < N) check(`${JSON.stringify(rect)} from ${id}`, rect, doc, id);
    }
  };

  it("leaves every cell where it was, with its text, and can be undone", () => {
    each((name, rect, doc, id) => {
      const at = { blockId: `t${id}`, offset: 1 };
      const done = command()({ doc, selection: { anchor: at, focus: at } })!;
      let after = doc;
      const inverses = done.ops.map((op) => {
        const next = applyOp(after, op);
        after = next.doc;
        return next.inverse;
      });
      expect(places(after), name).toEqual(expected(rect, id, what));
      expect(isWhole(after), name).toBe(true);
      for (const c of tableOf(after).rows.flatMap((r) => r.cells)) if (/^(M|\d\d)$/.test(c.id)) expect(c.blocks[0], name).toEqual(p(`t${c.id}`));
      expect(tableOf(after).colFractions, name).toHaveLength(linesOf(tableOf(after).rows, "column").length);
      expect(tableOf(after).colFractions!.reduce((a, b) => a + b, 0), name).toBeCloseTo(1);
      expect(done.ops.length, name).toBe(count(rect, id, what));
      const caret = locateParagraph(after, done.selectionAfter!.focus.blockId);
      expect(caret?.kind, name).toBe("cell");
      expect(plain(inverses.reduceRight((d, op) => applyOp(d, op).doc, after)), name).toEqual(plain(doc));
    });
  });

  it("can be suggested, and accepted or rejected after more was written", () => {
    each((name, rect, doc, id) => {
      const e = new Suggesting(doc);
      e.selection = { anchor: { blockId: `t${id}`, offset: 0 }, focus: { blockId: `t${id}`, offset: 0 } };
      expect(e.run(command()), name).toBe(true);
      expect(e.review.suggestions, name).toHaveLength(count(rect, id, what));
      const { op } = e.review.suggestions[0]!.structural!;
      expect(op.type === "setTableStructure" ? Object.keys(op.change!) : [/row/.test(what) ? "row" : "column"], name).toEqual([/row/.test(what) ? "row" : "column"]);
      const live = cellsOf(e.doc).find((c) => /^(M|\d\d)$/.test(c))!;
      e.apply([{ type: "insertText", at: { blockId: `t${live}`, offset: 0 }, text: "more " }]);
      const [suggested, review, { id: one }] = [e.doc, e.review, e.review.suggestions[0]!];
      e.settle(one, acceptSuggestion);
      expect(e.review.suggestions, name).toEqual([]);
      expect(plain(e.doc), name).toEqual(plain(suggested));
      Object.assign(e, { doc: suggested, review });
      e.settle(one, rejectSuggestion);
      const rejected = e.doc;
      const texts = (blocks: readonly Block[]): string[] => blocks.flatMap((b) => (b.kind === "paragraph" ? [textOfRuns(b.runs)] : b.kind === "table" ? b.rows.flatMap((r) => r.cells.flatMap((c) => texts(c.blocks))) : []));
      expect(places(rejected), name).toEqual(places(doc));
      expect(texts(rejected.blocks), name).toEqual(texts(doc.blocks).map((t) => (t === `t${live}` ? `more ${t}` : t)));
    });
  });
});
