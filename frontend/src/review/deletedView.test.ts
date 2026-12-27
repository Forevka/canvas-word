// Deleted paragraphs, tables and pictures are shown struck through where they were, and only shown.
import "../layout/test-canvas-setup";

import { describe, expect, it } from "vitest";
import {
  acceptSuggestion, colorForId, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, deletedBlocks, displayDocument, rejectSuggestion, rowTakenFrom, textOfRuns, withDeleted,
  type Block, type Document, type Paragraph, type ParaStyle, type TableBlock,
} from "@cw/shared";
import { deleteBackward, deleteTableRowCmd, insertTable, insertTableRowCmd, insertText, splitParagraph } from "../editor/commands";
import { createLayoutEngine } from "../layout/engine";
import { caretRect, hitTest, hitTestCell, hitTestRowBoundary, isWithin, lineEdges, positionOnAdjacentLine, selectionRects, struckAt } from "../layout/geometry";
import type { LayoutTree, PlacedBlock } from "../layout/layoutTree";
import { pageOfBlockMap } from "../recalc/recalcToc";
import { decorate } from "./decorate";
import { createDeletedView } from "./deletedView";
import { ME, Suggesting } from "./test-suggesting";

const p = (id: string, text: string, style: Partial<ParaStyle> = {}): Paragraph =>
  ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: { ...DEFAULT_CHAR_STYLE } }], style: { ...DEFAULT_PARA_STYLE, ...style } });
const table = (id: string, cells: Block[][]): TableBlock =>
  ({ kind: "table", id, revision: 0, colFractions: cells.map(() => 1 / cells.length), rows: [{ cells: cells.map((blocks) => ({ colSpan: 1, blocks })) }] }) as unknown as TableBlock;
const rows = (id: string): TableBlock => ({
  kind: "table", id, revision: 0, colFractions: [0.5, 0.5],
  rows: [0, 1, 2].map((r) => ({ cells: [0, 1].map((c) => ({ id: `${id}-${r}${c}`, blocks: [p(`${id}x${r}${c}`, `in ${r}${c}`), p(`${id}y${r}${c}`, `and ${r}${c}`)] })) })),
}) as unknown as TableBlock;
const picture = (id: string): Block => ({ kind: "image", id, revision: 0, src: "data:,", widthPx: 80, heightPx: 40, align: "left" }) as unknown as Block;
const docOf = (blocks: Block[], more: Partial<Document> = {}): Document =>
  ({ section: { pageWidthPx: 600, pageHeightPx: 500, marginPx: { top: 50, right: 50, bottom: 50, left: 50 } }, blocks, ...more }) as Document;

class Shown extends Suggesting {
  readonly engine = createLayoutEngine();
  readonly view = createDeletedView();
  get tree(): LayoutTree {
    return this.engine.layout(this.doc, undefined, { arrange: this.view.of(this.doc, this.review) });
  }
  select(from: [string, number], to: [string, number] = from): this {
    this.selection = { anchor: { blockId: from[0], offset: from[1] }, focus: { blockId: to[0], offset: to[1] } };
    return this;
  }
  /** In a cell only two paragraphs at a time can be joined. */
  join(first: string): this {
    this.run(() => ({ ops: [{ type: "mergeParagraphs", firstBlockId: first }], selectionAfter: null, origin: "command" }));
    return this;
  }
  cut(from: [string, number], to: [string, number]): this {
    this.select(from, to).run(deleteBackward());
    return this;
  }
}

const linesOf = (b: PlacedBlock): string => b.lines.map((l) => l.fragments.map((f) => f.text).join("")).join(" ");
/** What there is to read, from top to bottom. */
const read = (tree: LayoutTree): string => {
  const all = (on: { blocks: PlacedBlock[]; struck?: PlacedBlock[] }): string =>
    [...on.blocks, ...(on.struck ?? [])].sort((a, b) => a.y - b.y).map((b) => {
      const text = b.table ? `<${b.table.rows.flatMap((r) => r.cells.map(all)).join("|")}>` : b.image ? "[picture]" : linesOf(b);
      return b.struck ? `-${text}-` : text;
    }).join("/");
  return tree.pages.map(all).join("//");
};
const plain = (s: string): string => s.replace(/-/g, "");
const five = (): Document => docOf([p("a", "Alpha one"), p("b", "Beta two"), table("t", [[p("t1", "left")], [p("t2", "right")]]), picture("i"), p("c", "Gamma three"), p("d", "Delta four")]);

describe("what suggestions have deleted", () => {
  it("is where it was, with the paragraphs apart that are joined", () => {
    const s = new Shown(five()).cut(["a", 5], ["d", 5]);
    expect(s.doc.blocks).toHaveLength(1);
    expect(read(s.tree)).toBe("Alpha one/-Beta two-/-<left|right>-/-[picture]-/-Gamma three-/Delta four");
    const parts = s.tree.pages[0]!.blocks;
    expect(parts.map((b) => [b.blockId, b.firstLineIndex, b.joined !== undefined])).toEqual([["a", 0, true], ["a", 1, false]]);
    expect(parts[1]!.lines[0]!.fragments[0]!.startOffset).toBe("Alpha one".length);
  });

  it("has the caret at a join where typing goes, and arrow keys get past it", () => {
    for (const [second, passed] of [["Beta two", 1], ["", undefined]] as const) {
      const s = new Shown(docOf([p("a", "Alpha one"), p("b", second), p("c", "Gamma three")])).select(["b", 0]);
      s.run(deleteBackward());
      const seam = { blockId: "a", offset: 9 };
      expect(s.selection!.focus).toEqual(seam);
      const [first, next] = s.tree.pages[0]!.blocks as [PlacedBlock, PlacedBlock];
      const end = first.lines[0]!.fragments.at(-1)!;
      expect(caretRect(s.tree, seam)).toMatchObject({ x: first.x + end.x + end.width, y: first.y });
      expect(lineEdges(s.tree, { blockId: "a", offset: 3 })!.end).toEqual(seam);
      expect(lineEdges(s.tree, seam)).toEqual({ home: { blockId: "a", offset: 0 }, end: seam });
      expect(hitTest(s.tree, 0, 590, first.y + 2)).toEqual(seam);
      const move = (from: number | [string, number], way: "up" | "down") => {
        const [blockId, offset] = typeof from === "number" ? ["a", from] as const : from;
        const { position } = positionOnAdjacentLine(s.tree, { blockId, offset }, way, 50)!;
        return [position.blockId, position.offset];
      };
      expect(move(0, "down")).toEqual(passed ? ["a", 9 + passed] : ["c", 0]);
      expect(move(["c", 0], "up")).toEqual(passed ? ["a", 9 + passed] : ["a", 0]);
      if (passed) expect([move(10, "down"), move(10, "up")]).toEqual([["c", 0], ["a", 0]]);
      s.run(insertText("!"));
      expect(read(s.tree)).toBe(`Alpha one!/${second}/Gamma three`);
      expect(caretRect(s.tree, s.selection!.focus)!.y).toBe(first.y);
      expect(next.y).toBeGreaterThan(first.y);
    }
  });

  it("goes when it is accepted, and is back when it is rejected", () => {
    const [yes, no] = [new Shown(five()), new Shown(five())];
    for (const [s, how] of [[yes, acceptSuggestion], [no, rejectSuggestion]] as const) {
      s.cut(["a", 5], ["d", 5]);
      expect(s.tree.pages[0]!.struck).toBeDefined();
      s.settle(s.review.suggestions[0]!.id, how);
      expect(s.tree.pages[0]!.struck).toBeUndefined();
      expect(s.view.of(s.doc, s.review)).toBeUndefined();
    }
    expect(read(yes.tree)).toBe("Alpha four");
    expect(read(no.tree)).toBe("Alpha one/Beta two/<left|right>/[picture]/Gamma three/Delta four");
  });

  it("shows paragraphs of a cell apart that are joined", () => {
    const s = new Shown(docOf([p("a", "over"), table("t", [[p("x", "one"), p("y", "two"), p("z", "three")], [p("w", "beside")]]), p("b", "under")])).join("x").join("x");
    expect(read(s.tree)).toBe("over/<one/two/three|beside>/under");
    expect(read(s.tree)).toBe("over/<one/two/three|beside>/under"); // measured before
    for (let n = 0; n < 2; n++) s.settle(s.review.suggestions[0]!.id, acceptSuggestion);
    expect(read(s.tree)).toBe("over/<onetwothree|beside>/under");
  });

  it("stays in its place while one types around it", () => {
    const s = new Shown(five()).cut(["b", 0], ["c", 0]);
    s.select(["a", 9]).run(insertText(" more"));
    expect(plain(read(s.tree))).toBe("Alpha one more/Beta two/<left|right>/[picture]/Gamma three/Delta four");
    const { id } = s.doc.blocks[1]!;
    s.select([id, 0]).run(insertText("X"));
    expect(plain(read(s.tree))).toContain("Alpha one more/");
    expect(plain(read(s.tree))).toContain("/Delta four");
  });

  it("is worked out anew only when blocks or suggestions come or go", () => {
    const s = new Shown(five()).cut(["b", 0], ["c", 0]);
    void s.tree;
    s.select(["a", 9]).run(insertText("!"));
    expect(s.view.changed(s.doc, s.review)).toBe(false);
    s.settle(s.review.suggestions.find((x) => x.structural)!.id, acceptSuggestion);
    expect(s.view.changed(s.doc, s.review)).toBe(true);
  });

  it("isn't worked out anew for text far from a joined paragraph in a row that was away", () => {
    const s = new Shown(docOf([rows("t"), p("a", "a"), p("b", "b"), p("c", "c")])).join("tx21");
    s.select(["tx21", 0]).run(deleteTableRowCmd());
    s.settle(s.review.suggestions.find((x) => x.structural?.op.type === "removeTableRow")!.id, rejectSuggestion);
    void s.tree;
    s.select(["c", 1]).run(insertText(" far"));
    expect(s.view.changed(s.doc, s.review)).toBe(false);
    s.select(["tx21", 2]).run(insertText("ner"));
    expect(s.view.changed(s.doc, s.review)).toBe(true);
    expect(read(s.tree)).toBe(read(createLayoutEngine().layout(s.doc, undefined, { arrange: createDeletedView().of(s.doc, s.review) })));
  });

  it("isn't counted in lists", () => {
    const list = (id: string): Paragraph => p(id, id, { list: { listId: "l", level: 0 } });
    const s = new Shown(docOf(["a", "b", "c", "d"].map(list), { lists: { l: { id: "l", levels: [{ format: "decimal", text: "%1.", start: 1, indentLeftPx: 24, hangingPx: 24 }] } } as never })).cut(["b", 0], ["c", 0]);
    const live = s.tree.pages[0]!.blocks.filter((b) => b.marker).map((b) => b.marker!.text);
    const without = s.engine.layout(s.doc).pages[0]!.blocks.map((b) => b.marker?.text);
    expect(live.at(-1)).toBe(without.at(-1));
  });

  it("has the number it had in a list, as in Word", () => {
    const list = (id: string): Paragraph => p(id, id, { list: { listId: "l", level: 0 } });
    const names = ["one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten", "eleven"];
    const s = new Shown(docOf(names.map(list), { lists: { l: { id: "l", levels: [{ format: "decimal", text: "%1.", start: 1, indentLeftPx: 24, hangingPx: 24 }] } } as never }));
    const remove = (id: string): void => void s.run(() => ({ ops: [{ type: "removeBlock", blockId: id }], selectionAfter: null, origin: "command" }));
    s.select(["three", 5]).run(splitParagraph());
    s.run(insertText("new"));
    for (const id of ["two", "four", "five", "ten"]) remove(id);
    s.join("seven");
    // Before an item it is the item that gets another name.
    s.select(["nine", 0]).run(splitParagraph());
    s.select(["nine", 0]).run(insertText("before"));
    const nine = s.doc.blocks.find((b) => b.kind === "paragraph" && textOfRuns(b.runs) === "nine")!;
    remove(nine.id);
    const shown = s.tree.pages.flatMap((page) => [...page.blocks, ...(page.struck ?? [])].sort((a, b) => a.y - b.y)).map((b) => `${b.struck || b.marker!.struck ? "-" : ""}${b.marker!.text} ${linesOf(b)}`);
    expect(shown).toEqual(["1. one", "-2. two", "2. three", "3. new", "-4. four", "-5. five", "4. six", "5. seven", "-8. eight", "6. before", "-9. nine", "-10. ten", "7. eleven"]);
    expect(s.engine.layout(s.doc).pages.flatMap((page) => page.blocks).map((b) => b.marker!.text)).toEqual(["1.", "2.", "3.", "4.", "5.", "6.", "7."]);
  });

  it("leaves the number in a list to the first of the joined items that has text left", () => {
    const list = (id: string): Paragraph => p(id, id, { list: { listId: "l", level: 0 } });
    const s = new Shown(docOf(["one", "two", "three", "four"].map(list), { lists: { l: { id: "l", levels: [{ format: "decimal", text: "%1.", start: 1, indentLeftPx: 24, hangingPx: 24 }] } } as never }));
    const items = (): string[] => s.tree.pages[0]!.blocks.map((b) => `${b.marker!.struck ? "-" : ""}${b.marker!.text} ${linesOf(b)}`);
    s.cut(["two", 0], ["three", 0]);
    expect(items()).toEqual(["1. one", "-2. two", "2. three", "3. four"]);
    s.cut(["two", 3], ["two", 6]);
    expect(items()).toEqual(["1. one", "-2. two", "2. three", "3. four"]);
    expect(s.view.changed(s.doc, s.review)).toBe(false);
    s.review = { ...s.review, suggestions: s.review.suggestions.filter((x) => x.kind !== "delete") };
    expect(s.view.changed(s.doc, s.review)).toBe(true);
    expect(items()).toEqual(["1. one", "2. two", "-3. three", "3. four"]);
  });

  it("isn't found by the caret, a selection, or anything that reads the pages", () => {
    const s = new Shown(five()).cut(["a", 5], ["d", 5]);
    const { tree } = s;
    const [page] = tree.pages;
    for (const b of page!.struck!) {
      const at = hitTest(tree, 0, b.x + 5, b.y + 5);
      expect(at?.blockId).toBe("a");
      expect(caretRect(tree, { blockId: b.blockId, offset: 0 })).toBeNull();
    }
    expect([...pageOfBlockMap(tree).keys()]).toEqual(["a"]);
    const struck = page!.struck!.map((b) => b.y);
    for (const r of selectionRects(tree, { anchor: { blockId: "a", offset: 0 }, focus: { blockId: "a", offset: 19 } })) expect(struck).not.toContain(r.y);
    // Before and after what is deleted there is one place after the other.
    const [end, start] = [caretRect(tree, { blockId: "a", offset: 8 })!, caretRect(tree, { blockId: "a", offset: 10 })!];
    expect(start.y - end.y).toBeGreaterThan(40);
    expect(s.doc.blocks.map((b) => b.id)).toEqual(["a"]);
    expect(JSON.stringify(s.doc)).not.toContain("~");
  });

  it("lets the caret past it, up and down", () => {
    const s = new Shown(docOf([p("a", "First line"), p("b", "gone"), p("c", "last line")])).cut(["a", 10], ["c", 0]);
    const { tree } = s;
    const move = (offset: number, way: "up" | "down", x: number): number => positionOnAdjacentLine(tree, { blockId: "a", offset }, way, x)!.position.offset;
    expect(move(15, "up", 500)).toBe(10); // the end is where "last line" begins
    expect(caretRect(tree, { blockId: "a", offset: 10 })!.y).toBe(tree.pages[0]!.blocks[0]!.y);
    expect(move(3, "down", 50)).toBe(11);
  });

  it("is a suggestion to click on, with a bar beside it", () => {
    const s = new Shown(five()).cut(["b", 0], ["c", 0]);
    const { tree } = s;
    const [page] = tree.pages;
    for (const b of page!.struck!) {
      const id = struckAt(tree, 0, b.x + 5, b.y + 5);
      expect(s.review.suggestions.some((x) => x.id === id)).toBe(true);
    }
    expect(struckAt(tree, 0, page!.blocks[0]!.x + 5, page!.blocks[0]!.y + 5)).toBeNull();
    const { changeBars } = decorate(s.review, tree);
    for (const b of page!.struck!) expect(changeBars.some((r) => r.y <= b.y + 1 && r.y + r.height > b.y)).toBe(true);
  });

  describe("rows", () => {
    const grid = (id: string, rows: [string, (number | undefined)?, number?][][]): TableBlock =>
      ({ kind: "table", id, revision: 0, colFractions: [0.4, 0.3, 0.3], rows: rows.map((r) => ({ cells: r.map(([name, rowSpan, colSpan]) => ({ id: `c-${name}`, blocks: [p(name, name)], ...(rowSpan ? { rowSpan } : {}), ...(colSpan ? { colSpan } : {}) })) })) }) as unknown as TableBlock;
    const three = (): Document => docOf([p("a", "over"), grid("t", [[["a1"], ["b1"], ["c1"]], [["a2"], ["b2"], ["c2"]], [["a3"], ["b3"], ["c3"]]]), p("b", "under")]);
    /** Every cell by its number, on the pages of the document itself or on those shown. */
    const numbers = (tree: LayoutTree): string[] => tree.pages.flatMap((page) => page.blocks.flatMap((b) => (b.table?.rows ?? []).flatMap((r) => r.cells.filter((c) => c.blocks.length > 0).map((c) => `${c.originRow},${c.originCol} ${c.blocks.map(linesOf).join("/")}`)))).sort();
    /** The names of the cells from top to bottom, with "-" for one that is deleted. */
    const cells = (tree: LayoutTree): string[] => {
      const of = (list: readonly PlacedBlock[] | undefined, mark: string): { y: number; x: number; name: string }[] =>
        (list ?? []).flatMap((b) => (b.table?.rows ?? []).flatMap((r) => r.cells.flatMap((c) => c.blocks.map((x) => ({ y: c.y, x: c.x, name: mark + linesOf(x) })))));
      return tree.pages.flatMap((page) => [...of(page.blocks, ""), ...of(page.struck, "-")].sort((a, b) => a.y - b.y || a.x - b.x).map((c) => c.name));
    };

    it("are shown where they were, and the others keep their numbers", () => {
      const s = new Shown(three());
      s.select(["b2", 0]).run(deleteTableRowCmd());
      const { tree } = s;
      expect(cells(tree)).toEqual(["a1", "b1", "c1", "-a2", "-b2", "-c2", "a3", "b3", "c3"]);
      expect(numbers(tree)).toEqual(numbers(s.engine.layout(s.doc)));
      const [page] = tree.pages;
      const [row] = page!.struck!;
      expect(struckAt(tree, 0, row!.x + 5, row!.y + 5)).toBe(s.review.suggestions[0]!.id);
      expect(hitTestCell(tree, 0, row!.x + 5, row!.y + 5)).toBeNull();
      const last = page!.blocks[1]!.table!.rows.at(-1)!;
      expect(hitTestCell(tree, 0, row!.x + 5, last.y + 5)).toEqual({ tableId: "t", row: 1, col: 0 });
      expect(hitTestRowBoundary(tree, 0, row!.x + 5, last.y + last.height)!.rowIndex).toBe(1);
      expect(decorate(s.review, tree).changeBars).toHaveLength(1);
    });

    it("are divided at the end of a page, and so are those below them", () => {
      const long = (name: string): string => Array.from({ length: 200 }, (_, i) => `${name}${i}`).join(" ");
      const table = grid("t", [[["a1"], ["b1"], ["c1"]], [["a2"], ["b2"], ["c2"]], [["a3"], ["b3"], ["c3"]]]);
      const divided: string[] = [];
      for (const [row, name] of [[1, "a2"], [2, "a3"]] as const) {
        for (let above = 0; above < 60; above += 4) {
          const s = new Shown(docOf([...Array.from({ length: above }, (_, i) => p(`p${i}`, "above")), { ...table, rows: table.rows.map((r, i) => (i === row ? { cells: [{ ...r.cells[0]!, blocks: [p(name, long(name))] }, ...r.cells.slice(1)] } : r)) }, p("b", "under")]));
          s.select(["b2", 0]).run(deleteTableRowCmd());
          const { tree } = s;
          const on = tree.pages.flatMap((page) => ((row === 1 ? page.struck : page.blocks) ?? []).flatMap((b) => (b.table?.rows ?? []).flatMap((r) => r.cells.flatMap((c) => c.blocks.filter((x) => x.blockId.endsWith(name)).map((x) => ({ page: page.index, r, c, text: linesOf(x) }))))));
          expect(on.map((x) => x.text).join("").replace(/\s/g, "")).toBe(long(name).replace(/\s/g, ""));
          if (on.length < 2) continue;
          divided.push(name);
          for (const { page, r, c } of on) expect(hitTestCell(tree, page, c.x + 5, r.y + 5)).toEqual(row === 1 ? null : { tableId: "t", row: 1, col: 0 });
          const { page, r, c } = on.at(-1)!;
          if (row === 2) expect(hitTestRowBoundary(tree, page, c.x + 40, r.y + r.height)).toMatchObject({ rowIndex: 1, rowTop: r.y - on.slice(0, -1).reduce((h, x) => h + x.r.height, 0) });
        }
      }
      expect(new Set(divided)).toEqual(new Set(["a2", "a3"]));
    });

    it("go when that is accepted, and what is typed in the others is there", () => {
      const s = new Shown(three());
      s.select(["b1", 0]).run(deleteTableRowCmd());
      s.select(["b3", 2]).run(insertText("!"));
      expect(cells(s.tree)).toEqual(["-a1", "-b1", "-c1", "a2", "b2", "c2", "a3", "b3!", "c3"]);
      s.settle(s.review.suggestions.find((x) => x.structural)!.id, acceptSuggestion);
      expect(cells(s.tree)).toEqual(["a2", "b2", "c2", "a3", "b3!", "c3"]);
      expect(s.tree.pages[0]!.struck).toBeUndefined();
    });

    it("are each in the colour of who deleted them, one after the other", () => {
      const s = new Shown(three());
      s.select(["b1", 0]).run(deleteTableRowCmd());
      s.by = { id: "v", firstName: "Bea", lastName: "Roe" };
      s.select(["b2", 0]).run(deleteTableRowCmd());
      const { tree } = s;
      expect(cells(tree)).toEqual(["-a1", "-b1", "-c1", "-a2", "-b2", "-c2", "a3", "b3", "c3"]);
      expect(tree.pages[0]!.struck!.map((b) => b.struck!.color)).toEqual(["u", "v"].map(colorForId));
      expect(numbers(tree)).toEqual(numbers(s.engine.layout(s.doc)));
    });

    it("are of the right suggestion where a cell goes with the last of its rows", () => {
      const s = new Shown(docOf([p("a", "over"), grid("t", [[["a1"], ["b1"], ["c1"]], [["a2", 2], ["b2"], ["c2"]], [["b3"], ["c3"]]]), p("b", "under")]));
      s.select(["b2", 0]).run(deleteTableRowCmd());
      s.by = { id: "v", firstName: "Bea", lastName: "Roe" };
      s.select(["b3", 0]).run(deleteTableRowCmd());
      const { tree } = s;
      expect(cells(tree)).toEqual(["a1", "b1", "c1", "-a2", "-b2", "-c2", "-b3", "-c3"]);
      expect(tree.pages[0]!.struck!.map((b) => b.struck!.color)).toEqual(["u", "v"].map(colorForId));
    });

    it("stay a header that is on every page, and a row that is on two", () => {
      const long = "word ".repeat(1500);
      const t = grid("t", [[["a1"], ["b1"], ["c1"]], [["a2"], ["b2"], ["c2"]], [["a3"], ["b3"], ["c3"]]]);
      t.rows[0]!.props = { repeatHeader: true };
      (t.rows[1]!.cells[1]!.blocks[0] as Paragraph).runs[0]!.text = long;
      const struck = (id: string): [LayoutTree, string[]] => {
        const s = new Shown(docOf([p("a", "over"), t, p("b", "under")]));
        const before = s.engine.layout(s.doc).pages.length;
        s.select([id, 0]).run(deleteTableRowCmd());
        const { tree } = s;
        expect(tree.pages).toHaveLength(before);
        expect(before).toBeGreaterThan(2);
        return [tree, tree.pages.map((page) => (page.struck ?? []).map((b) => b.table!.rows[0]!.cells[0]!.originRow).join())];
      };
      const [, header] = struck("b1");
      expect(header.slice(0, 3)).toEqual(["0", "0", "0"]);
      const [tree, row] = struck("b2");
      expect(row.slice(0, 3)).toEqual(["1", "1", "1"]);
      expect(tree.pages[1]!.blocks.map((b) => b.table!.rows.map((r) => r.cells[0]!.originRow))).toEqual([[0]]);
    });

    it("are marked where they are new, and what is in them", () => {
      const s = new Shown(three());
      s.select(["b1", 0]).run(insertTableRowCmd("below"));
      const row = (s.doc.blocks[1] as TableBlock).rows[1]!;
      const deco = () => decorate(s.review, s.tree);
      const placed = () => s.tree.pages[0]!.blocks[1]!.table!.rows[1]!;
      expect(deco().changeBars.map((b) => [b.y, b.height])).toEqual([[placed().y, placed().height]]);
      expect(deco().inserts.map((b) => b.end)).toEqual([true, true, true]);
      s.by = { id: "v", firstName: "Bea", lastName: "Roe" };
      s.select([row.cells[0]!.blocks[0]!.id, 0]).run(insertText("new"));
      expect(deco().inserts.map((b) => [b.end ?? false, b.color])).toEqual([[false, colorForId("u")], [true, colorForId("u")], [true, colorForId("u")], [false, colorForId("v")]]);
      s.select(["b1", 0]).run(deleteTableRowCmd());
      expect(cells(s.tree).slice(0, 5)).toEqual(["-a1", "-b1", "-c1", "new", ""]);
      expect(deco().changeBars).toHaveLength(3);
    });

    it("are marked in a whole table that is new, on each of its pages", () => {
      const s = new Shown(docOf([p("a", "over"), p("b", "under")]));
      s.select(["a", 4]).run(insertTable(40, 2));
      const { rows } = s.doc.blocks.find((b) => b.kind === "table") as TableBlock;
      const deco = () => decorate(s.review, s.tree);
      const { pages } = s.tree;
      expect(pages.length).toBeGreaterThan(1);
      expect(deco().changeBars.map((b) => [b.pageIndex, b.y, b.height])).toEqual(expect.arrayContaining(pages.map((page) => {
        const { y, table: t } = page.blocks.find((b) => b.table)!;
        return [page.index, y, t!.height];
      })));
      expect(deco().inserts).toHaveLength(80);
      expect(deco().inserts.every((b) => b.end)).toBe(true);
      s.select([rows[0]!.cells[0]!.blocks[0]!.id, 0]).run(insertText("new"));
      expect(deco().inserts.filter((b) => !b.end)).not.toHaveLength(0);
      expect(deco().inserts.filter((b) => b.end)).toHaveLength(79);
    });

    it("are shown with cells over several rows, over pages, in any order", () => {
      let seed = 11;
      const random = (n: number): number => (seed = (seed * 48271) % 2147483647) % n;
      let shown = 0;
      for (let round = 0; round < 150; round++) {
        const tall = random(3);
        const rows: [string, (number | undefined)?, number?][][] = [];
        for (let r = 0; r < 14; r++) {
          const start = r % 4 === 1;
          const inside = r % 4 === 2 || (r % 4 === 3 && tall === 2);
          rows.push([...(inside ? [] : [[`a${r}`, start ? (tall === 2 ? 3 : 2) : undefined] as [string, number | undefined]]), ...(r % 5 === 3 ? [[`w${r}`, undefined, 2] as [string, undefined, number]] : [[`b${r}`] as [string], [`c${r}`] as [string]])]);
        }
        const s = new Shown(docOf([p("a", "over"), grid("t", rows), p("b", "under")]));
        const before = cells(s.engine.layout(s.doc));
        for (let step = 0; step < 4; step++) {
          const live = (s.doc.blocks[1] as TableBlock).rows.flatMap((r) => r.cells.flatMap((c) => c.blocks)).filter((b) => !b.id.startsWith("a"));
          s.select([live[random(live.length)]!.id, 0]).run(deleteTableRowCmd());
          const { tree } = s;
          expect(numbers(tree), `round ${round}, step ${step}`).toEqual(numbers(s.engine.layout(s.doc)));
          expect(cells(tree).map((x) => x.replace("-", "")), `round ${round}, step ${step}`).toEqual(before);
          shown += tree.pages.flatMap((page) => page.struck ?? []).length;
        }
      }
      expect(shown).toBeGreaterThan(1000);
    });
  });

  it("reads as it did before, whatever was deleted", () => {
    let seed = 7;
    const random = (n: number): number => (seed = (seed * 48271) % 2147483647) % n;
    for (let round = 0; round < 400; round++) {
      const s = new Shown(docOf(Array.from({ length: 9 }, (_, i) => (i % 4 === 2 ? table(`t${i}`, [[p(`x${i}`, `in ${i}`), p(`y${i}`, `and ${i}`), p(`z${i}`, `out ${i}`)], [p(`w${i}`, `by ${i}`)]]) : i === 5 ? picture("i") : p(`p${i}`, `word${i} text${i}`)))));
      const before = read(s.engine.layout(s.doc));
      for (let step = 0; step < 4; step++) {
        const tops = s.doc.blocks.filter((b): b is Paragraph => b.kind === "paragraph");
        const cells = s.doc.blocks.flatMap((b) => (b.kind === "table" ? [b.rows[0]!.cells[0]!.blocks as Paragraph[]] : []));
        const paras = random(3) === 0 && cells.length > 0 ? cells[random(cells.length)]! : tops;
        if (paras.length === 0) continue;
        const [i, j] = [random(paras.length), random(paras.length)].sort((a, b) => a - b);
        const [from, to] = [paras[i!]!, paras[j!]!];
        const length = (x: Paragraph): number => textOfRuns(x.runs).length;
        const [a, b] = [random(length(from) + 1), random(length(to) + 1)];
        if (i !== j && paras !== tops) s.join(paras[i!]!.id);
        else s.cut([from.id, i === j ? Math.min(a, b) : a], [to.id, i === j ? Math.max(a, b) : b]);
        expect(plain(read(s.tree)), `round ${round}, step ${step}`).toBe(before);
      }
    }
  });

  it("leaves the text apart that is still there when a joined paragraph is divided", () => {
    const three = (): Shown => new Shown(docOf([p("a", "Alpha one"), p("b", "Beta two"), p("c", "Gamma three")]));
    const enter = (s: Shown, offset: number): string => {
      s.select(["a", offset]).run(splitParagraph());
      return read(s.tree);
    };
    expect(enter(three().cut(["a", 6], ["c", 6]), 5)).toBe("Alpha/ one/-Beta two-/Gamma three");
    expect(enter(three().cut(["a", 9], ["b", 0]), 9)).toBe("Alpha one//Beta two/Gamma three");
    expect(enter(three().cut(["a", 9], ["b", 0]), 13)).toBe("Alpha one/Beta/ two/Gamma three");
  });

  it("names all of a joined paragraph alike, as spelling marks and menus go by that", () => {
    const s = new Shown(docOf([p("a", "Alpha one"), p("b", "Beta two")])).cut(["a", 9], ["b", 0]);
    expect(s.tree.pages[0]!.blocks.map((b) => b.lines.flatMap((l) => l.fragments.map((f) => f.blockId)))).toEqual([["a"], ["a"]]);
  });

  it("isn't at the caret when it is a row far away", () => {
    const s = new Shown(docOf([p("a", "over"), table("t", [[p("x", "in it")]]), p("b", "under")]));
    s.select(["x", 0]).run(deleteTableRowCmd());
    const { anchor } = s.review.suggestions[0]!;
    const start = { blockId: "a", offset: 0 };
    expect(isWithin(s.tree, start, anchor)).toBe(false);
    expect(isWithin(s.tree, start, { start, end: { blockId: "b", offset: 1 } })).toBe(true);
  });

  it("doesn't hide what is typed in its table", () => {
    const cell = (id: string, more: Block[] = []): { id: string; blocks: Block[] } => ({ id, blocks: [p(`${id}1`, `${id} one`), p(`${id}2`, `${id} two`), ...more] });
    const sources = { kind: "custom", id: "list", revision: 0, customType: "wordcanvas:bibliography", data: { all: true } } as unknown as Block;
    for (const more of [[], [sources]]) {
      const table = { kind: "table", id: "t", revision: 0, colFractions: [1], rows: [cell("x", more), cell("y"), cell("z")].map((c) => ({ cells: [c] })) } as unknown as TableBlock;
      const s = new Shown(docOf([p("a", "over"), table, p("b", "under")], { sources: { S: { tag: "S", type: "book", title: "A book", year: "2020" } } } as never));
      const type = (id: string, text: string): void => {
        void s.tree;
        s.select([id, 1]).run(insertText(text));
        expect(read(s.tree), text).toContain(text);
      };
      s.select(["y1", 0]).run(deleteTableRowCmd());
      type("x1", "first");
      s.cut(["z1", 5], ["z2", 0]);
      type("x2", "second");
      type("z1", "third");
    }
  });

  it("is where rejecting puts it, and all else is there once, whatever is done to it", () => {
    let seed = 5;
    const random = (n: number): number => (seed = (seed * 48271) % 2147483647) % n;
    const parasOf = (blocks: readonly Block[]): Paragraph[][] => {
      const cells = blocks.flatMap((b) => (b.kind === "table" ? b.rows.flatMap((r) => r.cells.flatMap((c) => parasOf(c.blocks))) : []));
      return [blocks.filter((b): b is Paragraph => b.kind === "paragraph"), ...cells];
    };
    const textsIn = (blocks: readonly Block[]): string =>
      blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind === "table" ? `<${b.rows.map((r) => r.cells.map((c) => textsIn(c.blocks)).join("|")).join("||")}>` : b.kind)).join("/");
    for (let round = 0; round < 80; round++) {
      const s = new Shown(docOf(Array.from({ length: 8 }, (_, i) => (i % 4 === 2 ? rows(`t${i}`) : i === 5 ? picture("i") : p(`p${i}`, i === 7 ? "" : `word${i} text${i}`)))));
      const place = (list: readonly Paragraph[]): [string, number] => {
        const x = list[random(list.length)]!;
        return [x.id, random(textOfRuns(x.runs).length + 1)];
      };
      for (let step = 0; step < 9; step++) {
        const lists = parasOf(s.doc.blocks).filter((x) => x.length > 0);
        const list = lists[random(2) === 0 ? 0 : random(lists.length)]!;
        const what = random(9);
        const { suggestions } = s.review;
        s.by = random(4) === 0 ? { id: "v", firstName: "Bea", lastName: "Roe" } : ME;
        if (what < 3) {
          const [a, b] = [place(list), place(list)].sort((x, y) => list.findIndex((q) => q.id === x[0]) - list.findIndex((q) => q.id === y[0]) || x[1] - y[1]);
          s.cut(a!, b!);
        } else if (what === 3) s.select(place(list)).run(splitParagraph());
        else if (what === 4) s.select(place(lists.at(-1)!)).run(deleteTableRowCmd());
        else if (what < 7 || suggestions.length === 0) s.select(place(list)).run(insertText("typed"));
        else s.settle(suggestions[random(suggestions.length)]!.id, what === 7 ? acceptSuggestion : rejectSuggestion);

        const name = `round ${round}, step ${step}`;
        const { tree } = s;
        const anew = createLayoutEngine();
        expect(read(tree), name).toBe(read(anew.layout(s.doc, undefined, { arrange: createDeletedView().of(s.doc, s.review) })));
        // By paragraph: a row may be divided at the end of a page in one of them, and not in the other.
        const live = (on: LayoutTree): Record<string, string> => {
          const texts: Record<string, string> = {};
          for (const b of on.pages.flatMap((page) => page.blocks.flatMap((b) => [b, ...(b.table?.rows ?? []).flatMap((r) => r.cells.flatMap((c) => c.blocks))]))) texts[b.blockId] = (texts[b.blockId] ?? "") + linesOf(b).replace(/\s/g, "");
          return texts;
        };
        expect(live(tree), name).toEqual(live(anew.layout(s.doc)));
        const taken = new Set([...deletedBlocks(s.doc, s.review).values(), ...s.review.suggestions.filter((x) => rowTakenFrom(x) !== undefined)]);
        const shown = displayDocument(s.doc);
        const arranged = createDeletedView().of(s.doc, s.review)?.(shown).doc ?? shown.doc;
        expect(textsIn(arranged.blocks), name).toBe(textsIn(withDeleted(s.doc, s.review, [...taken]).blocks));
      }
    }
  }, 30_000);
});
