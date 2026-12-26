// Deleted paragraphs, tables and pictures are shown struck through where they were, and only shown.
import "../layout/test-canvas-setup";

import { describe, expect, it } from "vitest";
import {
  acceptSuggestion, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, rejectSuggestion, textOfRuns,
  type Block, type Document, type Paragraph, type ParaStyle, type TableBlock,
} from "@cw/shared";
import { deleteBackward, insertText } from "../editor/commands";
import { createLayoutEngine } from "../layout/engine";
import { caretRect, hitTest, positionOnAdjacentLine, selectionRects, struckAt } from "../layout/geometry";
import type { LayoutTree, PlacedBlock } from "../layout/layoutTree";
import { pageOfBlockMap } from "../recalc/recalcToc";
import { decorate } from "./decorate";
import { createDeletedView } from "./deletedView";
import { Suggesting } from "./test-suggesting";

const p = (id: string, text: string, style: Partial<ParaStyle> = {}): Paragraph =>
  ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: { ...DEFAULT_CHAR_STYLE } }], style: { ...DEFAULT_PARA_STYLE, ...style } });
const table = (id: string, cells: Block[][]): TableBlock =>
  ({ kind: "table", id, revision: 0, colFractions: cells.map(() => 1 / cells.length), rows: [{ cells: cells.map((blocks) => ({ colSpan: 1, blocks })) }] }) as unknown as TableBlock;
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

  it("isn't counted in lists", () => {
    const list = (id: string): Paragraph => p(id, id, { list: { listId: "l", level: 0 } });
    const s = new Shown(docOf(["a", "b", "c", "d"].map(list), { lists: { l: { id: "l", levels: [{ format: "decimal", text: "%1.", start: 1, indentPx: 24, hangingPx: 24 }] } } as never })).cut(["b", 0], ["c", 0]);
    const live = s.tree.pages[0]!.blocks.filter((b) => b.marker).map((b) => b.marker!.text);
    const without = s.engine.layout(s.doc).pages[0]!.blocks.map((b) => b.marker?.text);
    expect(live.at(-1)).toBe(without.at(-1));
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
    expect(move(15, "up", 500)).toBe(9); // the end is where "last line" begins
    expect(caretRect(tree, { blockId: "a", offset: 9 })!.y).toBe(tree.pages[0]!.blocks[0]!.y);
    expect(move(3, "down", 50)).toBe(10);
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
});
