// What Word does with text that finds no room: beside pictures, in rows taller than a page, after tabs.
import "./test-canvas-setup";

import { describe, expect, it } from "vitest";
import type { Block, CharStyle, Document, ImageBlock, Paragraph, ParaStyle, ReviewLayer, TableBlock, TableCell, TableRow } from "@cw/shared";
import { decorate } from "../review/decorate";
import { createLayoutEngine } from "./engine";
import { caretRect, comparePositions, documentEdges, hitTest, positionOnAdjacentLine, selectionRects } from "./geometry";
import type { LayoutTree, Page, PlacedBlock, PlacedTableCell } from "./layoutTree";

const CHAR: CharStyle = { fontFamily: "Georgia, serif", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
const PARA: ParaStyle = { align: "left", lineHeight: 1, lineRule: "exact", lineHeightPx: 20, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };

const words = (n: number, word = "word"): string => Array.from({ length: n }, (_, i) => `${word}${i}`).join(" ");
const para = (id: string, runs: string | [string, Partial<CharStyle>?][], style: Partial<ParaStyle> = {}): Paragraph => ({
  kind: "paragraph", id, revision: 0, style: { ...PARA, ...style },
  runs: (typeof runs === "string" ? [[runs] as [string]] : runs).map(([text, s]) => ({ text, style: { ...CHAR, ...s } })),
});
const image = (id: string, widthPx: number, heightPx: number): ImageBlock => ({ kind: "image", id, revision: 0, src: "x", widthPx, heightPx, align: "left" });
/** A picture with the text beside it. */
const picture = (id: string, widthPx: number, heightPx: number): ImageBlock => ({ ...image(id, widthPx, heightPx), wrap: "square" });
const cell = (blocks: Block[], more: Partial<TableCell> = {}): TableCell => ({ id: `c-${blocks[0]!.id}`, blocks, ...more });
const table = (id: string, rows: (TableCell[] | TableRow)[], columns = 2): TableBlock => ({
  kind: "table", id, revision: 0, colFractions: Array.from({ length: columns }, () => 1 / columns), rows: rows.map((r) => (Array.isArray(r) ? { cells: r } : r)),
});
const doc = (blocks: Block[], more: Partial<Document> = {}, section: Partial<Document["section"]> = {}): Document => ({
  section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 }, ...section }, blocks, ...more,
});
const layout = (d: Document): LayoutTree => createLayoutEngine().layout(d);

const textOf = (b: PlacedBlock): string => b.lines.map((l) => l.fragments.map((f) => f.text).join("")).join("|");
const bottomOf = (b: PlacedBlock): number => b.y + b.lines.at(-1)!.y + b.lines.at(-1)!.height;
const placed = (page: Page, id: string): PlacedBlock[] => page.blocks.filter((b) => b.blockId === id);

describe("a note whose number stands beside a picture", () => {
  const noted = (id: string, note: string, before: number): Paragraph => para(id, [[words(before)], ["1", { footnoteRef: note }], [" and after"]]);
  const footnotes = { n1: [para("note1", "the first note")], n2: [para("note2", "the second note")] };

  it("is at the bottom of its page", () => {
    const tree = layout(doc([picture("pic", 200, 200), noted("p", "n1", 10)], { footnotes }));
    const page = tree.pages[0]!;
    expect(page.footnoteRuleY).toBeGreaterThan(bottomOf(placed(page, "p")[0]!));
    expect(bottomOf(placed(page, "note1")[0]!)).toBeCloseTo(page.contentBottomPx, 0);
  });

  it("has room there: the text goes on on the next page", () => {
    const filler = Array.from({ length: 36 }, (_, i) => para(`f${i}`, "a line"));
    const tree = layout(doc([...filler, picture("pic", 200, 60), para("p", [[words(60)], ["1", { footnoteRef: "n1" }], [` ${words(60)}`]])], { footnotes }));
    const all = tree.pages.flatMap((page) => placed(page, "note1").map(() => page));
    expect(all).toHaveLength(1);
    for (const page of tree.pages) for (const b of placed(page, "p")) expect(bottomOf(b)).toBeLessThanOrEqual((page.footnoteRuleY ?? page.contentBottomPx) + 0.5);
    expect(tree.pages.flatMap((page) => placed(page, "p")).length).toBeGreaterThan(1);
  });

  it("is placed once with several numbers, and in columns", () => {
    const blocks = [picture("pic", 100, 200), noted("p", "n1", 8), noted("q", "n2", 8)];
    const tree = layout(doc(blocks, { footnotes }, { columns: { count: 2, gapPx: 24 } }));
    expect(tree.pages).toHaveLength(1);
    const page = tree.pages[0]!;
    expect(["note1", "note2"].map((id) => placed(page, id).map(textOf))).toEqual([["the first note"], ["the second note"]]);
    expect(page.footnoteRuleY).toBeLessThan(placed(page, "note1")[0]!.y);
  });
});

describe("text beside a picture", () => {
  const PAGE_RIGHT = 720; // 816 wide with 96 of margin
  const right = (b: PlacedBlock): number => Math.max(...b.lines.flatMap((l) => l.fragments.map((f) => b.x + f.x + f.width)));

  it("ends at the margin when it is aligned right and has a left indent", () => {
    const tree = layout(doc([picture("pic", 200, 200), para("p", "aligned right", { align: "right", indentLeftPx: 36 }), para("q", "in the middle", { align: "center", indentLeftPx: 36 })]));
    expect(right(placed(tree.pages[0]!, "p")[0]!)).toBeCloseTo(PAGE_RIGHT);
    const q = placed(tree.pages[0]!, "q")[0]!;
    const from = 96 + 200 + 10 + 36;
    expect(q.x + q.lines[0]!.fragments[0]!.x - from).toBeCloseTo(PAGE_RIGHT - right(q));
  });

  it("goes below a picture that leaves no room for a few letters", () => {
    const beside = (widthPx: number, style: Partial<ParaStyle> = {}): PlacedBlock => placed(layout(doc([picture("pic", widthPx, 200), para("p", words(20), { ...style, shading: "#eeeeee" })])).pages[0]!, "p")[0]!;
    const narrow = beside(600);
    expect(right(narrow)).toBeLessThanOrEqual(PAGE_RIGHT);
    expect(narrow.y + narrow.lines[0]!.y).toBeGreaterThanOrEqual(96 + 200);
    expect(narrow.paraDecor!.height).toBeGreaterThanOrEqual(bottomOf(narrow) - narrow.y);
    expect(beside(500).lines[0]!.y).toBe(0);
    expect(beside(560, { indentLeftPx: 48 }).lines[0]!.fragments[0]!.x).toBeLessThan(100);
  });
});

describe("text after a tab", () => {
  const START = "aaaa bbbb cccc dddd";
  /** Each line as [offset, from, to] of its pieces, on a page 240 px wide between the margins: 30 letters. */
  const lines = (text: string, tab?: [number, "left" | "right" | "center" | "decimal"]): [number, number, number][][] => {
    const style = tab ? { tabStops: [{ posPx: tab[0], align: tab[1], leader: "none" as const }] } : {};
    const tree = layout(doc([para("p", text, style)], { defaultTabStopPx: 40 }, { pageWidthPx: 432 }));
    return tree.pages[0]!.blocks[0]!.lines.map((l) => l.fragments.map((f) => [f.startOffset, f.x, f.x + f.width]));
  };

  // As Word 365 places them.
  it.each<[string, string, [number, "left" | "right" | "center" | "decimal"] | undefined, [number, number, number][][]]>([
    ["goes to the next line with its tab when the first word doesn't fit", `${START} eee\tabcdefgh ijkl`, undefined, [[[0, 0, 184]], [[24, 40, 144]]]],
    ["also after two tabs", `${START} eeee ffff\t\tx y z`, undefined, [[[0, 0, 232]], [[31, 40, 80]]]],
    ["wraps after the words that fit", `${START}\tab cdefghijkl`, undefined, [[[0, 0, 152], [20, 160, 176]], [[23, 0, 80]]]],
    ["is cut when the word is wider than the line", "\tabcdefghijklmnopqrstuvwxyzabcdefgh", undefined, [[[1, 40, 240]], [[26, 0, 72]]]],
    ["goes below a tab stop outside the margin", "aaaa\tleft", [300, "left"], [[[0, 0, 32]], [], [[5, 0, 32]]]],
    ["is aligned with a right tab as far as it fits", `${START}\tright text here`, [240, "right"], [[[0, 0, 152], [20, 160, 240]], [[31, 0, 32]]]],
    ["ends at the margin when a right tab is outside", "aaaa\tright", [300, "right"], [[[0, 0, 32], [5, 200, 240]]]],
    ["is centred within the margins", "aaaa\tcentred text of that size", [200, "center"], [[[0, 0, 32], [5, 40, 240]]]],
    ["keeps a number's end within the margin", "aaaa\t12.50 and more", [216, "decimal"], [[[0, 0, 32], [5, 128, 240]]]],
  ])("%s", (_, text, tab, expected) => {
    expect(lines(text, tab)).toEqual(expected);
  });

  it("has a place for the caret on a line of tabs", () => {
    const tree = layout(doc([para("p", `${START} eeee ffff\t\t\t`)], { defaultTabStopPx: 40 }, { pageWidthPx: 432 }));
    const y = (offset: number): number => caretRect(tree, { blockId: "p", offset })!.y;
    expect(y(3)).toBe(96);
    expect(y(32)).toBeGreaterThan(96);
  });
});

describe("paragraphs that are all kept with the next", () => {
  /** The first paragraph of every page, for so many lines of text, kept lines and lines after them. */
  const starts = (text: number, kept: number, end: number): string[] => {
    const lines = (id: string, n: number, style: Partial<ParaStyle> = {}): Block[] => Array.from({ length: n }, (_, i) => para(`${id}${i}`, "x", style));
    const tree = layout(doc([...lines("text", text), ...lines("kept", kept, { keepWithNext: true }), ...lines("end", end)]));
    return tree.pages.map((page) => page.blocks[0]!.blockId);
  };
  const fits = layout(doc(Array.from({ length: 100 }, (_, i) => para(`p${i}`, "x")))).pages[0]!.blocks.length;

  it("stay together with the text after them on one page", () => {
    expect(starts(20, fits - 1, 5)).toEqual(["text0", "kept0", "end1"]);
  });

  // As Word 365 does it.
  it("begin on a new page and then fill the pages when they are more than a page", () => {
    expect(starts(20, fits, 5)).toEqual(["text0", "kept0", "end0"]);
    expect(starts(20, fits + 10, 5)).toEqual(["text0", "kept0", `kept${fits}`]);
    expect(starts(0, 4 * fits, 1)).toEqual(["kept0", `kept${fits}`, `kept${2 * fits}`, `kept${3 * fits}`, "end0"]);
  });

  it("don't keep a heading further on from its text", () => {
    const kept = (id: string): Block => para(id, "x", { keepWithNext: true });
    const blocks = [...Array.from({ length: fits + 5 }, (_, i) => kept(`kept${i}`)), ...Array.from({ length: fits - 6 }, (_, i) => para(`text${i}`, "x")), kept("heading"), para("body", "x")];
    expect(layout(doc(blocks)).pages.at(-1)!.blocks.map((b) => b.blockId)).toEqual(["heading", "body"]);
  });
});

describe("a table row at the end of a page", () => {
  type Row = TableCell[] | TableRow;
  /** One paragraph of so many lines. */
  const long = (id: string, n: number, style: Partial<ParaStyle> = {}): Paragraph => para(id, Array.from({ length: n }, () => "w".repeat(30)).join(" "), style);
  /** How many lines of each paragraph of the table are on each page, below `before` lines of text. */
  const parts = (before: number, rows: Row[], above: Block[] = []): Record<string, number>[] =>
    layout(doc([...Array.from({ length: before }, (_, i) => para(`p${i}`, "x")), ...above, table("t", rows), para("q", "after")])).pages.map((page) => {
      const n: Record<string, number> = {};
      for (const b of page.blocks) {
        if (above.some((a) => a.id === b.blockId)) n[b.blockId] = b.lines.length;
        for (const r of b.table?.rows ?? []) for (const c of r.cells) for (const x of c.blocks) n[x.blockId] = x.lines.length;
      }
      return n;
    });
  const row = (props?: TableRow["props"], style: Partial<ParaStyle> = {}): Row => ({ cells: [cell([long("a", 6, style)]), cell([long("b", 1, style)])], ...(props ? { props } : {}) });

  it("is divided where it stands", () => {
    expect(parts(40, [row()])).toEqual([{ a: 3, b: 1 }, { a: 3 }]);
    expect(parts(38, [row()])).toEqual([{ a: 4, b: 1 }, { a: 2 }]); // not one line alone
  });

  it("moves if one of its cells has nothing that fits", () => {
    expect(parts(42, [row()])).toEqual([{}, { a: 6, b: 1 }]);
    expect(parts(41, [[cell([long("a", 3)]), cell([long("b", 6)])]])).toEqual([{}, { a: 3, b: 6 }]);
    expect(parts(42, [row(undefined, { widowControl: false })])).toEqual([{ a: 1, b: 1 }, { a: 5 }]);
  });

  it("stays whole if it may not break, has an exact height, is a header or stays with the next", () => {
    const whole = [{}, { a: 6, b: 1 }];
    expect(parts(40, [row({ cantSplit: true })])).toEqual(whole);
    expect(parts(40, [row({ height: { value: 120, rule: "exact" } })])).toEqual(whole);
    expect(parts(40, [row(undefined, { keepLinesTogether: true })])).toEqual(whole);
    const next: Row = [cell([long("c", 1)]), cell([long("d", 1)])];
    expect(parts(40, [row({ repeatHeader: true }), next])).toEqual([{}, { a: 6, b: 1, c: 1, d: 1 }]);
    expect(parts(40, [row(undefined, { keepWithNext: true }), next])).toEqual([{}, { a: 6, b: 1, c: 1, d: 1 }]);
  });

  it("is divided if there is room for its least height", () => {
    expect(parts(40, [row({ height: { value: 50, rule: "atLeast" } })])).toEqual([{ a: 3, b: 1 }, { a: 3 }]);
    expect(parts(40, [row({ height: { value: 70, rule: "atLeast" } })])).toEqual([{}, { a: 6, b: 1 }]);
  });

  it("holds a heading above the table and the table's header with a part of it", () => {
    const heading = [para("h", "Heading", { keepWithNext: true })];
    expect(parts(39, [row()], heading)).toEqual([{ h: 1, a: 3, b: 1 }, { a: 3 }]);
    expect(parts(41, [row()], heading)).toEqual([{}, { h: 1, a: 6, b: 1 }]);
    const header: Row = { cells: [cell([long("h", 1)]), cell([long("i", 1)])], props: { repeatHeader: true } };
    expect(parts(39, [header, row()])).toEqual([{ h: 1, i: 1, a: 3, b: 1 }, { h: 1, i: 1, a: 3 }]);
    expect(parts(41, [header, row()])).toEqual([{}, { h: 1, i: 1, a: 6, b: 1 }]);
  });

  it("has the rest of a merged cell on the next page", () => {
    const merged = (): Row[] => [[cell([long("a", 6)], { rowSpan: 2 }), cell([long("b", 1)])], [cell([long("d", 1)])]];
    expect(parts(40, merged())).toEqual([{ a: 3, b: 1, d: 1 }, { a: 3 }]);
  });
});

describe("a table row that is taller than a page", () => {
  /** Paragraphs of a line each. */
  const lines = (id: string, n: number): Paragraph[] => Array.from({ length: n }, (_, i) => para(`${id}${i}`, `${id} line ${i}`, { widowControl: false }));
  const cellsOn = (tree: LayoutTree, page: number): PlacedTableCell[] => tree.pages[page]!.blocks.flatMap((b) => b.table?.rows ?? []).flatMap((r) => r.cells);
  const idsOf = (c: PlacedTableCell): string[] => c.blocks.map((b) => b.blockId);

  it("is divided line by line, in all its cells at once", () => {
    const tree = layout(doc([table("t", [[cell([para("long", words(260))]), cell(lines("b", 60))]])]));
    expect(tree.pages).toHaveLength(2);
    for (const page of [0, 1]) for (const c of cellsOn(tree, page)) {
      expect(c.y + c.height).toBeLessThanOrEqual(tree.pages[page]!.contentBottomPx + 0.5);
      for (const b of c.blocks) expect(bottomOf(b)).toBeLessThanOrEqual(c.y + c.height + 0.5);
    }
    const parts = [0, 1].map((page) => cellsOn(tree, page)[0]!.blocks[0]!);
    expect(parts.map(textOf).join("|").replaceAll("|", " ").replace(/ +/g, " ")).toBe(words(260));
    expect(parts[1]!.firstLineIndex).toBe(parts[0]!.lines.length);
    expect(parts[1]!.lines[0]!.y).toBe(0);
    expect([0, 1].flatMap((page) => idsOf(cellsOn(tree, page)[1]!))).toEqual(lines("b", 60).map((p) => p.id));
  });

  it("has borders and shading on both parts, and begins below the text before it", () => {
    const line = { style: "single" as const, widthPx: 1, color: "#ff0000" };
    const look = { shading: "#eeeeee", borders: { top: line, bottom: line, left: line, right: line } };
    const tree = layout(doc([para("p", "before"), table("t", [[cell(lines("a", 60), look), cell(lines("b", 3), look)]])]));
    expect(tree.pages[0]!.blocks.map((b) => b.blockId)).toEqual(["p", "t"]);
    for (const page of [0, 1]) {
      expect(cellsOn(tree, page)).toHaveLength(2);
      for (const c of cellsOn(tree, page)) expect(c).toMatchObject(look);
      const [a, b] = cellsOn(tree, page);
      expect(b!.height).toBe(a!.height);
    }
  });

  it("begins on a new page when it may not break across pages", () => {
    const tree = layout(doc([para("p", "before"), table("t", [{ cells: [cell(lines("a", 60))], props: { cantSplit: true } }], 1)]));
    expect(tree.pages.map((page) => page.blocks.map((b) => b.blockId))).toEqual([["p"], ["t"], ["t"]]);
  });

  it("ends when its margins or its line leave no room for the rest of its height", () => {
    const line = { style: "single" as const, widthPx: 2000, color: "#ff0000" };
    const props = { height: { value: 3000, rule: "atLeast" as const } };
    for (const look of [{ margin: { top: 600, right: 5, bottom: 600, left: 5 } }, { borders: { top: line } }]) {
      const one = layout(doc([table("t", [{ cells: [cell(lines("a", 1), look)], props }], 1), para("p", "after")]));
      const merged = layout(doc([table("t", [{ cells: [cell(lines("m", 1), { ...look, rowSpan: 2 }), cell(lines("a", 1), look)], props }, { cells: [cell(lines("b", 1), look)], props }]), para("p", "after")]));
      for (const tree of [one, merged]) {
        expect(tree.pages.length).toBeLessThan(10);
        expect(tree.pages.at(-1)!.blocks.at(-1)!.blockId).toBe("p");
      }
    }
  });

  it("divides merged cells too", () => {
    const tree = layout(doc([table("t", [[cell(lines("m", 100), { rowSpan: 2 }), cell(lines("a", 60))], [cell(lines("b", 50))]])]));
    const of = (id: string): string[] => tree.pages.flatMap((_, i) => cellsOn(tree, i).flatMap(idsOf)).filter((x) => x.startsWith(id));
    expect(of("m")).toEqual(lines("m", 100).map((p) => p.id));
    expect(of("a")).toEqual(lines("a", 60).map((p) => p.id));
    expect(of("b")).toEqual(lines("b", 50).map((p) => p.id));
    for (const page of tree.pages) expect(cellsOn(tree, page.index).find((c) => c.originCol === 0)).toMatchObject({ originRow: 0 });
  });

  it("divides a nested table, and moves pictures whole", () => {
    const inner = table("inner", Array.from({ length: 60 }, (_, i) => [cell([para(`i${i}`, `inner ${i}`)])]), 1);
    const tree = layout(doc([table("t", [[cell([inner]), cell([...lines("b", 40), image("pic", 100, 200), ...lines("c", 10)])]])]));
    expect(tree.pages).toHaveLength(2);
    const [rows1, rows2] = [0, 1].map((page) => cellsOn(tree, page)[0]!.blocks[0]!.table!.rows);
    expect([...rows1!, ...rows2!].flatMap((r) => r.cells.flatMap(idsOf))).toEqual(Array.from({ length: 60 }, (_, i) => `i${i}`));
    expect(idsOf(cellsOn(tree, 0)[1]!)).toEqual(lines("b", 40).map((p) => p.id));
    expect(idsOf(cellsOn(tree, 1)[1]!)[0]).toBe("pic");
  });

  it("has its notes on the page of their numbers", () => {
    const noted = (id: string, note: string): Paragraph => para(id, [["text"], ["1", { footnoteRef: note }]]);
    const footnotes = { n1: [para("note1", "first")], n2: [para("note2", "second")] };
    const tree = layout(doc([table("t", [[cell([noted("x", "n1"), ...lines("a", 60), noted("y", "n2")])]], 1)], { footnotes }));
    expect(tree.pages.map((page) => ["note1", "note2"].filter((id) => placed(page, id).length > 0))).toEqual([["note1"], ["note2"]]);
    expect(Math.max(...cellsOn(tree, 0).map((c) => c.y + c.height))).toBeLessThanOrEqual(tree.pages[0]!.footnoteRuleY!);
  });

  it("repeats the heading above both parts, unless it leaves no room", () => {
    const headed = (n: number): Document => doc([table("t", [{ cells: [cell(lines("h", n))], props: { repeatHeader: true } }, [cell(lines("a", 60))]], 1)]);
    const headings = (tree: LayoutTree): number => tree.pages.flatMap((_, i) => cellsOn(tree, i)).filter((c) => idsOf(c)[0] === "h0").length;
    const some = layout(headed(2));
    expect([some.pages.length, headings(some)]).toEqual([2, 2]);
    const full = layout(headed(43));
    expect([full.pages.length, headings(full)]).toEqual([3, 1]);
  });

  describe("caret, selection and comments", () => {
    const tree = layout(doc([para("p", "before"), table("t", [[cell(lines("a", 60)), cell(lines("b", 60))]]), para("q", "after")]));
    const at = (blockId: string, offset = 0): { blockId: string; offset: number } => ({ blockId, offset });
    const pageOf = (id: string): number => caretRect(tree, at(id))!.pageIndex;

    it("go through the first cell before the next, over the pages", () => {
      expect([pageOf("a0"), pageOf("a59"), pageOf("b0"), pageOf("b59")]).toEqual([0, 1, 0, 1]);
      expect(comparePositions(tree, at("a59"), at("b0"))).toBeLessThan(0);
      expect(comparePositions(tree, at("b0"), at("a59"))).toBeGreaterThan(0);
      expect(documentEdges(tree)).toEqual({ start: at("p"), end: at("q", 5) });
    });

    it("move up and down from one part into the other", () => {
      const last = lines("a", 60).map((p) => p.id).filter((id) => pageOf(id) === 0).at(-1)!;
      const next = `a${Number(last.slice(1)) + 1}`;
      expect(positionOnAdjacentLine(tree, at(last), "down", 0)!.position.blockId).toBe(next);
      expect(positionOnAdjacentLine(tree, at(next), "up", 0)!.position.blockId).toBe(last);
      expect(positionOnAdjacentLine(tree, at("a59"), "down", 0)!.position.blockId).toBe("q"); // not into the cell beside it
      expect(positionOnAdjacentLine(tree, at("b59"), "down", undefined)!.position.blockId).toBe("q");
      expect(positionOnAdjacentLine(tree, at("q"), "up", caretRect(tree, at("b59"))!.x)!.position.blockId).toBe("b59");
    });

    it("mark only the chosen text", () => {
      const x = caretRect(tree, at("b0"))!.x;
      const rects = selectionRects(tree, { anchor: at("a58"), focus: at("a59", 4) });
      expect(rects).toHaveLength(2);
      expect(rects.every((r) => r.pageIndex === 1 && r.x < x)).toBe(true);
      const all = selectionRects(tree, { anchor: at("a0"), focus: at("a59", 4) });
      expect(all).toHaveLength(60);
      expect(all.every((r) => r.x < x)).toBe(true);
      const review = { docId: "d", baseVersion: 0, suggestions: [], threads: [{ id: "c", anchor: { start: at("a0"), end: at("a59", 4) }, status: "open", comments: [] }] } as ReviewLayer;
      expect(decorate(review, tree).comments).toHaveLength(60);
    });

    it("are put where one clicks in the second part", () => {
      const { x, y } = caretRect(tree, at("b59"))!;
      expect(hitTest(tree, 1, x + 1, y + 2)?.blockId).toBe("b59");
    });
  });
});
