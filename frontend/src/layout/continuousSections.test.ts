// Sections that begin on the page of the one before: their place, their columns (balanced,
// as in Word), and what a page with several of them does to notes, numbers and bands.
import "./test-canvas-setup";

import { describe, expect, it } from "vitest";
import type { Block, CharStyle, Document, ImageBlock, Paragraph, ParaStyle, SectionBreakType, SectionPatch, SectionProps, TableBlock } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import type { LayoutTree, Page, PlacedBlock } from "./layoutTree";

const CHAR: CharStyle = { fontFamily: "Georgia, serif", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
const PARA: ParaStyle = { align: "left", lineHeight: 1, lineRule: "exact", lineHeightPx: 20, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
// 624 × 864 of text; a line is 20 high and a character 8 wide, so 43 lines of 78 characters.
const SECTION: SectionProps = { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } };
const TOP = 96;
const L = 20;
const BOTTOM = 960;
const TWO = { count: 2, gapPx: 24 }; // 300 wide each: 37 characters

let n = 0;
const para = (text: string, style: Partial<ParaStyle> = {}): Paragraph => ({ kind: "paragraph", id: `c${n++}`, revision: 0, runs: [{ text, style: { ...CHAR } }], style: { ...PARA, ...style } });
/** `count` paragraphs of one line. */
const lines = (count: number, style: Partial<ParaStyle> = {}): Paragraph[] => Array.from({ length: count }, (_, i) => para(`line ${i}`, style));
const wordy = (words: number, style: Partial<ParaStyle> = {}): Paragraph => para(Array.from({ length: words }, (_, i) => `word${i % 10}`).join(" "), style);
/** End a section after these blocks. `type` is how that section itself began. */
const section = (blocks: Block[], props: SectionPatch = {}, type: SectionBreakType = "nextPage"): Block[] => {
  const last = blocks[blocks.length - 1] as Paragraph;
  return [...blocks.slice(0, -1), { ...last, style: { ...last.style, sectionBreak: { type, props } } }];
};
const table = (rows: number, cols = 2, rowSpan?: number): TableBlock => ({
  kind: "table", id: `c${n++}`, revision: 0, defaultBorders: {}, colFractions: Array.from({ length: cols }, () => 1 / cols),
  rows: Array.from({ length: rows }, (_, r) => ({ cells: Array.from({ length: cols }, (_c, c) => ({ id: `c${n++}`, blocks: [para(`r${r}c${c}`)], ...(rowSpan && r === 0 && c === 0 ? { rowSpan } : {}) })) })),
});
const image = (heightPx: number, extra: Partial<ImageBlock> = {}): ImageBlock => ({ kind: "image", id: `c${n++}`, revision: 0, src: "x", widthPx: 100, heightPx, align: "left", ...extra });
const doc = (blocks: Block[], props: Partial<SectionProps> = {}, more: Partial<Document> = {}): Document => ({ section: { ...SECTION, ...props }, blocks, ...more });
const layout = (d: Document): LayoutTree => createLayoutEngine().layout(d);

const bottomOf = (b: PlacedBlock): number => {
  const o = b.image ?? b.table ?? b.shape;
  const last = b.lines[b.lines.length - 1];
  return b.y + (o ? o.height : last ? last.y + last.height : 0);
};
const on = (page: Page, blocks: Block[]): PlacedBlock[] => {
  const ids = new Set(blocks.map((b) => b.id));
  return page.blocks.filter((b) => ids.has(b.blockId));
};
/** Bottoms of the columns that these blocks fill on a page, left to right. */
const columnBottoms = (page: Page, blocks: Block[]): number[] => {
  const by = new Map<number, number>();
  for (const b of on(page, blocks)) by.set(Math.round(b.x), Math.max(by.get(Math.round(b.x)) ?? 0, bottomOf(b)));
  return [...by.entries()].sort((a, b) => a[0] - b[0]).map(([, y]) => y);
};

/** What must hold for any document: every line is placed once and in order, nothing in a
 *  column overlaps, and no text runs below the page or into the notes. */
function check(d: Document, tree: LayoutTree): void {
  const seen = new Map<string, number>();
  const order = new Map(d.blocks.map((b, i) => [b.id, i]));
  let last = -1;
  let section = 0;
  const sectionOf = d.blocks.map((b) => (b.kind === "paragraph" && b.style.sectionBreak ? section++ : section));
  for (const page of tree.pages) {
    const bottom = page.footnoteRuleY ?? page.contentBottomPx;
    const columns = new Map<number, number>();
    for (const b of page.blocks) {
      const at = order.get(b.blockId);
      if (at === undefined) continue; // a note
      expect(at).toBeGreaterThanOrEqual(last);
      last = at;
      const region = page.regions?.filter((r) => r.top <= b.y + 0.01).at(-1);
      if (region) expect(region.sectionIndex).toBe(sectionOf[at]);
      if (b.lines.length > 0) {
        expect(b.firstLineIndex).toBe(seen.get(b.blockId) ?? 0);
        seen.set(b.blockId, b.firstLineIndex + b.lines.length);
      }
      const x = Math.round(b.x);
      expect(b.y).toBeGreaterThanOrEqual((columns.get(x) ?? 0) - 0.01);
      expect(bottomOf(b)).toBeLessThanOrEqual(bottom + 0.01);
      columns.set(x, bottomOf(b));
    }
  }
  for (const b of d.blocks) if (b.kind === "paragraph") expect(seen.has(b.id)).toBe(true);
  const text = (id: string): string => tree.pages.flatMap((p) => p.blocks).filter((b) => b.blockId === id).flatMap((b) => b.lines.flatMap((l) => l.fragments.map((f) => f.text))).join("").replace(/\s/g, "");
  for (const b of d.blocks) if (b.kind === "paragraph") expect(text(b.id)).toBe(b.runs.map((r) => r.text).join("").replace(/\s/g, ""));
}

describe("a section that continues on the page", () => {
  it("puts two balanced columns between a title and text across the page", () => {
    const title = lines(3);
    const middle = lines(10);
    const rest = lines(2);
    const d = doc([...section(title), ...section(middle, { columns: TWO }, "continuous"), ...rest], { breakType: "continuous" });
    const tree = layout(d);
    check(d, tree);
    expect(tree.pages).toHaveLength(1);
    const page = tree.pages[0]!;
    expect(on(page, middle)[0]!.y).toBe(TOP + 3 * L);
    expect(columnBottoms(page, middle)).toEqual([TOP + 8 * L, TOP + 8 * L]);
    expect(on(page, middle)[5]!.x).toBe(96 + 324);
    expect(on(page, rest)[0]).toMatchObject({ x: 96, y: TOP + 8 * L });
    expect(page.regions!.map((r) => [r.sectionIndex, r.top, r.columns.length])).toEqual([[0, TOP, 1], [1, TOP + 3 * L, 2], [2, TOP + 8 * L, 1]]);
  });

  it("gives the odd line to the first column", () => {
    const middle = lines(7);
    const d = doc([...section(middle, { columns: TWO }), ...lines(1)], { breakType: "continuous" });
    expect(columnBottoms(layout(d).pages[0]!, middle)).toEqual([TOP + 4 * L, TOP + 3 * L]);
  });

  it("doesn't balance the last section of a document, nor one before a new page", () => {
    const only = lines(10);
    expect(columnBottoms(layout(doc(only, { columns: TWO })).pages[0]!, only)).toEqual([TOP + 10 * L]);
    const d = doc([...section(only, { columns: TWO }), ...lines(1)]);
    const tree = layout(d);
    expect(columnBottoms(tree.pages[0]!, only)).toEqual([TOP + 10 * L]);
    expect(tree.pages).toHaveLength(2);
  });

  it("takes left and right margins from the new section, and the page from the first", () => {
    const wide = lines(1);
    const narrow = wordy(40);
    const margin = { top: 20, right: 196, bottom: 20, left: 196 };
    const d = doc([...section(wide, { marginPx: SECTION.marginPx }), narrow], { breakType: "continuous", marginPx: margin });
    const page = layout(d).pages[0]!;
    expect(page).toMatchObject({ marginPx: SECTION.marginPx, contentTopPx: 96, contentBottomPx: 960 });
    expect(on(page, [narrow])[0]).toMatchObject({ x: 196, y: TOP + L });
    for (const l of on(page, [narrow])[0]!.lines) expect(l.fragments.at(-1)!.x + l.fragments.at(-1)!.width).toBeLessThanOrEqual(424);
  });

  it("starts a new page when the paper is another", () => {
    const first = lines(4);
    const d = doc([...section(first, { pageWidthPx: 1056, pageHeightPx: 816, columns: TWO }), ...lines(1)], { breakType: "continuous" });
    const tree = layout(d);
    expect(tree.pages.map((p) => p.widthPx)).toEqual([1056, 816]);
    expect(columnBottoms(tree.pages[0]!, first)).toHaveLength(1);
  });

  it("begins at the top of a page when the one before ended there", () => {
    const full = lines(43);
    const next = lines(2);
    const d = doc([...section(full), ...next], { breakType: "continuous", headerFirst: [para("first")], header: [para("other")] });
    const tree = layout(d);
    expect(tree.pages).toHaveLength(2);
    expect(on(tree.pages[1]!, next)[0]!.y).toBe(tree.pages[1]!.contentTopPx);
    expect(tree.pages[1]!.headerSource).toBe("headerFirst"); // it's this section's own first page
    expect(tree.pages[0]!.regions).toBeUndefined();
  });

  it("goes to the next page when there is no room for one line", () => {
    const full = lines(42);
    const next = lines(6, { spaceBeforePx: 6 });
    const d = doc([...section(full), ...section(next, { columns: TWO }, "continuous"), ...lines(1)], { breakType: "continuous" });
    const tree = layout(d);
    check(d, tree);
    expect(on(tree.pages[0]!, next)).toHaveLength(0);
    expect(columnBottoms(tree.pages[1]!, next)).toHaveLength(2);
  });

  it("carries columns over to the next page and balances what is left there", () => {
    const title = lines(10);
    const long = lines(110);
    const tail = lines(3);
    const d = doc([...section(title), ...section(long, { columns: TWO }, "continuous"), ...tail], { breakType: "continuous" });
    const tree = layout(d);
    check(d, tree);
    expect(tree.pages).toHaveLength(2);
    expect(columnBottoms(tree.pages[0]!, long)).toEqual([TOP + 43 * L, TOP + 43 * L]);
    expect(columnBottoms(tree.pages[1]!, long)).toEqual([TOP + 22 * L, TOP + 22 * L]); // 110 − 66 = 44
    expect(on(tree.pages[1]!, tail)[0]!.y).toBe(TOP + 22 * L);
  });

  it("balances a single long paragraph that crosses from the page before", () => {
    const text = wordy(900);
    const d = doc([...section(lines(20)), ...section([text], { columns: TWO }, "continuous"), ...lines(1)], { breakType: "continuous" });
    const tree = layout(d);
    check(d, tree);
    const [a, b] = columnBottoms(tree.pages.at(-1)!, [text]);
    expect(Math.abs(a! - b!)).toBeLessThanOrEqual(16);
  });

  it("holds three breaks on one page", () => {
    const parts = [lines(2), lines(8), lines(1), lines(9)];
    const d = doc([
      ...section(parts[0]!), ...section(parts[1]!, { columns: TWO }, "continuous"),
      ...section(parts[2]!, { columns: null }, "continuous"), ...section(parts[3]!, { columns: { count: 3, gapPx: 12, sep: true } }, "continuous"), ...lines(1),
    ], { breakType: "continuous" });
    const tree = layout(d);
    check(d, tree);
    const page = tree.pages[0]!;
    expect(page.regions!.map((r) => r.top)).toEqual([TOP, TOP + 2 * L, TOP + 6 * L, TOP + 7 * L, TOP + 10 * L]);
    expect(columnBottoms(page, parts[3]!)).toEqual([TOP + 10 * L, TOP + 10 * L, TOP + 10 * L]);
    expect(page.columnSeparatorsX).toBeUndefined();
    expect(page.columnRules).toEqual([{ x: 96 + 200 + 6, top: TOP + 7 * L, bottom: TOP + 10 * L }, { x: 96 + 412 + 6, top: TOP + 7 * L, bottom: TOP + 10 * L }]);
  });

  it("copes with sections that hold one empty paragraph", () => {
    const d = doc([...section([para("")]), ...section([para("")], { columns: TWO }, "continuous"), ...section([para("")], {}, "continuous"), para("x")], { breakType: "continuous" });
    const tree = layout(d);
    check(d, tree);
    expect(tree.pages).toHaveLength(1);
    expect(tree.pages[0]!.blocks.map((b) => b.y)).toEqual([0, 1, 2, 3].map((i) => TOP + i * L));
  });

  it("keeps an even-page start among continuous ones", () => {
    const d = doc([...section(lines(1)), ...section(lines(1), {}, "continuous"), ...lines(1)], { breakType: "evenPage" });
    expect(layout(d).pages).toHaveLength(2);
  });
});

describe("balancing", () => {
  const between = (middle: Block[], columns = TWO, more: Partial<Document> = {}): { d: Document; tree: LayoutTree; page: Page } => {
    const end = middle[middle.length - 1]!.kind === "paragraph" ? middle : [...middle, para("")];
    const d = doc([...section(lines(2)), ...section(end, { columns }, "continuous"), ...lines(1)], { breakType: "continuous" }, more);
    const tree = layout(d);
    return { d, tree, page: tree.pages[0]! };
  };

  it("doesn't leave one line of a paragraph alone", () => {
    const five = wordy(28); // 5 lines of 37 characters
    const { d, tree, page } = between([five]);
    check(d, tree);
    const chunks = on(page, [five]).map((b) => b.lines.length);
    expect(chunks.reduce((a, b) => a + b)).toBeGreaterThan(3);
    for (const c of chunks) expect(c).toBeGreaterThanOrEqual(2);
  });

  it("keeps a heading with the text after it", () => {
    const a = lines(4);
    const heading = para("Heading", { keepWithNext: true });
    const b = lines(4);
    const { d, tree, page } = between([...a, heading, ...b]);
    check(d, tree);
    expect(on(page, [heading])[0]!.x).toBe(on(page, b)[0]!.x);
  });

  it("places everything when a chain of kept paragraphs is too tall for a column", () => {
    const part = [...lines(3), ...Array.from({ length: 3 }, () => wordy(73, { keepWithNext: true })), wordy(41), para("end")];
    const d = doc([...section([para("Title")]), ...section(part, { columns: { count: 3, gapPx: 18 } }, "continuous"), para("tail")], { breakType: "continuous" });
    check(d, layout(d));
  });

  it("doesn't make columns longer to keep their last line with the next section", () => {
    const middle = [...lines(5), para("last", { keepWithNext: true })];
    const { page } = between(middle);
    expect(columnBottoms(page, middle)).toEqual([TOP + 5 * L, TOP + 5 * L]);
  });

  it("lets a table cross from one column to the next between rows", () => {
    const t = table(10);
    const { d, tree, page } = between([t, para("under it")]);
    check(d, tree);
    expect(on(page, [t]).map((b) => b.table!.rows.length)).toEqual([6, 4]);
    expect(on(page, [t]).map((b) => b.x)).toEqual([96, 420]);
  });

  it("lets a table with merged rows cross, too", () => {
    const t = table(6, 2, 3);
    const { d, tree, page } = between([t, ...lines(3)]);
    check(d, tree);
    expect(on(page, [t]).flatMap((b) => b.table!.rows)).toHaveLength(6);
  });

  it("keeps a picture and its caption in one column", () => {
    for (let before = 0; before < 46; before++) {
      const [pic, caption] = [image(120), para("Figure 1", { namedStyle: "Caption" })];
      const text = lines(before);
      const d = doc([...section([para("Title")]), ...section([...text, pic, caption, ...lines(9)], { columns: TWO }, "continuous"), para("Below")], { breakType: "continuous" });
      const tree = layout(d);
      check(d, tree);
      const place = (b: Block): unknown[] => tree.pages.flatMap((p) => on(p, [b]).map((x) => [p.number, x.x]));
      expect(place(caption), `after ${before} lines`).toEqual(place(pic));
    }
  });

  it("is as tall as its tallest picture", () => {
    const pictures = [image(300), image(40)];
    const { page } = between(pictures);
    const placed = on(page, pictures);
    expect(placed.map((b) => b.x)).toEqual([96, 420]);
  });

  it("starts the next section below a picture that text flows around", () => {
    const picture = image(200, { wrap: "square" });
    const d = doc([...section([picture, para("beside")]), para("below")], { breakType: "continuous" });
    const page = layout(d).pages[0]!;
    expect(page.blocks.at(-1)!.y).toBeGreaterThanOrEqual(bottomOf(page.blocks[0]!));
  });

  it("respects a column break", () => {
    const left = lines(2);
    const right = [para("right", { columnBreakBefore: true }), ...lines(5)];
    const { d, tree, page } = between([...left, ...right]);
    check(d, tree);
    expect(on(page, right).every((b) => b.x === 420)).toBe(true);
    expect(on(page, right)[0]!.y).toBe(TOP + 2 * L);
    expect(tree.pages[0]!.blocks.at(-1)!.y).toBe(TOP + 8 * L);
  });

  it("sends a second column break in two columns to the next page", () => {
    const { d, tree } = between([...lines(2), para("a", { columnBreakBefore: true }), para("b", { columnBreakBefore: true }), ...lines(3)]);
    check(d, tree);
    expect(tree.pages).toHaveLength(2);
    expect(columnBottoms(tree.pages[1]!, d.blocks.slice(5, 9))).toEqual([TOP + 2 * L, TOP + 2 * L]);
  });

  it("fills columns of different widths, breaking the text anew for each", () => {
    const cols = [{ widthPx: 200, spaceAfterPx: 24 }, { widthPx: 400, spaceAfterPx: 0 }];
    const text = wordy(300);
    const { d, tree, page } = between([text], { count: 2, gapPx: 24, cols } as typeof TWO);
    check(d, tree);
    const [narrow, broad] = on(page, [text]);
    const widest = (b: PlacedBlock): number => Math.max(...b.lines.map((l) => l.fragments.at(-1)!.x + l.fragments.at(-1)!.width));
    expect(widest(narrow!)).toBeLessThanOrEqual(200);
    expect(widest(broad!)).toBeGreaterThan(330);
    expect(widest(broad!)).toBeLessThanOrEqual(400);
    expect(broad!.lines[0]!.fragments[0]!.startOffset - narrow!.lines.at(-1)!.fragments.at(-1)!.endOffset).toBeLessThanOrEqual(1);
  });

  it("measures a table for the width of the column it lands in", () => {
    const cols = [{ widthPx: 200, spaceAfterPx: 24 }, { widthPx: 400, spaceAfterPx: 0 }];
    const t = table(12);
    const { page } = between([t], { count: 2, gapPx: 24, cols } as typeof TWO);
    expect(on(page, [t]).map((b) => Math.round(b.table!.width))).toEqual([200, 400]);
  });

  it("gives the same result when laid out again", () => {
    const engine = createLayoutEngine();
    const d = doc([...section(lines(2)), ...section([wordy(400), table(4), wordy(90)], { columns: { count: 3, gapPx: 20 } }, "continuous"), ...lines(1)], { breakType: "continuous" });
    const first = JSON.stringify(engine.layout(d));
    expect(JSON.stringify(engine.layout(d))).toBe(first);
  });
});

describe("notes, numbers and headers of a page with several sections", () => {
  const withNote = (text: string, id: string): Paragraph => {
    const p = para(text);
    p.runs.push({ text: "1", style: { ...CHAR, footnoteRef: id } });
    return p;
  };

  it("collects the notes of all parts at the bottom of the page, across its width", () => {
    const notes = { a: [para("note a")], b: [wordy(20)] };
    const d = doc([...section([withNote("one", "a")]), ...section([withNote("two", "b"), ...lines(5)], { columns: TWO }, "continuous"), ...lines(1)], { breakType: "continuous" }, { footnotes: notes });
    const tree = layout(d);
    check(d, tree);
    const page = tree.pages[0]!;
    const placed = on(page, [notes.a[0]!, notes.b[0]!]);
    expect(placed.map((b) => b.x)).toEqual([96, 96]);
    expect(placed[1]!.lines).toHaveLength(2); // 606 px, not a column's 282
    expect(bottomOf(placed[1]!)).toBeCloseTo(BOTTOM);
  });

  it("keeps the first column clear of a note that the second one brings", () => {
    const a = lines(70);
    const ref = withNote("with a note", "a");
    const d = doc([...a, ref, ...lines(60)], { columns: TWO }, { footnotes: { a: [wordy(40)] } });
    const tree = layout(d);
    check(d, tree);
    expect(tree.pages[0]!.footnoteRuleY).toBeDefined();
  });

  it("leaves room for notes in balanced columns that run over the page", () => {
    const body = [...lines(40), withNote("n1", "a"), ...lines(50), withNote("n2", "b"), ...lines(30), withNote("n3", "c"), ...lines(8)];
    const d = doc([...section(lines(4)), ...section(body, { columns: TWO }, "continuous"), ...lines(2)], { breakType: "continuous" }, { footnotes: { a: [wordy(30)], b: [wordy(50)], c: [wordy(10)] } });
    const tree = layout(d);
    check(d, tree);
    const notes = tree.pages.flatMap((p) => p.blocks).filter((b) => ["a", "b", "c"].some((k) => d.footnotes![k]![0]!.id === b.blockId));
    expect(notes).toHaveLength(3);
  });

  it("shows the first-page header only on the page where a section begins", () => {
    const bands = { header: [para("other")], headerFirst: [para("first")] };
    const d = doc([...section(lines(10)), ...lines(110)], { breakType: "continuous", ...bands });
    expect(layout(d).pages.map((p) => p.headerSource)).toEqual(["headerFirst", "header", "header"]);
  });

  // The rule is Word's, from what it shows for 400 documents like these. A page has 43 lines; "-" has none.
  type Section = [lines: number, type?: SectionBreakType, start?: number];
  it.each<[string, Section[], string]>([
    ["counts on across continuous sections", [[10], [80, "continuous"]], "1 2 3"],
    ["counts the page a continuous section starts on as its first", [[10], [110, "continuous", 7]], "1 8 9"],
    ["shows the number of the section above there, also with several of them", [[10], [5, "continuous", 7], [5, "continuous", 3], [40, "continuous"], [5, "nextPage"]], "1 4 5"],
    ["starts at the number on a page of its own", [[43], [50, "continuous", 7]], "1 7 8"],
    ["leaves a page empty before an even or odd one", [[50], [5, "evenPage"], [5, "evenPage"], [5, "oddPage"]], "1 2 - 4 - 6 7"],
    ["goes up by one instead when the section starts at the other kind", [[5], [50, "evenPage", 5], [5, "oddPage", 2]], "1 6 7 3"],
    ["leaves none when the section starts at the right kind", [[50], [5, "evenPage", 2], [5, "oddPage", 1], [5, "oddPage", 1]], "1 2 2 1 1"],
    ["goes by the numbers shown, not by the sheets", [[5], [5, "nextPage", 2], [5, "evenPage"], [5, "oddPage"]], "1 2 - 4 5"],
  ])("%s", (_, sections, expected) => {
    const blocks = sections.flatMap(([count, type, start], i) => (i < sections.length - 1 ? section(lines(count), start === undefined ? {} : { pageNumberStart: start }, type) : lines(count)));
    const [, breakType, pageNumberStart] = sections.at(-1)!;
    const d = doc(blocks, { ...(breakType ? { breakType } : {}), ...(pageNumberStart === undefined ? {} : { pageNumberStart }) });
    expect(layout(d).pages.map((p) => (p.blocks.length ? p.label : "-")).join(" ")).toBe(expected);
  });

  it("numbers lines only in the section that asks for it, beside each column", () => {
    const body = lines(6);
    const d = doc([...section(lines(3)), ...section(body, { columns: TWO, lineNumbering: {} }, "continuous"), ...lines(2)], { breakType: "continuous" });
    const numbers = layout(d).pages[0]!.lineNumbers!;
    expect(numbers.map((l) => l.text)).toEqual(["1", "2", "3", "4", "5", "6"]);
    expect(numbers.slice(0, 3).every((l) => l.x < 96)).toBe(true);
    expect(numbers.slice(3).every((l) => l.x > 390 && l.x < 420)).toBe(true);
  });

  it("holds for many random documents", () => {
    let seed = 7;
    const random = (k: number): number => (seed = (seed * 1103515245 + 12345) % 2147483648) % k;
    for (let round = 0; round < 60; round++) {
      const blocks: Block[] = [];
      const footnotes: Record<string, Paragraph[]> = {};
      const parts = 2 + random(4);
      for (let s = 0; s < parts; s++) {
        const part: Block[] = [];
        for (let i = 0, k = 1 + random(14); i < k; i++) {
          const kind = random(12);
          if (kind === 0) {
            const t = table(1 + random(9));
            for (const r of t.rows) if (random(3) === 0) (r.cells[0]!.blocks[0] as Paragraph).style.keepWithNext = true;
            part.push(t);
          }
          else if (kind === 2) part.push(image(40 + random(200)), para("Figure", { namedStyle: "Caption" }));
          else if (kind === 1 && Object.keys(footnotes).length < 6) {
            const id = `n${round}_${s}_${i}`;
            footnotes[id] = [wordy(1 + random(40))];
            part.push(withNote("see", id));
          } else part.push(wordy(1 + random(120), { spaceAfterPx: random(3) * 4, keepWithNext: random(6) === 0, keepLinesTogether: random(9) === 0, columnBreakBefore: random(25) === 0 }));
        }
        part.push(para("end"));
        const count = 1 + random(3);
        blocks.push(...section(part, { columns: count > 1 ? { count, gapPx: 18 } : null }, s > 0 && random(5) > 0 ? "continuous" : "nextPage"));
      }
      blocks.push(para("tail"));
      const d = doc(blocks, { breakType: "continuous" }, { footnotes });
      check(d, layout(d));
    }
  });
});
