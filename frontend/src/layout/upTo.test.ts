// Only the first pages of a long document (LayoutOptions.upTo): each looks as it does when all of
// it is laid out, except for the number of pages, which nobody knows then.
// More documents at random: SEEDS=500 npx vitest run src/layout/upTo
import "./test-canvas-setup";

import { describe, expect, it } from "vitest";
import { makeDefaultStylesheet, type Block, type CharStyle, type Document, type FieldDef, type Paragraph, type ParaStyle, type SectionProps, type ShapeBlock, type TableBlock } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import type { Page, PlacedBlock, PlacedShape } from "./layoutTree";
import { make, type Kinds } from "./test-random-documents";

const CHAR: CharStyle = { fontFamily: "Georgia, serif", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
const PARA: ParaStyle = { align: "left", lineHeight: 1, lineRule: "exact", lineHeightPx: 20, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const SECTION: SectionProps = { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } };

const para = (id: string, text: string, style: Partial<ParaStyle> = {}, char: Partial<CharStyle> = {}): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: { ...CHAR, ...char } }], style: { ...PARA, ...style } });
const lines = (count: number, from = 0, style: Partial<ParaStyle> = {}): Paragraph[] => Array.from({ length: count }, (_, i) => para(`p${from + i}`, `line ${from + i}`, style));
const table = (id: string, rows: number): TableBlock => ({
  kind: "table", id, revision: 0, defaultBorders: {}, colFractions: [0.5, 0.5],
  rows: Array.from({ length: rows }, (_, r) => ({ cells: [0, 1].map((c) => ({ id: `${id}r${r}c${c}`, blocks: [para(`${id}p${r}-${c}`, `r${r}c${c}`)] })) })),
});
const doc = (blocks: Block[], more: Partial<Document> = {}): Document => ({ section: SECTION, blocks, ...more });
const whole = (d: Document) => createLayoutEngine().layout(d);
const upTo = (d: Document, n: number) => createLayoutEngine().layout(d, undefined, { upTo: n });

const textOf = (blocks: readonly PlacedBlock[] = []): string => blocks.map((b) => b.lines.map((l) => l.fragments.map((f) => f.text).join("")).join("/")).join("|");
const samePages = (d: Document, numbers: number[]): void => {
  const all = whole(d).pages;
  for (const n of numbers) {
    const tree = upTo(d, n);
    expect(tree.partial, `page ${n}`).toBe(true);
    expect(tree.pages.length, `page ${n}`).toBeLessThan(all.length);
    const known = ({ sectionPages: _, ...page }: Page): Omit<Page, "sectionPages"> => page;
    expect(known(tree.pages[n - 1]!), `page ${n}`).toEqual(known(all[n - 1]!));
  }
};

describe("the first pages only", () => {
  it("lays out no more than they need", () => {
    const d = doc(lines(4000));
    expect(whole(d).pages).toHaveLength(94);
    expect(upTo(d, 1).pages.length).toBeLessThan(12);
    samePages(d, [1, 2, 7]);
  });

  it("is what an ordinary document gets, but not one whose headers name the chapter", () => {
    const chapter: FieldDef = { id: "ch", kind: "builtin", spec: { type: "STYLEREF", level: 1 } } as FieldDef;
    const report = (header: Paragraph): Document => doc(
      Array.from({ length: 30 }, (_, i) => [para(`c${i}`, `Chapter ${i}`, { namedStyle: "Heading1", keepWithNext: true, pageBreakBefore: i % 5 === 0 }), ...lines(35, i * 100), table(`t${i}`, 3)]).flat(),
      { section: { ...SECTION, header: [header], footer: [para("f", "{page} of {pages}")] }, fields: { ch: chapter }, stylesheet: makeDefaultStylesheet() },
    );
    const plain = report(para("h", "Report, page {page}"));
    const { pages } = whole(plain);
    expect(pages.length).toBeGreaterThanOrEqual(30);
    for (const n of [1, 2]) {
      const tree = upTo(plain, n);
      expect([tree.partial, tree.pages.length < pages.length / 2], `page ${n}`).toEqual([true, true]);
      expect(tree.pages[n - 1]!.blocks, `page ${n}`).toEqual(pages[n - 1]!.blocks);
    }
    const named = report(para("h", "stored", {}, { fieldId: "ch" }));
    const tree = upTo(named, 2);
    expect([tree.partial, textOf(tree.pages[1]!.header)]).toEqual([undefined, "Chapter 2"]); // the first that begins there
    expect(tree.pages[1]).toEqual(whole(named).pages[1]);
  });

  it("keeps sections: size, columns, numbers and bands", () => {
    const band = (text: string): Block[] => [para(`h${text}`, `${text} {page}`)];
    const blocks = [
      ...lines(60),
      para("s1", "end one", { sectionBreak: { type: "nextPage", props: { pageWidthPx: 1056, pageHeightPx: 816, header: band("wide"), pageNumberStart: 5 } } }),
      ...lines(700, 100),
      para("s2", "end two", { sectionBreak: { type: "nextPage", props: { columns: { count: 2, gapPx: 24 }, header: band("columns") } } }),
      ...lines(900, 1000),
    ];
    const d = doc(blocks, { section: { ...SECTION, header: band("last") } });
    samePages(d, [1, 2, 3, 6]);
    expect(textOf(upTo(d, 3).pages[2]!.header)).toBe("columns 7");
  });

  it("keeps lists, tables, notes and what stays together", () => {
    const ref = para("ref", "see");
    ref.runs.push({ text: "1", style: { ...CHAR, footnoteRef: "n1" } });
    const blocks: Block[] = [...lines(20), table("t", 90), ref, ...lines(12, 20, { keepWithNext: true }), ...lines(1500, 40)];
    samePages(doc(blocks, { footnotes: { n1: [para("n1p", "a note")] } }), [1, 2, 3, 4]);
  });

  it("goes on when all that is there stays with what follows", () => {
    const d = doc([...lines(150, 0, { keepWithNext: true }), ...lines(1500, 200)]);
    samePages(d, [1, 2, 4]);
  });

  it("says … for the number of pages, and the number if all of it is laid out", () => {
    const footer = [para("f", "{page} of {pages}, {sectionpages}")];
    const pages: FieldDef = { id: "np", kind: "builtin", spec: { type: "NUMPAGES" } } as FieldDef;
    const start = para("np", "{pages}", {}, { fieldId: "np" });
    const long = upTo(doc([start, ...lines(2000)], { section: { ...SECTION, footer }, fields: { np: pages } }), 1).pages[0]!;
    expect(textOf(long.footer)).toBe("1 of …, …");
    expect(textOf(long.blocks.slice(0, 1))).toBe("…");
    const short = upTo(doc([start, ...lines(60)], { section: { ...SECTION, footer }, fields: { np: pages } }), 1);
    expect(short.partial).toBeUndefined();
    expect(textOf(short.pages[0]!.footer)).toBe("1 of 2, 2");
    expect(textOf(short.pages[0]!.blocks.slice(0, 1))).toBe("2");
  });

  it("lays out all for a page with a table of contents or a reference to a page", () => {
    const entry = para("e", "Far", { tocEntry: { targetId: "p1500", level: 1 } as ParaStyle["tocEntry"] });
    const toc = doc([entry, ...lines(2000)]);
    const pageOf = (p: Page) => p.blocks[0]!.toc?.numText;
    expect(pageOf(upTo(toc, 1).pages[0]!)).toBe("35");
    expect(upTo(toc, 1).partial).toBeUndefined();
    expect(upTo(doc([...lines(300, 5000), entry, ...lines(2000)]), 3).partial).toBe(true);

    const def = { id: "pr", kind: "builtin", spec: { type: "PAGEREF", bookmark: "b" } } as FieldDef;
    const cross = doc([table("t", 1), para("r", "9", {}, { fieldId: "pr" }), ...lines(2000)], { fields: { pr: def }, bookmarks: { b: { start: { blockId: "p1500", offset: 0 } } } as unknown as NonNullable<Document["bookmarks"]> });
    expect(textOf(upTo(cross, 1).pages[0]!.blocks.slice(1, 2))).toBe(textOf(whole(cross).pages[0]!.blocks.slice(1, 2)));
    expect(upTo(cross, 1).partial).toBeUndefined();
  });

  it("lays out all for a reference to a page wherever it stands", () => {
    const def = { id: "pr", kind: "builtin", spec: { type: "PAGEREF", bookmark: "b" } } as FieldDef;
    const more = { fields: { pr: def }, bookmarks: { b: { start: { blockId: "p1500", offset: 0 } } } as unknown as NonNullable<Document["bookmarks"]> };
    const reference = para("r", "stored", {}, { fieldId: "pr" });
    const shape = (id: string, inside: Partial<ShapeBlock>): ShapeBlock => ({ kind: "shape", id, revision: 0, geometry: { preset: "rect" }, widthPx: 200, heightPx: 60, align: "left", ...inside });
    const box = shape("box", { text: { blocks: [reference] } });
    const group = (id: string, member: ShapeBlock): ShapeBlock => shape(id, { group: { childOffsetXPx: 0, childOffsetYPx: 0, childExtentXPx: 200, childExtentYPx: 60, children: [{ xPx: 0, yPx: 0, shape: member }] } });
    const inCell = (...blocks: Block[]): TableBlock => ({ ...table("t", 1), rows: [{ cells: [{ id: "c1", blocks }, { id: "c2", blocks: [para("c2p", "x")] }] }] });
    const note = para("a", "see");
    note.runs.push({ text: "1", style: { ...CHAR, footnoteRef: "n" } });
    const allText = (blocks: readonly PlacedBlock[]): string[] => blocks.flatMap((b) => [textOf([b]), ...(b.table?.rows.flatMap((row) => row.cells.flatMap((c) => allText(c.blocks))) ?? []), ...(b.shape ? shapeText(b.shape) : [])]);
    const shapeText = (s: PlacedShape): string[] => [...allText(s.text?.blocks ?? []), ...(s.children?.flatMap((c) => shapeText(c.shape)) ?? [])];
    const places: Record<string, Document> = {
      "a text box": doc([box]), "a cell": doc([inCell(reference)]), "a text box in a cell": doc([inCell(box)]),
      "a group": doc([group("g", box)]), "a group in a group": doc([group("g", group("h", box))]), "a group in a cell": doc([inCell(group("g", box))]),
      "a footnote": doc([note], { footnotes: { n: [reference] } }),
    };
    const shown = Object.entries(places).map(([place, d]) => {
      const tree = upTo({ ...d, ...more, blocks: [...d.blocks, ...lines(2000)] }, 1);
      return [place, tree.partial, allText(tree.pages[0]!.blocks).filter((text) => /^(stored|\d+)$/.test(text))];
    });
    expect(shown).toEqual(Object.keys(places).map((place) => [place, undefined, [expect.stringMatching(/^3\d$/)]]));
  });

  it("has the lines that the numbers of a table of contents take, on that page and on those after it", () => {
    // Only where the text leaves no room for the number does that take a line.
    const contents = (width: number): Document => doc([
      ...Array.from({ length: 60 }, (_, i) => para(`e${i}`, "x".repeat(width), { tocEntry: { targetId: `p${2000 + i}`, level: 1 } as ParaStyle["tocEntry"] })),
      ...lines(4000),
    ]);
    const full = Array.from({ length: 200 }, (_, i) => contents(i + 1)).find((d) => whole({ ...d, blocks: [d.blocks[0]!, ...lines(60, 1990)] }).pages[0]!.blocks[0]!.lines.at(-1)!.numberOnly)!;
    const all = whole(full).pages;
    expect(all[0]!.blocks[0]!.lines).toHaveLength(2);
    for (const n of [1, 2, 3, 4]) expect(textOf(upTo(full, n).pages[n - 1]!.blocks), `page ${n}`).toBe(textOf(all[n - 1]!.blocks));
  });

  describe("whose header shows the chapter", () => {
    const chapter: FieldDef = { id: "ch", kind: "builtin", spec: { type: "STYLEREF", level: 1 } } as FieldDef;
    const header = [para("h", "stored", {}, { fieldId: "ch" })];
    const book = (blocks: Block[]): Document => doc(blocks, { section: { ...SECTION, header }, fields: { ch: chapter }, stylesheet: makeDefaultStylesheet() });
    const heading = (id: string, text: string): Paragraph => para(id, text, { namedStyle: "Heading1" });

    it("know the first one also when it begins far behind", () => {
      const late = book([...lines(2000), heading("one", "The first"), ...lines(500, 3000)]);
      expect(textOf(upTo(late, 1).pages[0]!.header)).toBe("The first");
    });

    it("can all come later than the page", () => {
      const later: ParaStyle["sectionBreak"] = { type: "nextPage", props: { header } };
      const d = book([...lines(800), para("a", "end", { sectionBreak: { type: "nextPage", props: {} } }), heading("two", "Name"), ...lines(100, 1500), para("b", "end", { sectionBreak: later }), ...lines(300, 2000)]);
      delete d.section.header;
      expect(textOf(upTo(d, 1).pages[0]!.blocks)).toBe(textOf(whole(d).pages[0]!.blocks));
    });

    // Sections that go on on the same page share its header.
    it("leave the room that the longest name takes", () => {
      const sectionBreak: ParaStyle["sectionBreak"] = { type: "continuous", props: { header } };
      const long = "A name that takes more room than there is above the text ".repeat(9);
      const parts = book([heading("one", "Short"), ...lines(1500, 0, { sectionBreak }), para("two", long, { namedStyle: "Heading1", sectionBreak }), ...lines(10, 1500)]);
      expect(whole(parts).pages[0]!.blocks[0]!.y).toBeGreaterThan(SECTION.marginPx.top);
      for (const n of [1, 2]) expect(textOf(upTo(parts, n).pages[n - 1]!.blocks), `page ${n}`).toBe(textOf(whole(parts).pages[n - 1]!.blocks));
    });
  });

  it("doesn't take the text that ends a section for the pages that follow", () => {
    // In columns, and kept together over the part laid out.
    const d = doc([
      ...lines(88), ...lines(200, 100, { keepWithNext: true }),
      para("end", "lorem ipsum dolor ".repeat(4000), { sectionBreak: { type: "nextPage", props: { columns: { count: 3, gapPx: 20 } } } }),
      ...lines(300, 1000),
    ]);
    expect(textOf(upTo(d, 1).pages[0]!.blocks)).toBe(textOf(whole(d).pages[0]!.blocks));
  });

  it("lays out all of it when that goes wrong for a part", () => {
    const d = doc([para("a", "one", { list: { listId: "l", level: 0 } }), ...lines(2000)], { lists: { l: { id: "l", levels: [{ format: "decimal", text: "%1.", indentPx: 20, hangingPx: 20 }] } } as unknown as NonNullable<Document["lists"]> });
    const arrange = (fails: number) => ({ doc: shown }: { doc: Document }) => ({ doc: shown, isGone: () => { if (fails-- > 0) throw new Error("no"); return false; }, isNew: () => false, place: () => undefined });
    const laid = (fails: number) => createLayoutEngine().layout(d, undefined, { upTo: 1, arrange: arrange(fails) });
    expect(laid(0).partial).toBe(true);
    const tree = laid(1);
    expect([tree.partial, tree.pages.length]).toEqual([undefined, whole(d).pages.length]);
    expect(() => laid(2)).toThrow("no");
  });

  it("doesn't use for all of it what a part that went wrong knew of the contents", () => {
    // Where the text leaves no room for the number. In the part, without the heading, it needs none.
    const entry = (width: number, targetId: string): Paragraph => para("e", "x".repeat(width), { tocEntry: { targetId, level: 1 } as ParaStyle["tocEntry"] });
    const width = Array.from({ length: 200 }, (_, i) => i + 1).find((n) => whole(doc([entry(n, "p1"), ...lines(3)])).pages[0]!.blocks[0]!.lines.at(-1)!.numberOnly)!;
    /** How often it is laid out after it went wrong the time that `fails` says. */
    const passes = (fails: number, options: { upTo?: number }): number => {
      let count = 0;
      const isGone = (id: string): boolean => {
        if (id === "e" && ++count === fails) throw new Error("no");
        return false;
      };
      createLayoutEngine().layout(doc([entry(width, "p1500"), ...lines(2000)]), undefined, { ...options, arrange: ({ doc: shown }) => ({ doc: shown, isGone, isNew: () => false, place: () => undefined }) });
      return count - fails;
    };
    expect(passes(2, { upTo: 1 })).toBe(passes(0, {}));
  });

  it("knows after all of it that there is no such page", () => {
    const tree = upTo(doc(lines(100)), 50);
    expect(tree.partial).toBeUndefined();
    expect(tree.pages).toHaveLength(3);
  });

  it("puts endnotes after the text, not after the part laid out", () => {
    const ref = para("ref", "see");
    ref.runs.push({ text: "i", style: { ...CHAR, endnoteRef: "e1" } });
    const d = doc([ref, ...lines(2000)], { endnotes: { e1: [para("e1p", "at the end")] } });
    samePages(d, [1, 2]);
    const last = whole(d).pages.length;
    expect(upTo(d, last).pages[last - 1]).toEqual(whole(d).pages[last - 1]);
  });
});

describe("the first pages of documents at random", () => {
  const SEEDS = Number(process.env.SEEDS ?? 5);
  const all: Kinds = { long: true, notes: true, floats: true, tables: true, unequal: true, keep: true, tabs: true };
  it.each<[string, Kinds]>([
    ["text", { long: true, keep: true }], ["everything", all],
    ["headers that show chapters", { ...all, names: true }], ["contents and page numbers", { ...all, numbers: true }],
    ["text boxes", { ...all, boxes: true }],
  ])("%s", async (_, kinds) => {
    const found: string[] = [];
    let partial = 0;
    const seen = (page: Page | undefined): string => JSON.stringify(page, (key, value: unknown) => (key === "sectionPages" ? undefined : value));
    for (let seed = 1; seed <= SEEDS; seed++) {
      await new Promise((r) => setTimeout(r)); // the runner wants to hear of a long one
      const d = make(seed, kinds);
      const { pages } = whole(d);
      for (const n of [1, 2, 3]) {
        const tree = upTo(d, n);
        if (tree.partial) partial++;
        if (seen(tree.pages[n - 1]) !== seen(pages[n - 1])) found.push(`${seed}: page ${n}`);
      }
    }
    expect(found).toEqual([]);
    if (!kinds.names && !kinds.numbers) expect(partial).toBeGreaterThan(kinds.boxes ? SEEDS / 2 : SEEDS * 2);
  }, 5000 * SEEDS);
});
