// Citations and lists of sources are laid out as what they say, with the caret still counting
// in the text of the model.
import { beforeAll, describe, expect, it } from "vitest";
import {
  BIBLIOGRAPHY_BLOCK, blankDocument, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, buildInstruction,
  type Block, type CitationItem, type Document, type FieldDef, type Paragraph, type Run, type Source,
} from "@cw/shared";
import type { LayoutTree, PlacedBlock } from "./layoutTree";

beforeAll(async () => {
  (globalThis as unknown as { document: unknown }).document = {
    createElement: () => ({ getContext: () => ({ measureText: () => ({ width: 0 }), font: "" }) }),
  };
  const { installMeasureHost } = await import("../export/shared/measureHost");
  await installMeasureHost();
});

const source = (tag: string): Source => ({ tag, type: "book", title: `On ${tag}`, author: [{ family: tag, given: "Ann" }], year: "2020", publisher: "North Press" });
const run = (text: string, extra: object = {}): Run => ({ text, style: { ...DEFAULT_CHAR_STYLE, ...extra } });
const para = (id: string, ...runs: Run[]): Paragraph => ({ kind: "paragraph", id, revision: 0, runs, style: { ...DEFAULT_PARA_STYLE } });
const field = (id: string, ...items: CitationItem[]): FieldDef => {
  const spec = { type: "CITATION" as const, items };
  return { id, name: "CITATION", kind: "builtin", instruction: buildInstruction(spec), spec };
};
const cite = (id: string, text = "[?]"): Run => run(text, { fieldId: id });
const list = (id = "bib"): Block => ({ kind: "custom", id, revision: 0, customType: BIBLIOGRAPHY_BLOCK, data: {} });
const make = (blocks: Block[], fields: FieldDef[], tags: string[], style: "ieee" | "apa" = "apa", more: Partial<Document> = {}): Document => ({
  ...blankDocument(), blocks, fields: Object.fromEntries(fields.map((f) => [f.id, f])), sources: Object.fromEntries(tags.map((t) => [t, source(t)])), citationSettings: { style }, ...more,
});
const load = async () => ({ ...(await import("./engine")), ...(await import("./geometry")) });
/** What is painted; the spaces between two styles are only a distance. */
const text = (b: PlacedBlock): string => b.lines.map((l) => l.fragments.map((f) => f.text).join("")).join("|").replace(/ /g, "");
const placed = (tree: LayoutTree, id: string): PlacedBlock[] => tree.pages.flatMap((p) => p.blocks).filter((b) => b.blockId === id);

describe("a citation on the page", () => {
  it("says what the document makes of it, and the text after it keeps its places", async () => {
    const { createLayoutEngine, caretRect, hitTest } = await load();
    const doc = make([para("p", run("Before "), cite("f1"), run(" after"))], [field("f1", { tag: "Smith" })], ["Smith"]);
    const tree = createLayoutEngine().layout(doc);
    expect(text(placed(tree, "p")[0]!)).toBe("Before(Smith,2020)after");
    const x = (offset: number): number => caretRect(tree, { blockId: "p", offset })!.x;
    // "[?]" takes 7 to 10 in the model, and the width of "(Smith, 2020)" on the page.
    expect(x(10) - x(7)).toBeGreaterThan(60);
    expect(x(16)).toBeGreaterThan(x(10));
    const end = caretRect(tree, { blockId: "p", offset: 16 })!;
    expect(hitTest(tree, 0, end.x + 1, end.y + 2)).toMatchObject({ blockId: "p", offset: 16 });
    expect(hitTest(tree, 0, x(12), end.y + 2)).toMatchObject({ offset: 12 });
  });

  it("can run over two lines, and is selected on both", async () => {
    const { createLayoutEngine, selectionRects } = await load();
    const tags = ["Anderson", "Berg", "Christensen", "Dahl", "Eriksson", "Fischer", "Gustafsson", "Hansen", "Iversen", "Johansson", "Karlsson"];
    const doc = make([para("p", run("Many have said so "), cite("f1"), run("."))], [field("f1", ...tags.map((tag) => ({ tag })))], tags);
    const tree = createLayoutEngine().layout(doc);
    expect(placed(tree, "p")[0]!.lines.length).toBeGreaterThan(1);
    expect(selectionRects(tree, { anchor: { blockId: "p", offset: 18 }, focus: { blockId: "p", offset: 21 } })).toHaveLength(placed(tree, "p")[0]!.lines.length);
  });

  it("is numbered anew when one is added before it, though its paragraph didn't change", async () => {
    const { createLayoutEngine } = await load();
    const engine = createLayoutEngine();
    const a = para("a", run("First."));
    const b = para("b", cite("f1"));
    const fields = [field("f1", { tag: "Smith" }), field("f2", { tag: "Jones" })];
    const one = make([a, b], fields, ["Smith", "Jones"], "ieee");
    expect(text(placed(engine.layout(one), "b")[0]!)).toBe("[1]");
    const two = { ...one, blocks: [{ ...a, revision: 1, runs: [run("First."), cite("f2")] }, b] };
    const tree = engine.layout(two);
    expect(text(placed(tree, "a")[0]!)).toBe("First.[1]");
    expect(text(placed(tree, "b")[0]!)).toBe("[2]");
    expect(text(placed(engine.layout(one), "b")[0]!)).toBe("[1]");
  });

  it("works in tables and notes", async () => {
    const { createLayoutEngine, caretRect } = await load();
    const table = { kind: "table", id: "t", revision: 0, colFractions: [1], rows: [{ cells: [{ id: "c", blocks: [para("tp", cite("f1"), run("x"))] }] }] } as unknown as Block;
    const doc = make([para("p", run("A"), run("1", { footnoteRef: "n", verticalAlign: "super" })), table], [field("f1", { tag: "Smith" }), field("f2", { tag: "Jones" })], ["Smith", "Jones"], "apa", {
      footnotes: { n: [para("np", run("See "), cite("f2"), run("."))] },
    });
    const tree = createLayoutEngine().layout(doc);
    const cell = tree.pages[0]!.blocks.find((b) => b.table)!.table!.rows[0]!.cells[0]!;
    expect(text(cell.blocks[0]!)).toBe("(Smith,2020)x");
    expect(caretRect(tree, { blockId: "tp", offset: 4 })!.x - caretRect(tree, { blockId: "tp", offset: 3 })!.x).toBeLessThan(12);
    expect(tree.pages[0]!.blocks.map(text).join()).toContain("See(Jones,2020).");
  });
});

describe("the list of sources on the page", () => {
  it("is one object, over as many pages as it needs, with hanging lines", async () => {
    const { createLayoutEngine, hitTestCustom, listSelectableObjects, objectRect, caretRect } = await load();
    const tags = Array.from({ length: 60 }, (_, i) => `Author${String(i).padStart(2, "0")}`);
    const doc = make([para("p", cite("f1")), list(), para("end", run("End"))], [field("f1", ...tags.map((tag) => ({ tag })))], tags, "ieee");
    const tree = createLayoutEngine().layout(doc);
    const entries = placed(tree, "bib");
    expect(entries).toHaveLength(60);
    expect(tree.pages.length).toBeGreaterThan(1);
    expect(entries[0]!.lines[0]!.fragments[0]!.text).toBe("[1]");
    // The text of each starts where its following lines would, whatever the width of the number.
    const starts = new Set(entries.map((e) => Math.round(e.x + e.lines[0]!.fragments.find((f) => f.text.startsWith("A."))!.x)));
    expect(starts.size).toBe(1);
    expect(listSelectableObjects(tree)).toEqual(["bib"]);
    expect(objectRect(tree, "bib")).not.toBeNull();
    const e = entries[3]!;
    expect(hitTestCustom(tree, 0, e.x + 60, e.y + 4)).toMatchObject({ blockId: "bib" });
    expect(caretRect(tree, { blockId: "bib", offset: 0 })).toBeNull();
    expect(caretRect(tree, { blockId: "end", offset: 3 })).not.toBeNull();
  });
});

describe("what isn't a source, a citation or a style", () => {
  it("is laid out all the same", async () => {
    const { createLayoutEngine } = await load();
    for (const bad of [null, 7, "text", [], [null], {}, { a: 1 }]) {
      for (const more of [{ sources: bad }, { sources: { Smith: bad } }, { sources: { Smith: { type: bad, title: bad, author: [bad], year: bad } } }, { citationSettings: bad }, { citationSettings: { style: bad } }, { citationSettings: { style: "constructor" } }]) {
        const doc = { ...make([para("p", run("Before "), cite("f1"), run(" after")), list()], [field("f1", { tag: "Smith" })], ["Smith"]), ...more } as Document;
        expect(text(placed(createLayoutEngine().layout(doc), "p")[0]!)).toMatch(/^Before[[(].*[\])]after$/);
      }
      const doc = make([para("p", cite("f1")), { ...list(), data: bad } as Block], [{ ...field("f1"), spec: { type: "CITATION", items: bad } as unknown as FieldDef["spec"] & object }], ["Smith"]);
      expect(text(placed(createLayoutEngine().layout(doc), "p")[0]!)).toBe("[?]");
    }
  });

  it("takes no longer for list after list of many sources", async () => {
    const { createLayoutEngine } = await load();
    const tags = Array.from({ length: 1000 }, (_, i) => `Tag${i}`);
    const doc = make([...tags.map((t, i) => para(`p${i}`, cite(`f${i}`))), ...tags.map((t) => list(`b${t}`))], tags.map((t, i) => field(`f${i}`, { tag: t })), tags);
    const from = performance.now();
    const tree = createLayoutEngine().layout(doc);
    expect(performance.now() - from).toBeLessThan(20_000);
    expect(tree.pages.length).toBeLessThan(2000);
  }, 60_000);
});

describe("a list of sources in a section of its own", () => {
  const tags = Array.from({ length: 9 }, (_, i) => `Author${i}`);
  const ending = (id: string, says: string, props: object): Paragraph => ({ ...para(id, run(says)), style: { ...DEFAULT_PARA_STYLE, sectionBreak: { type: "continuous", props } } });

  it("fills two columns, with the text after it below both, and is one block for the caret", async () => {
    const { createLayoutEngine, hitTestCustom, objectRect } = await load();
    const cited = para("p", ...tags.map((_, i) => cite(`f${i}`)));
    const doc = make([cited, ending("a", "Above", {}), list(), ending("z", "", { columns: { count: 2, gapPx: 24 } }), para("q", run("Below"))], tags.map((t, i) => field(`f${i}`, { tag: t })), tags, "apa", { section: { ...blankDocument().section, breakType: "continuous" } });
    const engine = createLayoutEngine();
    const tree = engine.layout(doc);
    const entries = placed(tree, "bib");
    const columns = [...new Set(entries.map((b) => Math.round(b.x)))];
    expect(tree.pages).toHaveLength(1);
    expect(columns).toHaveLength(2);
    expect(entries.map(text).join("|")).toMatch(/Author0.*Author4.*Author8/);
    const bottom = Math.max(...entries.map((b) => b.y + b.lines.reduce((h, l) => h + l.height, 0)));
    expect(placed(tree, "q")[0]!.y).toBeGreaterThanOrEqual(bottom - 1);
    // A click takes the entry in its own column, and the frame goes around both.
    const pieces = columns.map((x) => hitTestCustom(tree, 0, x + 60, entries[0]!.y + 4)!);
    expect(pieces.map((p) => p.blockId)).toEqual(["bib", "bib"]);
    expect(pieces[0]!.rect.x + pieces[0]!.rect.width).toBeLessThan(pieces[1]!.rect.x);
    const frame = objectRect(tree, "bib")!;
    expect(frame.x + frame.width).toBeCloseTo(pieces[1]!.rect.x + pieces[1]!.rect.width);
    expect(frame.y + frame.height).toBeCloseTo(bottom);
    // The same when only the text of the page changes.
    const more = { ...doc, blocks: [{ ...cited, revision: 1, runs: [run("Longer "), ...cited.runs] }, ...doc.blocks.slice(1)] };
    expect(placed(engine.layout(more), "bib").map((b) => [b.x, b.y, text(b)])).toEqual(placed(createLayoutEngine().layout(more), "bib").map((b) => [b.x, b.y, text(b)]));
  });
});
