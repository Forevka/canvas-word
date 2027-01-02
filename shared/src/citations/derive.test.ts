import { describe, expect, it } from "vitest";
import { blankDocument } from "../model/blank";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "../model/defaults";
import type { Block, CustomBlock, Document, FieldDef, Paragraph, Run } from "../model/document";
import { mergeDocuments } from "../model/merge";
import { applyOp, type Op } from "../model/ops";
import { blockById, textOfRuns } from "../model/text";
import { buildInstruction, parseFieldInstruction, parseFieldSpec } from "../fieldEval";
import { applyOps } from "../replay";
import { transformBoth } from "../transform";
import { displayDocument } from "../display";
import { displayText, toModelOffset } from "../references";
import { BIBLIOGRAPHY_BLOCK, bibliographyParagraphs, citedTags, deriveCitations, documentLanguage, saysEmptyList } from "./derive";
import { plain } from "./text";
import type { CitationItem, Source } from "./types";

const book = (tag: string, year = "2020"): Source => ({ tag, type: "book", title: `On ${tag}`, author: [{ family: tag, given: "A." }], year });
const run = (text: string, extra: object = {}): Run => ({ text, style: { ...DEFAULT_CHAR_STYLE, ...extra } });
const para = (id: string, ...runs: Run[]): Paragraph => ({ kind: "paragraph", id, revision: 0, runs, style: { ...DEFAULT_PARA_STYLE } });
const field = (id: string, ...items: CitationItem[]): FieldDef => {
  const spec = { type: "CITATION" as const, items };
  return { id, name: "CITATION", kind: "builtin", instruction: buildInstruction(spec), spec };
};
const cite = (id: string, text = "(old)"): Run => run(text, { fieldId: id });
const bibliography = (id = "bib", data: object = {}): Block => ({ kind: "custom", id, revision: 0, customType: BIBLIOGRAPHY_BLOCK, data });

const make = (blocks: Block[], fields: FieldDef[], tags: string[], more: Partial<Document> = {}): Document => ({
  ...blankDocument(), blocks, fields: Object.fromEntries(fields.map((f) => [f.id, f])), sources: Object.fromEntries(tags.map((t) => [t, book(t)])), citationSettings: { style: "ieee" }, ...more,
});
const shown = (doc: Document): string[] => displayDocument(doc).doc.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind));

describe("what citations say", () => {
  it("is numbered by where they stand, and listed", () => {
    const doc = make([para("p", run("One "), cite("f1"), run(", two "), cite("f2"), run(".")), bibliography()], [field("f1", { tag: "Zed" }), field("f2", { tag: "Abe" }, { tag: "Zed" })], ["Abe", "Zed", "Unused"]);
    expect(shown(doc)).toEqual(["One [1], two [1], [2].", "[1]\tA. Zed, On Zed, 2020.", "[2]\tA. Abe, On Abe, 2020."]);
    expect(displayText(doc, doc.blocks[0] as Paragraph)).toBe("One [1], two [1], [2].");
  });
  it("counts notes where they are referred to, and what is in tables", () => {
    const table: Block = { kind: "table", id: "t", revision: 0, colFractions: [1], rows: [{ cells: [{ id: "c", colSpan: 1, rowSpan: 1, blocks: [para("tp", cite("f3"))] }] }] } as unknown as Block;
    const doc = make([para("p", run("A"), run("1", { footnoteRef: "n" }), cite("f1")), table], [field("f1", { tag: "B" }), field("f2", { tag: "A" }), field("f3", { tag: "C" })], ["A", "B", "C"], { footnotes: { n: [para("np", cite("f2"))] } });
    expect(citedTags(doc)).toEqual(["A", "B", "C"]);
    const d = displayDocument(doc);
    expect(textOfRuns(d.doc.footnotes!["n"]![0]!.runs)).toBe("[1]");
    expect(shown(doc)[0]).toBe("A1[2]");
    const inner = (d.doc.blocks[1] as Extract<Block, { kind: "table" }>).rows[0]!.cells[0]!.blocks[0] as Paragraph;
    expect(textOfRuns(inner.runs)).toBe("[3]");
  });
  it("keeps the text of a citation whose source is gone", () => {
    const doc = make([para("p", cite("f1", "(Lost, 1999)"))], [field("f1", { tag: "Lost" })], ["A"]);
    expect(displayText(doc, doc.blocks[0] as Paragraph)).toBe("(Lost, 1999)");
  });
  it("lists what isn't cited only when asked", () => {
    const blocks = (data: object): Block[] => [para("p", cite("f1")), bibliography("bib", data)];
    expect(shown(make(blocks({}), [field("f1", { tag: "B" })], ["A", "B"]))).toHaveLength(2);
    expect(shown(make(blocks({ all: true }), [field("f1", { tag: "B" })], ["A", "B"]))).toHaveLength(3);
  });
  it("leaves a document without citations alone", () => {
    const doc = blankDocument();
    expect(displayDocument(doc).doc).toBe(doc);
  });
  it("changes a paragraph's revision with what it shows, and only then", () => {
    const doc = make([para("a", run("x"), cite("f1")), para("b", cite("f2"))], [field("f1", { tag: "A" }), field("f2", { tag: "B" })], ["A", "B"]);
    const before = displayDocument(doc).doc.blocks;
    const typed = displayDocument(applyOp(doc, { type: "insertText", at: { blockId: "a", offset: 0 }, text: "y" }).doc)!.doc.blocks;
    expect(typed[0]!.revision).not.toBe(before[0]!.revision);
    expect(typed[1]!.revision).toBe(before[1]!.revision);
    const gone = displayDocument(applyOp(doc, { type: "deleteRange", blockId: "a", start: 1, end: 6 }).doc)!.doc.blocks;
    expect(gone[1]!.revision).not.toBe(before[1]!.revision);
  });
  it("maps what is shown back to the text", () => {
    const doc = make([para("p", run("ab"), cite("f1", "(old text)"), run("cd"))], [field("f1", { tag: "A" })], ["A"]);
    const s = displayDocument(doc).ranges.get("p"); // ab[1]cd
    expect([0, 2, 3, 5, 6, 7].map((o) => toModelOffset(s, o))).toEqual([0, 2, 2, 12, 13, 14]);
    expect(toModelOffset(s, 4, true)).toBe(12);
  });
});

describe("the language of a document", () => {
  it("is that of what an empty list says", () => {
    const says = (text: string): string => {
      const list = bibliography() as CustomBlock;
      const doc = { ...blankDocument(), blocks: [para("p", run(text)), list] };
      return bibliographyParagraphs(doc, list, deriveCitations(doc))[0]!.runs[0]!.text;
    };
    expect([says("The history of a town"), says("Історія міста")]).toEqual(["Sources you cite will be listed here.", "Тут будуть джерела, на які ви посилаєтеся."]);
    expect([says("The history"), says("Історія міста"), "Історія міста"].map(saysEmptyList)).toEqual([true, true, false]);
  });

  it("is told by its text", () => {
    const of = (text: string, lang?: string): string | undefined => documentLanguage({ ...blankDocument(), blocks: [para("p", run(text, lang ? { lang: { val: lang } } : {}))] });
    expect(of("Мова і мислення")).toBe("uk");
    expect(of("Мова і мислення", "en-US")).toBe("uk");
    expect(of("Мысли и язык")).toBe("ru");
    expect(of("Words", "en-GB")).toBe("en-GB");
    expect(of("Words")).toBeUndefined();
  });
});

describe("operations", () => {
  const base = make([para("p", run("One "), cite("f1"), run(" two."))], [field("f1", { tag: "B" })], ["B"]);
  it("put sources and settings in and take them back", () => {
    for (const op of [
      { type: "setSource", tag: "C", source: book("C") }, { type: "setSource", tag: "B", source: null }, { type: "setSource", tag: "B", source: book("B", "1999") },
      { type: "setCitationSettings", settings: { style: "apa" } }, { type: "setCitationSettings", settings: null },
    ] as Op[]) {
      const { doc, inverse } = applyOp(base, op);
      expect(doc).not.toEqual(base);
      expect(applyOp(doc, inverse).doc).toEqual(base);
    }
  });
  it("change every citation at once with the style", () => {
    const doc = applyOp(base, { type: "setCitationSettings", settings: { style: "apa" } }).doc;
    expect(displayText(doc, doc.blocks[0] as Paragraph)).toBe("One (B, 2020) two.");
  });
  it("number rightly for both when two people cite at the same moment", () => {
    const citeAt = (id: string, tag: string, offset: number): Op[] => [
      { type: "setSource", tag, source: book(tag) }, { type: "setField", id, def: field(id, { tag }) }, { type: "insertRuns", at: { blockId: "p", offset }, runs: [cite(id, "[1]")] },
    ];
    const mine = citeAt("m", "A", 0);
    const theirs = citeAt("t", "C", 9);
    const [mineAfter, theirsAfter] = transformBoth(mine, theirs, "right");
    const one = applyOps(applyOps(base, theirs), mineAfter);
    const other = applyOps(applyOps(base, mine), theirsAfter);
    const text = (d: Document): string => displayText(d, blockById(d, "p")!);
    expect(text(one)).toBe("[1]One [2][3] two.");
    expect(text(other)).toBe(text(one));
    expect(deriveCitations(other).entries.map((e) => plain(e.text))).toEqual(deriveCitations(one).entries.map((e) => plain(e.text)));
  });
  it("let the later of two edits of one source win, for both", () => {
    const a: Op[] = [{ type: "setSource", tag: "B", source: book("B", "2001") }];
    const b: Op[] = [{ type: "setSource", tag: "B", source: book("B", "2002") }];
    const [aAfter] = transformBoth(a, b, "right");
    const [, aFirst] = transformBoth(b, a, "right");
    expect(applyOps(applyOps(base, b), aAfter).sources!["B"]!.year).toBe("2001");
    expect(aFirst).toBeDefined();
  });
});

describe("the field of a citation", () => {
  const read = (instr: string): unknown => parseFieldSpec(parseFieldInstruction(instr), DEFAULT_CHAR_STYLE);
  it("is read as Word writes it", () => {
    expect(read(' CITATION Smi20 \\p 12-15 \\l 1033  \\m Oth19 \\n \\y \\m Thi18 \\f "see " \\s ", my emphasis" \\t \\v 2 ')).toEqual({
      type: "CITATION", lcid: "1033",
      items: [{ tag: "Smi20", locator: "12-15" }, { tag: "Oth19", suppressAuthor: true, suppressYear: true }, { tag: "Thi18", prefix: "see", suffix: "my emphasis", suppressTitle: true, volume: "2" }],
    });
    expect(read(" CITATION ")).toBeUndefined();
  });
  it("comes back from what is written", () => {
    const spec = { type: "CITATION" as const, lcid: "1058", items: [{ tag: "Іваненко2020", locator: "chapter 3", prefix: 'see "x"' }, { tag: "B", suffix: "a, b", suppressAuthor: true }] };
    expect(read(buildInstruction(spec))).toEqual({ ...spec, items: [{ ...spec.items[0], prefix: "see ”x”" }, spec.items[1]] });
  });
});

describe("putting documents together", () => {
  it("gives another work another tag, and keeps one entry for the same work", () => {
    const dest = make([para("p", cite("f1"))], [field("f1", { tag: "A" })], ["A", "S"]);
    const src = { ...make([para("p", cite("f1")), para("q", cite("f2"))], [field("f1", { tag: "A" }), field("f2", { tag: "S" })], ["S"]) };
    src.sources = { ...src.sources, A: { ...book("A", "1950"), title: "Another work" } };
    const { doc } = mergeDocuments(dest, src);
    expect(Object.keys(doc.sources!)).toEqual(["A", "S", "A-2"]);
    expect(citedTags(doc)).toEqual(["A", "A-2", "S"]);
    expect(Object.values(doc.fields!).map((f) => f.instruction)).toContain(" CITATION A-2 \\l 1033 ");
  });
});

describe("an editor of version 0.13 in the same document", () => {
  const doc = make([para("p", run("See "), cite("f1"), run("."))], [field("f1", { tag: "A" })], ["A"]);
  /** It takes what is typed right after a citation for a part of it. */
  const typed = applyOps(doc, [{ type: "insertText", at: { blockId: "p", offset: 9 }, text: " well" }]);
  const theirs = (extra: object): Run[] => [run("See "), run("(old) well", { fieldId: "f1", ...extra }), run(".")];

  it("doesn't make text a part of a citation when it formats it", () => {
    for (const op of [
      { type: "setRuns", blockId: "p", runs: theirs({ bold: true }) },
      { type: "setRuns", blockId: "p", runs: theirs({ bold: true }).slice(1, 2), range: { start: 4, end: 14 } },
    ] as Op[]) {
      const after = applyOp(typed, op);
      expect(shown(after.doc)).toEqual(["See [1] well."]);
      expect((after.doc.blocks[0] as Paragraph).runs.map((r) => [r.text, r.style.fieldId, r.style.bold])).toEqual([["See ", undefined, false], ["(old)", "f1", true], [" well", undefined, true], [".", undefined, false]]);
      expect(applyOp(after.doc, after.inverse).doc.blocks).toMatchObject([{ runs: (typed.blocks[0] as Paragraph).runs }]);
    }
  });
  it("can still take a citation's text out of it, and undo that", () => {
    const mere = applyOp(doc, { type: "setRuns", blockId: "p", runs: [run("See (old).")] });
    expect(shown(mere.doc)).toEqual(["See (old)."]);
    expect(shown(applyOp(mere.doc, mere.inverse).doc)).toEqual(["See [1]."]);
  });
});
