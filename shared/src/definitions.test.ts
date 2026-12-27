import { describe, expect, it } from "vitest";
import { applyOp, applyOps, BIBLIOGRAPHY_BLOCK, definitionOps, displayDocument, transformOp, tryApplyEdit, withoutLeftovers, type Document, type Op, type Paragraph } from "./index";

const para = (id: string, runs: [string, object?][], more: object = {}): Paragraph =>
  ({ kind: "paragraph", id, revision: 0, runs: runs.map(([text, style]) => ({ text, style: style ?? {} })), style: {}, ...more }) as unknown as Paragraph;
const field = (id: string, more: object = {}) => ({ id, instruction: ` X ${id} `, name: "X", kind: "custom", ...more });
const full = (): Document => ({
  section: { header: [para("h", [["page", { fieldId: "inHeader" }]])] },
  blocks: [
    para("a", [["Text"], ["1", { footnoteRef: "n" }], ["i", { endnoteRef: "e" }], ["yes", { fieldId: "if" }], ["name", { sdtPath: ["outer", "inner"] }]]),
    para("b", [["Figure 1"]], { style: { tocEntry: { targetId: "", level: 1, tocId: "figures" } }, sdtPath: ["block"] }),
    para("c", [["stays", { fieldId: "kept" }]]),
  ],
  footnotes: { n: [para("np", [["a note with a date", { fieldId: "inNote" }]])], old: [para("op", [["gone"]])] },
  endnotes: { e: [para("ep", [["at the end"]])] },
  fields: { inHeader: field("inHeader"), if: field("if", { spec: { type: "IF", trueRuns: [{ text: "yes", style: { fieldId: "nested" } }] } }), nested: field("nested"), inNote: field("inNote"), kept: field("kept"), lost: field("lost") },
  sdts: { outer: { type: "richText" }, inner: { type: "plainText" }, block: { type: "richText" }, lost: { type: "date" } },
  tocs: { figures: { instruction: " TOC \\c Figure " }, lost: { instruction: " TOC \\c Lost " } },
}) as unknown as Document;
const ids = (d: Document) => Object.fromEntries((["footnotes", "endnotes", "fields", "sdts", "tocs"] as const).map((k) => [k, Object.keys(d[k] ?? {}).sort()]));
/** Apply edits as an editor does, and give what undoes them. */
const edit = (doc: Document, ops: Op[]): { doc: Document; undo: Op[] } => {
  const undo: Op[] = [];
  for (const op of ops) {
    const res = tryApplyEdit(doc, op)!;
    undo.unshift(res.inverse);
    doc = res.doc;
  }
  return { doc, undo };
};

describe("definitions that nothing points to", () => {
  it("are left out, and no others", () => {
    expect(ids(withoutLeftovers(full()))).toEqual({
      footnotes: ["n"], endnotes: ["e"], fields: ["if", "inHeader", "inNote", "kept", "nested"], sdts: ["block", "inner", "outer"], tocs: ["figures"],
    });
    const plain = { section: {}, blocks: [para("a", [["x"]])] } as unknown as Document;
    expect(withoutLeftovers(plain)).toBe(plain);
  });

  it("stay when a suggestion can bring them back", () => {
    const doc = full();
    const inverse: Op = { type: "insertBlock", index: 0, block: para("z", [["x", { footnoteRef: "old" }]]) };
    expect(ids(withoutLeftovers(doc, [{ structural: { inverse } }])).footnotes).toEqual(["n", "old"]);
  });

  it("are told apart however far notes lead to notes", () => {
    const n = 20_000;
    const footnotes = Object.fromEntries(Array.from({ length: n }, (_, i) => [`n${i}`, [para(`p${i}`, [["more", { footnoteRef: `n${i + 1}` }]])]]));
    const doc = { section: {}, blocks: [para("a", [["1", { footnoteRef: "n1" }]])], footnotes } as unknown as Document;
    expect(Object.keys(withoutLeftovers(doc).footnotes!)).toHaveLength(n - 1);
    const all = definitionOps({ ...doc, blocks: [] }, [{ type: "insertBlock", index: 0, block: doc.blocks[0]! }]);
    expect(all).toHaveLength(n - 1);
  });

  it("don't hide behind names that every object has", () => {
    const doc = { ...full(), blocks: [para("a", [["x", { fieldId: "constructor", footnoteRef: "__proto__" }]])] };
    expect(definitionOps({ ...doc, blocks: [] }, doc.blocks)).toEqual([]);
    expect(ids(withoutLeftovers(doc)).footnotes).toEqual([]);
  });
});

describe("an edit that brings text back", () => {
  it.each<[string, Op[]]>([
    ["part of a paragraph", [{ type: "deleteRange", blockId: "a", start: 0, end: 13 }]],
    ["whole paragraphs", [{ type: "removeBlock", blockId: "a" }, { type: "removeBlock", blockId: "b" }]],
    ["new runs in the place of old ones", [{ type: "setRuns", blockId: "a", runs: [{ text: "new", style: {} }] as never }]],
  ])("brings along what it points to: %s", (_what, ops) => {
    const before = full();
    const { doc, undo } = edit(before, ops);
    const change = [...definitionOps(doc, undo), ...undo];
    // Somebody who opened the document in between, and was not told what had been in it.
    const theirs = applyOps(withoutLeftovers(doc), change);
    expect(ids(withoutLeftovers(theirs))).toEqual(ids(withoutLeftovers(before)));
    expect(theirs.footnotes?.n).toEqual(before.footnotes!.n);
    expect(theirs.footnotes).not.toHaveProperty("old");
    // For those who had it all, nothing else changes.
    expect(applyOps(doc, change)).toEqual(applyOps(doc, undo));
  });

  it("leaves alone what is in use elsewhere, since somebody may have changed it", () => {
    const doc = full();
    expect(definitionOps(doc, [{ type: "insertRuns", at: { blockId: "c", offset: 0 }, runs: [{ text: "stays", style: { fieldId: "kept" } }] }])).toEqual([]);
    expect(definitionOps(doc, [{ type: "insertText", at: { blockId: "c", offset: 0 }, text: "x" }, undefined])).toEqual([]);
  });
});

describe("the sources that citations cite", () => {
  const cite = (id: string, ...tags: string[]) => ({ id, name: "CITATION", kind: "builtin", instruction: ` CITATION ${tags[0]} `, spec: { type: "CITATION", items: tags.map((tag) => ({ tag })) } });
  const source = (tag: string, year = "2020") => ({ tag, type: "book", title: `Book ${tag}`, author: [{ family: `Doe${tag}`, given: "Ann" }], year, ...(tag === "N" ? {} : { withCitation: true }) });
  const list = (all: boolean) => ({ kind: "custom", id: "list", revision: 0, customType: BIBLIOGRAPHY_BLOCK, data: all ? { all: true } : {} });
  /** "a" cites A, "b" cites B and C in a note. D and E were cited by "gone", as was N, but
   *  somebody added N to the sources. */
  const citing = (all = false): Document => ({
    section: {},
    blocks: [para("a", [["Text "], ["(A)", { fieldId: "a" }]]), para("b", [["More"], ["1", { footnoteRef: "n" }]]), list(all), { ...list(false), id: "other", customType: "map" }],
    footnotes: { n: [para("np", [["(B)", { fieldId: "b" }]])] },
    fields: { a: cite("a", "A"), b: cite("b", "B", "C"), gone: cite("gone", "A", "D", "E", "N") },
    sources: Object.fromEntries(["A", "B", "C", "D", "E", "N"].map((t) => [t, source(t)])),
  }) as unknown as Document;
  const shown = (d: Document) => displayDocument(d).doc.blocks.map((b) => (b.kind === "paragraph" ? b.runs.map((r) => r.text).join("") : b.kind));
  const tags = (d: Document) => Object.keys(d.sources ?? {}).sort();
  const setSources = (ops: Op[]) => ops.flatMap((op) => (op.type === "setSource" ? [op.tag] : []));

  it("go when they came with a citation and nothing cites them, and what is shown stays the same", () => {
    const [doc, less] = [citing(), withoutLeftovers(citing())];
    expect([tags(less), Object.keys(less.fields!)]).toEqual([["A", "B", "C", "N"], ["a", "b"]]);
    expect(shown(doc)[0]).toBe("Text (DoeA, 2020)");
    expect(shown(less)).toEqual(shown(doc));
    const { N: _, ...cited } = doc.sources!;
    expect(withoutLeftovers({ ...doc, blocks: [para("x", [["x"]])], sources: cited })).not.toHaveProperty("sources");
    expect(tags(withoutLeftovers(doc, undefined, true))).toEqual(tags(doc));
    // A citation that was changed to another source.
    expect(tags(withoutLeftovers({ ...doc, fields: { ...doc.fields, b: cite("b", "B") as never } }))).toEqual(["A", "B", "N"]);
  });

  it("all stay when the list of sources lists them all", () => {
    expect(tags(withoutLeftovers(citing(true)))).toEqual(["A", "B", "C", "D", "E", "N"]);
  });

  it.each<[string, Op]>([
    ["a paragraph with a citation", { type: "insertBlock", index: 0, block: para("x", [["(D)", { fieldId: "gone" }]]) }],
  ])("stay when rejecting a suggestion can bring back what needs them: %s", (_what, inverse) => {
    const doc = citing();
    const given = withoutLeftovers(doc, [{ id: "s", kind: "structural", structural: { op: { type: "removeBlock", blockId: "x" }, inverse, blockId: "a" } }]);
    expect(tags(given)).toEqual(["A", "B", "C", "D", "E", "N"]);
    expect(shown(applyOps(given, [inverse]))).toEqual(shown(applyOps(doc, [inverse])));
  });

  it("don't come with a suggestion of a list of them all, but with the list itself", () => {
    const doc = citing();
    const inverse = { type: "insertBlock", index: 0, block: { ...list(true), id: "second" } } as unknown as Op;
    const given = withoutLeftovers(doc, [{ id: "s", kind: "structural", structural: { op: { type: "removeBlock", blockId: "x" }, inverse, blockId: "a" } }]);
    expect(tags(given)).toEqual(["A", "B", "C", "N"]);
    expect(shown(applyOps(given, [...definitionOps(doc, [inverse]), inverse]))).toEqual(shown(applyOps(doc, [inverse])));
  });

  it("don't undo a correction of them when they come along", () => {
    const doc = citing();
    const cites: Op[] = [{ type: "setField", id: "b", def: cite("b", "D") as never }];
    const [along] = definitionOps(doc, cites) as [Op];
    const correct: Op = { type: "setSource", tag: "D", source: source("D", "1998") as never };
    const remove: Op = { type: "setSource", tag: "D", source: null };
    const year = (d: Document) => d.sources?.["D"]?.year;
    for (const [first, second, expected] of [[along, correct, "1998"], [correct, along, "1998"], [along, remove, undefined], [remove, along, "2020"]] as const) {
      const one = applyOps(applyOps(doc, [first]), transformOp(second, first, "right"));
      const other = applyOps(applyOps(doc, [second]), transformOp(first, second, "left"));
      expect([year(one), year(other)]).toEqual([expected, expected]);
    }
    const undone = applyOp(doc, along);
    expect(applyOps(undone.doc, [undone.inverse])).toEqual(doc);
  });

  it("come back with their citation", () => {
    const before = citing();
    const { doc, undo } = edit(before, [{ type: "deleteRange", blockId: "a", start: 5, end: 8 }]);
    const given = withoutLeftovers(doc);
    expect(tags(given)).toEqual(["B", "C", "N"]);
    const theirs = applyOps(given, [...definitionOps(doc, undo), ...undo]);
    expect(tags(theirs)).toEqual(["A", "B", "C", "N"]);
    expect(shown(theirs)).toEqual(shown(before));
  });

  it.each<[string, Op[], string[]]>([
    ["a new citation", [{ type: "setField", id: "new", def: cite("new", "D") as never }, { type: "insertRuns", at: { blockId: "a", offset: 0 }, runs: [{ text: "(D)", style: { fieldId: "new" } as never }] }], ["D"]],
    ["another source for a citation", [{ type: "setField", id: "b", def: cite("b", "B", "E") as never }], ["E"]],
    ["a list that lists them all", [{ type: "setCustomBlockData", blockId: "list", data: { all: true } }], ["D", "E"]],
    ["a second list", [{ type: "insertBlock", index: 0, block: { ...list(true), id: "second" } as never }], ["D", "E"]],
    // Everybody has it, and somebody may be changing it.
    ["a source that was added for itself", [{ type: "setField", id: "a", def: cite("a", "N") as never }], []],
    // Merging sources changes deleted citations as well, for undo. They stay unseen.
    ["a deleted citation, changed", [{ type: "setField", id: "gone", def: cite("gone", "B", "E") as never }], []],
    ["another block's data", [{ type: "setCustomBlockData", blockId: "other", data: { all: true } }], []],
    ["typing", [{ type: "insertText", at: { blockId: "a", offset: 6 }, text: "x" }], []],
  ])("come along when an edit is the first to need them: %s", (_what, ops, expected) => {
    const doc = citing();
    const change = [...definitionOps(doc, ops), ...ops];
    expect(setSources(change)).toEqual(expected);
    expect(shown(applyOps(withoutLeftovers(doc), change))).toEqual(shown(applyOps(doc, ops)));
  });
});
