import { describe, expect, it } from "vitest";
import {
  acceptSuggestion, applyOp, applyOps, blankDocument, blockById, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, definitionOps, displayDocument, emptyReview, paragraphsOf, resolveSections, textOfRuns, withoutLeftovers,
  type Block, type CitationItem, type CitationStyleId, type Document, type FieldDef, type Op, type Paragraph, type Run, type Source,
} from "@cw/shared";
import { rangeToClipboard } from "../input/clipboard";
import { readPasted } from "../input/pasteHtml";
import { dom } from "../input/test-dom";
import { intercept } from "../review/intercept";
import {
  addSourcesCmd, bibliographyOf, citationAtPosition, citationCounts, editCitationCmd, editSourceCmd, insertBibliographyCmd,
  insertCitationCmd, mergeSourcesCmd, outsideCitations, previewCitation, removeCitationCmd, removeSourcesCmd, setBibliographyCmd, setCitationStyleCmd,
  suggestCitationCmd, withStyle,
} from "./citations";
import { deleteBackward, deleteForward, insertText, splitParagraph } from "./commands";
import { insertPasted } from "./paste";
import { setRangeGeometryOps } from "./sectionOps";
import type { Command, EditorState } from "./state";

const source = (tag: string, more: Partial<Source> = {}): Source => ({ tag, type: "book", title: `On ${tag}`, author: [{ family: tag, given: "Ann" }], year: "2020", ...more });
const run = (text: string): Run => ({ text, style: { ...DEFAULT_CHAR_STYLE } });
const para = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [run(text)], style: { ...DEFAULT_PARA_STYLE } });
const at = (blockId: string, offset: number) => ({ anchor: { blockId, offset }, focus: { blockId, offset } });

/** Runs commands one after another, as an editor does, and can take each back. */
class Bench {
  state: EditorState;
  undos: { ops: Op[]; selection: EditorState["selection"] }[] = [];
  constructor(blocks: Block[], tags: string[], style: CitationStyleId = "ieee", more: Partial<Document> = {}) {
    const doc = { ...blankDocument(), blocks, sources: Object.fromEntries(tags.map((t) => [t, source(t)])), citationSettings: { style }, ...more };
    this.state = { doc, selection: at(blocks[0]!.id, 0) };
  }
  at(blockId: string, offset: number): this {
    this.state = { ...this.state, selection: at(blockId, offset) };
    return this;
  }
  run(cmd: Command): this {
    const trn = cmd(this.state);
    if (!trn) throw new Error("the command did nothing");
    let doc = this.state.doc;
    const ops: Op[] = [];
    for (const op of trn.ops) {
      const r = applyOp(doc, op);
      doc = r.doc;
      ops.unshift(r.inverse);
    }
    this.undos.push({ ops, selection: this.state.selection });
    this.state = { ...this.state, doc, selection: trn.selectionAfter };
    return this;
  }
  undo(): this {
    const u = this.undos.pop()!;
    this.state = { ...this.state, doc: u.ops.reduce((d, op) => applyOp(d, op).doc, this.state.doc), selection: u.selection };
    return this;
  }
  get shown(): string[] {
    const doc = displayDocument(this.state.doc).doc;
    return doc.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind));
  }
  get caret(): number {
    return this.state.selection!.focus.offset;
  }
}
const cites = (...tags: string[]): CitationItem[] => tags.map((tag) => ({ tag }));

describe("citing", () => {
  it("puts a citation at the caret, and numbers it by its place", () => {
    const b = new Bench([para("p", "One two.")], ["A", "B"]);
    b.at("p", 7).run(insertCitationCmd(cites("A")));
    expect(b.shown).toEqual(["One two[1]."]);
    b.at("p", 3).run(insertCitationCmd(cites("B")));
    expect(b.shown).toEqual(["One[1] two[2]."]);
    // The text that was there is not rewritten.
    expect(textOfRuns((b.state.doc.blocks[0] as Paragraph).runs)).toBe("One[1] two[1].");
    b.undo();
    expect(b.shown).toEqual(["One two[1]."]);
    b.undo();
    expect(b.shown).toEqual(["One two."]);
    expect(b.state.doc.fields ?? {}).toEqual({});
  });

  it("brings a source along, and finds it if the document has it under another name", () => {
    const b = new Bench([para("p", "x")], ["A"], "apa");
    b.at("p", 1).run(insertCitationCmd(cites("lib1"), [source("lib1", { title: "On A", author: [{ family: "A", given: "Ann" }] })]));
    expect(Object.keys(b.state.doc.sources!)).toEqual(["A"]);
    b.run(insertCitationCmd(cites("A"), [source("A", { title: "Another work" })]));
    expect(Object.keys(b.state.doc.sources!)).toEqual(["A", "A-2"]);
    expect(b.shown).toEqual(["x(A, 2020b)(A, 2020a)"]);
    b.undo();
    expect(Object.keys(b.state.doc.sources!)).toEqual(["A"]);
  });

  it("works in a footnote", () => {
    const b = new Bench([{ ...para("p", "x"), runs: [run("x"), { text: "1", style: { ...DEFAULT_CHAR_STYLE, footnoteRef: "n" } }] }], ["A"], "apa", { footnotes: { n: [para("note", "See .")] } });
    b.at("note", 4).run(insertCitationCmd(cites("A")));
    expect(textOfRuns(displayDocument(b.state.doc).doc.footnotes!["n"]![0]!.runs)).toBe("See (A, 2020).");
  });

  it("is edited and removed as one", () => {
    const b = new Bench([para("p", "x.")], ["A", "B"], "apa");
    b.at("p", 1).run(insertCitationCmd(cites("A")));
    const c = citationAtPosition(b.state.doc, { blockId: "p", offset: 1 })!;
    expect(c).toMatchObject({ start: 1, end: 10 });
    b.run(editCitationCmd(c.fieldId, [{ tag: "A", suppressAuthor: true, locator: "5" }, { tag: "B" }]));
    expect(b.shown).toEqual(["x(2020, p. 5; B, 2020)."]);
    b.run(removeCitationCmd(c.fieldId));
    expect(b.shown).toEqual(["x."]);
    b.undo().undo();
    expect(b.shown).toEqual(["x(A, 2020)."]);
  });

  it("goes after selected text, and leaves it", () => {
    const b = new Bench([para("p", "One two.")], ["A"]);
    b.state = { ...b.state, selection: { anchor: { blockId: "p", offset: 7 }, focus: { blockId: "p", offset: 4 } } };
    b.run(insertCitationCmd(cites("A")));
    expect(b.shown).toEqual(["One two[1]."]);
  });

  it("is changed by a suggestion as a new one in the place of the old", () => {
    const b = new Bench([para("p", "x.")], ["A", "B"]);
    b.at("p", 1).run(insertCitationCmd(cites("A")));
    const { fieldId } = citationAtPosition(b.state.doc, { blockId: "p", offset: 1 })!;
    const change = suggestCitationCmd(fieldId, cites("B"))(b.state)!;
    expect(change.ops.map((op) => op.type)).toEqual(["setField", "insertRuns", "deleteRange"]);
    b.run(suggestCitationCmd(fieldId, cites("B")));
    expect(b.shown).toEqual(["x[1]."]);
    expect(citationAtPosition(b.state.doc, { blockId: "p", offset: 1 })!.fieldId).not.toBe(fieldId);
  });

  it("can be seen before it is there, with the number it will have", () => {
    const b = new Bench([para("p", "One two.")], ["A", "B"]);
    b.at("p", 7).run(insertCitationCmd(cites("A")));
    b.at("p", 3);
    expect(previewCitation(b.state, undefined, cites("B", "A"), [])).toBe("[1], [2]");
    expect(b.shown).toEqual(["One two[1]."]);
    expect(previewCitation({ ...b.state, selection: null }, undefined, cites("A"), [])).toBeNull();
  });

  it("brings the host's style to a document that has none, and undo takes both", () => {
    const b = new Bench([para("p", "x")], []);
    b.state = { ...b.state, doc: { ...b.state.doc, citationSettings: undefined as never } };
    b.at("p", 1).run(withStyle(insertCitationCmd(cites("A"), [source("A")]), "harvard"));
    expect(b.state.doc.citationSettings).toEqual({ style: "harvard" });
    b.undo();
    expect(b.state.doc.citationSettings).toBeUndefined();
    expect(b.shown).toEqual(["x"]);
  });

  it("is deleted in one go, from either side", () => {
    const b = new Bench([para("p", "x.")], ["A"], "apa");
    b.at("p", 1).run(insertCitationCmd(cites("A")));
    b.run(deleteBackward());
    expect(b.shown).toEqual(["x."]);
    b.undo();
    b.at("p", 1).run(deleteForward());
    expect(b.shown).toEqual(["x."]);
    expect(b.caret).toBe(1);
  });

  it("doesn't take in what is typed beside it", () => {
    const b = new Bench([para("p", "")], ["A"], "apa");
    b.at("p", 0).run(insertCitationCmd(cites("A"))).run(insertText(" says"));
    b.at("p", 0).run(insertText("So "));
    expect(b.shown).toEqual(["So (A, 2020) says"]);
    b.at("p", 3 + "(A, 2020)".length).run(splitParagraph());
    expect(b.shown).toEqual(["So (A, 2020)", " says"]);
  });

  it("keeps the caret and selections outside", () => {
    const b = new Bench([para("p", "ab")], ["A"], "apa");
    b.at("p", 1).run(insertCitationCmd(cites("A")));
    const { doc } = b.state;
    const move = (from: number, to: number): number => outsideCitations(doc, at("p", to), { blockId: "p", offset: from }).focus.offset;
    expect(move(1, 2)).toBe(10);
    expect(move(10, 9)).toBe(1);
    expect(move(0, 3)).toBe(1);
    expect(move(0, 8)).toBe(10);
    expect(move(0, 1)).toBe(1);
    expect(outsideCitations(doc, { anchor: { blockId: "p", offset: 0 }, focus: { blockId: "p", offset: 7 } }, null)).toMatchObject({ anchor: { offset: 0 }, focus: { offset: 10 } });
  });
});

describe("the list of sources", () => {
  it("comes with a heading and follows the citations", () => {
    const b = new Bench([para("p", "Text")], ["A", "B", "C"]);
    b.at("p", 4).run(insertCitationCmd(cites("B"))).run(insertBibliographyCmd());
    expect(b.shown).toEqual(["Text[1]", "References", "[1]\tA. B, On B, 2020.", ""]);
    expect(blockById(b.state.doc, b.state.doc.blocks[1]!.id)!.style.namedStyle).toBe("Heading1");
    expect(b.state.doc.stylesheet!.styles.some((s) => s.id === "Bibliography")).toBe(true);
    b.at("p", 0).run(insertCitationCmd(cites("A")));
    expect(b.shown.slice(0, 4)).toEqual(["[1]Text[2]", "References", "[1]\tA. A, On A, 2020.", "[2]\tA. B, On B, 2020."]);
    b.run(setBibliographyCmd(bibliographyOf(b.state.doc)!.id, true));
    expect(b.shown).toContain("[3]\tA. C, On C, 2020.");
    b.run(removeCitationCmd(citationAtPosition(b.state.doc, { blockId: "p", offset: 0 })!.fieldId));
    expect(b.shown[2]).toBe("[1]\tA. B, On B, 2020.");
  });

  it("is in the language of the document", () => {
    const b = new Bench([para("p", "Як показано у праці")], ["A"], "dstu");
    b.at("p", 19).run(insertCitationCmd(cites("A"))).run(insertBibliographyCmd());
    expect(b.shown[1]).toBe("Список використаних джерел");
  });

  it("goes with another style in one step, and so does its heading unless it was changed", () => {
    const b = new Bench([para("p", "x")], ["A"], "apa");
    b.at("p", 1).run(insertCitationCmd(cites("A"))).run(insertBibliographyCmd()).run(setCitationStyleCmd("mla"));
    expect(b.shown).toEqual(["x(A)", "Works Cited", expect.stringContaining("A, Ann. On A."), ""]);
    b.undo();
    expect(b.shown.slice(0, 2)).toEqual(["x(A, 2020)", "References"]);
    b.at(b.state.doc.blocks[1]!.id, 0).run(insertText("My ")).run(setCitationStyleCmd("mla"));
    expect(b.shown[1]).toBe("My References");
  });
});

describe("sources", () => {
  it("are added once, each under a tag of its own", () => {
    const b = new Bench([para("p", "x")], ["A"]);
    b.run(addSourcesCmd([source("A"), source("A", { title: "Other" }), source("", { title: "Third", author: [{ family: "Lee" }], year: "2019" })]));
    expect(Object.keys(b.state.doc.sources!)).toEqual(["A", "A-2", "Lee2019"]);
  });

  it("don't take the tag of one that others have, in a document that is shared", () => {
    const [mine, theirs] = [source("", { title: "Mine" }), source("", { title: "Theirs" })].map((s) => {
      const b = new Bench([para("p", "x")], [], "apa");
      b.state = { ...b.state, shared: true };
      b.at("p", 1).run(insertCitationCmd(cites(""), [s]));
      const [tag] = Object.keys(b.state.doc.sources!);
      expect(citationCounts(b.state.doc)).toEqual(new Map([[tag, 1]]));
      b.run(addSourcesCmd([source("", { title: "Third" })]));
      expect(Object.keys(b.state.doc.sources!)).toHaveLength(2);
      return tag;
    });
    expect(mine).not.toBe(theirs);
  });

  it("can change their tag, and citations follow", () => {
    const b = new Bench([para("p", "x")], ["A"], "apa");
    b.at("p", 1).run(insertCitationCmd(cites("A"))).run(editSourceCmd("A", source("Renamed", { year: "1999" })));
    expect(b.shown).toEqual(["x(Renamed, 1999)"]);
    expect(citationCounts(b.state.doc)).toEqual(new Map([["Renamed", 1]]));
    b.undo();
    expect(b.shown).toEqual(["x(A, 2020)"]);
  });

  it("leave their citations as they read when they are deleted", () => {
    const b = new Bench([para("p", "xy")], ["A", "B"]);
    b.at("p", 2).run(insertCitationCmd(cites("B"))).at("p", 1).run(insertCitationCmd(cites("A")));
    expect(b.shown).toEqual(["x[1]y[2]"]);
    b.run(removeSourcesCmd(["B"]));
    expect(b.shown).toEqual(["x[1]y[2]"]);
    b.undo();
    expect(Object.keys(b.state.doc.sources!)).toEqual(["A", "B"]);
  });

  it("stay for everybody while the deletion of their citation is only suggested", () => {
    const b = new Bench([para("p", "x")], ["A"], "apa");
    b.at("p", 1).run(insertCitationCmd(cites("A")));
    const { doc } = b.state;
    const [id] = Object.keys(doc.fields!);
    const { core, reviewOps } = intercept(removeCitationCmd(id!)(b.state)!, emptyReview("d", 0), doc, { id: "u", firstName: "Ann", lastName: "" }, 1);
    const suggestions = reviewOps.flatMap((op) => (op.type === "addSuggestion" ? [op.s] : []));
    expect([core.ops, suggestions.map((s) => s.kind)]).toEqual([[], ["delete"]]);
    expect(withoutLeftovers(doc, suggestions).sources).toEqual(doc.sources);

    b.run(() => ({ ops: acceptSuggestion(doc, { ...emptyReview("d", 0), suggestions }, suggestions[0]!.id)!.ops, selection: null, selectionAfter: null, origin: "command" }) as never);
    const given = withoutLeftovers(b.state.doc);
    expect(given).not.toHaveProperty("sources");
    const back = b.undos.at(-1)!.ops;
    expect(applyOps(given, [...definitionOps(b.state.doc, back), ...back]).sources).toEqual(doc.sources);
  });

  it("are merged with their citations", () => {
    const b = new Bench([para("p", "x")], ["A", "B"], "apa");
    b.at("p", 1).run(insertCitationCmd(cites("A", "B")));
    b.run(mergeSourcesCmd([["A", "B"]], [source("A", { publisher: "North" })]));
    expect(b.shown).toEqual(["x(A, 2020)"]);
    expect(Object.keys(b.state.doc.sources!)).toEqual(["A"]);
  });
});

describe("copying citations", () => {
  const copy = (b: Bench, from: number, to: number, last = "p") => {
    const { html, text } = rangeToClipboard(b.state.doc, paragraphsOf(b.state.doc), { blockId: "p", offset: from }, { blockId: last, offset: to });
    return { html, text, pasted: readPasted(dom(html), html)! };
  };

  it("copies what they say, and brings the sources into another document", () => {
    const b = new Bench([para("p", "xy")], ["A", "B"]);
    b.at("p", 2).run(insertCitationCmd(cites("B"))).at("p", 1).run(insertCitationCmd(cites("A")));
    const one = copy(b, 4, 8);
    expect(one.text).toBe("y[2]");

    // Which has another source of that name.
    const other = new Bench([para("q", "")], [], "apa", { sources: { B: source("B", { title: "Something else" }) } });
    other.run(insertPasted(one.pasted));
    expect(Object.keys(other.state.doc.sources!)).toEqual(["B", "B-2"]);
    expect(other.shown).toEqual(["y(B, 2020)"]);
    other.undo();
    expect(Object.keys(other.state.doc.sources!)).toEqual(["B"]);

    // In the same one it is the same source, and a citation of its own.
    b.at("p", 0).run(insertPasted(one.pasted));
    expect(b.shown).toEqual(["y[1]x[2]y[1]"]);
    expect(Object.keys(b.state.doc.sources!)).toEqual(["A", "B"]);
    expect(citationCounts(b.state.doc).get("B")).toBe(2);
  });

  it("copies a list of sources as text for others, and as a list for this editor", () => {
    const b = new Bench([para("p", "Text")], ["A", "B"]);
    b.at("p", 4).run(insertCitationCmd(cites("B"))).run(insertBibliographyCmd());
    const all = copy(b, 0, 0, b.state.doc.blocks.at(-1)!.id);
    expect(all.text).toBe("Text[1]\nReferences\n[1]\tA. B, On B, 2020.\n");
    expect(all.html).toContain("On B");
    const other = new Bench([para("q", "Cited "), para("r", "")], ["A"]);
    other.at("q", 6).run(insertCitationCmd(cites("A"))).at("r", 0).run(insertPasted(all.pasted));
    expect(other.shown.slice(0, 5)).toEqual(["Cited [1]", "Text[2]", "References", "[1]\tA. A, On A, 2020.", "[2]\tA. B, On B, 2020."]);
  });

  it("copies the citations of other programs, each as a field of its own", () => {
    const def = (id: string, instruction: string, data?: string[]): FieldDef => ({ id, instruction, name: "ADDIN", kind: "builtin", ...(data ? { data } : {}) });
    const fields = { z: def("z", ' ADDIN ZOTERO_ITEM CSL_CITATION {"citationID":"a|<b>"} '), e: def("e", " ADDIN EN.CITE { ADDIN EN.CITE.DATA }", ["AA==", "BB=="]), d: def("d", " DDEAUTO cmd ") };
    const cited = (id: string, text: string): Run => ({ text, style: { ...DEFAULT_CHAR_STYLE, fieldId: id } });
    const bench = (): Bench => new Bench([{ ...para("p", ""), runs: [run("See "), cited("z", "(Ray)"), run(" and "), cited("e", "(Sun)"), cited("d", "!")] }, para("q", "")], [], "apa", { fields });
    const b = bench();
    const all = copy(b, 0, 20);
    b.at("q", 0).run(insertPasted(all.pasted));
    const pasted = (doc: Document): (FieldDef | undefined)[] => (doc.blocks[1] as Paragraph).runs.filter((r) => r.style.fieldId).map((r) => doc.fields![r.style.fieldId!]);
    expect(b.shown[1]).toBe("See (Ray) and (Sun)!");
    const [z, e, ...more] = pasted(b.state.doc);
    expect(more).toEqual([]);
    expect([z, e]).toEqual([{ ...fields.z, id: z!.id }, { ...fields.e, id: e!.id }]);
    expect([z!.id, e!.id]).not.toContain("z");
    // What EndNote keeps besides doesn't come along, and without it the field would be nothing.
    const other = new Bench([para("p", ""), para("q", "")], []);
    other.at("q", 0).run(insertPasted(all.pasted));
    expect(pasted(other.state.doc).map((f) => f!.instruction)).toEqual([fields.z.instruction]);
  });

  it("takes nothing from a clipboard that isn't a source", () => {
    const html = '<p><span data-cw-field="f| CITATION A " data-cw-sources="[{&quot;tag&quot;:1},7]">[1]</span><span data-cw-field="g| CITATION B " data-cw-sources="{">[2]</span></p>';
    const pasted = readPasted(dom(html), html)!;
    expect(pasted.sources).toBeUndefined();
    const b = new Bench([para("p", "")], []);
    b.run(insertPasted(pasted));
    expect(b.shown).toEqual(["[1][2]"]);
  });
});

describe("a server that doesn't know sources yet", () => {
  it("is only sent what it knows: a pasted citation becomes text", () => {
    const from = new Bench([para("a", "See ")], ["Zed"], "apa").at("a", 4).run(insertCitationCmd([{ tag: "Zed" }]));
    const { html } = rangeToClipboard(from.state.doc, paragraphsOf(from.state.doc), { blockId: "a", offset: 0 }, { blockId: "a", offset: from.caret });
    const to = new Bench([para("b", "")], [], "apa", { sources: {} });
    const change = insertPasted(readPasted(dom(html), html)!, { citations: false })(to.state)!;
    expect(change.ops.map((op) => op.type)).not.toContain("setSource");
    expect(change.ops.map((op) => op.type)).not.toContain("setField");
    expect(to.run(() => change).shown[0]).toBe("See (Zed, 2020)");
  });
});

describe("a list of sources and the sections", () => {
  const ends = (p: Paragraph): Paragraph => ({ ...p, style: { ...p.style, sectionBreak: { type: "continuous", props: { columns: { count: 2, gapPx: 24 } } } } });
  const breaks = (b: Bench): (string | undefined)[] => b.state.doc.blocks.map((x) => (x.kind === "paragraph" ? x.style.sectionBreak?.type : undefined));

  it("stays in the section that the caret is in, also in its last paragraph", () => {
    const b = new Bench([ends(para("p", "Text")), para("q", "Next")], ["A"]);
    b.at("p", 4).run(insertBibliographyCmd());
    expect(b.state.doc.blocks.map((x) => x.kind)).toEqual(["paragraph", "paragraph", "custom", "paragraph", "paragraph"]);
    expect(breaks(b)).toEqual([undefined, undefined, undefined, "continuous", undefined]);
    b.undo();
    expect(breaks(b)).toEqual(["continuous", undefined]);
    // An empty last paragraph stays after it.
    const e = new Bench([para("p", "Text"), ends(para("e", "")), para("q", "Next")], ["A"]);
    e.at("e", 0).run(insertBibliographyCmd());
    expect(breaks(e)).toEqual([undefined, undefined, undefined, "continuous", undefined]);
  });

  it("can be put in columns", () => {
    const b = new Bench([para("p", "Text"), para("q", "Next")], ["A"]);
    b.at("p", 4).run(insertBibliographyCmd());
    const { doc } = b.state;
    const at = doc.blocks.findIndex((x) => x.kind === "custom");
    b.run(() => ({ ops: setRangeGeometryOps(doc, at, at, () => ({ columns: { count: 2, gapPx: 24 } })), selectionAfter: null, origin: "command" }));
    const sections = resolveSections(b.state.doc);
    const now = b.state.doc.blocks.findIndex((x) => x.kind === "custom");
    const own = sections.find((s) => now >= s.startBlock && now <= s.endBlock)!;
    expect(own.props.columns?.count).toBe(2);
    expect(sections.filter((s) => s.props.columns?.count === 2)).toHaveLength(1);
  });
});
