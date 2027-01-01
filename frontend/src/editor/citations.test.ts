import { describe, expect, it } from "vitest";
import {
  acceptSuggestion, applyOp, applyOps, blankDocument, blockById, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, definitionOps, displayDocument, emptyReview, listMarkers, makeDefaultStylesheet, paragraphsOf, resolveSections, textOfRuns, withoutLeftovers,
  type Block, type CitationItem, type CitationStyleId, type Document, type FieldDef, type Op, type Paragraph, type Run, type Source,
} from "@cw/shared";
import { rangeToClipboard } from "../input/clipboard";
import { readPasted } from "../input/pasteHtml";
import { dom } from "../input/test-dom";
import { intercept } from "../review/intercept";
import {
  addSourceOps, addSourcesCmd, bibliographyOf, citationAtPosition, citationCounts, citationsWithoutSource, citeInsteadCmd, editCitationCmd, editSourceCmd, insertBibliographyCmd,
  insertCitationCmd, citingNow, keepingCited, mergeSourcesCmd, onlyOwnEdits, missingSources, outsideCitations, previewCitation, removeCitationCmd, removeSourcesCmd, setBibliographyCmd, setCitationOrderCmd, setCitationStyleCmd,
  suggestCitationCmd, withStyle,
} from "./citations";
import { deleteBackward, deleteForward, insertText, splitParagraph } from "./commands";
import { insertPasted } from "./paste";
import { setHeadingNumberingCmd } from "./referenceCommands";
import { UndoManager } from "./undo";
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

  it("has a heading that isn't numbered like a chapter, whichever comes first", () => {
    const headings = (b: Bench): string[] => {
      const marks = listMarkers(b.state.doc);
      return b.state.doc.blocks.flatMap((x) => (x.kind === "paragraph" && x.style.namedStyle === "Heading1" ? [`${marks.get(x.id) ?? ""} ${textOfRuns(x.runs)}`.trim()] : []));
    };
    const start = (): Bench => new Bench([{ ...para("h", "Aims"), style: { ...DEFAULT_PARA_STYLE, namedStyle: "Heading1" } }, para("p", "Text")], ["A"], "ieee", { stylesheet: makeDefaultStylesheet() });
    const before = start().run(setHeadingNumberingCmd("decimal")).at("p", 4).run(insertBibliographyCmd());
    expect(headings(before)).toEqual(["1 Aims", "References"]);
    const after = start().at("p", 4).run(insertBibliographyCmd()).run(setHeadingNumberingCmd("decimal"));
    expect(headings(after)).toEqual(["1 Aims", "References"]);
    expect(headings(after.run(setHeadingNumberingCmd("chapter")))).toEqual(["Chapter 1 Aims", "References"]);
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

describe("numbers by the alphabet", () => {
  const list: Block = { kind: "custom", id: "bib", revision: 0, customType: "wordcanvas:bibliography", data: {} };
  const bench = (): Bench => {
    const b = new Bench([para("p", "x"), list], ["Їжак", "Ґудзь", "Гущак"]);
    for (const tag of ["Їжак", "Ґудзь", "Гущак"]) b.at("p", textOfRuns((b.state.doc.blocks[0] as Paragraph).runs).length).run(insertCitationCmd(cites(tag)));
    return b;
  };
  const cited = ["x[1][2][3]", "[1]\tA. Їжак", "[2]\tA. Ґудзь", "[3]\tA. Гущак"];
  const sorted = ["x[3][2][1]", "[1]\tA. Гущак", "[2]\tA. Ґудзь", "[3]\tA. Їжак"];
  const shown = (b: Bench): string[] => b.shown.map((t) => t.split(",")[0]!);

  it("is off at first, goes on in one step and can be undone", () => {
    const b = bench();
    expect(shown(b)).toEqual(cited);
    b.run(setCitationOrderCmd("alphabet"));
    expect(shown(b)).toEqual(sorted);
    expect(setCitationOrderCmd("alphabet")(b.state)).toBeNull();
    b.undo();
    expect(shown(b)).toEqual(cited);
    expect(b.state.doc.citationSettings).toEqual({ style: "ieee" });
  });

  it("stays when another style is chosen, and keeps what the Word file said of the style", () => {
    const b = bench().run(setCitationOrderCmd("alphabet")).run(setCitationStyleCmd("apa")).run(setCitationStyleCmd("vancouver"));
    expect(b.state.doc.citationSettings).toEqual({ style: "vancouver", order: "alphabet" });
    const word = { selectedStyle: "\\IEEE.XSL" };
    b.state = { ...b.state, doc: { ...b.state.doc, citationSettings: { style: "ieee", word } } };
    b.run(setCitationOrderCmd("alphabet"));
    expect(b.state.doc.citationSettings).toEqual({ style: "ieee", word, order: "alphabet" });
    b.run(setCitationOrderCmd("cited"));
    expect(b.state.doc.citationSettings).toEqual({ style: "ieee", word });
  });

  it("is undone without taking back the style that somebody else chose since, and the other way round", () => {
    const set = (settings: Document["citationSettings"] | null): Op => ({ type: "setCitationSettings", settings: settings ?? null });
    // In a document without a style, the host's comes along in the same step.
    for (const cmd of [setCitationOrderCmd("alphabet"), setCitationStyleCmd("dstu")]) {
      const doc: Document = { ...blankDocument(), blocks: [] };
      const trn = withStyle(cmd, "ieee")({ doc, selection: null } as unknown as EditorState)!;
      const replay = (from: Document, ops: readonly Op[]): { doc: Document; inverses: Op[] } => {
        const inverses: Op[] = [];
        return { doc: ops.reduce((d, op) => { const r = applyOp(d, op); inverses.unshift(r.inverse); return r.doc; }, from), inverses };
      };
      const done = replay(doc, trn.ops);
      const undone = replay(done.doc, onlyOwnEdits(done.doc, done.inverses, trn.ops));
      expect(undone.doc.citationSettings).toBeUndefined();
      const again = replay(undone.doc, onlyOwnEdits(undone.doc, undone.inverses, done.inverses));
      expect(again.doc.citationSettings).toEqual(done.doc.citationSettings);
    }
    const now = (citationSettings: Document["citationSettings"]): Document => ({ ...blankDocument(), blocks: [], ...(citationSettings ? { citationSettings } : {}) });
    const undo = (doc: Document, from: Document["citationSettings"] | null, to: Document["citationSettings"] | null): unknown =>
      (onlyOwnEdits(doc, [set(to)], [set(from)])[0] as Extract<Op, { type: "setCitationSettings" }>).settings;
    expect(undo(now({ style: "dstu", order: "alphabet" }), { style: "ieee", order: "alphabet" }, { style: "ieee" })).toEqual({ style: "dstu" });
    expect(undo(now({ style: "dstu", order: "alphabet" }), { style: "dstu" }, { style: "ieee" })).toEqual({ style: "ieee", order: "alphabet" });
    expect(undo(now({ style: "dstu" }), { style: "dstu" }, null)).toBeNull();
    expect(undo(now({ style: "dstu", order: "alphabet" }), { style: "dstu" }, null)).toEqual({ style: "apa", order: "alphabet" });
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
    expect(given.sources).toEqual(doc.sources); // it was there before it was cited
    const back = b.undos.at(-1)!.ops;
    const came = { A: { ...source("A"), withCitation: true } };
    const [then, now] = [{ ...doc, sources: came }, { ...b.state.doc, sources: came }];
    expect(withoutLeftovers(then, suggestions).sources).toEqual(came);
    expect(withoutLeftovers(now)).not.toHaveProperty("sources");
    expect(applyOps(withoutLeftovers(now), [...definitionOps(now, back), ...back]).sources).toEqual(came);
  });

  it("are the document's own once somebody adds them, and as deleted as their citation else", () => {
    const b = new Bench([para("p", "x")], []);
    b.at("p", 1).run(insertCitationCmd(cites("A"), [source("A")]));
    expect(b.state.doc.sources!["A"]).toHaveProperty("withCitation", true);
    b.run(addSourcesCmd([source("other tag", { title: "On A", author: [{ family: "A", given: "Ann" }] })]));
    expect(b.state.doc.sources).toEqual({ A: source("A") });
    expect(b.shown).toEqual(["x[1]"]);
    b.run(insertCitationCmd(cites("A"), [source("A")]));
    expect(b.state.doc.sources).toEqual({ A: source("A") });
    b.run(addSourcesCmd([source("B")]));
    expect(b.state.doc.sources!["B"]).not.toHaveProperty("withCitation");
  });

  it("are kept apart when they only look alike", () => {
    const [x, y] = ["2145-VIII", "1774-VIII"].map((number): Source => ({ tag: "", type: "law", title: "Про внесення змін", year: "2017", number }));
    const b = new Bench([para("p", "xy")], [], "ieee", { sources: {} });
    b.at("p", 1).run(insertCitationCmd([{ tag: "" }], [x!])).at("p", 5).run(insertCitationCmd([{ tag: "" }], [y!]));
    expect(b.shown).toEqual(["x[1]y[2]"]);
    expect(Object.values(b.state.doc.sources!).map((s) => s.number)).toEqual(["2145-VIII", "1774-VIII"]);
    expect(addSourceOps(blankDocument(), [x!, y!]).added).toBe(2);
    expect(addSourceOps(b.state.doc, [x!, y!]).added).toBe(0);
  });

  it("take what was changed in the form, and leave what somebody else corrected meanwhile", () => {
    const opened = source("A", { edition: "2" });
    const b = new Bench([para("p", "x")], [], "apa", { sources: { A: opened } });
    b.run(editSourceCmd("A", { ...opened, year: "1998", DOI: "10.1/x" }, opened));
    const { edition: _, ...rest } = opened;
    b.run(editSourceCmd("A", { ...rest, publisher: "Oxford" }, opened));
    expect(b.state.doc.sources).toEqual({ A: { ...rest, year: "1998", DOI: "10.1/x", publisher: "Oxford" } });
  });

  it.each<[string, CitationStyleId, number]>([["another style since", "apa", 0], ["numbers that moved on", "ieee", 11]])("leave each of several citations in a paragraph as it reads: %s", (_what, style, others) => {
    const text = "First claim here, second claim there, the third is this one.";
    const b = new Bench([para("p", text), para("q", "")], Array.from({ length: 12 }, (_, i) => `S${i}`));
    for (const before of [" here", " there", " this"]) b.at("p", b.shown[0]!.indexOf(before)).run(insertCitationCmd(cites("S11")));
    for (let i = 0; i < others; i++) b.at("p", 0).run(insertCitationCmd(cites(`S${i}`)));
    if (style !== "ieee") b.run(setCitationStyleCmd(style));
    const before = b.shown;
    b.run(removeSourcesCmd(["S11"]));
    expect(b.shown).toEqual(before);
    b.undo();
    expect(b.shown).toEqual(before);
  });

  it("are missed where they are cited and gone, and can be replaced by the one they became", () => {
    for (const [cmd, became] of [[removeSourcesCmd(["B"]), undefined], [mergeSourcesCmd([["A", "B"]], [source("A")]), "A"], [editSourceCmd("B", source("New")), "New"]] as const) {
      const b = new Bench([para("p", "xy")], ["A", "B"], "apa");
      const change = cmd(b.state)!;
      // Somebody cites it at the same moment.
      b.at("p", 1).run(insertCitationCmd(cites("B"))).run(() => change);
      expect(missingSources(b.state.doc)).toEqual([{ tag: "B", count: 1, ...(became ? { became: b.state.doc.sources![became] } : {}) }]);
      expect(citationsWithoutSource(b.state.doc)).toMatchObject([{ blockId: "p", start: 1, end: 10 }]);
      b.run(citeInsteadCmd("B", became ?? "A"));
      expect([missingSources(b.state.doc), citationsWithoutSource(b.state.doc)]).toEqual([[], []]);
      expect(b.shown).toEqual([`x(${became ?? "A"}, 2020)y`]);
    }
  });

  it("are merged with their citations", () => {
    const b = new Bench([para("p", "x")], ["A", "B"], "apa");
    b.at("p", 1).run(insertCitationCmd(cites("A", "B")));
    b.run(mergeSourcesCmd([["A", "B"]], [source("A", { publisher: "North" })]));
    expect(b.shown).toEqual(["x(A, 2020)"]);
    expect(Object.keys(b.state.doc.sources!)).toEqual(["A"]);
  });
});

describe("sources that several people work with", () => {
  /** An editor in a shared document: what it sends, and what undo sends. */
  class Site {
    undos = new UndoManager();
    time = 0;
    constructor(public doc: Document) {}
    private apply(ops: Op[]): Op[] {
      const inverses: Op[] = [];
      for (const op of ops) {
        const r = applyOp(this.doc, op);
        inverses.unshift(r.inverse);
        this.doc = r.doc;
      }
      return inverses;
    }
    run(cmd: Command, blockId = "p", offset = 1): Op[] {
      const change = cmd({ doc: this.doc, selection: at(blockId, offset), shared: true });
      if (!change) return [];
      const along = definitionOps(this.doc, change.ops);
      const inverseOps = this.apply(change.ops);
      this.undos.record({ ops: change.ops, inverseOps, selectionBefore: null, selectionAfter: null, origin: "command", time: (this.time += 5000) });
      return [...along, ...change.ops];
    }
    undo(): Op[] {
      const entry = this.undos.popUndo();
      if (!entry) return [];
      entry.inverseOps = onlyOwnEdits(this.doc, entry.inverseOps, entry.ops);
      const ops = keepingCited(this.doc, entry.inverseOps);
      const along = definitionOps(this.doc, ops);
      entry.ops = this.apply(ops);
      entry.citing = citingNow(this.doc.fields);
      return [...along, ...ops];
    }
    redo(): Op[] {
      const entry = this.undos.popRedo()!;
      entry.ops = onlyOwnEdits(this.doc, entry.ops, entry.inverseOps);
      const ops = keepingCited(this.doc, entry.ops, entry.citing);
      const along = definitionOps(this.doc, ops);
      entry.inverseOps = this.apply(ops);
      return [...along, ...ops];
    }
    remote(ops: Op[]): void {
      this.doc = applyOps(this.doc, ops);
      this.undos.rebase(ops);
    }
    get shown(): string {
      return displayDocument(this.doc).doc.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind)).join("\n");
    }
  }
  const start = (): Document => ({ ...blankDocument(), blocks: [para("p", "One two"), para("q", "Three four")], citationSettings: { style: "apa" } });

  it("keeps a source that somebody else cites by now when its citation is undone", () => {
    const [anna, ben] = [new Site(start()), new Site(start())];
    ben.remote(anna.run(insertCitationCmd(cites("A"), [source("A")])));
    const [tag] = Object.keys(ben.doc.sources!);
    anna.remote(ben.run(insertCitationCmd(cites(tag!)), "q", 5));
    ben.remote(anna.undo());
    for (const site of [anna, ben]) {
      expect(site.shown).toBe("One two\nThree(A, 2020) four");
      expect(missingSources(site.doc)).toEqual([]);
    }
    // Nobody else cites it: then it goes with its citation.
    const alone = new Site(start());
    alone.run(insertCitationCmd(cites("A"), [source("A")]));
    alone.undo();
    expect(alone.doc).not.toHaveProperty("sources");
  });

  it("keeps a source that somebody cites by now when its deletion is done again", () => {
    const doc = { ...start(), sources: { A: source("A") } };
    const [anna, ben] = [new Site(doc), new Site(doc)];
    ben.remote(anna.run(insertCitationCmd(cites("A"))));
    ben.remote(anna.run(removeSourcesCmd(["A"])));
    ben.remote(anna.undo());
    // Her own citation cited it when she deleted it.
    ben.remote(anna.redo());
    for (const site of [anna, ben]) expect(site.doc.sources?.A).toBeUndefined();
    ben.remote(anna.undo());
    anna.remote(ben.run(insertCitationCmd(cites("A")), "q", 5));
    ben.remote(anna.redo());
    for (const site of [anna, ben]) {
      expect(site.shown).toBe("O(A, 2020)ne two\nThree(A, 2020) four");
      expect(missingSources(site.doc)).toEqual([]);
    }
  });

  it("takes back, and does again, only what one changed in a source", () => {
    const doc = { ...start(), sources: { A: source("A") } };
    const edit = (site: Site, tag: string, more: Partial<Source>): Op[] => {
      const now = site.doc.sources![tag]!;
      return site.run(editSourceCmd(tag, { ...now, ...more }, now));
    };
    const [anna, ben] = [new Site(doc), new Site(doc)];
    const both = (more: Partial<Source>): void => { for (const site of [anna, ben]) expect(Object.values(site.doc.sources!)).toEqual([{ ...source("A"), ...more }]); };
    ben.remote(edit(anna, "A", { publisher: "North", title: "On B" }));
    anna.remote(edit(ben, "A", { year: "1998" }));
    ben.remote(anna.undo());
    both({ year: "1998" });
    anna.remote(edit(ben, "A", { pages: "7" }));
    ben.remote(anna.redo());
    both({ year: "1998", pages: "7", publisher: "North", title: "On B" });
    // What Ben has changed since in the same place is his.
    anna.remote(edit(ben, "A", { publisher: "South" }));
    ben.remote(anna.undo());
    both({ year: "1998", pages: "7", publisher: "South" });
    // Another tag, and he corrects it under that one.
    ben.remote(edit(anna, "A", { tag: "Z", title: "On Z" }));
    anna.remote(edit(ben, "Z", { year: "1999" }));
    ben.remote(anna.undo());
    both({ year: "1999", pages: "7", publisher: "South" });
    ben.remote(anna.redo());
    both({ tag: "Z", title: "On Z", formerTags: ["A"], year: "1999", pages: "7", publisher: "South" });
  });

  it("brings back both when a merge is undone, with what was corrected since", () => {
    const doc = { ...start(), sources: { A: source("A"), B: source("B") } };
    const [anna, ben] = [new Site(doc), new Site(doc)];
    ben.remote(anna.run(mergeSourcesCmd([["A", "B"]], [source("A", { publisher: "North" })])));
    const now = ben.doc.sources!.A!;
    anna.remote(ben.run(editSourceCmd("A", { ...now, year: "1998" }, now)));
    ben.remote(anna.undo());
    for (const site of [anna, ben]) expect(site.doc.sources).toEqual({ A: source("A", { year: "1998" }), B: source("B") });
  });

  it("shows the same to a reader who comes at any moment, and gives them no source of a deleted citation", () => {
    let n = 5;
    const random = (most: number): number => (n = (n * 48271) % 2147483647) % most;
    for (let round = 0; round < 120; round++) {
      const writer = new Site(start());
      writer.run(insertBibliographyCmd(), "q", 3);
      writer.run(addSourcesCmd([source("A"), source("B"), source("B2", { title: "On B", author: [{ family: "B", given: "Ann" }], volume: "9" })]));
      let reader = withoutLeftovers(writer.doc);
      for (let i = 0; i < 14; i++) {
        const tags = Object.keys(writer.doc.sources ?? {});
        const [tag, other] = [tags[random(tags.length)]!, tags[random(tags.length)]!];
        const placed = [...citationCounts(writer.doc).keys()].length ? paragraphsOf(writer.doc).flatMap((p) => p.runs.flatMap((r) => r.style.fieldId ?? [])) : [];
        const field = placed[random(placed.length || 1)];
        const now = tag && writer.doc.sources![tag]!;
        const steps: (() => Op[])[] = [
          () => writer.run(insertCitationCmd(cites("new"), [source(`N${round}x${i}`)])),
          () => (tag ? writer.run(insertCitationCmd(cites(tag)), random(2) ? "p" : "q", random(3)) : []),
          () => (field ? writer.run(removeCitationCmd(field)) : []),
          () => (field ? writer.run(removeCitationCmd(field)) : []),
          () => (field && tag ? writer.run(editCitationCmd(field, cites(tag))) : []),
          () => (tag && tag !== other ? writer.run(mergeSourcesCmd([[tag, other]], [writer.doc.sources![tag]!])) : []),
          () => (now ? writer.run(editSourceCmd(tag, { ...now, publisher: `P${i}` }, now)) : []),
          () => (tag ? writer.run(removeSourcesCmd([tag])) : []),
          () => writer.undo(),
        ];
        reader = applyOps(reader, steps[random(steps.length)]!());
        expect(new Site(reader).shown).toBe(writer.shown);
        const fresh = withoutLeftovers(writer.doc);
        expect(new Site(fresh).shown).toBe(writer.shown);
        const cited = citationCounts(writer.doc);
        expect(Object.values(fresh.sources ?? {}).filter((s) => s.withCitation && !cited.has(s.tag))).toEqual([]);
        // What somebody added is never held back.
        for (const s of Object.values(writer.doc.sources ?? {})) if (!s.withCitation) expect(fresh.sources).toHaveProperty([s.tag]);
        if (random(3) === 0) reader = fresh;
      }
    }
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

  it("brings along what a Word file says besides", () => {
    const more = ["<b:Medium>CD</b:Medium>"];
    const b = new Bench([para("p", "x")], [], "ieee", { sources: { A: source("A", { carried: more }) } }).at("p", 1).run(insertCitationCmd(cites("A")));
    const other = new Bench([para("q", "")], [], "apa", { sources: {} }).run(insertPasted(copy(b, 0, 4).pasted));
    expect(other.state.doc.sources!["A"]).toEqual({ ...source("A"), carried: more, withCitation: true });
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
