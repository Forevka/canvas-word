// Citations where the text of a document is taken out of it: comparing, letters, counting.
import { describe, expect, it } from "vitest";
import { compareDocuments } from "../compare";
import { displayDocument } from "../display";
import { buildInstruction } from "../fieldEval";
import { combineLetters, fillDocument } from "../mailMerge";
import { blankDocument } from "../model/blank";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "../model/defaults";
import type { Block, Document, FieldDef, FieldSpec, Paragraph, Run } from "../model/document";
import { textOfRuns } from "../model/text";
import { displayText } from "../references";
import { countableParts, countDocument } from "../wordCount";
import { BIBLIOGRAPHY_BLOCK } from "./derive";
import type { Source } from "./types";

const source = (tag: string, more: Partial<Source> = {}): Source => ({ tag, type: "book", title: `On ${tag}`, author: [{ family: tag, given: "Ann" }], year: "2020", ...more });
const run = (text: string, fieldId?: string): Run => ({ text, style: { ...DEFAULT_CHAR_STYLE, ...(fieldId ? { fieldId } : {}) } });
const para = (id: string, ...runs: Run[]): Paragraph => ({ kind: "paragraph", id, revision: 0, runs, style: { ...DEFAULT_PARA_STYLE } });
const field = (id: string, spec: FieldSpec): FieldDef => ({ id, name: spec.type, kind: "builtin", instruction: buildInstruction(spec), spec });
const cites = (id: string, tag: string): FieldDef => field(id, { type: "CITATION", items: [{ tag }] });
const list: Block = { kind: "custom", id: "list", revision: 0, customType: BIBLIOGRAPHY_BLOCK, data: {} };
const make = (blocks: Block[], fields: FieldDef[], tags: string[], more: Partial<Document> = {}): Document => ({
  ...blankDocument(), blocks, fields: Object.fromEntries(fields.map((f) => [f.id, f])), sources: Object.fromEntries(tags.map((t) => [t, source(t)])), citationSettings: { style: "ieee" }, ...more,
});
const shown = (doc: Document): string[] => displayDocument(doc).doc.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind));

describe("comparing", () => {
  const before = make([para("a", run("First.")), para("b", run("Second "), run("[1]", "f1"), run(".")), list], [cites("f1", "A")], ["A"]);
  it("says that a citation came, and not that the next has another number", () => {
    const after = make([para("a", run("First "), run("[1]", "f0"), run(".")), para("b", run("Second "), run("[1]", "f1"), run(".")), list], [cites("f0", "B"), cites("f1", "A")], ["A", "B"]);
    const { doc, changes } = compareDocuments(before, after);
    expect(changes).toHaveLength(1);
    expect(changes[0]).toMatchObject({ after: expect.stringContaining("[1]") });
    expect(Object.keys(doc.sources!).sort()).toEqual(["A", "B"]);
    expect(shown(doc)).toEqual(["First [1].", "Second [2].", "[1]\tA. B, On B, 2020.", "[2]\tA. A, On A, 2020."]);
  });
  it("takes a source that was corrected for the same one, as it is now, and the new style", () => {
    const after = { ...before, sources: { A: source("A", { title: "On A, corrected", year: "2021" }) }, citationSettings: { style: "apa" as const } };
    const { doc, changes } = compareDocuments(before, after);
    expect(changes.filter((c) => c.kind !== "format")).toEqual([]);
    expect(doc.sources).toEqual(after.sources);
    expect(doc.citationSettings).toEqual({ style: "apa" });
  });
  it("doesn't take what a file adds to a citation for a change", () => {
    const [a, b] = [{ tag: "A", suppressAuthor: true }, { tag: "A", suppressTitle: true, suppressAuthor: true }].map((it, i) =>
      make([before.blocks[1]!], [field("f1", { type: "CITATION", items: [it], ...(i ? { lcid: "1058" } : {}) })], ["A"]));
    expect(compareDocuments(a!, b!).changes).toEqual([]);
  });
  it("sees that another work is cited", () => {
    const after = make([before.blocks[0]!, before.blocks[1]!, list], [cites("f1", "B")], ["A", "B"]);
    expect(compareDocuments(before, after).changes).toHaveLength(1);
  });
});

describe("letters", () => {
  const name = field("n", { type: "MERGEFIELD", name: "Name" });
  const doc = make([para("a", run("Dear "), run("«Name»", "n"), run(", see "), run("[1]", "f1"), run(".")), list], [name, cites("f1", "A")], ["A", "B"]);
  it("number and list their own sources, also all in one document", () => {
    const letters = ["Ada", "Ben"].map((who, i) => fillDocument(doc, ["Name"], [who], i));
    expect(shown(letters[1]!)).toEqual(["Dear Ben, see [1].", "[1]\tA. A, On A, 2020."]);
    letters[1] = { ...letters[1]!, fields: { f1: cites("f1", "B") } };
    const all = combineLetters(letters)!;
    expect(shown(all)).toEqual(["Dear Ada, see [1].", "[1]\tA. A, On A, 2020.", "Dear Ben, see [1].", "[1]\tA. B, On B, 2020."]);
    expect(Object.keys(all.sources!)).toEqual(["A", "B"]);
    expect(Object.values(all.fields ?? {}).some((f) => f.spec?.type === "CITATION")).toBe(false);
  });
});

describe("the text of a document", () => {
  const doc = make([para("p", run("One two "), run("(old text)", "f1"), run(".")), list], [cites("f1", "A")], ["A"], { citationSettings: { style: "apa" } });
  it("counts what citations say, and the list unless it is left out", () => {
    expect(displayText(doc, doc.blocks[0] as Paragraph)).toBe("One two (A, 2020).");
    expect(countableParts(doc).bibliography).toBe(true);
    expect(countDocument(doc, { bibliography: false }).words).toBe(4);
    expect(countDocument(doc).words).toBe(4 + "A, A. (2020). On A.".split(" ").length);
  });
  it("has a citation in a caption that is referred to", () => {
    const ref = field("r", { type: "REF", bookmark: "cap" });
    const two = make([para("a", run("Before "), run("[1]", "f0")), para("p", run("Map "), run("[1]", "f1")), para("q", run("See "), run("Map [1]", "r"))], [cites("f0", "B"), cites("f1", "A"), ref], ["A", "B"], {
      bookmarks: { cap: { start: { blockId: "p", offset: 0 }, end: { blockId: "p", offset: 0 }, whole: true } },
    });
    expect(shown(two)).toEqual(["Before [1]", "Map [2]", "See Map [2]"]);
  });
});
