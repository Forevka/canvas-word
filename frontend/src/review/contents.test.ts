// A table of contents, a cross-reference and a list of figures say what they will say once all
// that is suggested is accepted, and in a file without suggestions what the heading says there.
import "../layout/test-canvas-setup";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import {
  bakeReview, contentsLines, contentsUpToDate, countDocument, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, defaultStylesheet, displayDocument, referenceTargets, rejectSuggestion, resolveReferences, struckText, textOfRuns,
  type Block, type Document, type Paragraph,
} from "@cw/shared";
import { applyNamedStyle, deleteBackward, insertText, insertTocCmd, splitParagraph, updateTocFieldCmd } from "../editor/commands";
import { insertCaptionCmd, insertCaptionListCmd, insertCrossReferenceCmd } from "../editor/referenceCommands";
import type { Command } from "../editor/state";
import { copyRange } from "../input/clipboard";
import { runExport } from "./ooxml/exportReview";
import { Suggesting } from "./test-suggesting";

const p = (id: string, text: string, namedStyle?: string): Paragraph => ({
  kind: "paragraph", id, revision: 0, runs: [{ text, style: DEFAULT_CHAR_STYLE }], style: { ...DEFAULT_PARA_STYLE, ...(namedStyle ? { namedStyle } : {}) },
});
const doc = (...blocks: Block[]): Document => ({
  section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, stylesheet: defaultStylesheet(), blocks,
}) as Document;
const paper = (): Document => doc(p("start", "Start"), p("one", "Heading struckhead", "Heading1"), p("text", "Body text"), p("two", "Second heading", "Heading2"), p("end", "Last"));

const text = (b: Block): string => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind);
const contents = (d: Document): string[] =>
  d.blocks.flatMap((b) => (b.kind === "paragraph" && b.style.tocEntry && b.style.tocEntry.tocId === undefined ? [`${b.style.tocEntry.level} ${text(b)}`] : []));
const headings = (d: Document): string[] => contentsLines(d).map((l) => `${l.level} ${l.text}`);

class Writer extends Suggesting {
  /** Without suggesting it. */
  plainly(command: Command): void {
    const t = command({ doc: this.doc, selection: this.selection, suggested: this.review } as Parameters<Command>[0]);
    if (t) this.apply(t.ops);
  }
  select(blockId: string, start: number, end = start): void {
    this.selection = { anchor: { blockId, offset: start }, focus: { blockId, offset: end } };
  }
}
const replaced = (d = paper()): Writer => {
  const w = new Writer(d);
  w.select("one", 8, 18);
  w.run(insertText("freshhead"));
  expect(text(w.doc.blocks.find((b) => b.id === "one")!)).toMatch(/struckhead/);
  return w;
};

const EDITS: Record<string, (w: Writer) => void> = {
  "words replaced": (w) => { w.select("one", 8, 18); w.run(insertText("freshhead")); },
  "all words of a heading gone": (w) => { w.select("one", 0, 18); w.run(deleteBackward()); },
  "a heading gone with its paragraph": (w) => { w.selection = { anchor: { blockId: "start", offset: 5 }, focus: { blockId: "one", offset: 18 } }; w.run(deleteBackward()); },
  "two headings gone": (w) => { w.selection = { anchor: { blockId: "one", offset: 0 }, focus: { blockId: "end", offset: 0 } }; w.run(deleteBackward()); },
  "a new heading": (w) => { w.select("text", 9); w.run(splitParagraph()); w.run(applyNamedStyle("Heading2")); w.run(insertText("Fresh")); },
  "a heading divided": (w) => { w.select("one", 8); w.run(splitParagraph()); w.run(applyNamedStyle("Heading2")); },
  "a heading joined with the text after it": (w) => { w.select("text", 0); w.run(deleteBackward()); },
  "another level": (w) => { w.select("one", 0); w.run(applyNamedStyle("Heading2")); },
  "text made a heading": (w) => { w.select("text", 0); w.run(applyNamedStyle("Heading1")); },
  "a heading made text": (w) => { w.select("two", 0); w.run(applyNamedStyle("Normal")); },
};

describe("a table of contents", () => {
  it("says what the heading will say", () => {
    const w = replaced();
    w.select("start", 0);
    w.plainly(insertTocCmd());
    expect(contents(w.doc)).toEqual(["1 Heading freshhead", "2 Second heading"]);
  });

  describe.each(Object.entries(EDITS))("with %s", (_name, edit) => {
    it.each(["before", "after"])("made %s that, goes along in a file", (when) => {
      const w = new Writer(paper());
      const make = (): void => { w.select("start", 0); w.plainly(insertTocCmd()); };
      if (when === "before") make();
      const original = headings(w.doc);
      edit(w);
      expect(w.review.suggestions.length).toBeGreaterThan(0);
      if (when === "after") make();
      for (const how of ["accept", "reject"] as const) {
        const file = bakeReview(w.doc, w.review, how);
        expect(contents(file), how).toEqual(headings(file));
        if (how === "reject") expect(contents(file)).toEqual(original);
      }
      w.plainly(updateTocFieldCmd());
      expect(contents(w.doc)).toEqual(headings(bakeReview(w.doc, w.review, "accept")));
    });
  });

  it("made by an older editor, with both words, goes along too", () => {
    const w = replaced();
    w.select("start", 0);
    w.plainly((s) => insertTocCmd()({ doc: s.doc, selection: s.selection }));
    expect(contents(w.doc)[0]).toMatch(/struckhead.*freshhead|freshhead.*struckhead/);
    expect(contents(bakeReview(w.doc, w.review, "reject"))[0]).toBe("1 Heading struckhead");
    expect(contents(bakeReview(w.doc, w.review, "accept"))[0]).toBe("1 Heading freshhead");
  });

  it.each([["words replaced", "Heading freshhead"], ["another level", "Heading struckhead"]] as const)("is copied whole with %s", (name, says) => {
    const w = new Writer(paper());
    w.select("start", 0);
    w.plainly(insertTocCmd());
    EDITS[name]!(w);
    const [one, two] = w.doc.blocks.filter((b) => b.kind === "paragraph" && b.style.tocEntry);
    const copied = copyRange(w.doc, w.review, { blockId: one!.id, offset: 0 }, { blockId: one!.id, offset: text(one!).length });
    expect(copied.text).toBe(says);
    expect(copyRange(w.doc, w.review, { blockId: one!.id, offset: 0 }, { blockId: two!.id, offset: 6 }).text).toBe(`${says}\nSecond`);
  });

  it("keeps a line that somebody wrote", () => {
    const w = replaced();
    w.select("start", 0);
    w.plainly(insertTocCmd());
    const entry = w.doc.blocks.find((b) => b.kind === "paragraph" && b.style.tocEntry?.targetId === "one")!;
    w.apply([{ type: "insertText", at: { blockId: entry.id, offset: 0 }, text: "My " }]);
    for (const how of ["accept", "reject"] as const) expect(contents(bakeReview(w.doc, w.review, how))[0]).toBe("1 My Heading freshhead");
  });

  it("knows when it is out of date", () => {
    const w = new Writer(paper());
    w.select("start", 0);
    w.plainly(insertTocCmd());
    const upToDate = (): boolean => contentsUpToDate(w.doc, bakeReview(w.doc, w.review, "accept"));
    expect(upToDate()).toBe(true);
    w.select("one", 8, 18);
    w.run(insertText("freshhead"));
    expect(upToDate()).toBe(false);
    w.plainly(updateTocFieldCmd());
    expect(upToDate()).toBe(true);
  });

  it("without a title is updated when one heading is left", () => {
    const w = new Writer(paper());
    w.select("start", 0);
    w.plainly(insertTocCmd({ title: null }));
    w.select("two", 0);
    w.run(applyNamedStyle("Normal"));
    w.plainly(updateTocFieldCmd());
    expect(contents(w.doc)).toEqual(["1 Heading struckhead"]);
  });

  it("is right with the next update once a suggestion is rejected", () => {
    const w = replaced();
    w.select("start", 0);
    w.plainly(insertTocCmd());
    for (const { id } of [...w.review.suggestions]) if (w.review.suggestions.some((s) => s.id === id)) w.settle(id, rejectSuggestion);
    w.plainly(updateTocFieldCmd());
    expect(contents(w.doc)[0]).toBe("1 Heading struckhead");
  });
});

describe("what refers to text that is suggested to go", () => {
  const shown = (w: Writer, id: string): string => text(displayDocument(w.doc, struckText(w.review)).doc.blocks.find((b) => b.id === id)!);
  const withReference = (): Writer => {
    const w = replaced();
    w.select("end", 4);
    const target = referenceTargets(w.doc, bakeReview(w.doc, w.review, "accept")).find((t) => t.blockId === "one")!;
    expect(target.text).toBe("Heading freshhead");
    w.plainly(insertCrossReferenceCmd(target, "text"));
    return w;
  };

  it("leaves it out: a cross-reference, in the document and in files", async () => {
    const w = withReference();
    expect(text(w.doc.blocks.find((b) => b.id === "end")!)).toBe("LastHeading freshhead"); // what is stored
    expect(shown(w, "end")).toBe("LastHeading freshhead");
    for (const [how, says] of [["accept", "freshhead"], ["reject", "struckhead"]] as const) {
      expect(text(resolveReferences(bakeReview(w.doc, w.review, how)).doc.blocks.find((b) => b.id === "end")!)).toBe(`LastHeading ${says}`);
    }
    const { bytes } = await runExport(w.doc, "docx", {}, undefined, undefined, w.review);
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
    expect(xml.slice(xml.indexOf("REF _Ref"))).toContain("Heading freshhead");
    for (const { id } of [...w.review.suggestions]) if (w.review.suggestions.some((s) => s.id === id)) w.settle(id, rejectSuggestion);
    expect(shown(w, "end")).toBe("LastHeading struckhead");
  });

  it("leaves it out once, where Word can't have the deletion as a suggestion", async () => {
    const heading = p("one", "Heading struckhead", "Heading1");
    const inControl = { text: " of a control", style: { ...DEFAULT_CHAR_STYLE, sdtPath: ["c"] } };
    const w = new Writer({ ...doc(p("start", "Start"), { ...heading, runs: [...heading.runs, inControl] }, p("end", "Last")), sdts: { c: { type: "richText" } } });
    w.select("one", 0, 8);
    w.run(deleteBackward());
    w.select("end", 4);
    w.plainly(insertCrossReferenceCmd(referenceTargets(w.doc, bakeReview(w.doc, w.review, "accept")).find((t) => t.blockId === "one")!, "text"));
    const { bytes, warnings } = await runExport(w.doc, "docx", {}, undefined, undefined, w.review);
    expect(warnings.map((x) => x.code)).toContain("review-in-controls");
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
    expect(xml.slice(xml.indexOf("REF _Ref")).replace(/<[^>]*>/g, "")).toContain("struckhead of a control");
  });

  it("leaves it out: a list of figures", () => {
    const w = new Writer(doc(p("a", "Text"), p("b", "More")));
    w.select("a", 4);
    w.plainly(insertCaptionCmd({ label: "Figure", text: "Old bridge" }));
    const caption = w.doc.blocks[1]!.id;
    const at = text(w.doc.blocks[1]!).indexOf("Old");
    w.select(caption, at, at + 3);
    w.run(insertText("New"));
    w.select("b", 0);
    w.plainly(insertCaptionListCmd("Figure"));
    const entry = w.doc.blocks.find((b) => b.kind === "paragraph" && b.style.tocEntry)!;
    expect([text(entry), shown(w, entry.id)]).toEqual(["Figure 1: New bridge", "Figure 1: New bridge"]);
  });

  it("isn't counted among the words", () => {
    const w = new Writer(paper());
    const before = countDocument(w.doc).words;
    w.select("one", 8, 18);
    w.run(insertText("two words"));
    expect(countDocument(w.doc, {}, struckText(w.review)).words).toBe(before + 1);
    expect(countDocument(bakeReview(w.doc, w.review, "accept")).words).toBe(before + 1);
  });
});
