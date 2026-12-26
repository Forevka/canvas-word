// What is written right beside a suggestion, or in the middle of it, is no part of it: whatever
// is decided on the suggestion, that text stays. Here, in the final view and in Word.
import { acceptAllSuggestions, acceptSuggestion, applyEdit, applyReviewOp, bakeReview, completeOp, emptyReview, rebaseReview, rejectAllSuggestions, rejectSuggestion, textOfRuns, type Document, type Op, type Paragraph, type ReviewLayer, type ReviewOp } from "@cw/shared";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { deleteBackward, insertFootnoteCmd, insertFragment, insertText, setCharStyle, splitParagraph } from "../editor/commands";
import type { Command } from "../editor/state";
import { CONTENT_TYPES_XML, documentXml, makeDocx } from "../import/docx/fixture";
import { intercept, unsuggested } from "./intercept";
import { runExport } from "./ooxml/exportReview";
import { runImport } from "./ooxml/importReview";
import { p, r, wordText } from "./ooxml/word";

const texts = (doc: Document): string[] => doc.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind));

class Desk {
  review: ReviewLayer = emptyReview("d");
  private now = 1;
  constructor(public doc: Document) {}
  apply(ops: readonly Op[], reviewOps: readonly ReviewOp[], who = ""): this {
    for (const raw of ops) {
      const op = unsuggested(completeOp(this.doc, raw), this.review, who);
      const next = applyEdit(this.doc, op);
      this.doc = next.doc;
      this.review = rebaseReview(this.review, next.mapPosition);
    }
    for (const op of reviewOps) this.review = applyReviewOp(this.review, op).layer;
    return this;
  }
  /** Does it where `mark` is, or over it. "|" in it is the caret. */
  private run(command: Command, mark: string): { ops: Op[] } {
    const [before, rest] = mark.includes("|") ? [mark.indexOf("|"), 0] : [0, mark.length];
    const found = this.doc.blocks.map((b) => ({ id: b.id, at: b.kind === "paragraph" ? textOfRuns(b.runs).indexOf(mark.replace("|", "")) : -1 })).find((x) => x.at >= 0)!;
    const at = (offset: number) => ({ blockId: found.id, offset: found.at + offset });
    return command({ doc: this.doc, selection: { anchor: at(before), focus: at(before + rest) }, cellSelection: null } as unknown as Parameters<Command>[0])!;
  }
  suggest(who: string, command: Command, mark: string): this {
    const res = intercept({ ...this.run(command, mark), origin: "typing", selectionAfter: null }, this.review, this.doc, { id: who, firstName: who, lastName: "" }, Date.UTC(2026, 5, 1) + 60_000 * this.now++);
    return this.apply(res.core.ops, res.reviewOps, who);
  }
  type(who: string, text: string, mark: string): this {
    for (const [i, ch] of [...text].entries()) this.suggest(who, insertText(ch), mark.replace("|", `${text.slice(0, i)}|`));
    return this;
  }
  write(command: Command, mark: string, who = "cleo"): this {
    return this.apply(this.run(command, mark).ops, [], who);
  }
}

const lines = (...all: string[]): Command => (state) => {
  const like = state.doc.blocks[0] as Paragraph;
  return insertFragment({ inline: false, blocks: all.map((text) => ({ ...like, runs: [{ text, style: like.runs[0]!.style }] })) } as never)(state);
};
const cutEnd = (d: Desk): Desk => d.suggest("ann", deleteBackward(), "30 days");
const added = (d: Desk): Desk => d.type("ann", " or so", "30 days|");

/** What is done to "Pay within 30 days" and "Thanks.", and what it says once all is accepted, and
 *  once all is refused. */
const CASES: Record<string, [(d: Desk) => Desk, string[], string[]]> = {
  "other words behind a deletion": [(d) => cutEnd(d).type("ann", "60 days", "30 days|"), ["Pay within 60 days"], ["Pay within 30 days"]],
  "other words before a deletion": [(d) => cutEnd(d).type("ann", "60 days", "within |"), ["Pay within 60 days"], ["Pay within 30 days"]],
  "somebody else's suggestion behind a deletion": [(d) => cutEnd(d).type("ben", "60 days", "30 days|"), ["Pay within 60 days"], ["Pay within 30 days"]],
  "plain text behind a deletion": [(d) => cutEnd(d).write(insertText("60 days"), "30 days|"), ["Pay within 60 days"], ["Pay within 30 days60 days"]],
  "plain text within a deletion": [(d) => cutEnd(d).write(insertText("60"), "30| days"), ["Pay within 60"], ["Pay within 3060 days"]],
  "a suggestion within a deletion": [(d) => cutEnd(d).type("ben", "60", "30| days"), ["Pay within 60"], ["Pay within 30 days"]],
  "typing on in one's own insertion": [(d) => added(d).type("ann", " more", "or so|"), ["Pay within 30 days or so more"], ["Pay within 30 days"]],
  "typing within one's own insertion": [(d) => added(d).type("ann", " perhaps", "or| so"), ["Pay within 30 days or perhaps so"], ["Pay within 30 days"]],
  "correcting one's own insertion without suggesting": [(d) => added(d).write(insertText("ders"), "or| so", "ann"), ["Pay within 30 days orders so"], ["Pay within 30 days"]],
  "going on behind one's own insertion without suggesting": [(d) => added(d).write(insertText(", please"), "or so|", "ann"), ["Pay within 30 days or so, please"], ["Pay within 30 days, please"]],
  "plain text behind an insertion": [(d) => added(d).write(insertText(", please"), "or so|"), ["Pay within 30 days or so, please"], ["Pay within 30 days, please"]],
  "plain text before an insertion": [(d) => added(d).write(insertText(" net"), "30 days|"), ["Pay within 30 days net or so"], ["Pay within 30 days net"]],
  "plain text within an insertion": [(d) => added(d).write(insertText(" net"), "or| so"), ["Pay within 30 days or net so"], ["Pay within 30 days net"]],
  "typing on after somebody wrote in between": [(d) => added(d).write(insertText("!"), "or| so").type("ann", " more", "! so|"), ["Pay within 30 days or! so more"], ["Pay within 30 days!"]],
  "paragraphs pasted behind a deletion": [(d) => cutEnd(d).write(lines("60 days", "net", "or so"), "30 days|"), ["Pay within 60 days", "net", "or so"], ["Pay within 30 days60 days", "net", "or so"]],
  "paragraphs pasted within a deletion": [(d) => cutEnd(d).write(lines("60", "net", "or so"), "30| days"), ["Pay within 60", "net", "or so"], ["Pay within 3060", "net", "or so days"]],
  "paragraphs suggested within a deletion": [(d) => cutEnd(d).suggest("ben", lines("60", "net", "or so"), "30| days"), ["Pay within 60", "net", "or so"], ["Pay within 30 days"]],
  "Enter behind a deletion, and more": [(d) => cutEnd(d).write(splitParagraph(), "30 days|").write(insertText("Soon. "), "|Thanks."), ["Pay within ", "", "Soon. Thanks."], ["Pay within 30 days", "", "Soon. Thanks."]],
  "Enter within a deletion, and text on either side": [(d) => cutEnd(d).write(splitParagraph(), "30| days").write(insertText("60"), "within 30|").write(insertText("net"), "| days"), ["Pay within 60", "net"], ["Pay within 3060", "net days"]],
  "words made bold, and more behind them": [(d) => d.suggest("ann", setCharStyle({ bold: true }), "30 days").write(insertText(" net"), "30 days|"), ["Pay within 30 days net"], ["Pay within 30 days net"]],
};

describe("text beside a suggestion", () => {
  const start = (): Desk => new Desk(runImport(makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(p(r("Pay within 30 days")) + p(r("Thanks."))) })).doc);
  /** Without the second paragraph, which is only there to be something else. */
  const said = (all: string[]): string[] => (all.at(-1) === "Thanks." ? all.slice(0, -1) : all);

  it.each(Object.entries(CASES))("%s", async (_name, [edit, accepted, refused]) => {
    const d = edit(start());
    const settled = (how: typeof acceptAllSuggestions): string[] => said(texts(how(d.doc, d.review)!.ops.reduce((doc, op) => applyEdit(doc, op).doc, d.doc)));
    expect([settled(acceptAllSuggestions), settled(rejectAllSuggestions)]).toEqual([accepted, refused]);
    // One after the other, from either end.
    for (const [how, want] of [[acceptSuggestion, accepted], [rejectSuggestion, refused]] as const) {
      for (const from of [0, -1]) {
        const one = Object.assign(new Desk(d.doc), { review: d.review });
        for (let n = 0; one.review.suggestions.length > 0 && n < 50; n++) {
          const res = how(one.doc, one.review, one.review.suggestions.at(from)!.id)!;
          one.apply(res.ops, res.reviewOps);
        }
        expect(said(texts(one.doc))).toEqual(want);
      }
    }
    expect([said(texts(bakeReview(d.doc, d.review, "accept"))), said(texts(bakeReview(d.doc, d.review, "reject")))]).toEqual([accepted, refused]);
    // Word, and the file opened here again.
    const { bytes } = await runExport(d.doc, "docx", {}, undefined, undefined, d.review);
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
    expect([said(wordText(xml, "accept")), said(wordText(xml, "reject"))]).toEqual([accepted, refused]);
    const again = runImport(bytes, undefined, { tracked: true });
    expect([said(texts(bakeReview(again.doc, again.review!, "accept"))), said(texts(bakeReview(again.doc, again.review!, "reject")))]).toEqual([accepted, refused]);
  });

  // What is settled alone, of a suggestion whose paragraph was divided or joined since.
  const across: Record<string, [(d: Desk) => Desk, string, string[], string[]]> = {
    "one's own Enter within an insertion": [(d) => d.type("ann", " Or so. Or not.", "30 days|").suggest("ann", splitParagraph(), "Or so.|"), "insert", ["Pay within 30 days Or so.", " Or not."], ["Pay within 30 days", ""]],
    "somebody's Enter within a deletion": [(d) => cutEnd(d).write(splitParagraph(), "30| days"), "delete", ["Pay within ", ""], ["Pay within 30", " days"]],
    "a deletion where two paragraphs were joined, once the join was refused": [
      (d) => {
        d.write(splitParagraph(), "within |").suggest("ann", deleteBackward(), "|30 days").suggest("ann", deleteBackward(), "within 30");
        const join = d.review.suggestions.find((s) => s.kind === "structural")!;
        const res = rejectSuggestion(d.doc, d.review, join.id)!;
        return d.apply(res.ops, res.reviewOps);
      }, "delete", ["Pay ", " days"], ["Pay within ", "30 days"]],
  };
  it.each(Object.entries(across))("%s: settled alone it is done in both paragraphs", (_name, [edit, kind, accepted, refused]) => {
    const d = edit(start());
    const settled = (how: typeof acceptSuggestion): string[] => {
      const one = Object.assign(new Desk(d.doc), { review: d.review });
      const id = d.review.suggestions.find((s) => s.kind === kind)!.id;
      const res = how(one.doc, one.review, id)!;
      one.apply(res.ops, res.reviewOps);
      expect(one.review.suggestions.some((s) => s.id === id)).toBe(false);
      return said(texts(one.doc));
    };
    expect([settled(acceptSuggestion), settled(rejectSuggestion)]).toEqual([accepted, refused]);
  });

  it("bold that is refused goes from both halves of a paragraph divided since", () => {
    const d = start().suggest("ann", setCharStyle({ bold: true }), "30 days").write(splitParagraph(), "30| days");
    const res = rejectSuggestion(d.doc, d.review, d.review.suggestions[0]!.id)!;
    expect(d.apply(res.ops, res.reviewOps).doc.blocks.flatMap((b) => (b as Paragraph).runs.map((x) => x.style.bold))).not.toContain(true);
  });

  it("goes for the number of a note as well", () => {
    const d = cutEnd(start()).write(insertFootnoteCmd(), "30 days|");
    const cited = (doc: Document): number => (doc.blocks[0] as Paragraph).runs.filter((x) => x.style.footnoteRef).length;
    expect([cited(bakeReview(d.doc, d.review, "accept")), cited(bakeReview(d.doc, d.review, "reject"))]).toEqual([1, 1]);
    const own = cutEnd(start()).suggest("ann", insertFootnoteCmd(), "30 days|");
    expect([cited(bakeReview(own.doc, own.review, "accept")), cited(bakeReview(own.doc, own.review, "reject"))]).toEqual([1, 0]);
  });
});
