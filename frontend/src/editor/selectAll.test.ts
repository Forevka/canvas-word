// "Select all" means what has no letters as well.
import { describe, expect, it } from "vitest";
import {
  applyEdit, applyOps, blankDocument, bodyParagraphs, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, emptyReview, excerptOf, isHiddenParagraph, rejectAllSuggestions, textOfRuns,
  type Block, type DocSelection, type Document, type Op, type Paragraph, type TableBlock,
} from "@cw/shared";
import { copyRange } from "../input/clipboard";
import { registerMediaBytes } from "../media/store";
import { Suggesting } from "../review/test-suggesting";
import { selectionIn, selectionPast } from "../sync/caret";
import { allSoFar, deleteBackward, insertText } from "./commands";

const mediaId = await registerMediaBytes(new Uint8Array([1]), "image/png");
const para = (id: string, text: string, hidden = false): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: { ...DEFAULT_CHAR_STYLE, ...(hidden ? { hidden } : {}) } }], style: DEFAULT_PARA_STYLE });
const picture = (id: string): Block => ({ kind: "image", id, revision: 0, src: "", mediaId, widthPx: 40, heightPx: 20, align: "left" });
const table = (id: string, cells: Block[][]): TableBlock => ({ kind: "table", id, revision: 0, rows: [{ cells: cells.map((blocks, i) => ({ id: `${id}${i}`, blocks })) }] });
const docOf = (...blocks: Block[]): Document => ({ ...blankDocument(), blocks });
const all = (from: string, to: string, end: number): DocSelection => ({ anchor: { blockId: from, offset: 0 }, focus: { blockId: to, offset: end }, all: true });
const ids = (blocks: readonly Block[]): string[] => blocks.map((b) => b.id);
const taken = (doc: Document, { anchor, focus, all }: DocSelection): string[] => ids(excerptOf(doc, emptyReview("d"), anchor, focus, all)!.doc.blocks);
const html = (doc: Document, { anchor, focus, all }: DocSelection): string => copyRange(doc, emptyReview("d"), anchor, focus, undefined, undefined, all).html;
const pictures = (text: string): number => text.split("<img").length - 1;
const after = (doc: Document, selection: DocSelection, cmd = deleteBackward()): Document => applyOps(doc, cmd({ doc, selection })!.ops);

const letter = docOf(picture("logo"), para("a", "Dear Ms Lindqvist,"), picture("shelf"), para("b", "Tom"), picture("seal"));
const whole = all("a", "b", 3);

describe("everything is selected", () => {
  it("copies the pictures above the first line and below the last", () => {
    expect(taken(letter, whole)).toEqual(["logo", "a", "shelf", "b", "seal"]);
    expect(pictures(html(letter, whole))).toBe(3);
  });
  it("copies only what is between, if the text was selected by hand", () => {
    const { all: _, ...byHand } = whole;
    expect(taken(letter, byHand)).toEqual(["a", "shelf", "b"]);
    expect(pictures(html(letter, byHand))).toBe(1);
    expect(ids(after(letter, byHand).blocks)).toEqual(["logo", "a", "seal"]);
  });
  it("is gone when it is deleted or typed over, but for the paragraph that is written in", () => {
    expect(ids(after(letter, whole).blocks)).toEqual(["a"]);
    const typed = after(letter, whole, insertText("x"));
    expect(typed.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.id))).toEqual(["x"]);
  });
  it("with one paragraph", () => {
    const one = docOf(picture("logo"), para("a", "Hello"));
    expect(taken(one, all("a", "a", 5))).toEqual(["logo", "a"]);
    expect(pictures(html(one, all("a", "a", 5)))).toBe(1);
    expect(ids(after(one, all("a", "a", 5)).blocks)).toEqual(["a"]);
  });
  it("copies a picture in a cell before the first letter", () => {
    const head = docOf(table("t", [[picture("logo")], [para("address", "Mill Lane 4")]]), para("b", "Tom"));
    const copied = excerptOf(head, emptyReview("d"), { blockId: "address", offset: 0 }, { blockId: "b", offset: 3 }, true)!.doc.blocks[0] as TableBlock;
    expect(ids(copied.rows[0]!.cells[0]!.blocks)).toEqual(["logo"]);
    expect(pictures(html(head, all("address", "b", 3)))).toBe(1);
  });
  it("leaves hidden paragraphs where they are when it is deleted", () => {
    const doc = docOf(para("h", "anchor", true), picture("logo"), para("a", "Hello"), para("b", "Tom"));
    expect(ids(after(doc, all("a", "b", 3)).blocks)).toEqual(["h", "a"]);
  });
  it("is deleted with its notes, though the last letter is in one", () => {
    const refers = para("a", "One");
    refers.runs.push({ text: "1", style: { ...DEFAULT_CHAR_STYLE, footnoteRef: "f" } });
    const doc: Document = { ...docOf(refers, para("b", "Two"), picture("seal")), footnotes: { f: [para("n", "A note")] } };
    const left = after(doc, all("a", "n", 6), insertText("x"));
    expect(left.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.id))).toEqual(["x"]);
    expect(taken(doc, all("a", "n", 6))).toEqual(["a", "b", "seal"]);
  });
  it("of a header is only the header", () => {
    const doc = letter;
    const banded: Document = { ...doc, section: { ...doc.section, header: [picture("small"), para("h", "Halden")] } };
    expect(taken(banded, all("h", "h", 6))).toEqual(["small", "h"]);
    const left = after(banded, all("h", "h", 6));
    expect(ids(left.section.header!)).toEqual(["h"]);
    expect(ids(left.blocks)).toEqual(ids(doc.blocks));
  });
  it("of a text box is only the text of that box", () => {
    const box = (id: string, text: string): Block => ({ kind: "shape", id, revision: 0, shapeType: "rect", widthPx: 90, heightPx: 40, text: { blocks: [para(`${id}-text`, text)] } }) as unknown as Block;
    const doc = docOf(box("one", "First"), box("two", "Second"), para("a", "Body"));
    const of = html(doc, all("one-text", "one-text", 5));
    expect(of).toContain("First");
    expect(of).not.toMatch(/Second|Body/);
    expect(ids(after(doc, all("one-text", "one-text", 5)).blocks)).toEqual(["one", "two", "a"]);
  });
  it("ends with what somebody else does, for what they made isn't selected", () => {
    const op: Op = { type: "insertBlock", at: 5, block: picture("theirs") } as unknown as Op;
    expect(selectionPast(whole, op, (p) => p, null, false).all).toBeUndefined();
    expect(selectionIn(letter, letter, whole)?.all).toBeUndefined();
  });
  it("can still be deleted after somebody else's edit, though it ended in a note", () => {
    const refers = para("a", "One");
    refers.runs.push({ text: "1", style: { ...DEFAULT_CHAR_STYLE, footnoteRef: "f" } });
    const doc: Document = { ...docOf(refers, para("b", "Two")), footnotes: { f: [para("n", "A note")] } };
    const theirs: Op = { type: "insertText", at: { blockId: "b", offset: 1 }, text: "x" };
    const done = applyEdit(doc, theirs);
    const selection = selectionPast(allSoFar(doc, all("a", "n", 6)), theirs, done.mapPosition, null, false);
    expect(after(done.doc, selection).blocks.map((b) => textOfRuns((b as Paragraph).runs))).toEqual([""]);
  });
  // What is cut is what is copied: nothing is lost, and nothing is there twice after pasting.
  it("cuts exactly what it copies, whatever the document is made of", () => {
    let seed = 7;
    const pick = (n: number): number => (seed = (seed * 48271) % 2147483647) % n;
    for (let i = 0; i < 400; i++) {
      let n = 0;
      const id = (): string => `x${n++}`;
      const simple = (): Block => (pick(3) === 0 ? picture(id()) : para(id(), pick(5) === 0 ? "" : `text ${n}`, pick(7) === 0));
      const cell = (): Block[] => Array.from({ length: 1 + pick(3) }, simple);
      const doc = docOf(...Array.from({ length: 1 + pick(5) }, (): Block => (pick(4) === 0 ? table(id(), Array.from({ length: 1 + pick(3) }, cell)) : simple())));
      const seen = bodyParagraphs(doc).filter((p) => !isHiddenParagraph(p));
      const [first, last] = [seen[0], seen.at(-1)];
      if (!first || !last || (first === last && textOfRuns(first.runs) === "")) continue;
      const selection = all(first.id, last.id, textOfRuns(last.runs).length);
      const things = (blocks: readonly Block[]): string[] => blocks.flatMap((b) => (b.kind === "table" ? b.rows.flatMap((r) => r.cells.flatMap((c) => things(c.blocks))) : b.kind === "image" ? [b.id] : textOfRuns((b as Paragraph).runs) && !isHiddenParagraph(b as Paragraph) ? [textOfRuns((b as Paragraph).runs)] : []));
      const copied = excerptOf(doc, emptyReview("d"), selection.anchor, selection.focus, true);
      const left = after(doc, selection);
      expect(things(left.blocks), JSON.stringify(doc.blocks)).toEqual([]);
      if (copied) expect(things(copied.doc.blocks)).toEqual(things(doc.blocks));
      expect(pictures(html(doc, selection))).toBe(things(doc.blocks).filter((x) => x.startsWith("x")).length);
      for (const b of left.blocks) if (b.kind === "table") for (const c of b.rows[0]!.cells) expect(c.blocks.some((x) => x.kind === "paragraph")).toBe(true);
    }
  });
  it("is suggested to go while suggesting, and comes back when that is rejected", () => {
    const s = new Suggesting(letter);
    s.selection = whole;
    expect(s.run(deleteBackward())).toBe(true);
    expect(s.review.suggestions.filter((x) => x.structural).length).toBeGreaterThanOrEqual(3);
    s.apply(rejectAllSuggestions(s.doc, s.review).ops);
    expect(ids(s.doc.blocks)).toEqual(ids(letter.blocks));
  });
});
