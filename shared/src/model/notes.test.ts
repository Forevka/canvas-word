import { describe, expect, it } from "vitest";
import { applyOps, blankDocument, bodyParagraphs, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, renumberedNotes, textOfRuns, withNotes, type Document, type Paragraph } from "../index";

/** "one[1]" is a paragraph with a footnote; its id is the text before it. */
const para = (text: string): Paragraph => {
  const [, words, number] = /^(\w+)(?:\[(\d+)\])?$/.exec(text)!;
  const mark = number ? [{ text: number, style: { ...DEFAULT_CHAR_STYLE, footnoteRef: `note ${words}` } }] : [];
  return { kind: "paragraph", id: words!, revision: 0, runs: [{ text: words!, style: DEFAULT_CHAR_STYLE }, ...mark], style: DEFAULT_PARA_STYLE };
};
const doc = (...paragraphs: string[]): Document => ({ ...blankDocument(), blocks: paragraphs.map(para) });
const words = (d: Document): string => bodyParagraphs(d).map((p) => textOfRuns(p.runs)).join(" ");

describe("the numbers of notes", () => {
  const three = doc("one[1]", "two[2]", "three[3]");

  it.each([
    ["one is gone", doc("one", "two[2]", "three[3]"), "one two1 three2"],
    ["one came", doc("one[1]", "new[2]", "two[2]", "three[3]"), "one1 new2 two3 three4"],
    ["they are in another order", doc("three[3]", "one[1]", "two[2]"), "three1 one2 two3"],
    ["there are more than nine", doc(...Array.from({ length: 11 }, (_, i) => `p${i}[${i === 0 ? 1 : i}]`)), Array.from({ length: 11 }, (_, i) => `p${i}${i + 1}`).join(" ")],
  ])("are right again when %s", (_, after, want) => {
    expect(words(applyOps(after, renumberedNotes(three, after)))).toBe(want);
  });

  it("leave the text beside them alone, with both kinds in one paragraph", () => {
    const mark = (text: string, note: object) => ({ text, style: { ...DEFAULT_CHAR_STYLE, ...note } });
    const both = (foot: string, end: string): Paragraph => ({ ...para("both"), runs: [mark("both", {}), mark(foot, { footnoteRef: "f" }), mark("and", {}), mark(end, { endnoteRef: "e" }), mark("after", {})] });
    const before = doc(...Array.from({ length: 9 }, (_, i) => `p${i}[${i + 1}]`));
    const after = { ...before, blocks: [...before.blocks, both("1", "7")] };
    expect(words(applyOps(after, renumberedNotes(before, after)))).toMatch(/both10and1after$/);
  });

  it("stay as they are while the notes are the same, unless all are to be right", () => {
    const wrong = doc("one[1]", "two[3]", "three[3]");
    expect(renumberedNotes(three, wrong)).toEqual([]);
    expect(words(applyOps(wrong, renumberedNotes(undefined, wrong)))).toBe("one1 two2 three3");
  });

  it("only depend on ops with a mark in them", () => {
    expect(withNotes([{ type: "insertBlock", index: 0, block: para("one[1]") }])).toBe(true);
    expect(withNotes([{ type: "insertBlock", index: 0, block: para("one") }, { type: "removeBlock", blockId: "one" }])).toBe(false);
  });
});
