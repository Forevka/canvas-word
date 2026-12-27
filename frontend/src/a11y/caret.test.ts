import { describe, expect, it } from "vitest";
import type { Block, Document, Paragraph } from "@cw/shared";
import { describeCaretMove, type CaretPlace } from "./caret";

const para = (id: string, text: string, style: object = {}): Paragraph => ({ kind: "paragraph", id, revision: 0, style: { ...style }, runs: [{ text, style: {} }] }) as unknown as Paragraph;
const docOf = (...blocks: Block[]): Document => ({ blocks, section: {}, stylesheet: { styles: [{ id: "Heading2", name: "Heading 2" }] } }) as unknown as Document;
/** The caret at a place; lines break where told. */
const at = (doc: Document, blockId: string, offset: number, over: Partial<CaretPlace> = {}): CaretPlace => ({
  doc, selection: { anchor: { blockId, offset }, focus: { blockId, offset } }, line: { start: 0, end: 100 }, page: "1", ...over,
});

describe("moving", () => {
  const doc = docOf(para("a", "Hello big world, bye"), para("b", ""), para("h", "Costs", { namedStyle: "Heading2" }), para("l", "milk", { list: { listId: "x", level: 0 } }));
  const say = (from: [string, number], to: [string, number], over: Partial<CaretPlace> = {}): string | null => describeCaretMove(at(doc, ...from, over), at(doc, ...to, over));

  it("says the character after one step, by name if it has no sound", () => {
    expect(say(["a", 0], ["a", 1])).toBe("e");
    expect(say(["a", 6], ["a", 5])).toBe("space");
    expect(say(["a", 19], ["a", 20])).toBe("end of paragraph");
  });
  it("counts an emoji as one step", () => {
    const d = docOf(para("e", "a👩‍👩‍👧b"));
    expect(describeCaretMove(at(d, "e", 0), at(d, "e", 1))).toBe("👩‍👩‍👧");
    expect(describeCaretMove(at(d, "e", 1), at(d, "e", 9))).toBe("b");
  });
  it("says the word after a longer jump in the line, and the character at the line's ends", () => {
    expect(say(["a", 0], ["a", 6])).toBe("big");
    expect(say(["a", 6], ["a", 0])).toBe("H");
    expect(say(["a", 0], ["a", 5])).toBe("Hello");
    const line = { start: 0, end: 20 };
    expect(say(["a", 16], ["a", 20], { line })).toBe("bye");
    expect(say(["a", 0], ["a", 20], { line })).toBe("end of paragraph");
  });
  it("says the line after moving to another", () => {
    expect(describeCaretMove(at(doc, "a", 2, { line: { start: 0, end: 6 } }), at(doc, "a", 12, { line: { start: 6, end: 20 } }))).toBe("big world, bye");
    expect(say(["a", 3], ["b", 0])).toBe("blank");
  });
  it("says the line where a wrapped line's end is the next one's start", () => {
    const d = docOf(para("z", "你好世界"));
    expect(describeCaretMove(at(d, "z", 2, { line: { start: 2, end: 4 } }), at(d, "z", 0, { line: { start: 0, end: 2 } }))).toBe("你好");
  });
  it("says what kind of paragraph it has come to", () => {
    expect(say(["a", 0], ["h", 0])).toBe("heading 2, Costs");
    expect(say(["a", 0], ["l", 0], { marker: "3." })).toBe("3., milk");
    expect(say(["a", 0], ["l", 0], { marker: "•" })).toBe("bullet, milk");
    expect(describeCaretMove(at(doc, "a", 0), at(doc, "h", 0, { page: "2" }))).toBe("page 2, heading 2, Costs");
  });
  it("says nothing when nothing moved, or while selecting", () => {
    expect(say(["a", 3], ["a", 3])).toBeNull();
    expect(describeCaretMove(at(doc, "a", 0), { ...at(doc, "a", 0), selection: { anchor: { blockId: "a", offset: 0 }, focus: { blockId: "a", offset: 4 } } })).toBeNull();
  });
});

it("says where in a table it is, on the way in, inside, and out", () => {
  const cell = (id: string, colSpan?: number) => ({ blocks: [para(id, id)], ...(colSpan ? { colSpan } : {}) });
  const table = { kind: "table", id: "t", revision: 0, rows: [{ cells: [cell("wide", 2), cell("c3")] }, { cells: [cell("x"), cell("y"), cell("z")] }] } as unknown as Block;
  const doc = docOf(para("p", "before"), table);
  const say = (from: string, to: string) => describeCaretMove(at(doc, from, 0), at(doc, to, 0));
  expect(say("p", "wide")).toBe("table with 2 rows and 3 columns, row 1 column 1, wide");
  expect(say("wide", "c3")).toBe("row 1 column 3, c3");
  expect(say("c3", "p")).toBe("out of table, before");

  const tall = { kind: "table", id: "t2", revision: 0, rows: [{ cells: [{ blocks: [para("A", "A")], rowSpan: 2 }, cell("B")] }, { cells: [cell("C")] }] } as unknown as Block;
  expect(describeCaretMove(at(docOf(tall), "B", 0), at(docOf(tall), "C", 0))).toBe("row 2 column 2, C");
});

describe("editing", () => {
  const move = (before: string, a: number, after: string, b: number) => describeCaretMove(at(docOf(para("p", before)), "p", a), at(docOf(para("p", after)), "p", b));
  it("says what was deleted, backwards, forwards and by the word", () => {
    expect(move("cat", 3, "ca", 2)).toBe("deleted t");
    expect(move("cat", 1, "ct", 1)).toBe("deleted a");
    expect(move("a b", 2, "ab", 1)).toBe("deleted space");
    expect(move("one two", 7, "one ", 4)).toBe("deleted two");
  });
  it("leaves typing to the screen reader", () => {
    expect(move("ca", 2, "cat", 3)).toBeNull();
  });
  it("says that a new paragraph is empty", () => {
    expect(describeCaretMove(at(docOf(para("p", "end")), "p", 3), at(docOf(para("p", "end"), para("q", "")), "q", 0))).toBe("blank");
  });
});
