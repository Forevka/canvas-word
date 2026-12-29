import { describe, expect, it } from "vitest";
import { applyOps, blankDocument, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type Block, type Document, type Op, type Paragraph, type ShapeBlock, type TableBlock } from "@cw/shared";
import { cellsIn, endOfTyped, positionIn, selectionIn, takesPlace } from "./caret";

const p = (id: string, text = id): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: DEFAULT_CHAR_STYLE }], style: DEFAULT_PARA_STYLE });
const doc = (...blocks: Block[]): Document => ({ ...blankDocument(), blocks });
const table = (rows: string[][]): TableBlock => ({ kind: "table", id: "t", revision: 0, rows: rows.map((r) => ({ cells: r.map((id) => ({ id, blocks: [p(`${id}-p`)] })) })) });

describe("a caret when an earlier version is restored", () => {
  const at = (before: string, after: string): string => {
    const offset = before.indexOf("|");
    const is = doc(p("a", after));
    const to = positionIn(is, doc(p("a", before.replace("|", ""))), { blockId: "a", offset })!;
    return `${after.slice(0, to.offset)}|${after.slice(to.offset)}`;
  };

  it("stays between the same words", () => {
    expect(at("trained on labels m01 m02 |that people gave", "trained on labels that people gave")).toBe("trained on labels |that people gave");
    expect(at("trained |on labels m01", "trained on labels")).toBe("trained |on labels");
    expect(at("on labels|", "They are trained on labels")).toBe("They are trained on labels|");
    expect(at("one two| three", "one 2 three")).toBe("one 2| three");
    expect(at("gone|", "")).toBe("|");
  });

  it("isn't put into the middle of a sign", () => {
    expect(at("a\u{1F600}|", "a\u{1F601}")).toBe("a\u{1F601}|");
    expect(at("\u{1F600}|b", "\u{1FA00}b")).toBe("\u{1FA00}|b"); // the same second half
  });

  it("goes to the nearest paragraph that is there, if its own isn't", () => {
    const before = doc(p("a", "first"), p("b"), p("c"), p("d", "last"));
    const c = { blockId: "c", offset: 1 };
    expect(positionIn(doc(p("a", "first"), p("d", "last")), before, c)).toEqual({ blockId: "a", offset: 5 });
    expect(positionIn(doc(p("d", "last")), before, c)).toEqual({ blockId: "d", offset: 0 });
    expect(positionIn(doc(p("x", "other"), p("y", "one")), before, c)).toEqual({ blockId: "y", offset: 3 });
  });

  it("leaves a table that isn't there, and a note", () => {
    const before = doc(p("a", "first"), table([["c1", "c2"]]), p("b"));
    expect(positionIn(doc(p("a", "first"), p("b")), before, { blockId: "c2-p", offset: 2 })).toEqual({ blockId: "a", offset: 5 });
    const noted = { ...doc({ ...p("a", "first"), runs: [{ text: "first", style: DEFAULT_CHAR_STYLE }, { text: "1", style: { ...DEFAULT_CHAR_STYLE, footnoteRef: "n" } }] }, p("b")), footnotes: { n: [p("note")] } };
    expect(positionIn(doc(p("a", "first"), p("b")), noted, { blockId: "note", offset: 2 })).toEqual({ blockId: "a", offset: 5 });
  });
});

describe("a text box when an earlier version is restored", () => {
  const box = (...blocks: Paragraph[]): Block => ({ kind: "shape", id: "s", revision: 0, text: { blocks } }) as unknown as ShapeBlock;
  const before = doc(p("a", "first"), box(p("s1", "in it"), p("s2")), p("b"));

  it("keeps the caret, or it goes to the text above when the box isn't there", () => {
    expect(positionIn(doc(p("a", "first"), box(p("s1", "in it")), p("b")), before, { blockId: "s2", offset: 1 })).toEqual({ blockId: "s1", offset: 5 });
    expect(positionIn(doc(p("a", "first"), p("b")), before, { blockId: "s2", offset: 1 })).toEqual({ blockId: "a", offset: 5 });
  });
});

describe("a selection when an earlier version is restored", () => {
  const from = (a: string, x: number, b: string, y: number) => ({ anchor: { blockId: a, offset: x }, focus: { blockId: b, offset: y } });
  const before = doc(p("a", "one two three"), p("n", "new text"), p("d", "last"));

  it("stays if its text is there", () => {
    expect(selectionIn(doc(p("a", "And one two three")), before, from("a", 4, "a", 7))).toEqual(from("a", 8, "a", 11));
    expect(selectionIn(doc(p("a", "And one two three")), before, from("a", 7, "a", 4))).toEqual(from("a", 11, "a", 8));
  });

  it("doesn't take in what came back", () => {
    expect(selectionIn(doc(p("a", "one 2 and two three")), before, from("a", 3, "a", 7))).toEqual(from("a", 13, "a", 13));
    expect(selectionIn(doc(p("a", "one two three"), p("x", "came back"), p("d", "last")), before, from("n", 0, "d", 2))).toEqual(from("d", 2, "d", 2));
  });
});

describe("where the text ends that isn't saved yet", () => {
  const typed = (blockId: string, offset: number, text: string): Op => ({ type: "insertText", at: { blockId, offset }, text, style: DEFAULT_CHAR_STYLE });

  it("is behind the last of it, also when some was deleted again", () => {
    expect(endOfTyped([])).toBeNull();
    expect(endOfTyped([typed("a", 4, "f"), typed("a", 5, "o")])).toEqual({ blockId: "a", offset: 6 });
    expect(endOfTyped([typed("a", 4, "foo"), { type: "deleteRange", blockId: "a", start: 6, end: 7 }])).toEqual({ blockId: "a", offset: 6 });
  });
});

describe("selected cells when somebody else edits", () => {
  const before = doc(p("a"), table([["c1", "c2"], ["c3", "c4"]]));
  const selected = { tableId: "t", anchor: { row: 1, col: 0 }, focus: { row: 1, col: 1 } };

  it("stay selected, wherever they are then", () => {
    expect(cellsIn(doc(p("a", "more"), before.blocks[1]!), before, selected)).toEqual(selected);
    expect(cellsIn(doc(p("a"), table([["c3", "c4"]])), before, selected)).toEqual({ tableId: "t", anchor: { row: 0, col: 0 }, focus: { row: 0, col: 1 } });
    expect(cellsIn(doc(p("a"), table([["c1", "c2"], ["n1", "n2"], ["c3", "c4"]])), before, selected)).toEqual({ tableId: "t", anchor: { row: 2, col: 0 }, focus: { row: 2, col: 1 } });
    expect(cellsIn(doc(p("a"), table([["n1", "c1", "c2"], ["n2", "c3", "c4"]])), before, selected)).toEqual({ tableId: "t", anchor: { row: 1, col: 1 }, focus: { row: 1, col: 2 } });
  });

  it("aren't any more when somebody has put others among them", () => {
    const both = { tableId: "t", anchor: { row: 0, col: 0 }, focus: { row: 1, col: 1 } };
    expect(cellsIn(doc(p("a"), table([["c1", "c2"], ["n1", "n2"], ["c3", "c4"]])), before, both)).toBeNull();
    expect(cellsIn(doc(p("a"), table([["c1", "c2"], ["c3", "c4"], ["n1", "n2"]])), before, both)).toEqual(both);
  });

  it("aren't any more when one at a corner is gone, or the table", () => {
    expect(cellsIn(doc(p("a"), table([["c1"], ["c3"]])), before, selected)).toBeNull();
    expect(cellsIn(doc(p("a")), before, selected)).toBeNull();
  });
});

it("the place of a caret is gone with its row, column or paragraph, not when that is joined, moved or beside it", () => {
  const before = doc(p("a"), table([["c1", "c2"], ["c3", "c4"]]), p("b"));
  const taken = (blockId: string, op: Op): boolean => takesPlace(before, op, applyOps(before, [op]), { blockId, offset: 1 });
  expect(taken("c1-p", { type: "removeTableRow", tableId: "t", rowIndex: 0 })).toBe(true);
  expect(taken("c3-p", { type: "removeTableRow", tableId: "t", rowIndex: 0 })).toBe(false);
  expect(taken("c2-p", { type: "removeBlock", blockId: "t" })).toBe(true);
  expect(taken("b", { type: "removeBlock", blockId: "b" })).toBe(true);
  expect(taken("b", { type: "removeBlock", blockId: "b", moved: true })).toBe(false);
  // Of an earlier version somebody is told, and writing goes on at the nearest place.
  expect(taken("b", { type: "setDocument", doc: doc(p("a")) } as Op)).toBe(false);
});
