// What keys, buttons and pasting do while suggesting: rejecting gives the document as it was,
// accepting the one that the same steps give directly.
import { describe, expect, it } from "vitest";
import {
  acceptSuggestion, applyOp, bakeReview, blankDocument, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, rejectSuggestion, shownSuggestions, textOfRuns,
  type Block, type CharStyle, type Document, type Paragraph, type TableBlock,
} from "@cw/shared";
import { adjustIndentCmd, tabIndent, applyHeading, changeCaseCmd, clearCharFormatting, deleteBackward, deleteForward, deleteNoteCmd, deleteTableRowCmd, insertText, setAlignment, setCharStyle, splitParagraph, toggleList } from "../editor/commands";
import { insertPasted } from "../editor/paste";
import type { Command } from "../editor/state";
import { struckIn } from "./struck";
import { Suggesting } from "./test-suggesting";

const p = (id: string, ...runs: (string | [string, Partial<CharStyle>])[]): Paragraph =>
  ({ kind: "paragraph", id, revision: 0, style: DEFAULT_PARA_STYLE, runs: runs.map((r) => (typeof r === "string" ? { text: r, style: DEFAULT_CHAR_STYLE } : { text: r[0], style: { ...DEFAULT_CHAR_STYLE, ...r[1] } })) });
const docOf = (...blocks: Block[]): Document => ({ ...blankDocument(), blocks });
const sel = (a: string, i: number, b = a, j = i) => ({ anchor: { blockId: a, offset: i }, focus: { blockId: b, offset: j } });
type Where = ReturnType<typeof sel>;

const texts = (blocks: readonly Block[]): string[] =>
  blocks.flatMap((b) => (b.kind === "paragraph" ? [textOfRuns(b.runs)] : b.kind === "table" ? b.rows.flatMap((r) => r.cells.map((c) => texts(c.blocks).join("/"))) : []));
/** Everything but revisions, and what is off is absent. */
const plain = (doc: Document): unknown => JSON.parse(JSON.stringify(doc.blocks, (k, v: unknown) => (k === "revision" || k === "id" ? undefined : v)));
const settled = (e: Suggesting, how: "accept" | "reject"): Document => bakeReview(e.doc, e.review, how);
const cards = (e: Suggesting): number => shownSuggestions(e.doc, e.review).length;
const after = (doc: Document, at: Where, ...commands: Command[]): Suggesting => {
  const e = new Suggesting(doc);
  e.selection = at;
  for (const c of commands) e.run(c);
  return e;
};
const directly = (doc: Document, at: Where, ...commands: Command[]): Document => {
  let selection = at;
  for (const c of commands) {
    const t = c({ doc, selection } as Parameters<Command>[0]);
    if (!t) continue;
    doc = t.ops.reduce((d, op) => applyOp(d, op).doc, doc);
    selection = (t.selectionAfter as Where | null) ?? selection;
  }
  return doc;
};

describe("deleting key by key", () => {
  const doc = (): Document => docOf(p("a", "Payment is due"), p("b", "today"));
  it.each<[string, Command, Where]>([
    ["Delete", deleteForward(), sel("a", 0)],
    ["Backspace", deleteBackward(), sel("a", 14)],
    ["Ctrl+Delete", deleteForward("word"), sel("a", 0)],
    ["Ctrl+Backspace", deleteBackward("word"), sel("a", 14)],
  ])("goes on with %s, and is one suggestion", (_name, key, at) => {
    for (const times of [1, 2, 3]) {
      const e = after(doc(), at, ...Array<Command>(times).fill(key));
      expect(texts(settled(e, "accept").blocks)).toEqual(texts(directly(doc(), at, ...Array<Command>(times).fill(key)).blocks));
      expect(plain(settled(e, "reject"))).toEqual(plain(doc()));
      expect(cards(e)).toBe(1);
    }
  });

  it("passes over what is struck, and goes on to the next paragraph", () => {
    const gone = after(doc(), sel("a", 8, "a", 11), deleteBackward()); // "is "
    gone.selection = sel("a", 7);
    for (let i = 0; i < 5; i++) gone.run(deleteForward()); // the blank, "due" and the end
    expect(texts(settled(gone, "accept").blocks)).toEqual(["Paymenttoday"]);
    expect(plain(settled(gone, "reject"))).toEqual(plain(doc()));
    const word = after(doc(), sel("a", 11, "a", 14), deleteBackward()); // "due"
    word.selection = sel("a", 14);
    word.run(deleteBackward("word"));
    expect(texts(settled(word, "accept").blocks)).toEqual(["Payment ", "today"]);
  });

  it("and then typing keeps what is typed", () => {
    for (const [key, at] of [[deleteForward(), 8], [deleteBackward(), 10], [deleteForward("word"), 8]] as const) {
      const e = after(doc(), sel("a", at), key, insertText("w"), insertText("as "));
      expect(texts(settled(e, "accept").blocks)[0]).toContain("was ");
      expect(plain(settled(e, "reject"))).toEqual(plain(doc()));
    }
  });

  it("finds what was typed inside a struck word, and not the word", () => {
    const e = after(doc(), sel("a", 0, "a", 7), deleteBackward());
    e.selection = sel("a", 3);
    e.run(insertText("new"));
    expect(struckIn(e.review, "a")).toEqual([{ start: 0, end: 3 }, { start: 6, end: 10 }]);
    expect(texts(settled(e, "accept").blocks)[0]).toBe("new is due");
    e.selection = sel("a", 0);
    e.run(deleteForward());
    expect(texts(settled(e, "accept").blocks)[0]).toBe("ew is due");
  });

  it("takes back one's own new letters", () => {
    const e = after(doc(), sel("a", 7), insertText("x"), insertText("y"), deleteBackward(), deleteBackward(), deleteBackward());
    expect(texts(settled(e, "accept").blocks)[0]).toBe("Paymen is due");
    expect(cards(e)).toBe(1);
  });
});

it("Ctrl+Delete and Ctrl+Backspace take a word with its blanks, as Word does", () => {
  const gone = (text: string, offset: number, key: Command): string => texts(directly(docOf(p("a", text)), sel("a", offset), key).blocks)[0]!;
  expect(gone("one two three", 4, deleteForward("word"))).toBe("one three");
  expect(gone("one two three", 5, deleteForward("word"))).toBe("one tthree");
  expect(gone("one   two", 3, deleteForward("word"))).toBe("onetwo");
  expect(gone("one two three", 8, deleteBackward("word"))).toBe("one three");
  expect(gone("one two three", 6, deleteBackward("word"))).toBe("one o three");
  expect(gone("one, two", 4, deleteBackward("word"))).toBe("one two");
});

describe("formatting of text", () => {
  const mixed = (): Document => docOf(p("a", "plain ", ["bold", { bold: true }], " then ", ["red", { color: "#ff0000", fontSizePx: 30 }], " end"));
  it.each<[string, Command]>([
    ["bold", setCharStyle({ bold: true })],
    ["a size", setCharStyle({ fontSizePx: 20 })],
    ["a color and italic", setCharStyle({ color: "#00ff00", italic: true })],
    ["none", clearCharFormatting()],
  ])("%s over mixed text: each word gets the look back that it had, with one decision", (_name, command) => {
    const e = after(mixed(), sel("a", 2, "a", 21), command);
    expect(cards(e)).toBe(1);
    expect(plain(settled(e, "accept"))).toEqual(plain(directly(mixed(), sel("a", 2, "a", 21), command)));
    e.settle(e.review.suggestions[1]!.id, rejectSuggestion);
    expect(e.review.suggestions).toEqual([]);
    const looks = (d: Document): unknown => (d.blocks[0] as Paragraph).runs.map(({ text, style }) => [text, style.bold, style.italic, style.color, style.fontSizePx]);
    expect(looks(e.doc)).toEqual(looks(mixed()));
  });

  it("twice over the same text is undone from the last one on", () => {
    const e = after(mixed(), sel("a", 0, "a", 14), setCharStyle({ fontSizePx: 20 }), setCharStyle({ fontSizePx: 40 }));
    expect(plain(settled(e, "reject"))).toEqual(plain(mixed()));
  });
});

describe("the look of paragraphs", () => {
  const doc = (): Document => docOf(p("a", "Terms ", ["and", { bold: true }], " more"), p("b", "second"), p("c", "third"));
  it.each<[string, Command, number]>([
    ["a heading", applyHeading(2), 2],
    ["alignment", setAlignment("center"), 2],
    ["indents", adjustIndentCmd(24), 2],
    ["the Tab key", tabIndent(1), 2],
    ["a list", toggleList("bullet"), 2],
  ])("%s goes back as a whole", (_name, command, count) => {
    const at = sel("a", 0, "b", 6);
    const e = after(doc(), at, command);
    expect(cards(e)).toBe(count);
    expect(plain(settled(e, "accept"))).toEqual(plain(directly(doc(), at, command)));
    expect(plain(settled(e, "reject"))).toEqual(plain(doc()));
    for (const s of shownSuggestions(e.doc, e.review)) e.settle(s.id, rejectSuggestion);
    expect([plain(e.doc), e.review.suggestions]).toEqual([plain(doc()), []]);
  });

  it("goes back only as far as nobody has changed it since", () => {
    const e = after(doc(), sel("b", 0), applyHeading(1));
    e.apply([{ type: "setParaStyle", blockId: "b", patch: { align: "right" } }]);
    e.settle(shownSuggestions(e.doc, e.review)[0]!.id, rejectSuggestion);
    expect(plain(e.doc)).toEqual(plain(applyOp(doc(), { type: "setParaStyle", blockId: "b", patch: { align: "right" } }).doc));
  });

  it("is no suggestion of its own in a paragraph that one suggests oneself", () => {
    const e = after(doc(), sel("b", 6), splitParagraph(), insertText("new"));
    const before = e.review.suggestions.length;
    e.run(setAlignment("right"));
    expect(e.review.suggestions).toHaveLength(before);
    expect(plain(settled(e, "reject"))).toEqual(plain(doc()));
  });
});

describe("changing case", () => {
  const doc = (): Document => docOf(p("a", "the ", ["quick", { bold: true }], " BROWN fox"));
  it("is new text in place of the old", () => {
    const e = after(doc(), sel("a", 4, "a", 19), changeCaseCmd("upper"));
    expect(plain(settled(e, "accept"))).toEqual(plain(directly(doc(), sel("a", 4, "a", 19), changeCaseCmd("upper"))));
    expect(plain(settled(e, "reject"))).toEqual(plain(doc()));
    // What doesn't change is left alone.
    expect(e.review.suggestions.map((s) => s.kind).sort()).toEqual(["delete", "delete", "insert", "insert"]);
  });

  it("again and again changes the same words", () => {
    const e = after(doc(), sel("a", 0, "a", 19), changeCaseCmd("upper"), changeCaseCmd("lower"), changeCaseCmd("title"));
    expect(texts(settled(e, "accept").blocks)).toEqual(["The Quick Brown Fox"]);
    expect(plain(settled(e, "reject"))).toEqual(plain(doc()));
  });
});

it("a deleted note stays until that is accepted", () => {
  const doc = { ...docOf(p("a", "noted", ["1", { footnoteRef: "f" }], " here")), footnotes: { f: [p("n", "the note")] } };
  const e = after(doc, sel("a", 0), deleteNoteCmd("footnote", "f"));
  expect(e.doc.footnotes).toEqual(doc.footnotes);
  expect(texts(settled(e, "reject").blocks)).toEqual(["noted1 here"]);
  expect(texts(settled(e, "accept").blocks)).toEqual(["noted here"]);
  expect(e.run(deleteNoteCmd("footnote", "f"))).toBe(false);
});

it("a row whose deletion is rejected comes back with each cell in its column, whatever columns there are by then", () => {
  const cell = (id: string) => ({ id: `c${id}`, blocks: [p(id, id)] });
  const doc = docOf({ kind: "table", id: "t", revision: 0, rows: ["a", "b", "c"].map((r) => ({ cells: [cell(`${r}1`), cell(`${r}2`), cell(`${r}3`)] })) }, p("end", "end"));
  const e = after(doc, sel("b1", 0), deleteTableRowCmd());
  const [suggested] = e.review.suggestions;
  e.apply([{ type: "removeTableColumn", tableId: "t", colIndex: 1 }, { type: "insertTableColumn", tableId: "t", colIndex: 0, cells: [cell("x"), cell("y")] }]);
  e.settle(suggested!.id, rejectSuggestion);
  expect(texts(e.doc.blocks)).toEqual(["x", "a1", "a3", "", "b1", "b3", "y", "c1", "c3", "end"]);
});

it("rows whose deletions are rejected one by one, in any order, have all their text again", () => {
  let seed = 5;
  const random = (n: number): number => (seed = (seed * 48271) % 2147483647) % n;
  const cell = (id: string, rowSpan?: number) => ({ id: `c${id}`, blocks: [p(id, id)], ...(rowSpan ? { rowSpan } : {}) });
  for (let round = 0; round < 400; round++) {
    const tall = 1 + random(3); // "a1" is over so many rows
    const columns = ["a", "b", "c"].slice(0, 2 + random(2));
    const rows = Array.from({ length: 6 }, (_, y) => ({ cells: columns.filter((c) => c !== "a" || y < 2 || y > tall).map((c) => cell(c + y, c + y === "a1" && tall > 1 ? tall : undefined)) }));
    const e = after(docOf({ kind: "table", id: "t", revision: 0, rows } as TableBlock, p("end", "end")), sel("b0", 0));
    const log = [`over ${tall}`];
    const before = texts(e.doc.blocks).sort();
    for (let i = 0; i < 4; i++) {
      const live = texts((e.doc.blocks[0] as TableBlock).rows.flatMap((r) => r.cells.flatMap((c) => c.blocks))).filter((x) => x.startsWith("b"));
      const at = live[random(live.length)]!;
      log.push(at);
      e.selection = sel(at, 0);
      e.run(deleteTableRowCmd());
    }
    while (e.review.suggestions.length > 0) {
      const i = random(e.review.suggestions.length);
      log.push(`reject ${i}`);
      e.settle(e.review.suggestions[i]!.id, rejectSuggestion);
    }
    expect(texts(e.doc.blocks).sort(), log.join(", ")).toEqual(before);
  }
});

describe("pasting over cells", () => {
  const cell = (id: string, text: string) => ({ id: `c${id}`, blocks: [p(id, text)] });
  const table = (): TableBlock => ({ kind: "table", id: "t", revision: 0, rows: [{ cells: [cell("w", "one"), cell("x", "two")] }, { cells: [cell("y", "three"), cell("z", "four")] }] });
  const doc = (): Document => docOf(table(), p("end", "end"));
  const text = (t: string, align?: "right") => ({ kind: "text", para: align ? { align } : {}, runs: [{ text: t, style: {} }] });
  const pasted = (rows: ReturnType<typeof text>[][][]): Command =>
    insertPasted({ lists: [], inline: false, missingImages: 0, blocks: [{ kind: "table", rows: rows.map((r) => r.map((blocks) => ({ blocks }))) }] } as never);
  it("suggests what goes and what comes, with more paragraphs and rows", () => {
    const command = pasted([[[text("A"), text("B", "right")]], [[text("C")]], [[text("D")]]]);
    const e = after(doc(), sel("x", 0), command);
    expect(texts(settled(e, "accept").blocks)).toEqual(["one", "A/B", "three", "C", "", "D", "end"]);
    expect(plain(settled(e, "accept"))).toEqual(plain(directly(doc(), sel("x", 0), command)));
    expect(plain(settled(e, "reject"))).toEqual(plain(doc()));
  });
  it("can be done over what was pasted before", () => {
    const e = after(doc(), sel("x", 0), pasted([[[text("A")]]]));
    e.selection = sel("x", 0);
    e.run(pasted([[[text("B")]]]));
    expect(texts(settled(e, "accept").blocks)).toEqual(["one", "B", "three", "four", "end"]);
    expect(plain(settled(e, "reject"))).toEqual(plain(doc()));
    for (const s of shownSuggestions(e.doc, e.review)) e.settle(s.id, acceptSuggestion);
    expect(texts(e.doc.blocks)).toEqual(["one", "B", "three", "four", "end"]);
  });
});
