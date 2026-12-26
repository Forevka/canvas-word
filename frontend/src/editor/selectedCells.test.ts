// Deleting, typing and pasting over what is selected in a table: several paragraphs of a cell,
// several cells, and from the text into a table, with undo and while suggesting.
import { describe, expect, it } from "vitest";
import {
  applyOp, bakeReview, blankDocument, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, textOfRuns,
  type Block, type Document, type DocPosition, type Op, type Paragraph, type TableBlock,
} from "@cw/shared";
import { Suggesting } from "../review/test-suggesting";
import { deleteBackward, deleteForward, deleteToType, insertText, splitParagraph } from "./commands";
import { insertPasted } from "./paste";
import type { CellSelection, Command, EditorState } from "./state";

const p = (id: string, text = id, more: Partial<Paragraph["style"]> = {}): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: DEFAULT_CHAR_STYLE }], style: { ...DEFAULT_PARA_STYLE, ...more } });
const picture = (id: string): Block => ({ kind: "image", id, revision: 0, src: "data:,", widthPx: 10, heightPx: 10, align: "left" });
const table = (rows: Block[][][]): TableBlock => ({ kind: "table", id: "t", revision: 0, rows: rows.map((r, y) => ({ cells: r.map((blocks, x) => ({ id: `c${y}${x}`, blocks })) })) });
const doc = (): Document => ({
  ...blankDocument(),
  blocks: [
    p("over", "over it"), p("near", "near it"),
    table([[[p("a1", "alpha"), p("a2", "beta"), p("a3", "gamma")], [p("b1", "bravo"), picture("i"), p("b2", "bold")]], [[p("c1", "charlie")], [picture("j"), p("d1", "delta")]]]),
    p("under", "under it"),
  ],
});
const read = (blocks: readonly Block[]): string =>
  blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind === "table" ? `<${b.rows.map((r) => r.cells.map((c) => read(c.blocks)).join("|")).join("||")}>` : "[picture]")).join("/");
const all = "over it/near it/<alpha/beta/gamma|bravo/[picture]/bold||charlie|[picture]/delta>/under it";
const plain = (d: Document): unknown => JSON.parse(JSON.stringify(d, (k, v: unknown) => (k === "revision" ? undefined : v)));

type At = [string, number];
interface Selected { selection: { anchor: DocPosition; focus: DocPosition }; cellSelection?: CellSelection }
const text = (a: At, b: At): Selected => ({ selection: { anchor: { blockId: a[0], offset: a[1] }, focus: { blockId: b[0], offset: b[1] } } });
/** Dragged over: the caret stays where that began. */
const cells = (from: [number, number], to: [number, number], caret: At): Selected => ({
  ...text(caret, caret), cellSelection: { tableId: "t", anchor: { row: from[0], col: from[1] }, focus: { row: to[0], col: to[1] } },
});
/** The document after it, and what undoing gives. */
function after(command: Command, s: Selected, d = doc()): { doc: Document; caret: DocPosition } {
  const t = command({ doc: d, ...s } as EditorState)!;
  const inverses: Op[] = [];
  const now = t.ops.reduce((x, op) => {
    const done = applyOp(x, op);
    inverses.unshift(done.inverse);
    return done.doc;
  }, d);
  expect(plain(inverses.reduce((x, op) => applyOp(x, op).doc, now))).toEqual(plain(d));
  return { doc: now, caret: t.selectionAfter!.focus };
}
const pasted = (...lines: string[]): Command =>
  insertPasted({ lists: [], inline: lines.length === 1, missingImages: 0, blocks: lines.map((t) => ({ kind: "text", para: {}, runs: [{ text: t, style: {} }] })) } as never);
const pastedCells = (rows: string[][]): Command =>
  insertPasted({ lists: [], inline: false, missingImages: 0, blocks: [{ kind: "table", rows: rows.map((r) => r.map((t) => ({ blocks: [{ kind: "text", para: {}, runs: [{ text: t, style: {} }] }] }))) }] } as never);

const inCell = text(["a1", 2], ["a3", 3]);
const backwards = text(["a3", 3], ["a1", 2]);

describe("several paragraphs of a cell", () => {
  it.each<[string, Command, string, number]>([
    ["Backspace", deleteBackward(), "alma", 2], ["Delete", deleteForward(), "alma", 2], ["Ctrl+Backspace", deleteBackward("word"), "alma", 2],
    ["typing", insertText("X"), "alXma", 3], ["an input method", deleteToType(), "alma", 2], ["Enter", splitParagraph(), "al/ma", 0],
    ["pasting", pasted("X"), "alXma", 3], ["pasting two paragraphs", pasted("X", "Y"), "alX/Yma", 1],
  ])("go with %s, and the rest is joined", (_name, command, left, offset) => {
    for (const s of [inCell, backwards]) {
      const e = after(command, s);
      expect(read(e.doc.blocks)).toBe(all.replace("alpha/beta/gamma", left));
      expect(e.caret.offset).toBe(offset);
    }
  });

  it("go with a picture between them", () => {
    expect(read(after(deleteBackward(), text(["b1", 1], ["b2", 2])).doc.blocks)).toBe(all.replace("bravo/[picture]/bold", "bld"));
  });

  it("can be the same in a header, a text box and a note", () => {
    const box = { kind: "shape", id: "s", revision: 0, geometry: "rect", widthPx: 9, heightPx: 9, align: "left", text: { blocks: [p("s1", "one"), p("s2", "two"), p("s3", "three")] } } as unknown as Block;
    const d = { ...doc(), section: { ...blankDocument().section, header: [{ ...table([[[p("h1", "head"), p("h2", "line")]]]), id: "ht" }] }, blocks: [p("x"), box], footnotes: { n: [p("n1", "note"), p("n2", "more")] } } as Document;
    expect(read((after(deleteBackward(), text(["s1", 1], ["s3", 2]), d).doc.blocks[1] as unknown as { text: { blocks: Block[] } }).text.blocks)).toBe("oree");
    expect(read(after(deleteBackward(), text(["h1", 1], ["h2", 2]), d).doc.section.header!)).toBe("<hne>");
    expect(read(after(deleteBackward(), text(["n1", 1], ["n2", 2]), d).doc.footnotes!["n"]!)).toBe("nre");
  });
});

describe("several cells", () => {
  const both = cells([0, 0], [0, 1], ["a1", 3]);
  it("are emptied, with their pictures, and stay", () => {
    for (const command of [deleteBackward(), deleteForward()]) {
      expect(read(after(command, both).doc.blocks)).toBe("over it/near it/<|||charlie|[picture]/delta>/under it");
      expect(read(after(command, cells([1, 1], [0, 0], ["d1", 1])).doc.blocks)).toBe("over it/near it/<|||" + "|>/under it");
      expect(after(command, cells([1, 1], [0, 0], ["d1", 1])).caret).toEqual({ blockId: "a1", offset: 0 });
    }
  });
  it("get in the first what is typed or pasted, as in Word", () => {
    expect(read(after(insertText("X"), both).doc.blocks)).toBe(all.replace("alpha/beta/gamma", "X"));
    expect(read(after(pasted("X"), both).doc.blocks)).toBe(all.replace("alpha/beta/gamma", "X"));
    expect(read(after(pastedCells([["1", "2"], ["3", "4"]]), cells([1, 1], [0, 0], ["d1", 1])).doc.blocks)).toBe("over it/near it/<1|2||3|4>/under it");
  });
  it("lose what is selected of their text, also when it was selected with keys", () => {
    expect(read(after(deleteBackward(), text(["a2", 2], ["c1", 4])).doc.blocks)).toBe("over it/near it/<alpha/be|||lie|[picture]/delta>/under it");
  });
});

describe("from the text into a table, and out of it", () => {
  it("what is selected goes, and the table stays", () => {
    expect(read(after(deleteBackward(), text(["over", 4], ["b1", 2])).doc.blocks)).toBe("over/<|avo/[picture]/bold||charlie|[picture]/delta>/under it");
    expect(read(after(deleteForward(), text(["c1", 4], ["under", 6])).doc.blocks)).toBe("over it/near it/<alpha/beta/gamma|bravo/[picture]/bold||char|>/it");
  });
  it("text and a header have nothing in common", () => {
    const d = { ...doc(), section: { ...blankDocument().section, header: [p("h", "head")] } };
    for (const command of [deleteBackward(), deleteForward(), insertText("X")]) expect(command({ doc: d, ...text(["a1", 1], ["h", 2]) } as EditorState)).toBeNull();
  });
});

describe("while suggesting", () => {
  const cases: [string, Selected, string][] = [
    ["several paragraphs of a cell", inCell, all.replace("alpha/beta/gamma", "alma")],
    ["several cells", cells([0, 0], [1, 0], ["a1", 1]), all.replace("alpha/beta/gamma", "").replace("charlie", "")],
    ["one with a picture, which stays", cells([0, 1], [0, 1], ["b1", 1]), all.replace("bravo/[picture]/bold", "/[picture]/")],
    ["from the text into a table", text(["over", 4], ["a2", 2]), all.replace("over it/near it", "over").replace("alpha/beta", "ta")],
  ];
  it.each(cases)("%s: accepting it is as deleting, rejecting it as nothing", (_name, s, accepted) => {
    for (const [command, typed] of [[deleteBackward(), ""], [deleteForward(), ""]] as const) {
      const e = new Suggesting(doc());
      e.selection = s.selection;
      e.run((state) => command({ ...state, ...s }));
      expect(read(bakeReview(e.doc, e.review, "accept").blocks)).toBe(accepted + typed);
      expect(read(bakeReview(e.doc, e.review, "reject").blocks)).toBe(all);
    }
  });
  it("typing over it is a deletion and an insertion", () => {
    const e = new Suggesting(doc());
    e.run((state) => insertText("X")({ ...state, ...inCell }));
    expect(read(bakeReview(e.doc, e.review, "accept").blocks)).toBe(all.replace("alpha/beta/gamma", "alXma"));
    expect(read(bakeReview(e.doc, e.review, "reject").blocks)).toBe(all);
  });
});
