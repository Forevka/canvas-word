// What a card says about a suggestion, and the mark where something was deleted.
import "../layout/test-canvas-setup";
import { describe, expect, it } from "vitest";
import {
  blankDocument, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, describeSuggestions, suggestionCards,
  type Block, type Document, type Paragraph, type TableBlock,
} from "@cw/shared";
import { deleteBackward, deleteTableCmd, deleteTableColumnCmd, deleteTableRowCmd, insertTableColumnCmd, insertTableRowCmd, insertText, setAlignment, splitParagraph } from "../editor/commands";
import type { Command } from "../editor/state";
import { createLayoutEngine } from "../layout/engine";
import { decorate } from "./decorate";
import { Suggesting } from "./test-suggesting";

const p = (id: string, text: string, note?: string): Paragraph => ({
  kind: "paragraph", id, revision: 0, style: DEFAULT_PARA_STYLE,
  runs: [{ text, style: DEFAULT_CHAR_STYLE }, ...(note ? [{ text: "1", style: { ...DEFAULT_CHAR_STYLE, footnoteRef: note } }] : [])],
});
const table = (id: string, rows: string[][]): TableBlock => ({
  kind: "table", id, revision: 0, rows: rows.map((r) => ({ cells: r.map((t) => ({ id: `c${t}`, blocks: [p(t, t)] })) })),
});
const suggest = (blocks: Block[], from: [string, number], to: [string, number], ...commands: Command[]): Suggesting => {
  const e = new Suggesting({ ...blankDocument(), blocks } as Document);
  e.selection = { anchor: { blockId: from[0], offset: from[1] }, focus: { blockId: to[0], offset: to[1] } };
  for (const c of commands) expect(e.run(c)).toBe(true);
  return e;
};
const cards = (e: Suggesting): string[] => suggestionCards(e.doc, e.review).map((c) => ((c.deleted || c.inserted) ? `${c.title}: ${c.deleted || c.inserted}` : c.title));

describe("the card of a suggestion", () => {
  const contract = (): Block[] => [p("a", "Price and terms"), p("b", "The seller pays all taxes.", "n"), table("t", [["Fee", "10"], ["Fine", "20"]]), p("c", "Law of Norway")];

  it("says which paragraphs and tables a deletion took", () => {
    const e = suggest(contract(), ["a", 5], ["c", 3], deleteBackward());
    expect(cards(e)).toEqual(["Deletion: and terms\nThe seller pays all taxes.\nFee\t10\nFine\t20\nLaw"]);
  });

  it("puts what goes together in the order of the document", () => {
    const e = suggest(contract(), ["a", 5], ["c", 3], deleteBackward());
    expect(describeSuggestions(e.doc, e.review.suggestions)).toMatchObject({ title: "Deletion", deleted: "and terms\nThe seller pays all taxes.\nFee\t10\nFine\t20\nLaw" });
    const end = suggest(contract(), ["a", 5], ["c", 0], deleteBackward());
    expect(describeSuggestions(end.doc, end.review.suggestions).deleted).toBe("and terms\nThe seller pays all taxes.\nFee\t10\nFine\t20");
    const start = suggest(contract(), ["a", 15], ["c", 3], deleteBackward());
    expect(describeSuggestions(start.doc, start.review.suggestions).deleted).toBe("The seller pays all taxes.\nFee\t10\nFine\t20\nLaw");
    const top = suggest(contract(), ["a", 0], ["c", 3], deleteBackward());
    expect(describeSuggestions(top.doc, top.review.suggestions).deleted).toBe("Price and terms\nThe seller pays all taxes.\nFee\t10\nFine\t20\nLaw");
  });

  it("says what was deleted of a table", () => {
    const rows = [["Fee", "10"], ["Fine", "20"]];
    expect(cards(suggest([table("t", rows), p("z", "end")], ["Fine", 0], ["Fine", 0], deleteTableRowCmd()))).toEqual(["Deleted row: Fine\t20"]);
    expect(cards(suggest([table("t", rows), p("z", "end")], ["20", 0], ["20", 0], deleteTableColumnCmd()))).toEqual(["Deleted column: 10\n20"]);
    expect(cards(suggest([table("t", rows), p("z", "end")], ["20", 0], ["20", 0], deleteTableCmd()))).toEqual(["Deleted table: Fee\t10\nFine\t20"]);
  });

  it("says it beside a merged cell, too, but not what that has, since it stays", () => {
    const merged = (): Block[] => [{
      ...table("t", [["Tall", "b1"], ["b2"], ["a3", "b3"]]), rows: table("t", [["Tall", "b1"], ["b2"], ["a3", "b3"]]).rows.map((r, i) => (i === 0 ? { ...r, cells: [{ ...r.cells[0]!, rowSpan: 2 }, r.cells[1]!] } : r)),
    }, p("z", "end")];
    const at = (id: string, command: Command): string[] => cards(suggest(merged(), [id, 0], [id, 0], command));
    expect(at("b1", deleteTableRowCmd())).toEqual(["Deleted row: b1"]);
    expect(at("b2", deleteTableRowCmd())).toEqual(["Deleted row: b2"]);
    expect(at("b2", deleteTableColumnCmd())).toEqual(["Deleted column: b1\nb2\nb3"]);
    expect(at("b2", insertTableRowCmd("above"))).toEqual(["New row"]);
    expect(at("Tall", insertTableColumnCmd("right"))).toEqual(["New column"]);
  });

  it("has the right name", () => {
    expect(cards(suggest([p("a", "One two")], ["a", 3], ["a", 3], splitParagraph()))).toEqual(["New paragraph"]);
    expect(cards(suggest([p("a", "One two")], ["a", 3], ["a", 3], insertText("x")))).toEqual(["Insertion: x"]);
    expect(cards(suggest([p("a", "One two")], ["a", 3], ["a", 3], setAlignment("right")))).toEqual(["Formatting"]);
    expect(cards(suggest([p("a", "One"), p("b", ""), p("c", "Two")], ["a", 3], ["c", 0], deleteBackward()))).toEqual(["Deletion"]);
    expect(cards(suggest([p("a", "One"), p("b", "Two")], ["b", 0], ["b", 0], deleteBackward()))).toEqual(["Joined paragraphs"]);
  });
});

it("says of a note that it is one, and what it says", () => {
  const e = suggest([p("a", "The seller pays.", "n"), p("b", "End")], ["a", 17], ["a", 17], deleteBackward());
  e.doc = { ...e.doc, footnotes: { n: [p("n1", "See clause 4.")] } };
  expect(cards(e)).toEqual(["Deleted footnote: See clause 4."]);
  expect(cards(suggest([p("a", "The seller pays.", "n"), p("b", "End")], ["a", 11], ["a", 17], deleteBackward()))).toEqual(["Deletion: pays."]);
});

it("puts the cards in the order of the text, whatever was suggested first", () => {
  const e = suggest([p("a", "First"), table("t", [["Fee", "10"], ["Fine", "20"], ["Tax", "30"]]), p("z", "Last")], ["z", 4], ["z", 4], insertText(" one"));
  const at = (id: string, offset: number, command: Command): void => {
    e.selection = { anchor: { blockId: id, offset }, focus: { blockId: id, offset } };
    expect(e.run(command)).toBe(true);
  };
  at("30", 2, insertText(" euros"));
  at("Fine", 0, deleteTableRowCmd());
  at("10", 2, insertText(" euros"));
  at("Tax", 0, insertTableRowCmd("below"));
  at("a", 5, insertText(" of all"));
  expect(cards(e)).toEqual(["Insertion: of all", "Insertion: euros", "Deleted row: Fine\t20", "Insertion: euros", "New row", "Insertion: one"]);
  at("Fee", 0, deleteTableRowCmd());
  expect(cards(e).slice(0, 3)).toEqual(["Insertion: of all", "Deleted row: Fee\t10 euros", "Deleted row: Fine\t20"]);
});

it("marks the place of a deleted block, and not the block beside it", () => {
  const marks = (blocks: Block[], id: string) => {
    const e = suggest(blocks, [id, 0], [id, 0], deleteTableCmd());
    const tree = createLayoutEngine().layout(e.doc);
    const { changeBars } = decorate(e.review, tree);
    expect(changeBars).toHaveLength(1);
    return { bar: changeBars[0]!, blocks: tree.pages[0]!.blocks };
  };
  const t = table("t", [["Fee", "10"]]);
  const between = marks([p("a", "Before"), t, p("b", "Behind")], "Fee");
  expect(between.bar.height).toBeLessThan(4);
  expect(Math.abs(between.bar.y - between.blocks[1]!.y)).toBeLessThan(3);
  const last = marks([p("a", "Before"), t], "Fee");
  const a = last.blocks[0]!;
  expect(Math.abs(last.bar.y - (a.y + a.lines.at(-1)!.y + a.lines.at(-1)!.height))).toBeLessThan(3);
});

it("marks the words of an open comment, and leaves a resolved one its pin", () => {
  const e = new Suggesting({ ...blankDocument(), blocks: [p("a", "Price and terms")] } as Document);
  const drawn = (status: "open" | "resolved") => {
    const thread = { id: "t", status, anchor: { start: { blockId: "a", offset: 0 }, end: { blockId: "a", offset: 5 } }, comments: [] };
    const { comments, pins } = decorate({ ...e.review, threads: [thread] }, createLayoutEngine().layout(e.doc));
    return [comments.length, pins.map((pin) => pin.resolved)];
  };
  expect(drawn("open")).toEqual([1, [false]]);
  expect(drawn("resolved")).toEqual([0, [true]]);
});
