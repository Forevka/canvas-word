// A deletion over several paragraphs makes many records, and is one suggestion.
import { describe, expect, it } from "vitest";
import {
  acceptSuggestion, applyEdit, applyReviewOps, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, emptyReview, rebaseReview, rejectSuggestion, settledWith, shownSuggestions, textOfRuns,
  type Block, type Document, type Op, type Paragraph, type ReviewLayer, type TableBlock,
} from "@cw/shared";
import { deleteBackward, insertTable, insertText, splitParagraph } from "../editor/commands";
import type { Command } from "../editor/state";
import { intercept } from "./intercept";

const p = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: DEFAULT_CHAR_STYLE }], style: { ...DEFAULT_PARA_STYLE } });
const said = (blocks: readonly Block[]): string => blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : `<${b.kind}>`)).join("/");
type State = { doc: Document; review: ReviewLayer };
const run = ({ doc, review }: State, ops: readonly Op[]): State => {
  for (const op of ops) {
    const done = applyEdit(doc, op);
    doc = done.doc;
    review = rebaseReview(review, done.mapPosition);
  }
  return { doc, review };
};
const suggest = (s: State, command: Command, from: [string, number], to = from, who = "ann", now = 1000): State => {
  const t = command({ doc: s.doc, selection: { anchor: { blockId: from[0], offset: from[1] }, focus: { blockId: to[0], offset: to[1] } }, cellSelection: null } as Parameters<Command>[0])!;
  const r = intercept(t, s.review, s.doc, { id: who, firstName: who, lastName: "Doe" }, now);
  const next = run(s, r.core.ops);
  return { doc: next.doc, review: applyReviewOps(next.review, r.reviewOps) };
};
const settle = (s: State, how: typeof acceptSuggestion, id: string): State => {
  const r = how(s.doc, s.review, id)!;
  const next = run(s, r.ops);
  return { doc: next.doc, review: applyReviewOps(next.review, r.reviewOps) };
};
const five = (): State => {
  const table = insertTable(1, 2)({ doc: { section: {}, blocks: [p("x", "")] }, selection: { anchor: { blockId: "x", offset: 0 }, focus: { blockId: "x", offset: 0 } } } as never)!.ops.find((op) => op.type === "insertBlock")!.block as TableBlock;
  return { doc: { section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks: [p("a", "Alpha one"), p("b", "Beta two"), { ...table, id: "t" }, p("c", "Gamma three"), p("d", "Delta four")] }, review: emptyReview("d") };
};
const START = "Alpha one/Beta two/<table>/Gamma three/Delta four";
const across = (s = five()): State => suggest(s, deleteBackward(), ["a", 5], ["d", 5]);
/** As it was stored when the records of one step had only their time in common. */
const before = (s: State): State => ({ ...s, review: { ...s.review, suggestions: s.review.suggestions.map(({ groupId: _, ...x }) => x) } });

describe("paragraphs that are joined", () => {
  it("and divided right there again come apart there, whatever was typed before that", () => {
    const joined = suggest(five(), deleteBackward(), ["b", 0]);
    const divided = suggest(joined, splitParagraph(), ["a", 9], ["a", 9], "ann", 2000);
    const s = suggest(divided, insertText("typed"), ["a", 2], ["a", 2], "ann", 3000);
    const no = settle(s, rejectSuggestion, joined.review.suggestions[0]!.id);
    expect(said(no.doc.blocks)).toBe("Altypedpha one//Beta two/<table>/Gamma three/Delta four");
    expect(no.doc.blocks[2]!.id).toBe("b");
  });
});

describe("a deletion over several paragraphs", () => {
  it.each([["as it is stored now", across()], ["as it was stored before", before(across())]])("is one suggestion, whichever record one takes, %s", (_name, s) => {
    expect(s.review.suggestions.length).toBeGreaterThan(4);
    expect(shownSuggestions(s.doc, s.review)).toHaveLength(1);
    for (const { id } of s.review.suggestions) {
      const [no, yes] = [settle(s, rejectSuggestion, id), settle(s, acceptSuggestion, id)];
      expect([said(no.doc.blocks), no.review.suggestions]).toEqual([START, []]);
      expect([said(yes.doc.blocks), yes.review.suggestions]).toEqual(["Alpha four", []]);
    }
  });

  it("leaves what was typed instead to be decided on its own", () => {
    const s = suggest(five(), insertText("NEW"), ["a", 5], ["d", 5]);
    const shown = shownSuggestions(s.doc, s.review);
    expect(shown.map((x) => x.kind).sort()).toEqual(["delete", "insert"]);
    const no = settle(s, rejectSuggestion, shown.find((x) => x.kind === "delete")!.id);
    expect(said(no.doc.blocks).replace("NEW", "")).toBe(START);
    expect(no.review.suggestions.map((x) => x.kind)).toEqual(["insert"]);
  });

  it("is not one with another deletion, by somebody else or at another time", () => {
    const two = suggest(suggest(five(), deleteBackward(), ["a", 5], ["b", 4]), deleteBackward(), ["c", 5], ["d", 5], "ben");
    expect(shownSuggestions(two.doc, before(two).review)).toHaveLength(2);
    const later = suggest(suggest(five(), deleteBackward(), ["a", 5], ["b", 4]), deleteBackward(), ["c", 5], ["d", 5], "ann", 2000);
    expect(shownSuggestions(later.doc, before(later).review)).toHaveLength(2);
  });

  it("read from Word isn't put together by the time, which is the same for a whole minute", () => {
    const s = before(suggest(suggest(five(), deleteBackward(), ["a", 5], ["b", 4], "word:Ann Doe"), deleteBackward(), ["c", 5], ["d", 5], "word:Ann Doe"));
    for (const x of s.review.suggestions) expect(settledWith(s.review, x)).toEqual([x]);
  });

  it("in places that have nothing to do with one another, as Replace all makes them, is one for each", () => {
    let s = five();
    const ops: Op[] = [{ type: "deleteRange", blockId: "a", start: 0, end: 5 }, { type: "deleteRange", blockId: "c", start: 0, end: 5 }];
    const r = intercept({ ops, selectionAfter: null, origin: "command" } as never, s.review, s.doc, { id: "ann", firstName: "Ann", lastName: "Doe" }, 1000);
    s = { doc: s.doc, review: applyReviewOps(s.review, r.reviewOps) };
    expect(shownSuggestions(s.doc, s.review)).toHaveLength(2);
  });
});
