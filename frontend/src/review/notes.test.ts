import {
  acceptAllSuggestions, acceptSuggestion, applyEdit, applyReviewOps, blankDocument, bodyParagraphs, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE,
  emptyReview, rebaseReview, rejectAllSuggestions, rejectSuggestion, textOfRuns, wireOps, type Document, type Op, type Paragraph, type Resolution, type ReviewLayer,
} from "@cw/shared";
import { describe, expect, it } from "vitest";
import { deleteBackward, insertEndnoteCmd, insertFootnoteCmd } from "../editor/commands";
import type { Command } from "../editor/state";
import { intercept } from "./intercept";

interface State { doc: Document; review: ReviewLayer }
const para = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: DEFAULT_CHAR_STYLE }], style: DEFAULT_PARA_STYLE });
const empty = (): State => ({ doc: { ...blankDocument(), blocks: [para("p1", "one"), para("p2", "two"), para("p3", "three")] }, review: emptyReview("d") });
const ann = { id: "ann", firstName: "Ann", lastName: "" };
let now = 1000;

function run({ doc, review }: State, ops: Op[]): State & { inverse: Op[] } {
  const inverse: Op[] = [];
  for (const op of wireOps(ops)) {
    const done = applyEdit(doc, op);
    doc = done.doc;
    review = rebaseReview(review, done.mapPosition);
    inverse.unshift(done.inverse);
  }
  return { doc, review, inverse };
}
const state = ({ doc, review }: State, from: [string, number], to: [string, number]) =>
  ({ doc, review, cellSelection: null, selection: { anchor: { blockId: from[0], offset: from[1] }, focus: { blockId: to[0], offset: to[1] } } });
const write = (s: State, command: Command, from: [string, number], to = from): State => run(s, command(state(s, from, to))!.ops);
function suggest(s: State, command: Command, from: [string, number], to = from): State {
  const r = intercept(command(state(s, from, to))!, s.review, s.doc, ann, (now += 100_000));
  const next = run(s, r.core.ops);
  return { doc: next.doc, review: applyReviewOps(next.review, r.reviewOps) };
}
const settle = (s: State, r: Resolution | null): State & { inverse: Op[] } => {
  const next = run(s, r!.ops);
  return { ...next, review: applyReviewOps(next.review, r!.reviewOps) };
};
const words = ({ doc }: State): string => bodyParagraphs(doc).map((p) => textOfRuns(p.runs)).join("/");
const last = (s: State): string => s.review.suggestions.at(-1)!.id;

describe.each([["footnotes", insertFootnoteCmd], ["endnotes", insertEndnoteCmd]] as const)("the numbers of %s", (_, note) => {
  it("go down again when one before them is refused, in one step", () => {
    const s = suggest(write(empty(), note(), ["p2", 3]), note(), ["p1", 3]);
    expect(words(s)).toBe("one1/two2/three");
    const refused = settle(s, rejectSuggestion(s.doc, s.review, last(s)));
    expect(words(refused)).toBe("one/two1/three");
    expect(words(run(refused, refused.inverse))).toBe("one1/two2/three");
  });

  it("follow a deletion that is accepted, and stay when it is refused", () => {
    const s = suggest(write(write(empty(), note(), ["p2", 3]), note(), ["p1", 3]), deleteBackward(), ["p1", 0], ["p1", 4]);
    expect(words(settle(s, acceptSuggestion(s.doc, s.review, last(s))))).toBe("/two1/three");
    expect(words(settle(s, rejectSuggestion(s.doc, s.review, last(s))))).toBe("one1/two2/three");
  });

  it("leave the other suggested ones as they are", () => {
    const s = suggest(suggest(empty(), note(), ["p2", 3]), note(), ["p1", 3]);
    const one = settle(s, rejectSuggestion(s.doc, s.review, last(s)));
    expect(words(one)).toBe("one/two1/three");
    expect(words(settle(one, rejectAllSuggestions(one.doc, one.review)))).toBe("one/two/three");
    expect(words(settle(one, acceptAllSuggestions(one.doc, one.review)))).toBe("one/two1/three");
  });

  it("are right when a deleted paragraph comes back", () => {
    let s = write(write(write(empty(), note(), ["p3", 5]), note(), ["p2", 3]), note(), ["p1", 3]);
    s = suggest(s, () => ({ ops: [{ type: "removeBlock", blockId: "p2" }], selectionAfter: null, origin: "command" }), ["p2", 0]);
    const other = s.review.suggestions[0]!.id;
    s = suggest(s, deleteBackward(), ["p1", 0], ["p1", 4]);
    s = settle(s, acceptSuggestion(s.doc, s.review, last(s)));
    expect(words(s)).toBe("/three1");
    expect(words(settle(s, rejectSuggestion(s.doc, s.review, other)))).toBe("/two1/three2");
  });
});
