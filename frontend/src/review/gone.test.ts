// Suggestions in a paragraph, row, column or table that is then deleted: when that comes back,
// so do they.
import { describe, expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import {
  acceptAllSuggestions, acceptSuggestion, applyEdit, applyReviewOps, bakeReview, blankDocument, blockById, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, emptyReview, rebaseReview, rejectSuggestion, shownSuggestions,
  type Block, type Document, type Op, type Paragraph, type ReviewLayer, type TableBlock,
} from "@cw/shared";
import { deleteBackward, deleteTableCmd, deleteTableColumnCmd, deleteTableRowCmd, insertText, setCharStyle } from "../editor/commands";
import type { Command } from "../editor/state";
import { intercept } from "./intercept";
import { runExport } from "./ooxml/exportReview";
import { wordText } from "./ooxml/word";

const p = (id: string, text = id): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: DEFAULT_CHAR_STYLE }], style: DEFAULT_PARA_STYLE });
const table: TableBlock = { kind: "table", id: "t", revision: 0, rows: ["1", "2", "3"].map((n) => ({ cells: ["a", "b"].map((c) => ({ id: `cell ${c}${n}`, blocks: [p(`${c}${n}`, `text ${c}${n}`)] })) })) };
const start = (): Document => ({ ...blankDocument(), blocks: [p("p1", "First one"), p("p2", "Second one"), p("p3", "Third one"), table, p("p4", "Last one")] });
const looks = (blocks: readonly Block[]): string[] => blocks.flatMap((b) =>
  b.kind === "paragraph" ? [b.runs.map((r) => (r.style.bold ? `*${r.text}*` : r.text)).join("")] : b.kind === "table" ? b.rows.map((r) => r.cells.map((c) => looks(c.blocks)).join("|")) : []);

type State = { doc: Document; review: ReviewLayer; undo: Op[] };
let now = 1000;
function suggest(s: State, who: string, command: Command, from: [string, number], to = from): State {
  const t = command({ doc: s.doc, selection: { anchor: { blockId: from[0], offset: from[1] }, focus: { blockId: to[0], offset: to[1] } }, cellSelection: null } as Parameters<Command>[0])!;
  const r = intercept(t, s.review, s.doc, { id: who, firstName: who, lastName: "" }, (now += 100_000));
  const next = run(s, r.core.ops);
  return { ...next, review: applyReviewOps(next.review, r.reviewOps) };
}
function run({ doc, review }: Omit<State, "undo">, ops: readonly Op[]): State {
  const undo: Op[] = [];
  for (const op of ops) {
    const done = applyEdit(doc, op);
    undo.unshift(done.inverse);
    doc = done.doc;
    review = rebaseReview(review, done.mapPosition);
  }
  return { doc, review, undo };
}

const CHANGES: [string, Command, (id: string) => [[string, number], [string, number]]][] = [
  ["typed", insertText("new "), (id) => [[id, 2], [id, 2]]],
  ["deleted", deleteBackward(), (id) => [[id, 1], [id, 4]]],
  ["made bold", setCharStyle({ bold: true }), (id) => [[id, 1], [id, 4]]],
];
const DELETIONS: [string, string, Command, [string, number], [string, number]][] = [
  ["a paragraph", "p2", deleteBackward(), ["p1", 5], ["p3", 3]],
  ["a row", "b2", deleteTableRowCmd(), ["a2", 0], ["a2", 0]],
  ["the last row", "a3", deleteTableRowCmd(), ["b3", 0], ["b3", 0]],
  ["a column", "b2", deleteTableColumnCmd(), ["b1", 0], ["b1", 0]],
  ["a table", "a1", deleteTableCmd(), ["b1", 0], ["b1", 0]],
];
const all = DELETIONS.flatMap(([what, id, remove, from, to]) => CHANGES.flatMap(([did, change, at]) => ["ann", "ben"].map((who) => [did, what, who, { id, remove, from, to, change, at: at(id) }] as const)));

describe("a suggestion in what is then deleted", () => {
  it.each(all)("%s in %s, by %s", async (_did, what, who, { id, remove, from, to, change, at }) => {
    const before = suggest({ doc: start(), review: emptyReview("d"), undo: [] }, who, change, ...at);
    const [first] = before.review.suggestions;
    const s = suggest(before, "ann", remove, from, to);
    expect(blockById(s.doc, id)).toBeUndefined();
    expect(shownSuggestions(s.doc, s.review).map((x) => x.id)).not.toContain(first!.id);
    expect(s.review.suggestions).toContainEqual(first);

    // Undone, and with only the deletion rejected, it is suggested as before.
    const undone = run(s, s.undo);
    expect([looks(undone.doc.blocks), undone.review.suggestions[0]]).toEqual([looks(before.doc.blocks), first]);
    const [deletion] = shownSuggestions(s.doc, s.review);
    const no = rejectSuggestion(s.doc, s.review, deletion!.id)!;
    const back = run(s, no.ops);
    expect(looks(back.doc.blocks)).toEqual(looks(before.doc.blocks));
    expect(shownSuggestions(back.doc, applyReviewOps(back.review, no.reviewOps))).toEqual([first]);

    expect(looks(bakeReview(s.doc, s.review, "reject").blocks)).toEqual(looks(start().blocks));
    const yes = acceptAllSuggestions(s.doc, s.review)!;
    expect(blockById(run(s, yes.ops).doc, id)).toBeUndefined();
    expect(applyReviewOps(s.review, yes.reviewOps).suggestions).toEqual([]);

    if (what === "a column") return; // Word can't show that one was deleted
    const { bytes, warnings } = await runExport(s.doc, "docx", {}, undefined, undefined, s.review);
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
    const plain = (doc: Document): string[] => looks(doc.blocks).flatMap((x) => x.replaceAll("*", "").split("|"));
    expect([warnings.map((w) => w.code).filter((c) => c !== "image-unresolved"), wordText(xml, "reject")]).toEqual([[], plain(start())]);
    expect(wordText(xml, "accept")).toEqual(plain(bakeReview(s.doc, s.review, "accept")));
  });
});

it("a deletion in a paragraph that is gone can be decided once that is back", () => {
  const settle = (s: State, how: typeof acceptSuggestion, id: string): State => {
    const r = how(s.doc, s.review, id)!;
    const next = run(s, r.ops);
    return { ...next, review: applyReviewOps(next.review, r.reviewOps) };
  };
  // p2 and p3 become one, and then that goes, too.
  const one = suggest({ doc: start(), review: emptyReview("d"), undo: [] }, "ann", deleteBackward(), ["p2", 6], ["p3", 5]);
  const both = suggest(one, "ben", () => ({ ops: [{ type: "removeBlock", blockId: "p2" }], selectionAfter: null, origin: "command" }), ["p2", 0]);
  const accepted = settle(both, acceptSuggestion, one.review.suggestions[0]!.id);
  const back = settle(accepted, rejectSuggestion, both.review.suggestions.at(-1)!.id);
  expect(looks(back.doc.blocks).slice(0, 3)).toEqual(["First one", "Second oneThird one", "text a1|text b1"]);
  const left = shownSuggestions(back.doc, back.review);
  expect(left.map((s) => s.kind)).toEqual(["delete", "delete"]);
  expect(looks(left.reduce((s, { id }) => settle(s, acceptSuggestion, id), back).doc.blocks)[1]).toBe("Second one");
});
