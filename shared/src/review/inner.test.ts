// Suggestions in a table within a table, which come with files from Word. No op reaches the text
// there but one that has the whole row around it.
import { describe, expect, it } from "vitest";
import type { Block, Document, Paragraph, TableBlock } from "../model/document";
import type { Op } from "../model/ops";
import { textOfRuns } from "../model/text";
import { applyOps } from "../replay";
import { transformOps } from "../transform";
import type { ReviewLayer, Suggestion } from "./model";
import { applyReviewOps } from "./ops";
import { acceptAllSuggestions, acceptSuggestion, rejectSuggestion, shownSuggestions } from "./resolve";
import { settleAll } from "./settle";

const CHAR = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const PARA = { align: "left" as const, lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const para = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: CHAR }], style: PARA });
const table = (id: string, ...rows: Block[][][]): TableBlock => ({ kind: "table", id, revision: 0, rows: rows.map((cells, r) => ({ cells: cells.map((blocks, c) => ({ id: `${id}${r}${c}`, blocks })) })) });
const inTable = (): TableBlock => table("o", [[para("a", "beside")], [table("i", [[para("x", "The old new text")], [table("d", [[para("y", "deep gone")]])]]), para("b", "")]], [[para("c", "below")], [para("e", "")]]);
const section = { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } };
const body = (): Document => ({ section, blocks: [para("p", "first"), inTable()], bookmarks: { m: { start: { blockId: "x", offset: 12 }, end: { blockId: "x", offset: 16 } } } });
const header = (): Document => ({ section: { ...section, header: [inTable()] }, blocks: [para("p", "first")] });

const suggest = (id: string, kind: "insert" | "delete" | "format", blockId: string, from: number, to: number): Suggestion =>
  ({ id, kind, anchor: { start: { blockId, offset: from }, end: { blockId, offset: to } }, author: { id: "u", firstName: "A", lastName: "A" }, createdAt: 1, ...(kind === "format" ? { patch: { bold: false }, inverse: { bold: true } } : {}) });
const review = (): ReviewLayer => ({ docId: "d", baseVersion: 0, threads: [], suggestions: [suggest("del", "delete", "x", 4, 8), suggest("ins", "insert", "x", 8, 12), suggest("gone", "delete", "y", 4, 9)] });

const texts = (blocks: readonly Block[]): string[] => blocks.flatMap((b) => (b.kind === "paragraph" ? [textOfRuns(b.runs)] : b.kind === "table" ? b.rows.flatMap((r) => r.cells.flatMap((c) => texts(c.blocks))) : [])).filter((t) => t);
const inner = (doc: Document): string[] => texts([...(doc.section.header ?? []), ...doc.blocks]).filter((t) => !["first", "beside", "below"].includes(t));

describe.each([["body", body], ["header", header]])("suggestions in a table within a table of the %s", (_where, make) => {
  it("are all accepted or rejected", () => {
    expect(inner(settleAll(make(), review(), "accept").doc)).toEqual(["The new text", "deep"]);
    expect(inner(settleAll(make(), review(), "reject").doc)).toEqual(["The old text", "deep gone"]);
  });

  it("are shown, and accepted or rejected one by one, with the others staying where they are", () => {
    let [doc, now] = [make(), review()];
    expect(shownSuggestions(doc, now).map((s) => s.id)).toEqual(["del", "ins", "gone"]);
    const step = (r: ReturnType<typeof acceptSuggestion>): void => {
      doc = applyOps(doc, r!.ops);
      now = applyReviewOps(now, r!.reviewOps);
    };
    step(acceptSuggestion(doc, now, "del"));
    expect([inner(doc), now.suggestions.map((s) => [s.id, s.anchor.start.offset, s.anchor.end.offset])]).toEqual([["The new text", "deep gone"], [["ins", 4, 8], ["gone", 4, 9]]]);
    step(rejectSuggestion(doc, now, "ins"));
    step(rejectSuggestion(doc, now, "gone"));
    expect([inner(doc), now.suggestions]).toEqual([["The text", "deep gone"], []]);
  });

  it("get their look back", () => {
    const r = rejectSuggestion(make(), { ...review(), suggestions: [suggest("bold", "format", "x", 0, 3)] }, "bold")!;
    expect(JSON.stringify(applyOps(make(), r.ops))).toContain('"text":"The","style":{"fontFamily":"Georgia","fontSizePx":16,"bold":true');
    expect(r.reviewOps).toEqual([{ type: "removeSuggestion", id: "bold" }]);
  });
});

it("a bookmark there goes along", () => {
  const { ops } = acceptSuggestion(body(), review(), "del")!;
  expect(applyOps(body(), ops).bookmarks!.m).toMatchObject({ start: { blockId: "x", offset: 8 }, end: { blockId: "x", offset: 12 } });
});

it("one op has all changes of a row, and what others write beside it meanwhile stays", () => {
  const { ops } = acceptAllSuggestions(body(), review());
  expect(ops.map((op) => op.type)).toEqual(["setTableRow", "setBookmark"]);
  const typed: Op = { type: "insertText", at: { blockId: "a", offset: 6 }, text: " it" };
  for (const doc of [applyOps(applyOps(body(), [typed]), transformOps(ops, [typed], "right")), applyOps(applyOps(body(), ops), transformOps([typed], ops, "left"))]) {
    expect(texts(doc.blocks)).toEqual(["first", "beside it", "The new text", "deep", "below"]);
  }
});
