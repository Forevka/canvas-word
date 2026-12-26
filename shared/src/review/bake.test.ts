// Accepting or rejecting all suggestions at once, with the comments that stay.
import { describe, expect, it } from "vitest";
import type { Document, Paragraph } from "../model/document";
import { rangeText } from "../model/query";
import { bakeSuggestions } from "./bake";
import type { CommentThread, ReviewLayer, Suggestion } from "./model";

const style = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const para = (text: string): Paragraph => ({
  kind: "paragraph", id: "p", revision: 0, runs: [{ text, style }],
  style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 },
});
const doc = { section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 0, right: 0, bottom: 0, left: 0 } }, blocks: [para("new old end")] } as Document;
const at = (start: number, end: number) => ({ start: { blockId: "p", offset: start }, end: { blockId: "p", offset: end } });
const ada = { id: "ada", firstName: "Ada", lastName: "" };
const mark = (id: string, kind: "insert" | "delete", start: number, end: number): Suggestion => ({ id, kind, anchor: at(start, end), author: ada, createdAt: 1 });
const thread: CommentThread = { id: "t", status: "open", anchor: at(8, 11), comments: [] };
const review: ReviewLayer = { docId: "", baseVersion: 0, suggestions: [mark("i", "insert", 0, 4), mark("d", "delete", 4, 8)], threads: [thread] };

describe("bakeSuggestions", () => {
  it.each([["accept", "new end"], ["reject", "old end"]] as const)("%s: comments stay on their words", (mode, text) => {
    const { doc: d, review: left } = bakeSuggestions(doc, review, mode);
    expect((d.blocks[0] as Paragraph).runs.map((r) => r.text).join("")).toBe(text);
    expect(left.suggestions).toEqual([]);
    const { start, end } = left.threads[0]!.anchor;
    expect(rangeText(d, { anchor: start, focus: end })).toBe("end");
    expect(review.threads[0]!.anchor).toEqual(at(8, 11)); // what came in is as it was
  });
});
