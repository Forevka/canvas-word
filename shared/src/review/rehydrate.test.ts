import { describe, expect, it } from "vitest";
import type { Change, UserInfo } from "../change";
import type { Document, Paragraph, SectionProps } from "../model/document";
import type { Op } from "../model/ops";
import { SNAPSHOT_VERSION, type SerializedDocument } from "../persist/serialize";
import type { CommentThread, Suggestion } from "./model";
import type { ReviewOpEnvelope } from "./ops";
import { rehydrateReview } from "./rehydrate";

const section = (): SectionProps => ({ pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } });
const CHAR = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const PARA = { align: "left" as const, lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const para = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: CHAR }], style: PARA });
const docOf = (...ps: Paragraph[]): Document => ({ section: section(), blocks: ps });
const snap = (doc: Document): SerializedDocument => ({ version: SNAPSHOT_VERSION, doc });
const alice: UserInfo = { id: "u", firstName: "A", lastName: "A" };

const change = (seq: number, ops: Op[]): Change => ({ id: `c${seq}`, docId: "d", baseVersion: seq, seq, siteId: "s", origin: "command", ts: 1, ops });
const pos = (o: number) => ({ blockId: "p", offset: o });
const thread = (id: string, s: number, e: number): CommentThread => ({ id, anchor: { start: pos(s), end: pos(e) }, status: "open", comments: [{ id: id + "c", author: alice, body: [{ text: "note", style: CHAR }], createdAt: 1 }] });
const sug = (id: string, s: number, e: number): Suggestion => ({ id, kind: "delete", anchor: { start: pos(s), end: pos(e) }, author: alice, createdAt: 1 });
const env = (op: ReviewOpEnvelope["op"], dependsOnSeq: number): ReviewOpEnvelope => ({ op, dependsOnSeq, author: alice });

describe("rehydrateReview — fast-forward anchors to head", () => {
  it("follows an anchor through one change with very many ops", () => {
    const n = 150_000;
    const ops = Array.from({ length: n }, (): Op => ({ type: "insertText", at: pos(0), text: "x" }));
    const layer = rehydrateReview("d", snap(docOf(para("p", "Hello world"))), 0, [change(0, ops)], [env({ type: "addThread", t: thread("t1", 6, 11) }, 0)]);
    expect(layer.threads[0]!.anchor).toEqual({ start: pos(n + 6), end: pos(n + 11) });
  }, 30_000);

  it("maps a comment authored BEFORE later edits forward to head", () => {
    const base = snap(docOf(para("p", "Hello world")));
    // seq0 inserts "XX" at offset 0 → head text "XXHello world".
    const changes = [change(0, [{ type: "insertText", at: pos(0), text: "XX" }])];
    // comment on [0,5] authored at version 0 (before the insert).
    const layer = rehydrateReview("d", base, 0, changes, [env({ type: "addThread", t: thread("t1", 0, 5) }, 0)]);
    expect(layer.threads).toHaveLength(1);
    expect(layer.threads[0]!.anchor).toEqual({ start: pos(2), end: pos(7) }); // shifted +2
    expect(layer.baseVersion).toBe(1);
  });

  it("drops a suggestion whose text was cut off by a new paragraph break and then deleted", () => {
    const base = snap(docOf(para("p", "HelloWorld")));
    const changes = [change(0, [{ type: "splitParagraph", at: pos(5), newBlockId: "q" }]), change(1, [{ type: "deleteRange", blockId: "p", start: 0, end: 5 }])];
    const s = env({ type: "addSuggestion", s: sug("s1", 0, 5) }, 0);
    expect(rehydrateReview("d", base, 0, changes, [s]).suggestions).toEqual([]);
    const checkpoint = { layer: rehydrateReview("d", base, 0, [], [s]), version: 0 };
    expect(rehydrateReview("d", base, 0, changes, [], checkpoint).suggestions).toEqual([]);
  });

  it("takes out of a stored deletion what was suggested behind it since", () => {
    const base = snap(docOf(para("p", "30 days60 days")));
    const layer = { ...rehydrateReview("d", base, 0, [], []), suggestions: [sug("s1", 0, 14), { ...sug("s2", 7, 14), kind: "insert" as const, createdAt: 2 }] };
    const after = [change(0, [{ type: "insertText", at: pos(0), text: "in " }])];
    expect(rehydrateReview("d", base, 0, after, [], { layer, version: 0 }).suggestions.map((s) => s.anchor)).toEqual([{ start: pos(3), end: pos(10) }, { start: pos(10), end: pos(17) }]);
  });

  it("leaves out of a stored suggestion what was put between the halves of its paragraph since", () => {
    const base = snap(docOf(para("p", "HelloWorld")));
    const changes = [change(0, [{ type: "splitParagraph", at: pos(5), newBlockId: "q" }]), change(1, [{ type: "insertBlock", index: 1, block: para("n", "Not suggested") }])];
    const stored: Suggestion = { ...sug("s1", 2, 8), anchor: { start: pos(2), end: { blockId: "q", offset: 3 } } };
    const layer = { ...rehydrateReview("d", base, 0, [], []), suggestions: [stored] };
    expect(rehydrateReview("d", base, 0, changes, [], { layer, version: 1 }).suggestions[0]!.parts).toEqual([{ start: pos(2), end: pos(5) }, { start: { blockId: "q", offset: 0 }, end: { blockId: "q", offset: 3 } }]);
  });

  it("leaves an anchor authored AFTER the edit untouched", () => {
    const base = snap(docOf(para("p", "Hello world")));
    const changes = [change(0, [{ type: "insertText", at: pos(0), text: "XX" }])];
    // comment authored at version 1 (after the insert) with head-coords [2,7].
    const layer = rehydrateReview("d", base, 0, changes, [env({ type: "addThread", t: thread("t1", 2, 7) }, 1)]);
    expect(layer.threads[0]!.anchor).toEqual({ start: pos(2), end: pos(7) });
  });

  it("folds add+remove so a resolved/rejected suggestion does not resurface", () => {
    const base = snap(docOf(para("p", "Hello world")));
    const layer = rehydrateReview("d", base, 0, [], [
      env({ type: "addSuggestion", s: sug("s1", 0, 5) }, 0),
      env({ type: "removeSuggestion", id: "s1" }, 0),
    ]);
    expect(layer.suggestions).toHaveLength(0);
  });

  it("drops a suggestion whose text was deleted by a later edit (collapsed → GC)", () => {
    const base = snap(docOf(para("p", "Hello world")));
    // delete "Hello " (offsets 0..6) at seq0.
    const changes = [change(0, [{ type: "deleteRange", blockId: "p", start: 0, end: 6 }])];
    const layer = rehydrateReview("d", base, 0, changes, [env({ type: "addSuggestion", s: sug("s1", 0, 5) }, 0)]);
    expect(layer.suggestions).toHaveLength(0);
  });
});
