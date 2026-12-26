import { describe, expect, it } from "vitest";
import type { Document, Paragraph, SectionProps } from "../model/document";
import { applyOp, type Op } from "../model/ops";
import { completeOp } from "../shareOps";
import type { UserInfo } from "../change";
import { mappersOf } from "../transform";
import type { ReviewLayer, Suggestion } from "./model";
import { emptyReview, rangesOf } from "./model";
import { cutBy, gcReviewLayer, mapReviewAnchors, mapSuggestion, rebaseReview, untangled } from "./rebase";

// Drives the real core applyOp so anchors are rebased through the SAME
// position-mapper the editor uses (the rebaseBookmarks path).
const section = (): SectionProps => ({ pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } });
const CHAR = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const PARA = { align: "left" as const, lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const para = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: CHAR }], style: PARA });
const docOf = (...ps: Paragraph[]): Document => ({ section: section(), blocks: ps });
const alice: UserInfo = { id: "u", firstName: "A", lastName: "A" };

const pos = (blockId: string, offset: number) => ({ blockId, offset });
const sug = (id: string, s: number, e: number, blockId = "p"): Suggestion => ({
  id,
  kind: "delete",
  anchor: { start: pos(blockId, s), end: pos(blockId, e) },
  author: alice,
  createdAt: 1,
});
const layerWith = (...ss: Suggestion[]): ReviewLayer => ({ ...emptyReview("d"), suggestions: ss });

describe("mapReviewAnchors — anchors travel with edits", () => {
  it("a range that ends where its paragraph is divided stays in the first half", () => {
    const res = applyOp(docOf(para("p", "hello world")), { type: "splitParagraph", at: pos("p", 5), newBlockId: "q" });
    const [ends, begins, spans] = mapReviewAnchors(layerWith(sug("a", 0, 5), sug("b", 5, 8), sug("c", 3, 8)), res.mapPosition).suggestions;
    expect(ends!.anchor).toEqual({ start: pos("p", 0), end: pos("p", 5) });
    expect(begins!.anchor).toEqual({ start: pos("q", 0), end: pos("q", 3) });
    expect(spans!.anchor).toEqual({ start: pos("p", 3), end: pos("q", 3) });
  });

  it("insert before the anchor shifts it right", () => {
    const doc = docOf(para("p", "hello world"));
    const res = applyOp(doc, { type: "insertText", at: pos("p", 0), text: "XX" });
    const l = mapReviewAnchors(layerWith(sug("s", 6, 11)), res.mapPosition);
    expect(l.suggestions[0]!.anchor).toEqual({ start: pos("p", 8), end: pos("p", 13) });
  });

  it("insert inside the anchor grows it", () => {
    const doc = docOf(para("p", "hello world"));
    const res = applyOp(doc, { type: "insertText", at: pos("p", 8), text: "ZZ" }); // inside [6,11)
    const l = mapReviewAnchors(layerWith(sug("s", 6, 11)), res.mapPosition);
    expect(l.suggestions[0]!.anchor).toEqual({ start: pos("p", 6), end: pos("p", 13) });
  });

  it("deleting the whole anchored range collapses it (→ GC'd)", () => {
    const doc = docOf(para("p", "hello world"));
    const res = applyOp(doc, { type: "deleteRange", blockId: "p", start: 6, end: 11 });
    const l = rebaseReview(layerWith(sug("s", 6, 11)), res.mapPosition);
    expect(l.suggestions).toHaveLength(0); // dead record dropped
  });

  it("splitParagraph moves the tail anchor into the new block", () => {
    const doc = docOf(para("p", "hello world"));
    const res = applyOp(doc, { type: "splitParagraph", at: pos("p", 5), newBlockId: "p2" });
    const l = mapReviewAnchors(layerWith(sug("s", 6, 11)), res.mapPosition);
    expect(l.suggestions[0]!.anchor).toEqual({ start: pos("p2", 1), end: pos("p2", 6) });
  });

  it("an unrelated edit on another block leaves the anchor untouched", () => {
    const doc = docOf(para("p", "hello"), para("q", "world"));
    const res = applyOp(doc, { type: "insertText", at: pos("q", 0), text: "ZZ" });
    const l = mapReviewAnchors(layerWith(sug("s", 0, 5)), res.mapPosition);
    expect(l.suggestions[0]!.anchor).toEqual({ start: pos("p", 0), end: pos("p", 5) });
  });
});

describe("text typed beside or within a suggestion", () => {
  const doc = docOf(para("p", "0123456789"), para("q", "after"));
  const type = (offset: number, suggestion?: string): Op => ({ type: "insertText", at: pos("p", offset), text: "XY", ...(suggestion === undefined ? {} : { suggestion }) });
  const covered = (s: Suggestion): string => rangesOf(s).map((r) => `${r.start.blockId}${r.start.offset}-${r.end.blockId === r.start.blockId ? "" : r.end.blockId}${r.end.offset}`).join(" ");
  const after = (s: Suggestion, ...ops: Op[]): Suggestion => {
    let d = doc;
    for (const raw of ops) {
      const op = completeOp(d, raw);
      const next = applyOp(d, op);
      d = next.doc;
      const mapped = mapSuggestion(s, next.mapPosition);
      // Those who only have the op, and not the document, get the same.
      expect(mappersOf([op]).reduce(mapSuggestion, s)).toEqual(mapped);
      s = mapped;
    }
    return s;
  };
  const deletion = { ...sug("s", 3, 6), exact: true };
  const insertion: Suggestion = { ...deletion, kind: "insert" };

  it.each([[2, "p5-8"], [3, "p5-8"], [4, "p3-4 p6-8"], [6, "p3-6"], [7, "p3-6"]] as const)("is no part of it at %i", (offset, want) => {
    for (const s of [deletion, insertion, sug("s", 3, 6)]) {
      expect(covered(after(s, type(offset)))).toBe(want);
      expect(covered(after(s, type(offset, "another")))).toBe(want);
    }
  });

  it("is part of the insertion that it names", () => {
    expect(covered(after(insertion, type(6, "s")))).toBe("p3-8");
    expect(covered(after(insertion, type(4, "s")))).toBe("p3-8");
    expect(covered(after(insertion, type(3, "s")))).toBe("p3-8");
    // Somebody else's text came in between.
    expect(covered(after(insertion, type(6), type(8, "s")))).toBe("p3-6 p8-10");
    expect(covered(after(deletion, type(6, "s")))).toBe("p3-8");
  });

  it("is part of an insertion made by an older editor, which counts on that, unless said otherwise", () => {
    const { exact: _, ...old } = insertion;
    expect(covered(after(old, type(6)))).toBe("p3-8");
    expect(covered(after(old, type(6, "")))).toBe("p3-6");
  });

  it("stays out of it whatever happens to the paragraph", () => {
    const halves = after(deletion, type(4));
    expect(halves.anchor).toEqual({ start: pos("p", 3), end: pos("p", 8) });
    expect(covered(after(deletion, type(4), { type: "deleteRange", blockId: "p", start: 4, end: 6 }))).toBe("p3-6");
    expect(covered(after(deletion, type(4), { type: "deleteRange", blockId: "p", start: 2, end: 4 }))).toBe("p4-6");
    expect(covered(after(deletion, type(4), { type: "splitParagraph", at: pos("p", 5), newBlockId: "n" }))).toBe("p3-4 n1-3");
    expect(covered(after(deletion, { type: "splitParagraph", at: pos("p", 5), newBlockId: "n" }))).toBe("p3-5 n0-1");
    expect(covered(after(deletion, { type: "splitParagraph", at: pos("p", 5), newBlockId: "n" }, { type: "insertText", at: pos("n", 0), text: "XY" }, type(5)))).toBe("p3-5 n2-3");
    expect(covered(after(deletion, { type: "splitParagraph", at: pos("p", 5), newBlockId: "n" }, { type: "mergeParagraphs", firstBlockId: "p" }))).toBe("p3-6");
  });

  it("goes by the anchor if an older editor has moved that and left the parts", () => {
    const halves = after(deletion, type(4));
    expect(covered({ ...halves, anchor: { start: pos("p", 0), end: pos("p", 5) } })).toBe("p0-5");
  });

  it("grows a comment and a change of formatting, which take no text away", () => {
    const format: Suggestion = { ...sug("s", 3, 6), kind: "format" };
    expect(covered(after(format, type(6)))).toBe("p3-8");
  });

  it("is taken out of what was stored when they still grew", () => {
    const stored = (over: Partial<Suggestion>, later: Partial<Suggestion>): string => covered(untangled(layerWith({ ...sug("s", 0, 6), ...over }, { ...sug("later", 4, 6), kind: "insert", createdAt: 2, author: { ...alice, id: "ben" }, ...later })).suggestions[0]!);
    expect(stored({}, {})).toBe("p0-4");
    expect(stored({}, { author: alice })).toBe("p0-4");
    expect(stored({}, { anchor: { start: pos("p", 2), end: pos("p", 4) } })).toBe("p0-2 p4-6");
    expect(stored({ kind: "insert" }, {})).toBe("p0-4");
    // Deleting what was added before is a decision of its own, and so is one's own text.
    expect(stored({}, { createdAt: 0 })).toBe("p0-6");
    expect(stored({ kind: "insert" }, { author: alice })).toBe("p0-6");
    expect(stored({ exact: true }, {})).toBe("p0-6");
    expect(stored({}, { kind: "delete" })).toBe("p0-6");
  });

  it("tells what an edit cut, so that undoing it can put that back", () => {
    const cut = (...ops: Op[]): string[] => {
      const layer = layerWith(deletion, { ...sug("far", 8, 9), exact: true });
      let [d, now] = [doc, layer];
      const inverses: Op[] = [];
      for (const op of ops) {
        const next = applyOp(d, op);
        [d, now] = [next.doc, rebaseReview(now, next.mapPosition)];
        inverses.unshift(next.inverse);
      }
      return cutBy(layer, now, ops, inverses).map((s) => `${s.id} ${covered(s)}`);
    };
    expect(cut({ type: "deleteRange", blockId: "p", start: 4, end: 7 })).toEqual(["s p3-6"]);
    expect(cut({ type: "deleteRange", blockId: "p", start: 2, end: 7 })).toEqual(["s p3-6"]);
    expect(cut({ type: "deleteRange", blockId: "p", start: 0, end: 3 })).toEqual([]);
    expect(cut({ type: "splitParagraph", at: pos("p", 5), newBlockId: "n" })).toEqual([]);
    expect(cut(type(4))).toEqual([]);
  });
});

describe("gcReviewLayer", () => {
  it("drops collapsed suggestions but keeps point-comment threads", () => {
    const l: ReviewLayer = {
      ...emptyReview("d"),
      suggestions: [sug("dead", 4, 4), sug("live", 0, 3)],
      threads: [{ id: "t", anchor: { start: pos("p", 2), end: pos("p", 2) }, status: "open", comments: [] }],
    };
    const gc = gcReviewLayer(l);
    expect(gc.suggestions.map((s) => s.id)).toEqual(["live"]);
    expect(gc.threads).toHaveLength(1); // point comment survives
  });
});
