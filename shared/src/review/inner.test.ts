// Suggestions in a table within a table, which come with files from Word. No op reaches the text
// there but one that has the whole row around it.
import { describe, expect, it } from "vitest";
import type { Block, Document, Paragraph, TableBlock } from "../model/document";
import type { Op } from "../model/ops";
import { textOfRuns } from "../model/text";
import { applyEdit, applyOps, restoreBookmarks } from "../replay";
import { mappersOf, transformOps } from "../transform";
import { rangesOf, type ReviewLayer, type Suggestion } from "./model";
import { applyReviewOp, applyReviewOps, type ReviewOp } from "./ops";
import { rebaseReview } from "./rebase";
import { mapReviewOpAnchors } from "./rehydrate";
import { acceptAllSuggestions, acceptSuggestion, rejectSuggestion, shownSuggestions } from "./resolve";
import { settleAll } from "./settle";
import { isPossibleOp } from "../sound";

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

describe("what two people decide in the same table within a table", () => {
  /** Applies what somebody decided as an editor does; `back` takes it back. */
  const step = (doc: Document, now: ReviewLayer, { ops, reviewOps }: { ops: readonly Op[]; reviewOps: readonly ReviewOp[] }) => {
    const [back, reviewBack]: [Op[], ReviewOp[]] = [[], []];
    const before = new Map(now.suggestions.map((s) => [s.id, s]));
    for (const op of ops) {
      const res = applyEdit(doc, op);
      back.unshift(res.inverse, ...restoreBookmarks(doc, res));
      [doc, now] = [res.doc, rebaseReview(now, res.mapPosition)];
    }
    for (const op of reviewOps) {
      const res = applyReviewOp(now, op);
      const s = before.get(op.type === "addSuggestion" ? op.s.id : op.type === "removeSuggestion" ? op.id : "");
      reviewBack.unshift(s ? { ...(op.type === "addSuggestion" ? op : { type: "addSuggestion" }), s } : res.inverse);
      now = res.layer;
    }
    return { doc, now, back: { ops: back, reviewOps: reviewBack } };
  };
  type Decision = { ops: readonly Op[]; reviewOps: readonly ReviewOp[] };
  const past = (d: Decision, by: readonly Op[], side: "left" | "right"): Decision => ({ ops: transformOps(d.ops, by, side), reviewOps: d.reviewOps.map((op) => mapReviewOpAnchors(op, ...mappersOf(transformOps(by, d.ops, side === "left" ? "right" : "left")))) });
  const placed = (now: ReviewLayer): unknown[] => now.suggestions.map((s) => [s.id, rangesOf(s)]);
  /** `b` came to the server after `a`: what whoever made `a`, and whoever made `b`, has then. */
  const atOnce = (doc: Document, now: ReviewLayer, a: Decision, b: Decision) => {
    const one = step(doc, now, a);
    const other = step(doc, now, b);
    return [step(one.doc, one.now, past(b, a.ops, "right")), step(other.doc, other.now, past(a, b.ops, "left"))] as const;
  };

  it.each([["del", "gone"], ["gone", "del"], ["del", "ins"], ["ins", "del"]])("both hold, if %s and %s are accepted at once", (first, last) => {
    const [a, b] = [first, last].map((id) => acceptSuggestion(body(), review(), id)!) as Decision[] as [Decision, Decision];
    const [one, other] = atOnce(body(), review(), a, b);
    const left = review().suggestions.filter((s) => s.id !== first && s.id !== last);
    expect(inner(one.doc)).toEqual(first === "gone" || last === "gone" ? ["The new text", "deep"] : ["The new text", "deep gone"]);
    expect(inner(other.doc)).toEqual(inner(one.doc));
    expect([one, other].map((x) => x.doc.bookmarks!.m!.start.offset)).toEqual([8, 8]);
    for (const { now } of [one, other]) expect(placed(now).map((x) => (x as [string])[0])).toEqual(left.map((s) => s.id));
    expect(placed(other.now)).toEqual(placed(one.now));
  });

  it("undoing one's own leaves the other's, and brings none of theirs back", () => {
    const mine = step(body(), review(), acceptSuggestion(body(), review(), "del")!);
    const theirs = acceptSuggestion(mine.doc, mine.now, "ins")!;
    const deep = step(mine.doc, mine.now, theirs);
    const more = acceptSuggestion(deep.doc, deep.now, "gone")!;
    const after = step(deep.doc, deep.now, more);
    const undone = step(after.doc, after.now, past(mine.back, [...theirs.ops, ...more.ops], "right"));
    expect(inner(undone.doc)).toEqual(["The old new text", "deep"]);
    expect(placed(undone.now)).toEqual([["del", [{ start: { blockId: "x", offset: 4 }, end: { blockId: "x", offset: 8 } }]]]);
  });

  it("one that was decided meanwhile isn't open again because it has another place", () => {
    const [a, b] = [acceptSuggestion(body(), review(), "del")!, rejectSuggestion(body(), { ...review(), suggestions: [review().suggestions[0]!, suggest("ins", "delete", "x", 8, 12)] }, "ins")!];
    const now = applyReviewOps(applyReviewOps(review(), b.reviewOps), a.reviewOps);
    expect(now.suggestions.map((s) => s.id)).toEqual(["gone"]);
  });

  it("one that was decided and taken back meanwhile stays open where its text is", () => {
    const rejected = step(body(), review(), rejectSuggestion(body(), review(), "ins")!);
    const back = step(rejected.doc, rejected.now, rejected.back);
    const theirs = past(acceptSuggestion(body(), review(), "del")!, [...rejectSuggestion(body(), review(), "ins")!.ops, ...rejected.back.ops], "right");
    const moved = theirs.reviewOps.filter((op) => op.type === "addSuggestion");
    expect(moved.map((op) => op.s.id)).toEqual(["ins"]);
    const after = step(back.doc, back.now, theirs);
    expect(inner(after.doc)).toEqual(["The new text", "deep gone"]);
    const open = ["ins", [{ start: { blockId: "x", offset: 4 }, end: { blockId: "x", offset: 8 } }]];
    expect(placed(after.now)).toContainEqual(open);
    expect(placed(applyReviewOps(after.now, moved))).toContainEqual(open);
  });

  it("the server takes nothing that says what it can't carry out", () => {
    const [row] = acceptSuggestion(body(), review(), "del")!.ops as [Extract<Op, { type: "setTableRow" }>];
    expect(isPossibleOp(row)).toBe(true);
    for (const texts of ["all", [null], [{ type: "removeBlock", blockId: "x" }], [{ type: "deleteRange", start: 1, end: 2 }]]) {
      expect(isPossibleOp({ ...row, change: { ...row.change, texts } } as unknown as Op)).toBe(false);
    }
  });

  it("all who took part have the same, whatever they decided and took back, and all that was to go is gone", () => {
    const contentOf = (doc: Document): string => JSON.stringify(doc.blocks, (key, v: unknown) => (key === "revision" ? undefined : v));
    let seed = 7;
    const random = (n: number): number => (seed = (Math.imul(seed, 1103515245) + 12345) >>> 0) % n;
    for (let round = 0; round < 300; round++) {
      const suggestions = ["x", "y"].flatMap((blockId) => {
        const length = blockId === "x" ? 16 : 9;
        const cuts = [...new Set(Array.from({ length: 6 }, () => random(length + 1)))].sort((a, b) => a - b);
        return cuts.slice(1).flatMap((to, i) => (random(3) === 0 ? [] : [suggest(`${blockId}${i}`, (["insert", "delete", "format"] as const)[random(3)]!, blockId, cuts[i]!, to)]));
      });
      const all: ReviewLayer = { ...review(), suggestions };
      const gone = new Set<string>();
      let tookBack = false;
      /** Some of them decided one after another, the last perhaps taken back. */
      const decide = (doc: Document, now: ReviewLayer): Decision => {
        const done: Decision[] = [];
        let at = { doc, now };
        const own: Decision[] = [];
        for (let i = 0; i <= random(3); i++) {
          const s = at.now.suggestions[random(Math.max(1, at.now.suggestions.length))];
          const accepts = random(2) === 1;
          const d = s && (accepts ? acceptSuggestion : rejectSuggestion)(at.doc, at.now, s.id);
          if (!d) continue;
          if (s.kind === (accepts ? "delete" : "insert")) gone.add(s.id);
          const next = step(at.doc, at.now, d);
          own.push(next.back);
          done.push(d);
          at = next;
        }
        if (random(3) === 0 && own.length > 0) {
          done.push(own.at(-1)!);
          tookBack = true;
        }
        return { ops: done.flatMap((d) => d.ops), reviewOps: done.flatMap((d) => d.reviewOps) };
      };
      const [a, b] = [decide(body(), all), decide(body(), all)];
      const [one, other] = atOnce(body(), all, a, b);
      expect([round, contentOf(other.doc)]).toEqual([round, contentOf(one.doc)]);
      // An older editor gets the same without knowing what the rows say of themselves.
      const older = [...a.ops, ...past(b, a.ops, "right").ops].map((op) => (op.type === "setTableRow" ? { ...op, change: undefined } : op)) as Op[];
      expect([round, contentOf(applyOps(body(), older))]).toEqual([round, contentOf(one.doc)]);
      if (tookBack) continue;
      const left = (blockId: string, text: string): string => suggestions.filter((s) => gone.has(s.id) && s.anchor.start.blockId === blockId).reduceRight((t, { anchor: { start, end } }) => t.slice(0, start.offset) + t.slice(end.offset), text);
      expect([round, ...inner(one.doc)]).toEqual([round, ...[left("x", "The old new text"), left("y", "deep gone")].filter((t) => t)]);
    }
  });
});
