// What suggesting does with sections, page setup and breaks: rejecting everything has to give
// the document as it was, accepting everything the one that the same edits give directly.
import { describe, expect, it } from "vitest";
import {
  acceptSuggestion, applyEdit, applyReviewOps, bakeReview, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, emptyReview, rebaseReview, rejectSuggestion, shownSuggestions, structuralRejectOps, wireOps,
  type Document, type Op, type Paragraph, type ReviewLayer, type SectionPatch, type UserInfo,
} from "@cw/shared";
import {
  applyPageSetup, deleteBackward, deleteForward, insertColumnBreak, insertPageBreak, insertSectionBreak, insertText, pageSetupAt, setAlignment, setColumnsCmd, splitParagraph, type SectionScope,
} from "../editor/commands";
import type { Command } from "../editor/state";
import { intercept } from "./intercept";

const ME: UserInfo = { id: "u", firstName: "Ann", lastName: "Doe" };
const PAGE = { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } };
const p = (id: string, text = id, more: Partial<Paragraph["style"]> = {}): Paragraph =>
  ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: DEFAULT_CHAR_STYLE }], style: { ...DEFAULT_PARA_STYLE, ...more } });
const LANDSCAPE: SectionPatch = { ...PAGE, pageWidthPx: 1056, pageHeightPx: 816, columns: null, header: [p("header", "Tables")] };
const report = (): Document => ({ section: PAGE, blocks: [p("a", "An intro"), p("b", "A wide table", { sectionBreak: { type: "nextPage", props: LANDSCAPE } }), p("c", "After it"), p("d", "The end")] });
const sel = (a: string, i: number, b = a, j = i) => ({ anchor: { blockId: a, offset: i }, focus: { blockId: b, offset: j } });

/** Without revisions, and what is off is absent. */
const plain = (doc: Document): unknown =>
  JSON.parse(JSON.stringify(doc, (k, v: unknown) => (k === "revision" || ((k === "pageBreakBefore" || k === "columnBreakBefore") && v === false) ? undefined : v)));

/** An editor that suggests; what it stores and sends goes through JSON. */
class Suggesting {
  review: ReviewLayer = emptyReview("d");
  selection = sel("a", 0);
  private now = 1;
  constructor(public doc: Document) {}
  apply(ops: readonly Op[]): void {
    for (const op of wireOps(ops)) {
      const done = applyEdit(this.doc, JSON.parse(JSON.stringify(op)) as Op);
      this.doc = done.doc;
      this.review = rebaseReview(this.review, done.mapPosition);
    }
  }
  run(command: Command): boolean {
    const t = command({ doc: this.doc, selection: this.selection } as Parameters<Command>[0]);
    if (!t) return false;
    const r = intercept(t, this.review, this.doc, ME, this.now++);
    this.apply(r.core.ops);
    this.review = applyReviewOps(this.review, JSON.parse(JSON.stringify(r.reviewOps)) as typeof r.reviewOps);
    if (t.selectionAfter) this.selection = t.selectionAfter;
    return true;
  }
  settle(id: string, how: typeof acceptSuggestion): void {
    const r = how(this.doc, this.review, id)!;
    this.apply(r.ops);
    this.review = applyReviewOps(this.review, r.reviewOps);
  }
}
const suggested = (doc: Document, command: Command, at: ReturnType<typeof sel>): Suggesting => {
  const editor = new Suggesting(doc);
  editor.selection = at;
  expect(editor.run(command)).toBe(true);
  return editor;
};
const directly = (doc: Document, command: Command, at: ReturnType<typeof sel>): Document =>
  command({ doc, selection: at } as Parameters<Command>[0])!.ops.reduce((d, op) => applyEdit(d, op).doc, doc);
/** New blocks get random ids. */
const shape = (doc: Document): unknown => {
  const known = JSON.stringify(report());
  return JSON.parse(JSON.stringify(plain(doc)).replace(/"id":"([^"]+)"/g, (all, id: string) => (known.includes(`"${id}"`) ? all : '"id":"new"')));
};
const setup = (change: Partial<ReturnType<typeof pageSetupAt>>, scope: SectionScope = "section"): Command => (s) => applyPageSetup({ ...pageSetupAt(s), ...change }, scope)(s);
const WIDE = { pageWidthPx: 1056, pageHeightPx: 816 };

const COMMANDS: [string, Command, ReturnType<typeof sel>][] = [
  ["Enter in the last paragraph of a section", splitParagraph(), sel("b", 4)],
  ["Enter at the end of a section", splitParagraph(), sel("b", 12)],
  ["Backspace after a section break", deleteBackward(), sel("c", 0)],
  ["Delete before a section break", deleteForward(), sel("b", 12)],
  ["deleting across a section break", deleteBackward(), sel("b", 5, "c", 5)],
  ["deleting a whole section and more", deleteBackward(), sel("a", 3, "d", 3)],
  ["a page break at the end of a section", insertPageBreak(), sel("b", 4)],
  ["a column break", insertColumnBreak(), sel("c", 3)],
  ["a section break", insertSectionBreak("nextPage"), sel("c", 3)],
  ["a continuous section break before a paragraph", insertSectionBreak("continuous"), sel("d", 0)],
  ["a section break in the last paragraph of a section", insertSectionBreak("oddPage"), sel("b", 4)],
  ["another size of the last section", setup(WIDE), sel("c", 0)],
  ["other margins of a section", setup({ marginPx: { top: 50, right: 50, bottom: 50, left: 50 } }), sel("b", 0)],
  ["another size from here on", setup({ pageWidthPx: 700 }, "fromHere"), sel("a", 2)],
  ["another size of the document", setup({ pageWidthPx: 500 }, "document"), sel("a", 2)],
  ["two columns for a paragraph", setColumnsCmd("two", "selection"), sel("c", 0, "c", 8)],
];

describe("suggested changes of sections and breaks", () => {
  it.each(COMMANDS)("%s", (_, command, at) => {
    const doc = report();
    const { doc: now, review } = suggested(doc, command, at);
    expect(plain(bakeReview(now, review, "reject"))).toEqual(plain(doc));
    // A store may give them back in another order.
    expect(plain(bakeReview(now, { ...review, suggestions: [...review.suggestions].reverse() }, "reject"))).toEqual(plain(doc));
    expect(shape(bakeReview(now, review, "accept"))).toEqual(shape(directly(doc, command, at)));
  });

  it.each(COMMANDS.filter(([name]) => !name.startsWith("deleting")))("are one suggestion: %s", (_, command, at) => {
    const editor = suggested(report(), command, at);
    const shown = shownSuggestions(editor.doc, editor.review);
    expect(shown).toHaveLength(1);
    editor.settle(shown[0]!.id, rejectSuggestion);
    expect([plain(editor.doc), editor.review.suggestions]).toEqual([plain(report()), []]);
  });

  it("are rejected by an editor of an earlier version too", () => {
    for (const [name, command, at] of COMMANDS) {
      const { doc, review } = suggested(report(), command, at);
      // It applies the inverses, those of splits by looking up what came.
      const back = [...review.suggestions].filter((s) => s.structural).sort((a, b) => b.structural!.order! - a.structural!.order! || -1)
        .reduce((d, s) => (s.structural!.op.type === "splitParagraph" ? structuralRejectOps(d, s) : [s.structural!.inverse]).reduce((e, op) => applyEdit(e, op).doc, d), doc);
      expect(plain(back), name).toEqual(plain(report()));
    }
  });

  it("can be undone by further suggestions", () => {
    const editor = suggested(report(), splitParagraph(), sel("b", 4));
    editor.run(deleteBackward());
    editor.run(insertSectionBreak());
    editor.run(deleteBackward());
    expect(plain(bakeReview(editor.doc, editor.review, "reject"))).toEqual(plain(report()));
  });

  it("leave what others did to the section meanwhile", () => {
    const margins = { top: 10, right: 20, bottom: 30, left: 40 };
    for (const at of ["b", "d"]) {
      const editor = suggested(report(), setup(WIDE), sel(at, 0));
      editor.apply(setup({ marginPx: margins })({ doc: editor.doc, selection: sel(at, 0) } as Parameters<Command>[0])!.ops);
      const back = pageSetupAt({ doc: bakeReview(editor.doc, editor.review, "reject"), selection: sel(at, 0) } as Parameters<Command>[0]);
      expect([back.pageWidthPx, back.marginPx]).toEqual([at === "b" ? 1056 : 816, margins]);
    }
    // The section that a joined or divided paragraph ends.
    for (const [command, from] of [[splitParagraph(), sel("b", 4)], [deleteBackward(), sel("a", 3, "b", 3)]] as const) {
      const editor = suggested(report(), command, from);
      editor.apply(setup({ marginPx: margins })({ doc: editor.doc, selection: editor.selection } as Parameters<Command>[0])!.ops);
      const back = bakeReview(editor.doc, editor.review, "reject");
      expect(back.blocks.map((b) => b.kind === "paragraph" && b.style.sectionBreak?.props.marginPx)).toEqual([undefined, margins, undefined, undefined]);
    }
  });

  it("bring a removed paragraph back without one's own new text in it", () => {
    const editor = suggested(report(), insertText("new "), sel("b", 2));
    editor.selection = sel("a", 3, "c", 3);
    editor.run(deleteBackward());
    expect(plain(bakeReview(editor.doc, editor.review, "reject"))).toEqual(plain(report()));
  });

  it("say when something can't be suggested", () => {
    const untracked = (command: Command, at: ReturnType<typeof sel>, review = emptyReview("d"), doc = report()): boolean | undefined =>
      intercept(command({ doc, selection: at } as Parameters<Command>[0])!, review, doc, ME, 1).untracked;
    expect(untracked(setAlignment("center"), sel("a", 0))).toBe(true);
    for (const [name, command, at] of COMMANDS) expect(untracked(command, at), name).toBeUndefined();
    // Going on in one's own suggestion makes no new one, but is part of it.
    const { doc, review } = suggested(report(), insertText("new"), sel("a", 0));
    expect(untracked(insertText("er"), sel("a", 3), review, doc)).toBeUndefined();
    expect(untracked(deleteBackward(), sel("a", 3), review, doc)).toBeUndefined();
  });

  it("don't bring back what was rejected before", () => {
    for (const at of ["b", "d"]) {
      const editor = new Suggesting(report());
      editor.selection = sel(at, 0);
      for (const top of [10, 20]) editor.run(setup({ marginPx: { ...PAGE.marginPx, top } }));
      const [first, second] = editor.review.suggestions.filter((s) => shownSuggestions(editor.doc, editor.review).includes(s)).map((s) => s.id);
      const top = (): number => pageSetupAt({ doc: editor.doc, selection: sel(at, 0) } as Parameters<Command>[0]).marginPx.top;
      editor.settle(first!, rejectSuggestion);
      expect(top()).toBe(20);
      editor.settle(second!, rejectSuggestion);
      expect([top(), editor.review.suggestions]).toEqual([96, []]);
    }
  });
});

describe("many suggestions one after the other", () => {
  const random = (seed: number) => () => ((seed = (seed * 48271) % 2147483647) / 2147483647);
  it("are rejected as a whole when text and sections were deleted in between", () => {
    // The last ones join within a paragraph that is then removed.
    for (const seed of [...Array.from({ length: 400 }, (_, i) => i + 1), 458, 2328, 2396, 2464]) {
      const r = random(seed);
      const pick = <T,>(of: readonly T[]): T => of[Math.floor(r() * of.length)]!;
      const editor = new Suggesting(report());
      const log: string[] = [];
      for (let i = 0; i < 5; i++) {
        const blocks = editor.doc.blocks.filter((b): b is Paragraph => b.kind === "paragraph");
        const from = Math.floor(r() * blocks.length);
        const to = Math.min(blocks.length - 1, from + Math.floor(r() * 3));
        const at = (n: number, offset: number) => Math.min(offset, blocks[n]!.runs.reduce((k, x) => k + x.text.length, 0));
        const [name, command] = pick<[string, Command]>([
          ["delete", deleteBackward()], ["delete", deleteBackward()], ["Enter", splitParagraph()], ["page break", insertPageBreak()],
          ["section break", insertSectionBreak(pick(["nextPage", "continuous"] as const))], ["size", setup({ pageWidthPx: pick([500, 700]) }, pick(["section", "fromHere"] as const))],
        ]);
        editor.selection = sel(blocks[from]!.id, at(from, Math.floor(r() * 5)), blocks[to]!.id, at(to, 5 + Math.floor(r() * 9)));
        if (editor.run(command)) log.push(`${name} ${from}-${to}`);
      }
      expect(plain(bakeReview(editor.doc, editor.review, "reject")), `${seed}: ${log.join(", ")}`).toEqual(plain(report()));
    }
  });

  it("are rejected and accepted as a whole", () => {
    for (let seed = 1; seed <= 400; seed++) {
      const r = random(seed);
      const pick = <T,>(of: readonly T[]): T => of[Math.floor(r() * of.length)]!;
      const doc = report();
      const editor = new Suggesting(doc);
      let direct = doc;
      const log: string[] = [];
      for (let i = 0; i < 8; i++) {
        const blocks = editor.doc.blocks.filter((b): b is Paragraph => b.kind === "paragraph");
        const b = pick(blocks);
        const offset = pick([0, Math.floor(r() * 5), 99]);
        editor.selection = sel(b.id, Math.min(offset, b.runs.reduce((n, x) => n + x.text.length, 0)));
        const [name, command] = pick<[string, Command]>([
          ["Enter", splitParagraph()], ["Enter", splitParagraph()], ["page break", insertPageBreak()], ["column break", insertColumnBreak()], ["text", insertText("x")],
          ["section break", insertSectionBreak(pick(["nextPage", "continuous", "oddPage"] as const))], ["join", (s) => (s.selection!.focus.offset === 0 ? deleteBackward()(s) : null)],
          ["join", (s) => (s.selection!.focus.offset === (blocks.find((x) => x.id === s.selection!.focus.blockId)?.runs.reduce((n, x) => n + x.text.length, 0) ?? 0) ? deleteForward()(s) : null)],
          ["size", setup({ pageWidthPx: pick([500, 700, 900]) }, pick(["section", "fromHere", "document", "selection"] as const))], ["columns", setColumnsCmd(pick(["one", "two"] as const), pick(["section", "selection"] as const))],
        ]);
        const before = editor.doc;
        const at = editor.selection;
        if (!editor.run(command)) continue;
        log.push(`${name} ${at.focus.blockId}:${at.focus.offset}`);
        // None of these deletes text, so the document is what editing directly gives.
        direct = editor.doc;
        expect(before).not.toBe(direct);
      }
      expect(plain(bakeReview(editor.doc, editor.review, "accept")), `${seed}: ${log.join(", ")}`).toEqual(plain(direct));
      expect(plain(bakeReview(editor.doc, editor.review, "reject")), `${seed}: ${log.join(", ")}`).toEqual(plain(doc));
    }
  });
});
