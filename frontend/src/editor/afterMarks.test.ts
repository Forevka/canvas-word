// Text beside the number of a note, a formula or a symbol, with the editor's own commands.
import { describe, expect, it } from "vitest";
import { applyEdit, applyOps, blankDocument, emptyReview, freshId, textOfRuns, transformOps, type CharStyle, type Document, type Op, type Paragraph, type Run } from "@cw/shared";
import { unzipSync, strFromU8 } from "fflate";
import { writeDocx } from "../export/docx/writeDocx";
import { intercept } from "../review/intercept";
import { deleteNoteCmd, insertEndnoteCmd, insertFootnoteCmd, insertInlineEquation, insertSymbolCmd, insertText, splitParagraph } from "./commands";
import { insertPasted, plainLines } from "./paste";
import type { Command, EditorState } from "./state";

const CHAR: CharStyle = { fontFamily: "Georgia, serif", fontSizePx: 14, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const para = (id: string, ...runs: Run[]): Paragraph => ({ kind: "paragraph", id, revision: 0, runs, style: { align: "left", lineHeight: 1.35, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } });
const start = (...texts: string[]): Document => ({ ...blankDocument(), blocks: texts.map((text, i) => para(`p${i}`, { text, style: CHAR })) });

class Editing {
  doc: Document;
  sent: Op[] = [];
  private undos: Op[][] = [];
  constructor(doc: Document) {
    this.doc = doc;
  }
  do(command: Command, block: number, offset: number, more: Partial<EditorState> = {}): this {
    const at = { blockId: (this.doc.blocks[block] as Paragraph).id, offset };
    const { ops } = command({ doc: this.doc, selection: { anchor: at, focus: at }, ...more })!;
    this.undos.push(this.apply(ops));
    return this;
  }
  undo(): this {
    this.apply(this.undos.pop()!);
    return this;
  }
  private apply(ops: Op[]): Op[] {
    const back: Op[] = [];
    for (const op of ops) {
      const { doc, inverse } = applyEdit(this.doc, op);
      back.unshift(inverse);
      this.doc = doc;
    }
    this.sent.push(...ops);
    return back;
  }
  get text(): string {
    return shown(this.doc);
  }
}
const shown = (doc: Document): string =>
  (doc.blocks as Paragraph[]).map((p) => p.runs.map(({ text, style: s }) => (s.footnoteRef || s.endnoteRef || s.equation || s.symbol ? `[${s.equation ? "formula" : s.symbol ? "symbol" : text}]` : text)).join("")).join(" / ");
const MARKS: [string, Command, string][] = [
  ["footnote", insertFootnoteCmd(), "1"],
  ["endnote", insertEndnoteCmd(), "1"],
  ["formula", insertInlineEquation({ root: { type: "row", children: [] }, display: false } as never), "formula"],
  ["symbol", insertSymbolCmd("Wingdings", "F0E0"), "symbol"],
];

describe.each(MARKS)("after a %s", (_, insert, mark) => {
  const marked = (): Editing => new Editing(start("Text.")).do(insert, 0, 4);

  it("text is typed, pasted, put in bold and undone as anywhere", () => {
    const e = marked().do(insertText(" and"), 0, 5);
    expect(e.text).toBe(`Text[${mark}] and.`);
    expect((e.doc.blocks[0] as Paragraph).runs.at(-1)!.style).toEqual(CHAR);
    e.do(insertText(" bold"), 0, 5, { pendingStyle: { bold: true } });
    expect((e.doc.blocks[0] as Paragraph).runs[2]).toEqual({ text: " bold", style: { ...CHAR, bold: true } });
    expect(e.undo().text).toBe(`Text[${mark}] and.`);
    expect(e.undo().text).toBe(`Text[${mark}].`);
    e.do(insertPasted({ blocks: plainLines(" pasted"), lists: [], inline: false, missingImages: 0 }), 0, 5);
    expect(e.text).toBe(`Text[${mark}] pasted.`);
  });

  it("Enter begins a paragraph like any other", () => {
    const e = new Editing(start("Text")).do(insert, 0, 4).do(splitParagraph(), 0, 5);
    expect((e.doc.blocks[1] as Paragraph).runs).toEqual([{ text: "", style: CHAR }]);
    expect(e.do(insertText("New"), 1, 0).text).toBe(`Text[${mark}] / New`);
  });

  it("text is in the Word file, also from a document that has it in the mark", () => {
    const { doc } = marked().do(insertText(" and"), 0, 5);
    const [p] = doc.blocks as Paragraph[];
    const held = { ...doc, blocks: [{ ...p!, runs: [p!.runs[0]!, { ...p!.runs[1]!, text: `${p!.runs[1]!.text} and.` }] }] };
    for (const d of [doc, held]) {
      const xml = strFromU8(unzipSync(writeDocx(d).bytes)["word/document.xml"]!);
      expect(xml.replace(/<[^>]*>/g, "").trim()).toBe("Text and.");
      expect(xml).toMatch(/<(w:footnoteReference|w:endnoteReference|m:oMath|w:sym) ?/);
    }
  });

  it("text stays with somebody who types where the mark is put in", () => {
    const before = start("Text");
    const theirs = new Editing(before).do(insert, 0, 4).sent;
    const ours = new Editing(before).do(insertText(" and"), 0, 4).do(insertText(" more"), 0, 8).sent;
    expect(shown(applyOps(applyOps(before, theirs), transformOps(ours, theirs, "right")))).toBe(`Text[${mark}] and more`);
  });
});

describe.each([["footnote", insertFootnoteCmd()], ["endnote", insertEndnoteCmd()]] as const)("numbers of a %s", (kind, insert) => {
  const idOf = (doc: Document, number: string): string => {
    const { style } = (doc.blocks as Paragraph[]).flatMap((p) => p.runs).find((r) => r.text === number && (r.style.footnoteRef || r.style.endnoteRef))!;
    return (style.footnoteRef ?? style.endnoteRef)!;
  };
  const three = (): Editing => new Editing(start("One two", "three")).do(insert, 0, 3).do(insert, 0, 8).do(insert, 1, 5).do(insertText(" a"), 0, 4).do(insertText(" b"), 0, 11).do(insertText(" c"), 1, 6);

  it("change alone when notes come and go", () => {
    const e = three();
    expect(e.text).toBe("One[1] a two[2] b / three[3] c");
    expect(e.do(insert, 0, 0).text).toBe("[1]One[2] a two[3] b / three[4] c");
    expect(e.undo().text).toBe("One[1] a two[2] b / three[3] c");
    expect(e.do(deleteNoteCmd(kind, idOf(e.doc, "1")), 0, 0).text).toBe("One a two[1] b / three[2] c");
    expect(e.undo().text).toBe("One[1] a two[2] b / three[3] c");
  });

  it("leave what a colleague types beside them meanwhile", () => {
    const { doc, text } = three();
    expect(text).toContain("[1]");
    const typed: Op[] = [{ type: "insertText", at: { blockId: "p0", offset: 13 }, text: "!" }, { type: "insertText", at: { blockId: "p1", offset: 6 }, text: "?" }];
    for (const [command, now] of [[insert, "[1]One[2] a two[3] b! / three[4]? c"], [deleteNoteCmd(kind, idOf(doc, "1")), "One a two[1] b! / three[2]? c"]] as const) {
      const { sent } = new Editing(doc).do(command, 0, 0);
      expect(shown(applyOps(applyOps(doc, sent), transformOps(typed, sent, "right")))).toBe(now);
      expect(shown(applyOps(applyOps(doc, typed), transformOps(sent, typed, "right")))).toBe(now);
    }
  });

  it("get longer from nine to ten, and are one piece then", () => {
    const e = new Editing(start("x".repeat(10)));
    for (let i = 0; i < 10; i++) e.do(insert, 0, i * 2 + 1);
    expect(e.text).toBe(`x${Array.from({ length: 10 }, (_, i) => `[${i + 1}]`).join("x")}`);
    e.do(insertText("in"), 0, e.text.replace(/[[\]]/g, "").length - 1);
    expect(e.text.endsWith("x[10]in")).toBe(true);
    e.undo().do(insert, 0, 0);
    expect(e.text.endsWith("x[10]x[11]")).toBe(true);
    e.do(insert, 0, e.text.replace(/[[\]]/g, "").length - 1);
    expect(e.text.endsWith("x[10]x[11][12]")).toBe(true);
  });

  it("stay whole when one of the digits was put in bold", () => {
    const { doc } = three();
    const twelve = { ...doc, blocks: (doc.blocks as Paragraph[]).map((p) => ({ ...p, runs: p.runs.flatMap((r) => (r.text === "3" ? [{ ...r, text: "1" }, { text: "2", style: { ...r.style, bold: true } }] : [r])) })) };
    expect(new Editing(twelve).do(insert, 0, 0).text).toBe("[1]One[2] a two[3] b / three[4] c");
  });

  it("aren't suggestions, but text beside them is", () => {
    const { doc } = three();
    const at = { blockId: "p0", offset: 4 };
    const suggest = (command: Command) => {
      const trn = command({ doc, selection: { anchor: at, focus: at } })!;
      const { core, reviewOps } = intercept(trn, emptyReview(freshId()), doc, { id: "ada", firstName: "Ada", lastName: "" }, 1);
      const now = applyOps(doc, core.ops);
      return { text: shown(now), parts: reviewOps.map((o) => (o.type === "addSuggestion" ? [o.s.kind, textOfRuns((now.blocks[0] as Paragraph).runs).slice(o.s.anchor.start.offset, o.s.anchor.end.offset)] : [])) };
    };
    expect(suggest(insertText(" x"))).toEqual({ text: "One[1] x a two[2] b / three[3] c", parts: [["insert", " x"]] });
    expect(suggest(insert)).toEqual({ text: "One[1][2] a two[3] b / three[4] c", parts: [["insert", "2"]] });
  });
});
