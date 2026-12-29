import { describe, expect, it } from "vitest";
import {
  applyEdit, applyReviewOp, blankDocument, blockById, bodyParagraphs, CARRIED_OBJECT, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, displayDocument, emptyReview, excerptOf, excerptOfCells, isCollapsedAnchor, makeDefaultStylesheet, paragraphsOf, rebaseReview,
  rejectAllSuggestions, renumberedNotes, textOfRuns,
  type Block, type DocPosition, type Document, type Excerpt, type FieldDef, type Paragraph, type ReviewAnchor, type ReviewLayer, type ReviewOp, type Source, type TableBlock, type UserInfo,
} from "@cw/shared";
import { readOwn, writeOwn } from "../input/ownClip";
import { intercept } from "../review/intercept";
import { insertBibliographyCmd, insertCitationCmd } from "./citations";
import { deleteBackward, deleteTableRowCmd, insertEndnoteCmd, insertFootnoteCmd, insertText } from "./commands";
import { insertExcerpt } from "./pasteExcerpt";
import { insertCaptionCmd } from "./referenceCommands";
import type { Command } from "./state";

const ADA: UserInfo = { id: "ada", firstName: "Ada", lastName: "" };
const BEA: UserInfo = { id: "bea", firstName: "Bea", lastName: "" };
const para = (id: string, text: string, style: Partial<Paragraph["style"]> = {}): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: { ...DEFAULT_CHAR_STYLE } }], style: { ...DEFAULT_PARA_STYLE, ...style } });
const table = (id: string, rows: string[][]): TableBlock => ({ kind: "table", id, revision: 0, rows: rows.map((r, i) => ({ cells: r.map((text, j) => ({ id: `${id}${i}${j}`, blocks: [para(`${id}-${i}-${j}`, text)] })) })) });
const source: Source = { tag: "Ada20", type: "book", title: "On engines", author: [{ family: "Ada", given: "Ann" }], year: "2020" };
const at = (blockId: string, offset: number): DocPosition => ({ blockId, offset });

/** A document that is edited as in the editor: comments and suggestions go along. */
class Bench {
  doc: Document;
  review: ReviewLayer = emptyReview("d");
  suggesting = false;
  back: { doc: Document; review: ReviewLayer }[] = [];
  constructor(blocks: Block[], readonly me = ADA) {
    this.doc = { ...blankDocument(), stylesheet: makeDefaultStylesheet(), blocks };
  }
  run(from: DocPosition, to: DocPosition, cmd: Command): this {
    const trn = cmd({ doc: this.doc, selection: { anchor: from, focus: to }, ...(this.suggesting ? { review: this.review } : {}) });
    if (!trn) throw new Error("nothing happened");
    this.back.push({ doc: this.doc, review: this.review });
    const r = this.suggesting ? intercept(trn, this.review, this.doc, this.me, this.back.length) : { core: trn, reviewOps: [] };
    const before = this.doc;
    for (const op of r.core.ops) this.edit(op);
    for (const op of renumberedNotes(before, this.doc)) this.edit(op);
    for (const op of [...r.reviewOps, ...(trn.reviewOps ?? [])]) this.review = applyReviewOp(this.review, op).layer;
    return this;
  }
  private edit(op: Parameters<typeof applyEdit>[1]): void {
    const res = applyEdit(this.doc, op);
    this.doc = res.doc;
    this.review = rebaseReview(this.review, res.mapPosition);
  }
  comment(id: string, from: DocPosition, to: DocPosition, author = BEA): this {
    const op: ReviewOp = { type: "addThread", t: { id, anchor: { start: from, end: to }, status: "open", comments: [{ id: `${id}-c`, author, body: [{ text: "why?", style: { ...DEFAULT_CHAR_STYLE } }], createdAt: 7 }] } };
    this.review = applyReviewOp(this.review, op).layer;
    return this;
  }
  /** As it comes from the clipboard. */
  copy(from: DocPosition, to: DocPosition, cut?: true): Excerpt {
    return readOwn(writeOwn({ ...excerptOf(this.doc, this.review, from, to)!, ...(cut ? { cut } : {}) }, "d"))!.excerpt;
  }
  cut(from: DocPosition, to: DocPosition): Excerpt {
    const taken = this.copy(from, to, true);
    this.run(from, to, deleteBackward());
    return taken;
  }
  paste(taken: Excerpt, where: DocPosition, more: Partial<Parameters<typeof insertExcerpt>[1]> = { same: true }, to = where): this {
    return this.run(where, to, insertExcerpt(taken, { review: this.review, ...more }));
  }
  text(a: ReviewAnchor): string {
    return a.start.blockId === a.end.blockId ? textOfRuns(blockById(this.doc, a.start.blockId)!.runs).slice(a.start.offset, a.end.offset) : "?";
  }
  get lines(): string[] {
    return bodyParagraphs(this.doc).map((p) => textOfRuns(p.runs));
  }
  /** The marks of the notes, with what the notes say. */
  get notes(): string[] {
    return bodyParagraphs(this.doc).flatMap((p) => p.runs).flatMap(({ text, style: s }) => {
      const paras = s.footnoteRef ? this.doc.footnotes?.[s.footnoteRef] : s.endnoteRef ? this.doc.endnotes?.[s.endnoteRef] : undefined;
      return s.footnoteRef || s.endnoteRef ? [`${text}:${paras?.map((p) => textOfRuns(p.runs)).join("/")}`] : [];
    });
  }
  get comments(): string[] {
    return this.review.threads.map((t) => `${t.id}:${this.text(t.anchor)}`);
  }
}
const idsOf = (doc: Document): string[] => paragraphsOf(doc).map((p) => p.id);
const noted = (): Bench => {
  const b = new Bench([para("a", "Alpha one"), para("b", "Beta two"), para("c", "Gamma")]);
  b.run(at("a", 5), at("a", 5), insertFootnoteCmd()).run(at("b", 4), at("b", 4), insertFootnoteCmd()).run(at("b", 9), at("b", 9), insertEndnoteCmd());
  const [first, second] = Object.values(b.doc.footnotes!).map((ps) => ps[0]!);
  const [end] = Object.values(b.doc.endnotes!).map((ps) => ps[0]!);
  for (const [p, text] of [[first, "of a"], [second, "of b"], [end, "end"]] as const) b.run(at(p!.id, textOfRuns(p!.runs).length), at(p!.id, textOfRuns(p!.runs).length), insertText(text));
  return b;
};
const lengthOf = (b: Bench, id: string): number => textOfRuns(blockById(b.doc, id)!.runs).length;

describe("notes", () => {
  it("move with their text, and are numbered anew", () => {
    const b = noted();
    const before = b.notes.map((n) => n.replace(/^\S+:\s*/, ""));
    expect(before).toEqual(["of a", "of b", "end"]);
    b.paste(b.cut(at("b", 0), at("b", lengthOf(b, "b"))), at("a", 0));
    expect(b.notes.map((n) => n.replace(/:\s*/, ":"))).toEqual(["1:of b", "i:end", "2:of a"].map((n) => n.replace("i:", `${b.notes[1]!.split(":")[0]}:`)));
    expect(b.lines[0]!.startsWith("Beta1 two")).toBe(true);
  });

  it("are others when they are copied", () => {
    const b = noted();
    b.paste(b.copy(at("a", 0), at("a", lengthOf(b, "a"))), at("c", 5));
    expect(b.notes.filter((n) => n.endsWith("of a"))).toHaveLength(2);
    expect(new Set(idsOf(b.doc)).size).toBe(idsOf(b.doc).length);
  });

  it("come with everything that is selected up to the last of them", () => {
    const b = noted();
    const last = Object.values(b.doc.endnotes!)[0]!.at(-1)!;
    const taken = b.copy(at("a", 0), at(last.id, lengthOf(b, last.id)));
    const other = new Bench([para("x", "")]).paste(taken, at("x", 0), {});
    expect(other.lines).toEqual(b.lines);
    expect(other.notes).toEqual(b.notes);
  });

  it("can't stand in a note, where the text goes in as from another program", () => {
    const b = noted();
    const note = Object.values(b.doc.footnotes!)[0]![0]!.id;
    expect(insertExcerpt(b.copy(at("b", 0), at("b", 6)), { review: b.review })({ doc: b.doc, selection: { anchor: at(note, 0), focus: at(note, 0) } })).toBeNull();
  });
});

describe("comments", () => {
  it("move with text that is cut", () => {
    const b = new Bench([para("a", "one two three"), para("b", "end")]).comment("t", at("a", 4), at("a", 7));
    const taken = b.cut(at("a", 3), at("a", 8));
    b.paste(taken, at("b", 3));
    expect(b.comments).toEqual(["t:two"]);
    expect(b.review.threads[0]).toMatchObject({ anchor: { start: at("b", 4) }, comments: [{ id: "t-c", author: BEA }] });
    // Once more it's a copy.
    b.paste(taken, at("a", 0));
    expect(b.comments).toHaveLength(2);
    expect(b.comments[1]).toMatch(/^(?!t:).*:two$/);
  });

  it("are copied, and stay where they are as well", () => {
    const b = new Bench([para("a", "one two three"), para("b", "end")]).comment("t", at("a", 4), at("a", 7));
    b.paste(b.copy(at("a", 0), at("a", 13)), at("b", 0));
    expect(b.comments.map((c) => c.split(":")[1])).toEqual(["two", "two"]);
    expect(b.review.threads[1]!.comments[0]).toMatchObject({ copyOf: "t-c", author: BEA, createdAt: 7 });
  });

  it("have all of their text again when a part of it was cut and is put back", () => {
    const b = new Bench([para("a", "one two three"), para("b", "four")]).comment("t", at("a", 4), at("a", 13));
    b.paste(b.cut(at("a", 8), at("b", 2)), at("a", 8));
    expect(b.lines).toEqual(["one two three", "four"]);
    expect(b.comments).toEqual(["t:two three"]);
  });

  it("say whose they are where nobody can write under another's name", () => {
    const from = new Bench([para("a", "one two")]).comment("t", at("a", 4), at("a", 7));
    const to = new Bench([para("x", "")]).paste(from.copy(at("a", 0), at("a", 7)), at("x", 0), { author: ADA });
    expect(to.review.threads[0]!.comments[0]).toMatchObject({ author: ADA });
    expect(textOfRuns(to.review.threads[0]!.comments[0]!.body)).toBe("Bea: why?");
    const alone = new Bench([para("x", "")]).paste(from.copy(at("a", 0), at("a", 7)), at("x", 0), {});
    expect(alone.review.threads[0]!.comments[0]).toMatchObject({ author: BEA, createdAt: 7 });
  });

  it("move with a table that is cut, and leave none behind", () => {
    const b = new Bench([para("a", "before"), table("t", [["one", "two"]]), para("b", "after")]).comment("t", at("t-0-1", 0), at("t-0-1", 3));
    b.paste(b.cut(at("a", 3), at("b", 2)), at("a", 3));
    expect(b.lines).toEqual(["before", "one", "two", "after"]);
    expect(b.comments).toEqual(["t:two"]);
  });

  it("tell nobody anew: a copy says of what it is one, and in another document nobody is mentioned", () => {
    const from = new Bench([para("a", "one two")]).comment("t", at("a", 4), at("a", 7));
    from.review = { ...from.review, threads: from.review.threads.map((t) => ({ ...t, comments: t.comments.map((c) => ({ ...c, mentions: [ADA] })) })) };
    const taken = from.copy(at("a", 0), at("a", 7));
    expect(new Bench([para("x", "")]).paste(taken, at("x", 0), {}).review.threads[0]!.comments[0]!.mentions).toBeUndefined();
    expect(from.paste(taken, at("a", 0)).review.threads[1]!.comments[0]).toMatchObject({ copyOf: "t-c", mentions: [ADA] });
  });

  it("don't come when only a part of their text does", () => {
    const b = new Bench([para("a", "one two")]).comment("t", at("a", 2), at("a", 7));
    expect(b.copy(at("a", 4), at("a", 7))).toMatchObject({ review: { threads: [] } });
  });
});

describe("suggestions", () => {
  const suggested = (): Bench => {
    const b = new Bench([para("a", "within thirty days"), para("b", "end")], BEA);
    b.suggesting = true;
    b.run(at("a", 7), at("a", 13), insertText("ten"));
    b.suggesting = false;
    return b;
  };
  const kinds = (b: Bench): string[] => b.review.suggestions.map((s) => `${s.kind} ${s.author.id} ${b.text(s.anchor)}`).sort();

  it("stay suggestions, by whom they are", () => {
    const b = suggested();
    const had = kinds(b);
    expect(had).toEqual(["delete bea thirty", "insert bea ten"]);
    const [line] = b.lines;
    b.paste(b.cut(at("a", 0), at("a", line!.length)), at("b", 3));
    expect(b.lines).toEqual(["", `end${line}`]);
    expect(kinds(b)).toEqual(had);
    const other = new Bench([para("x", "")]).paste(suggested().copy(at("a", 0), at("a", line!.length)), at("x", 0), {});
    expect(kinds(other)).toEqual(had);
    expect(rejectAllSuggestions(other.doc, other.review).ops.reduce((d, op) => applyEdit(d, op).doc, other.doc).blocks.map((p) => textOfRuns((p as Paragraph).runs))).toEqual(["within thirty days"]);
  });

  it("are the paster's where nobody can write under another's name", () => {
    const b = suggested();
    const other = new Bench([para("x", "")]).paste(b.copy(at("a", 0), at("a", b.lines[0]!.length)), at("x", 0), { author: ADA });
    expect(kinds(other)).toEqual(["delete ada thirty", "insert ada ten"]);
  });

  it("stay their author's when they are cut and pasted, and are the paster's when they are copied", () => {
    const b = suggested();
    const had = b.review.suggestions;
    const [line] = b.lines;
    b.paste(b.cut(at("a", 0), at("a", line!.length)), at("b", 3), { same: true, author: ADA });
    expect(b.review.suggestions.map((s) => [s.id, s.author, s.createdAt])).toEqual(had.map((s) => [s.id, s.author, s.createdAt]));
    b.paste(b.copy(at("b", 3), at("b", 3 + line!.length)), at("a", 0), { same: true, author: ADA });
    expect(kinds(b)).toEqual(["delete ada thirty", "delete bea thirty", "insert ada ten", "insert bea ten"]);
    // Pasting what was cut once more is a copy, too.
    const again = suggested();
    const taken = again.cut(at("a", 0), at("a", line!.length));
    again.paste(taken, at("b", 3), { same: true, author: ADA }).paste(taken, at("b", 0), { same: true, author: ADA });
    expect(kinds(again)).toEqual(["delete ada thirty", "delete bea thirty", "insert ada ten", "insert bea ten"]);
  });

  it("in a table that is cut leave none behind", () => {
    const b = new Bench([para("a", "before"), table("t", [["one", "two"]]), para("b", "after")], BEA);
    b.suggesting = true;
    b.run(at("t-0-1", 3), at("t-0-1", 3), insertText(" more"));
    b.suggesting = false;
    b.paste(b.cut(at("a", 3), at("b", 2)), at("a", 3));
    expect(kinds(b)).toEqual(["insert bea  more"]);
  });

  it("count as made in what is pasted while suggesting", () => {
    const b = suggested();
    const taken = b.copy(at("a", 0), at("a", b.lines[0]!.length));
    const other = new Bench([para("x", "")]);
    other.suggesting = true;
    other.paste(taken, at("x", 0), {});
    expect(other.lines).toEqual(["within ten days"]);
    expect(kinds(other)).toEqual(["insert ada within ten days"]);
  });

  it("of a new paragraph move with it, once", () => {
    const b = new Bench([para("a", "one two"), para("b", "end")], BEA);
    b.suggesting = true;
    b.run(at("a", 3), at("a", 3), (s) => ({ ops: [{ type: "splitParagraph", at: at("a", 3), newBlockId: "n" }], selectionAfter: s.selection, origin: "command" }));
    b.suggesting = false;
    const [split] = b.review.suggestions;
    expect(split!.structural!.op.type).toBe("splitParagraph");
    b.paste(b.cut(at("a", 0), at("n", 4)), at("b", 3));
    expect(b.lines).toEqual(["", "endone", " two"]);
    expect(b.review.suggestions.map((s) => s.id)).toEqual([split!.id]);
    const res = rejectAllSuggestions(b.doc, b.review).ops.reduce((d, op) => applyEdit(d, op).doc, b.doc);
    expect(res.blocks.map((p) => textOfRuns((p as Paragraph).runs))).toEqual(["", "endone two"]);
  });
});

describe("captions, bookmarks and sources", () => {
  const captioned = (): Bench => {
    const b = new Bench([para("a", "See "), para("p", "A picture"), para("z", "end")]);
    b.run(at("p", 0), at("p", 0), insertCaptionCmd({ label: "Figure", position: "below", text: "" } as Parameters<typeof insertCaptionCmd>[0]));
    return b;
  };

  it("number themselves in the other document", () => {
    const b = captioned();
    const line = bodyParagraphs(b.doc).find((p) => /^Figure/.test(textOfRuns(p.runs)))!;
    const taken = b.copy(at(line.id, 0), at(line.id, textOfRuns(line.runs).length));
    b.paste(taken, at("z", 0));
    const numbers = bodyParagraphs(displayDocument(b.doc).doc).map((p) => textOfRuns(p.runs)).filter((t) => /^Figure/.test(t));
    expect(numbers.map((t) => t.match(/\d/)?.[0])).toEqual(["1", "2"]);
  });

  it("move a bookmark that was cut; a copy leaves it where it is", () => {
    const b = new Bench([para("a", "one two"), para("b", "end")]);
    b.doc = { ...b.doc, bookmarks: { Here: { start: at("a", 4), end: at("a", 7) } } };
    b.paste(b.copy(at("a", 0), at("a", 7)), at("b", 0));
    expect(b.doc.bookmarks).toEqual({ Here: { start: at("a", 4), end: at("a", 7) } });
    b.paste(b.cut(at("a", 0), at("a", 7)), at("b", 0));
    expect(b.text(b.doc.bookmarks!.Here!)).toBe("two");
    expect(b.doc.bookmarks!.Here!.start.blockId).toBe("b");
  });

  it("bring their source, and the list", () => {
    const b = new Bench([para("a", "Cited"), para("b", "")]);
    b.run(at("a", 5), at("a", 5), insertCitationCmd([{ tag: "Ada20" }], [source])).run(at("b", 0), at("b", 0), insertBibliographyCmd());
    const last = bodyParagraphs(b.doc).at(-1)!;
    const taken = b.copy(at("a", 0), at(last.id, textOfRuns(last.runs).length));
    const other = new Bench([para("x", "")]).paste(taken, at("x", 0), {});
    expect(Object.values(other.doc.sources ?? {})).toMatchObject([{ title: "On engines" }]);
    expect(other.doc.blocks.map((x) => x.kind)).toEqual(b.doc.blocks.map((x) => x.kind));
    const without = new Bench([para("x", "")]).paste(taken, at("x", 0), { citations: false });
    expect(without.doc.sources).toBeUndefined();
    expect(without.doc.fields).toBeUndefined();
    expect(without.lines[0]).toBe(b.lines[0]);
  });
});

describe("what is taken", () => {
  it("has a paragraph in each cell, also in one that had only a picture", () => {
    const t = table("t", [["1", "2"], ["3", ""]]);
    t.rows[1]!.cells[1]!.blocks = [{ kind: "image", id: "i", revision: 0, src: "", widthPx: 9, heightPx: 9, align: "left" } as Block];
    const part = new Bench([para("a", "before"), t]).copy(at("a", 0), at("t-1-0", 1)).doc.blocks[1] as TableBlock;
    expect(part.rows[1]!.cells[1]!.blocks).toMatchObject([{ kind: "paragraph", runs: [{ text: "" }] }]);
  });

  it("has nothing of the rest of the document", () => {
    const b = noted();
    b.doc = { ...b.doc, sources: { Ada20: source }, section: { ...b.doc.section, header: [para("h", "secret")] } };
    b.comment("t", at("a", 0), at("a", 3));
    const json = writeOwn(excerptOf(b.doc, b.review, at("c", 0), at("c", 5))!, "d");
    expect(json).toContain("Gamma");
    for (const rest of ["Alpha", "of a", "secret", "engines", "why?"]) expect(json).not.toContain(rest);
  });

  it("is a rectangle of cells", () => {
    const b = new Bench([para("a", "before"), table("t", [["1", "2"], ["3", "4"]]), para("b", "after")]);
    const cells = excerptOfCells(b.doc, b.review, b.doc.blocks[1] as TableBlock, { r0: 0, c0: 1, r1: 1, c1: 1 });
    expect(new Bench([para("x", "")]).paste(cells, at("x", 0), {}).doc.blocks.map((x) => (x.kind === "table" ? x.rows.length : 0))).toEqual([0, 2, 0]); // a line stays for the caret
    expect(insertExcerpt(cells, { review: b.review })({ doc: b.doc, selection: { anchor: at("t-0-0", 0), focus: at("t-0-0", 0) } })).toBeNull();
  });

  it("is, of a table that the selection begins or ends in, what is marked", () => {
    const cells = (): TableBlock => table("t", [["one", "two"], ["three", "four"], ["five", "six"]]);
    const b = new Bench([para("a", "before"), cells(), para("b", "after")]);
    b.comment("on", at("t-1-0", 0), at("t-1-0", 3)).comment("off", at("t-1-1", 0), at("t-1-1", 0));
    b.doc = { ...b.doc, bookmarks: { off: { start: at("t-1-1", 0), end: at("t-1-1", 0) } } };
    const texts = (taken: Excerpt): unknown[] => taken.doc.blocks.map((x) => (x.kind === "table" ? x.rows.map((r) => r.cells.map((c) => c.blocks.map((p) => textOfRuns((p as Paragraph).runs)).join("/"))) : textOfRuns((x as Paragraph).runs)));
    const into = b.copy(at("a", 3), at("t-1-0", 3));
    expect(texts(into)).toEqual(["ore", [["one", "two"], ["thr", ""]]]);
    expect(into.review.threads.map((t) => t.id)).toEqual(["on"]);
    expect(into.doc.bookmarks).toBeUndefined();
    expect(texts(b.copy(at("t-1-1", 2), at("b", 2)))).toEqual([[["", "ur"], ["five", "six"]], "af"]);
    expect(texts(b.copy(at("t-0-0", 0), at("b", 0)))).toEqual([[["one", "two"], ["three", "four"], ["five", "six"]], ""]);

    // What is cut and what is left are together what there was.
    const taken = b.cut(at("t-1-1", 2), at("b", 2));
    expect(texts(taken)).toEqual([[["", "ur"], ["five", "six"]], "af"]);
    expect(b.lines).toEqual(["before", "one", "two", "three", "fo", "", "", "ter"]);
    expect(new Bench([para("x", "")]).paste(taken, at("x", 0), {}).lines).toEqual(["", "", "ur", "five", "six", "af"]); // the line before a table stays
  });

  it("has no text of cells that aren't marked, whatever they hold", () => {
    const b = new Bench([para("a", "before"), table("t", [["one", "secret"], ["secret", "secret"]])]);
    b.run(at("t-0-1", 0), at("t-0-1", 0), insertFootnoteCmd());
    b.suggesting = true;
    b.run(at("t-0-1", 3), at("t-0-1", 3), insertText("secret"));
    b.run(at("t-1-0", 0), at("t-1-0", 0), deleteTableRowCmd());
    expect(b.review.suggestions.some((s) => s.structural)).toBe(true);
    const taken = b.copy(at("a", 0), at("t-0-0", 3));
    expect(JSON.stringify(taken)).not.toContain("secret");
    expect(taken.doc.footnotes).toBeUndefined();
    expect(taken.review.suggestions).toEqual([]);
  });

  it("has a cell that is merged over several rows with all of them", () => {
    const t = table("t", [["tall", "two"], ["four"], ["five", "six"]]);
    t.rows[0]!.cells[0]!.rowSpan = 2;
    const b = new Bench([para("a", "before"), t, para("b", "after")]);
    const part = b.copy(at("t-1-0", 0), at("b", 5)).doc.blocks[0] as TableBlock;
    expect(part.rows.map((r) => r.cells.map((c) => textOfRuns((c.blocks[0] as Paragraph).runs)))).toEqual([["", ""], ["four"], ["five", "six"]]);
  });

  it("has nothing of a note that is only before it in its paragraph", () => {
    const b = new Bench([para("a", "one"), para("b", "two")]);
    b.run(at("a", 0), at("a", 0), insertFootnoteCmd());
    expect(b.copy(at("a", textOfRuns((b.doc.blocks[0] as Paragraph).runs).length), at("b", 2)).doc.footnotes).toBeUndefined();
  });

  it("has hidden text, which comes back with the rest", () => {
    const b = new Bench([{ ...para("a", ""), runs: ["open ", "hidden ", "end"].map((text) => ({ text, style: { ...DEFAULT_CHAR_STYLE, ...(text === "hidden " ? { hidden: true } : {}) } })) }]);
    b.paste(b.cut(at("a", 2), at("a", 14)), at("a", 2));
    expect((b.doc.blocks[0] as Paragraph).runs.map((r) => [r.text, r.style.hidden ?? false])).toEqual([["open ", false], ["hidden ", true], ["end", false]]);
  });

  it("keeps how paragraphs look, and leaves those it joins as they are", () => {
    const b = new Bench([para("a", "one", { align: "center" }), para("b", "two", { align: "right" }), para("c", "three", { align: "justify" })]);
    b.paste(b.copy(at("a", 1), at("c", 2)), at("b", 1));
    expect(b.doc.blocks.map((p) => `${textOfRuns((p as Paragraph).runs)} ${(p as Paragraph).style.align}`)).toEqual(["one center", "tne right", "two right", "thwo right", "three justify"]);
  });
});

describe("a clipboard that somebody else wrote", () => {
  const good = (): Record<string, unknown> => JSON.parse(writeOwn(excerptOf(noted().doc, emptyReview("d"), at("a", 0), at("a", 3))!, "d")) as Record<string, unknown>;
  it("is no clip at all, or a sound one", () => {
    for (const bad of ["", "{", "null", "[]", "{}", JSON.stringify({ ...good(), v: 2 }), JSON.stringify({ ...good(), from: 7 })]) expect(readOwn(bad), bad).toBeNull();
    const junk = [null, 7, "x", [], { blocks: 7 }, { blocks: [{ kind: "paragraph" }] }, { blocks: [{ kind: "table", id: "t", rows: "no" }], footnotes: [], bookmarks: { x: 1 }, fields: { __proto__: 1 } }];
    for (const doc of junk) for (const review of [null, { suggestions: [{ kind: "structural", id: "s", structural: { op: { type: "removeBlock" } } }], threads: [{}] }, "x"]) {
      const clip = readOwn(JSON.stringify({ ...good(), doc, review }));
      if (!clip) continue;
      const b = new Bench([para("x", "ab")]);
      const trn = insertExcerpt(clip.excerpt, { review: b.review })({ doc: b.doc, selection: { anchor: at("x", 1), focus: at("x", 1) } });
      trn?.ops.reduce((d, op) => applyEdit(d, op).doc, b.doc);
    }
  });

  it("brings no field but those the editor makes, those of an add-in, and those the document has", () => {
    const fields: Record<string, FieldDef> = Object.fromEntries(([
      [" REF there \\h ", { type: "REF", bookmark: "there" }], [" DATE \\@ \"d\" ", { type: "DATE", format: "d" }], [' ADDIN ZOTERO_ITEM {"link":"x"} '],
      [' DDEAUTO c:\\\\windows\\\\system32\\\\cmd.exe "/k calc" '], [' INCLUDEPICTURE "http://example.com/a.png" \\d '], [' MYCHART { INCLUDETEXT "http://example.com" } '], [" MYCHART sales "], [' EQ \\o(a,b) '],
      [" TITLE ", { type: "PAGEREF", bookmark: "there" }], [' "D\u00adDE" cmd '], [' LINK Excel.Sheet.12 "C:\\\\a.xlsx" '],
    ] as [string, FieldDef["spec"]?][]).map(([instruction, spec], i) => [`f${i}`, { id: `f${i}`, instruction, name: "X", kind: i % 2 ? "builtin" : "custom", ...(spec ? { spec } : {}) }]));
    const from = new Bench([{ ...para("a", ""), runs: Object.keys(fields).map((fieldId) => ({ text: fieldId, style: { ...DEFAULT_CHAR_STYLE, fieldId } })) }]);
    from.doc = { ...from.doc, fields, bookmarks: { there: { start: at("a", 0), end: at("a", 20) } } };
    const taken = from.copy(at("a", 0), at("a", 23));
    const into = (has: Record<string, FieldDef>): string[] => {
      const b = new Bench([para("x", "")]);
      b.doc = { ...b.doc, fields: has };
      b.paste(taken, at("x", 0), {});
      expect(b.lines[0]).toBe("f0f1f2f3f4f5f6f7f8f9f10");
      return (b.doc.blocks[0] as Paragraph).runs.flatMap((r) => (r.style.fieldId ? [`${r.text}${b.doc.fields![r.style.fieldId]!.instruction}`] : []));
    };
    const always = ["f0 REF there \\h ", 'f1 DATE \\@ "d" ', 'f2 ADDIN ZOTERO_ITEM {"link":"x"} ', "f8 PAGEREF there \\h "];
    expect(into({}).sort()).toEqual(always);
    expect(into(fields).sort()).toEqual([...always.slice(0, 2), 'f10 LINK Excel.Sheet.12 "C:\\\\a.xlsx" ', always[2], 'f5 MYCHART { INCLUDETEXT "http://example.com" } ', "f6 MYCHART sales ", "f7 EQ \\o(a,b) ", always[3]]);
  });

  it("brings no such field in the text of a chart either", () => {
    const drawing = (instr: string): string => `<w:drawing><w:p><w:fldSimple w:instr="${instr}"><w:r><w:t>shown</w:t></w:r></w:fldSimple></w:p></w:drawing>`;
    const pasted = (instr: string): string => {
      const chart = (id: string): Block => ({ kind: "custom", id, revision: 0, customType: CARRIED_OBJECT, data: { label: "Chart", widthPx: 10, heightPx: 10, align: "left", parts: {}, xml: drawing(instr) } });
      const cells = table("t", [["c"]]);
      cells.rows[0]!.cells[0]!.blocks.push(chart("inner"));
      const b = new Bench([para("x", "")]);
      b.paste(new Bench([para("a", "one"), chart("o"), cells, para("z", "two")]).copy(at("a", 0), at("z", 3)), at("x", 0), {});
      const said = JSON.stringify(b.doc.blocks).split("shown");
      expect(said).toHaveLength(3);
      return said.join("");
    };
    for (const instr of [" LINK Excel.Sheet.12 a ", " &#76;INK a "]) expect(pasted(instr), instr).not.toContain("fldSimple");
    expect(pasted(" PAGE ")).toContain("fldSimple");
  });

  it("can't take a comment that is in the document away from its place", () => {
    const b = new Bench([para("a", "one two")]).comment("t", at("a", 0), at("a", 3));
    b.paste(b.copy(at("a", 0), at("a", 3), true), at("a", 7));
    expect(b.comments.map((c) => c.split(":")[1])).toEqual(["one", "one"]);
    expect(b.review.threads.every((t) => !isCollapsedAnchor(t.anchor))).toBe(true);
  });
});

it("a picture has no empty line above it at the start of a paragraph, also of the first, and stays behind a page break there", () => {
  const image = { kind: "image", id: "i", revision: 0, src: "data:,", widthPx: 9, heightPx: 9, align: "center" } as Block;
  const copied = new Bench([para("a", "a"), image, para("b", "b")]);
  const excerpt = { ...copied.copy(at("a", 0), at("b", 1)) };
  excerpt.doc = { ...excerpt.doc, blocks: excerpt.doc.blocks.filter((b) => b.kind === "image") };
  const into = (style: Partial<Paragraph["style"]>): string[] =>
    new Bench([para("p", "text", style)]).run(at("p", 0), at("p", 0), insertExcerpt(excerpt, { review: emptyReview("d") })).doc.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind));
  expect(into({})).toEqual(["image", "text"]);
  expect(into({ pageBreakBefore: true })).toEqual(["", "image", "text"]);
});
