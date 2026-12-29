// "{page}" and its like are one thing: for the caret, deleting, copying, counting and reading aloud.
import "../layout/test-canvas-setup";
import { describe, expect, it } from "vitest";
import {
  applyOp, bakeReview, blankDocument, countDocument, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, paragraphsOf, suggestionCards, textOfRuns, tokensIn, transformOps,
  type Block, type Document, type FieldSpec, type Op, type Paragraph,
} from "@cw/shared";
import { describe as describeNodes } from "../a11y/mirror";
import { describeCaretMove, type CaretPlace } from "../a11y/caret";
import { exportText } from "../export/text";
import { copyObjects, copyRange } from "../input/clipboard";
import { readPasted } from "../input/pasteHtml";
import { dom } from "../input/test-dom";
import { createLayoutEngine } from "../layout/engine";
import { storyTree } from "../layout/geometry";
import { tokensInBoxes, tokensOn } from "../layout/tokens";
import { Suggesting } from "../review/test-suggesting";
import { outsideCitations } from "./citations";
import { changeCaseCmd, cycleCase, deleteBackward, deleteForward, insertFieldCmd, insertText } from "./commands";
import { findMatches } from "./find";
import { wordsOf } from "../spellcheck/spellcheck";
import { insertPasted } from "./paste";
import type { Command } from "./state";

const p = (id: string, text: string, more: Partial<Paragraph["style"]> = {}): Paragraph =>
  ({ kind: "paragraph", id, revision: 0, style: { ...DEFAULT_PARA_STYLE, ...more }, runs: [{ text, style: DEFAULT_CHAR_STYLE }] });
const sel = (id: string, from: number, to = from) => ({ anchor: { blockId: id, offset: from }, focus: { blockId: id, offset: to } });
const run = (doc: Document, at: ReturnType<typeof sel>, command: Command): Document => (command({ doc, selection: at })?.ops ?? []).reduce((d, op) => applyOp(d, op).doc, doc);
const textIn = (doc: Document, id: string): string => textOfRuns(paragraphsOf(doc).find((x) => x.id === id)!.runs);
const cell = (id: string, text: string) => ({ id: `${id}-cell`, blocks: [p(id, text)] });

/** "Report {page} end" in the text, a cell, a header and a note. */
const report = (spec: FieldSpec = { type: "PAGE" }): Document => {
  const blank = blankDocument();
  let doc: Document = {
    ...blank,
    section: { ...blank.section, header: [p("head", "Report  end")] },
    blocks: [p("a", "Report  end"), { kind: "table", id: "t", revision: 0, colFractions: [1], rows: [{ cells: [cell("c", "Report  end")] }] } as Block, p("z", "last")],
    footnotes: { n: [p("note", "Report  end")] },
  };
  for (const id of ["a", "c", "head", "note"]) doc = run(doc, sel(id, 7), insertFieldCmd(spec));
  return doc;
};
const PLACES = ["a", "c", "head", "note"];
const [START, END] = [7, 13];

describe("a page number", () => {
  it("goes as a whole with Backspace, Delete and by words", () => {
    for (const id of PLACES) {
      const doc = report();
      expect(textIn(doc, id)).toBe("Report {page} end");
      for (const [at, command] of [[END, deleteBackward()], [START, deleteForward()], [END, deleteBackward("word")]] as const) expect(textIn(run(doc, sel(id, at), command), id)).toBe("Report  end");
      expect(textIn(run(doc, sel(id, START), deleteForward("word")), id)).toMatch(/^Report {1,2}end$/);
    }
  });

  it("isn't divided by typing, also from an older place of the caret", () => {
    for (const id of PLACES) {
      expect(textIn(run(report(), sel(id, START + 3), insertText("X")), id)).toBe("Report {page}X end");
      expect(textIn(run(report(), sel(id, START + 1, END - 1), insertText("X")), id)).toBe("Report X end");
      expect(textIn(run(report(), sel(id, 2, START + 2), insertText("X")), id)).toBe("ReX end");
    }
    const typed = run(report(), sel("a", END), insertText("X"));
    expect(paragraphsOf(typed)[0]!.runs.filter((r) => r.style.fieldId).map((r) => r.text)).toEqual(["{page}"]);
  });

  it("has no place for the caret inside, and is selected whole", () => {
    for (const id of PLACES) {
      const doc = report();
      const to = (was: number, now: number): number => outsideCitations(doc, sel(id, now), { blockId: id, offset: was }).focus.offset;
      expect([to(START, START + 1), to(END, END - 1), to(0, START + 1), to(0, END - 1)]).toEqual([END, START, START, END]);
      for (const was of [START, END, 0]) expect(outsideCitations(doc, sel(id, START + 1, END - 1), { blockId: id, offset: was })).toEqual(sel(id, START, END));
      expect(outsideCitations(doc, sel(id, 0, START + 1), { blockId: id, offset: START })).toEqual(sel(id, 0, END)); // Shift+Right
      expect(outsideCitations(doc, sel(id, 0, END - 1), { blockId: id, offset: END })).toEqual(sel(id, 0, START)); // Shift+Left
    }
  });

  it("stays one when the case is changed", () => {
    expect(textIn(run(report(), sel("a", 0, 17), changeCaseCmd("upper")), "a")).toBe("REPORT {page} END");
    let doc = report();
    const seen = [1, 2, 3].map(() => textIn((doc = run(doc, sel("a", 0, 17), cycleCase())), "a"));
    expect(seen).toEqual(["REPORT {page} END", "report {page} end", "Report {page} End"]);
  });

  it("isn't found, and counts as a number", () => {
    const doc = report();
    expect(findMatches(doc, { q: "page", matchCase: false, wholeWord: false })).toEqual([]);
    expect(findMatches(doc, { q: "report", matchCase: false, wholeWord: true })).toHaveLength(4);
    expect(countDocument({ ...doc, blocks: [doc.blocks[0]!] })).toMatchObject({ words: 3, chars: 12 });
  });

  it("has no words to check, also without a field", () => {
    for (const text of ["Seite {page} von {pages}", "{date}, {time}"]) expect(wordsOf(p("h", text), "de").map((w) => w.text)).toEqual(text.startsWith("S") ? ["Seite", "von"] : []);
  });

  it("stays whole or goes, whatever two people do beside it at once", () => {
    const steps: [number, number, Command][] = [
      [START, START, insertText("X")], [END, END, insertText("Y")], [START + 3, START + 3, insertText("Z")], [END, END, deleteBackward()], [START, START, deleteForward()],
      [START, START, deleteBackward()], [END, END, deleteForward()], [2, START + 2, deleteBackward()], [END - 2, 17, insertText("W")], [0, 17, changeCaseCmd("upper")],
    ];
    for (const id of PLACES) for (const mine of steps) for (const theirs of steps) {
      const doc = report();
      const [a, b] = [mine, theirs].map(([from, to, c]) => c({ doc, selection: sel(id, from, to) })?.ops ?? []) as [Op[], Op[]];
      const both = (first: Op[], then: Op[]): string => textIn([...first, ...then].reduce((d, op) => applyOp(d, op).doc, doc), id);
      const text = both(a, transformOps(b, a, "right"));
      expect(both(b, transformOps(a, b, "left"))).toBe(text);
      expect(text.replace("{page}", "")).not.toMatch(/[{}]/);
    }
  });

  it("is one suggestion, and is named in its card", () => {
    const e = new Suggesting(report());
    e.selection = sel("a", END);
    e.run(deleteBackward());
    expect(suggestionCards(e.doc, e.review).map((c) => c.deleted)).toEqual(["page number"]);
    expect(textIn(bakeReview(e.doc, e.review, "accept"), "a")).toBe("Report  end");
    expect(textIn(bakeReview(e.doc, e.review, "reject"), "a")).toBe("Report {page} end");
  });

  it("is read aloud by its name", () => {
    const doc = report();
    const at = (offset: number): CaretPlace => ({ doc, selection: sel("a", offset), line: { start: 0, end: 17 }, page: "1" });
    expect(describeCaretMove(at(END), at(START))).toBe("page number");
    expect(describeCaretMove({ ...at(0), selection: sel("z", 0) }, at(0))).toMatch(/Report page number end$/);
    const gone = run(doc, sel("a", END), deleteBackward());
    expect(describeCaretMove(at(END), { ...at(START), doc: gone })).toBe("deleted page number");
    const nodes: Parameters<typeof describeNodes>[2] = [];
    describeNodes(doc, doc.blocks, nodes);
    expect(nodes.find((n) => n.blockId === "a")!.text).toBe("Report page number end");
  });
});

describe("what is copied", () => {
  const twoPages = (spec?: FieldSpec): Document => {
    const doc = report(spec);
    const first = p("first", "First page");
    const [a, ...rest] = doc.blocks as [Paragraph, ...Block[]];
    return { ...doc, blocks: [first, { ...a, style: { ...a.style, pageBreakBefore: true } }, ...rest] };
  };
  const copied = (doc: Document, id: string, from = 0, to = 17, scope?: Parameters<typeof tokensOn>[1]) =>
    copyRange(doc, { suggestions: [], comments: [] } as never, { blockId: id, offset: from }, { blockId: id, offset: to }, undefined, tokensOn(createLayoutEngine().layout(doc), scope));

  it("has the number that stands on the page", () => {
    const doc = twoPages();
    for (const id of ["a", "c"]) expect(copied(doc, id).text).toBe("Report 2 end");
    expect(copied(doc, "a").html).toContain(">2</span>");
    expect(copied(doc, "a").html).not.toContain("{page}");
    expect(copied(doc, "a", END, 17).text).toBe(" end");
    expect(copied(twoPages({ type: "PAGE", numFmt: "roman" }), "a", 0, 23).text).toBe("Report ii end");
    expect(copied(twoPages({ type: "NUMPAGES" }), "a", 0, 18).text).toBe("Report 2 end");
  });

  it("is the number of the page it stands on again where it is pasted", () => {
    const doc = twoPages();
    const { html } = copied(doc, "a");
    const pasted = run(doc, sel("first", 0), insertPasted(readPasted(dom(html), html)!));
    expect(textIn(pasted, "first")).toBe("Report {page} endFirst page");
    expect(tokensIn(pasted, paragraphsOf(pasted)[0]!)).toMatchObject([{ start: 7, end: 13, spec: { type: "PAGE" } }]);
  });

  it("also of a text box that is selected itself, in the text and in a header", () => {
    const box = (id: string): Block => ({ kind: "shape", id, revision: 0, geometry: { preset: "rect" }, widthPx: 180, heightPx: 60, align: "left", text: { blocks: [p(`${id}-text`, "Report  end")] } });
    let doc = twoPages();
    doc = { ...doc, section: { ...doc.section, header: [box("top"), ...doc.section.header!] }, blocks: [...doc.blocks, box("box")] };
    doc = run(doc, sel("box-text", 7), insertFieldCmd({ type: "PAGE" }));
    doc = run(doc, sel("top-text", 7), insertFieldCmd({ type: "PAGE" }));
    const tree = createLayoutEngine().layout(doc);
    const copy = (id: string, on: typeof tree) => copyObjects(doc, { suggestions: [], comments: [] } as never, new Set([id]), tokensInBoxes(on, doc, [id]));
    expect(copy("box", tree).text).toBe("Report 2 end");
    expect(copy("box", tree).html).not.toContain("{page}");
    expect([0, 1].map((pageIndex) => copy("top", storyTree(tree, { band: "header", pageIndex })).text)).toEqual(["Report 1 end", "Report 2 end"]);
  });

  it("also in a text file", async () => {
    const doc = twoPages();
    const text = await (await exportText(doc, "txt", "T", new Map(), undefined, tokensOn(createLayoutEngine().layout(doc)))).text();
    expect(text).toContain("Report 2 end");
    expect(text).not.toContain("{page}");
  });
});

it("letters that somebody typed are letters in the text, and a token in a header", () => {
  const blank = blankDocument();
  const doc: Document = { ...blank, section: { ...blank.section, header: [p("h", "a {page} of {pages}, {date}")] }, blocks: [p("a", "write {page} here")] };
  expect(tokensIn(doc, doc.blocks[0] as Paragraph)).toEqual([]);
  expect(textIn(run(doc, sel("a", 12), deleteBackward()), "a")).toBe("write {page here");
  expect(tokensIn(doc, doc.section.header![0] as Paragraph).map((t) => t.text)).toEqual(["{page}", "{pages}", "{date}"]);
  expect(textIn(run(doc, sel("h", 8), deleteBackward()), "h")).toBe("a  of {pages}, {date}");
});
