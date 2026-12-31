import "../layout/test-canvas-setup";

import { describe, expect, it } from "vitest";
import type { Block, Document, EquationBlock, ImageBlock, Op, Paragraph, ReferenceTarget, TableBlock } from "@cw/shared";
import {
  applyEdit, applyOps, applyReviewOp, captionLabels, captionsOf, captionTextAfterNumber, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, emptyReview, freshId, headingNumberingOf, labelKey, listMarkers, makeDefaultStylesheet,
  MISSING_REFERENCE, paragraphsOf, referenceTargets, rejectAllSuggestions, resolveReferences, restoreBookmarks, textOfRuns, transformBoth,
} from "@cw/shared";
import { createLayoutEngine } from "../layout/engine";
import type { LayoutTree, PlacedBlock } from "../layout/layoutTree";
import { parseMathml } from "../mathml/parse";
import { writeDocx } from "../export/docx/writeDocx";
import { runImport } from "../import/docx/pipeline";
import { rangeToClipboard } from "../input/clipboard";
import { readPasted } from "../input/pasteHtml";
import { dom } from "../input/test-dom";
import { intercept } from "../review/intercept";
import { applyNamedStyle, deleteBackward, deleteForward, insertText, insertTocCmd, splitParagraph, toggleList } from "./commands";
import {
  captionSuggestion, equationHasNumber, insertCaptionCmd, insertCaptionListCmd, insertCrossReferenceCmd, numberEquationCmd,
  removeCaptionListCmd, setHeadingNumberingCmd, updateCaptionListCmd, updateCaptionListsCmd, type ReferenceForm,
} from "./referenceCommands";
import { insertPasted } from "./paste";
import type { Command, EditorState } from "./state";

const para = (id: string, text: string, style: Partial<Paragraph["style"]> = {}): Paragraph => ({
  kind: "paragraph", id, revision: 0, runs: [{ text, style: { ...DEFAULT_CHAR_STYLE } }], style: { ...DEFAULT_PARA_STYLE, ...style },
});
const image = (id: string, heightPx = 100): ImageBlock => ({ kind: "image", id, revision: 0, src: "blob:test", widthPx: 200, heightPx, align: "center" });
const equation = (id: string): EquationBlock => ({
  kind: "equation", id, revision: 0, align: "center", equation: { ...parseMathml("<math><mi>x</mi></math>"), display: true },
});
const table = (id: string, blocks: Block[]): TableBlock => ({ kind: "table", id, revision: 0, rows: [{ cells: [{ id: `${id}c`, blocks }] }] });
const document = (...blocks: Block[]): Document => ({
  section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
  blocks, stylesheet: makeDefaultStylesheet(),
});

const at = (doc: Document, blockId: string, offset = 0, end = offset): EditorState => ({
  doc, selection: { anchor: { blockId, offset }, focus: { blockId, offset: end } },
});
const run = (doc: Document, cmd: Command, blockId = doc.blocks[0]!.id, offset = 0): Document => {
  const t = cmd(at(doc, blockId, offset));
  if (!t) throw new Error("nothing to do");
  return applyOps(doc, t.ops);
};
/** What is read, a line for each paragraph; pictures and the like by their kind. */
const read = (doc: Document): string[] => {
  const lines = (blocks: Block[]): string[] =>
    blocks.flatMap((b) => (b.kind === "paragraph" ? [textOfRuns(b.runs)] : b.kind === "table" ? b.rows.flatMap((r) => r.cells.flatMap((c) => lines(c.blocks))) : [`<${b.kind}>`]));
  return lines(resolveReferences(doc).doc.blocks);
};
/** The entries of the contents and of the lists of captions. */
const entries = (doc: Document): string[] => {
  const shown = resolveReferences(doc).doc.blocks;
  return shown.flatMap((b) => (b.kind === "paragraph" && b.style.tocEntry ? [textOfRuns(b.runs)] : []));
};
const find = (doc: Document, text: string): ReferenceTarget => referenceTargets(doc).find((t) => t.text.includes(text))!;

/** Two people at the same document: each makes an edit before seeing the other's. */
const both = (doc: Document, a: (doc: Document) => Op[], b: (doc: Document) => Op[]): Document => {
  const [first, second] = [a(doc), b(doc)];
  const [firstLate, secondLate] = transformBoth(first, second, "left");
  const one = applyOps(applyOps(doc, first), secondLate);
  const other = applyOps(applyOps(doc, second), firstLate);
  const content = (d: Document): unknown => JSON.parse(JSON.stringify(d, (k, v: unknown) => (k === "revision" ? undefined : v)));
  expect(content(one)).toEqual(content(other));
  return one;
};
const ops = (cmd: Command, blockId: string, offset = 0) => (doc: Document): Op[] => cmd(at(doc, blockId, offset))!.ops;

describe("captions", () => {
  it("go under a picture and above a table, in the Caption style", () => {
    const start = document(image("i"), para("p", "text"), table("t", [para("c", "cell")]));
    let doc = run(start, insertCaptionCmd({ label: "Figure", text: "A bridge" }, "i"));
    doc = run(doc, insertCaptionCmd({ label: "Table", text: "Costs" }), "c");
    expect(read(doc)).toEqual(["<image>", "Figure 1: A bridge", "text", "Table 1: Costs", "cell"]);
    const [figure, costs] = [doc.blocks[1] as Paragraph, doc.blocks[3] as Paragraph];
    expect(figure.style).toMatchObject({ namedStyle: "Caption", align: "center" });
    expect(costs.style).toMatchObject({ namedStyle: "Caption", align: "left", keepWithNext: true });
    expect(doc.stylesheet!.styles.filter((s) => s.name === "caption")).toHaveLength(1);
    expect(Object.values(doc.fields!).map((f) => f.instruction)).toEqual([" SEQ Figure \\* ARABIC ", " SEQ Table \\* ARABIC "]);
  });

  it("are for what the caret is in or right after, or stand after its paragraph", () => {
    const doc = document(image("i"), para("p", "text"), table("t", [image("j"), para("c", "")]));
    expect(captionSuggestion(at(doc, "p", 0))).toEqual({ label: "Figure", position: "below", hasObject: true });
    expect(captionSuggestion(at(doc, "p", 3))).toEqual({ label: "Figure", position: "below", hasObject: false });
    expect(captionSuggestion(at(doc, "c"))).toMatchObject({ label: "Figure", hasObject: true });
    expect(captionSuggestion(at(doc, "c"), "t")).toMatchObject({ label: "Table", position: "above" });
    expect(read(run(doc, insertCaptionCmd({ label: "Figure" }), "p", 3))).toEqual(["<image>", "text", "Figure 1", "<image>", ""]);
    expect(read(run(doc, insertCaptionCmd({ label: "Figure", position: "above" }), "c"))).toEqual(["<image>", "text", "Figure 1", "<image>", ""]);
  });

  it("have a colon before their text unless it brings its own", () => {
    expect(["", " A bridge ", ". A bridge", "– A bridge", ": A"].map((t) => captionTextAfterNumber(t))).toEqual(["", ": A bridge", ". A bridge", " – A bridge", ": A"]);
  });

  it("can have other separators, and are as before without", () => {
    let doc = document(para("h", "Intro", { namedStyle: "Heading1" }), image("i"), image("j"), image("k"), image("l"));
    doc = run(doc, setHeadingNumberingCmd("chapter"));
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "A", chapterLevel: 1 }, "i"));
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "B", chapterLevel: 1, numberSeparator: ".", titleSeparator: ". " }, "j"));
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "C", chapterLevel: 1, numberSeparator: ".", titleSeparator: " – " }, "k"));
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "(D)", titleSeparator: ". " }, "l"));
    expect(read(doc).filter((l) => l.startsWith("Fig"))).toEqual(["Figure 1-1: A", "Figure 1.2. B", "Figure 1.3 – C", "Figure 4. (D)"]);
    doc = run(doc, insertCaptionListCmd("Figure"), "h");
    expect(entries(doc)).toEqual(["Figure 1-1: A", "Figure 1.2. B", "Figure 1.3 – C", "Figure 4. (D)"]);
    expect(referenceTargets(doc).filter((t) => t.kind === "caption").map((t) => [t.start, t.end])).toEqual([[7, 10], [7, 10], [7, 10], [7, 8]]);
  });

  it("have the full stop of their label in their sequence, as in Word, and go on with one that lacks it", () => {
    let doc = document(image("i"), image("j"));
    doc = run(doc, insertCaptionCmd({ label: "Fig.", text: "A" }, "i"));
    expect(captionLabels(doc)).toEqual(["Figure", "Table", "Equation", "Fig."]);
    expect(Object.values(doc.fields!)[0]!.instruction).toBe(" SEQ Fig. \\* ARABIC ");
    for (const label of ["Fig.", "Fig"]) expect(read(run(doc, insertCaptionCmd({ label }, "j"))).at(-1)).toBe(`${label} 2`);
    // As earlier versions wrote it.
    const [id, def] = Object.entries(doc.fields!)[0]!;
    doc = applyOps(doc, [{ type: "setField", id, def: { ...def, instruction: " SEQ Fig_ \\* ARABIC ", spec: { type: "SEQ", label: "Fig_" } } }]);
    doc = run(doc, insertCaptionCmd({ label: "Fig." }, "j"));
    expect(captionsOf(doc).map((c) => [c.sequence, c.text])).toEqual([["Fig_", "Fig. 1: A"], ["Fig_", "Fig. 2"]]);
  });

  it("count on where their label begins with a digit", () => {
    let doc = document(image("i"), image("j"));
    doc = run(doc, insertCaptionCmd({ label: "3D model" }, "i"));
    expect(captionLabels(doc)).toEqual(["Figure", "Table", "Equation", "3D model"]);
    expect(labelKey("3D model")).toBe(labelKey(referenceTargets(doc)[0]!.sequence!));
    expect(read(run(doc, insertCaptionCmd({ label: "3D model" }, "j"))).at(-1)).toBe("3D model 2");
  });

  it("count with the numbered equations where the label is written with a full stop", () => {
    let doc = document(equation("e"), equation("f"), para("p", "end"));
    doc = run(doc, insertCaptionCmd({ label: "Equation.", position: "above" }, "e"));
    doc = run(doc, numberEquationCmd("f"));
    doc = run(doc, insertCaptionListCmd("Equation"), "p");
    expect(entries(doc)).toEqual(["Equation. 1", "(2)"]);
  });

  it("renumber when one comes in before them, moves or goes, and undo takes back one step", () => {
    let doc = document(image("i"), para("p", "one"), image("j"), para("q", "two"));
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "Second" }, "j"));
    const t = insertCaptionCmd({ label: "Figure", text: "First" }, "i")(at(doc, "p"))!;
    const inverses: Op[] = [];
    let now = doc;
    for (const op of t.ops) {
      const res = applyEdit(now, op);
      inverses.unshift(res.inverse, ...restoreBookmarks(now, res));
      now = res.doc;
    }
    expect(read(now)).toEqual(["<image>", "Figure 1: First", "one", "<image>", "Figure 2: Second", "two"]);
    expect(read(applyOps(now, inverses))).toEqual(read(doc));
    const second = now.blocks[4]!;
    const moved = applyOps(now, [{ type: "removeBlock", blockId: second.id }, { type: "insertBlock", index: 0, block: second }]);
    expect(read(moved)).toEqual(["Figure 1: Second", "<image>", "Figure 2: First", "one", "<image>", "two"]);
    expect(read(applyOps(now, [{ type: "removeBlock", blockId: now.blocks[1]!.id }]))[3]).toBe("Figure 1: Second");
  });

  it("can have the number of their chapter, which starts them again", () => {
    let doc = document(para("h", "Intro", { namedStyle: "Heading1" }), image("i"), para("g", "Work", { namedStyle: "Heading1" }), image("j"), image("k"));
    doc = run(doc, setHeadingNumberingCmd("chapter"));
    for (const id of ["i", "j", "k"]) doc = run(doc, insertCaptionCmd({ label: "Figure", chapterLevel: 1 }, id));
    expect(read(doc).filter((l) => l.startsWith("Fig"))).toEqual(["Figure 1-1", "Figure 2-1", "Figure 2-2"]);
  });

  it("keep their number whole when a part of it is deleted or typed into", () => {
    let doc = document(...Array.from({ length: 11 }, (_, i) => image(`i${i}`)), para("p", "end"));
    for (let i = 0; i < 11; i++) doc = run(doc, insertCaptionCmd({ label: "Figure", text: "x" }, `i${i}`));
    const last = doc.blocks[21] as Paragraph;
    expect(textOfRuns(last.runs)).toBe("Figure 11: x");
    expect(read(run(doc, deleteBackward(), last.id, 9))[21]).toBe("Figure : x");
    expect(read(run(doc, deleteForward(), last.id, 7))[21]).toBe("Figure : x");
    expect(read(run(doc, insertText("!"), last.id, 8))[21]).toBe("Figure 11!: x");
    expect(read(run(doc, insertText("a"), last.id, 9))[21]).toBe("Figure 11a: x");
  });
});

describe("two people at once", () => {
  const start = (): Document => {
    let doc = document(image("i"), para("p", "one"), image("j"), para("q", "two"));
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "Old" }, "j"));
    return run(doc, insertCrossReferenceCmd(find(doc, "Old"), "labelAndNumber"), "q", 3);
  };

  it("insert captions: everybody gets the same numbers, without another edit", () => {
    const doc = both(start(), ops(insertCaptionCmd({ label: "Figure", text: "A" }, "i"), "p"), ops(insertCaptionCmd({ label: "Figure", text: "B" }), "p", 2));
    const lines = read(doc);
    expect(lines.filter((l) => l.startsWith("Figure")).map((l) => l.slice(0, 8))).toEqual(["Figure 1", "Figure 2", "Figure 3"]);
    expect(lines.at(-1)).toBe("twoFigure 3");
  });

  it("one deletes what the other refers to", () => {
    const doc = both(start(), (d) => [{ type: "removeBlock", blockId: d.blocks[3]!.id }], (d) => insertCrossReferenceCmd(find(d, "Old"), "number")(at(d, "p", 3))!.ops);
    expect(read(doc)).toEqual(["<image>", `one${MISSING_REFERENCE}`, "<image>", `two${MISSING_REFERENCE}`]);
  });

  it("one writes in a caption that the other makes a reference to", () => {
    const before = start();
    const caption = before.blocks[3]!.id;
    const doc = both(before, ops(insertText("New "), caption, 0), (d) => insertCrossReferenceCmd(find(d, "Old"), "text")(at(d, "p", 3))!.ops);
    expect(read(doc)[1]).toBe("oneNew Figure 1: Old");
  });

  it("update the same list", () => {
    let doc = start();
    doc = run(doc, insertCaptionListCmd("Figure"), "p");
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "New" }, "i"));
    const tocId = Object.keys(doc.tocs!)[0]!;
    const now = both(doc, ops(updateCaptionListCmd(tocId), "p"), ops(updateCaptionListCmd(tocId), "p"));
    expect(entries(now)).toEqual(["Figure 1: New", "Figure 2: Old"]);
    expect(updateCaptionListCmd(tocId)(at(now, "p"))).toBeNull();
  });

  describe("update the contents", () => {
    const heading = (id: string, text: string): Paragraph => para(id, text, { namedStyle: "Heading1" });
    const start = (): Document => {
      let doc = run(document(para("top", "Report"), heading("a", "Aims"), para("p", "text"), heading("b", "Costs"), heading("c", "End")), insertTocCmd(), "a");
      doc = run(doc, insertText("New "), "b");
      return { ...doc, blocks: [...doc.blocks, heading("d", "Notes")] };
    };
    const updated = ["Aims", "New Costs", "End", "Notes"];
    const titles = (doc: Document): number => doc.blocks.filter((b) => b.kind === "paragraph" && b.style.namedStyle === "tocTitle").length;

    it("both: every entry is there once", () => {
      const now = both(start(), ops(insertTocCmd(), "p"), ops(insertTocCmd(), "p"));
      expect([entries(now), titles(now)]).toEqual([updated, 1]);
      expect(insertTocCmd()(at(now, "p"))).toBeNull();
    });

    it("both, where every entry came from a file and gets another look", () => {
      const doc = start();
      const old = { ...doc, blocks: doc.blocks.map((b) => (b.kind === "paragraph" && b.style.tocEntry ? { ...b, runs: b.runs.map((r) => ({ ...r, style: { ...r.style, link: "#x" } })) } : b)) };
      const now = both(old, ops(insertTocCmd(), "p"), ops(insertTocCmd(), "p"));
      expect([entries(now), titles(now)]).toEqual([updated, 1]);
    });

    it("both, one with a heading that the other hasn't seen", () => {
      const added = (doc: Document): Op[] => {
        const more: Op[] = [{ type: "insertBlock", index: doc.blocks.findIndex((x) => x.id === "b"), block: heading("e", "Extra") }];
        return [...more, ...insertTocCmd()(at(applyOps(doc, more), "p"))!.ops];
      };
      const now = both(run(document(heading("a", "Aims"), heading("b", "Costs"), heading("c", "End")), (s) => {
        const t = insertTocCmd()(s)!;
        return { ...t, ops: [...t.ops, { type: "insertBlock", index: 7, block: heading("d", "Notes") }] };
      }), added, ops(insertTocCmd(), "b"));
      expect(entries(now)).toEqual(["Aims", "Extra", "Costs", "End", "Notes"]);
    });

    it("both, for the first time, in two places", () => {
      const doc = document(para("top", "Report"), heading("a", "Aims"), para("p", "text"), heading("b", "Costs"));
      const now = both(doc, ops(insertTocCmd(), "a"), ops(insertTocCmd(), "b"));
      expect([entries(now), titles(now)]).toEqual([["Aims", "Costs"], 1]);
    });

    it("puts entries together again that have come apart", () => {
      const doc = run(start(), insertTocCmd(), "p");
      const blocks = [...doc.blocks];
      const at3 = blocks.findIndex((b) => b.kind === "paragraph" && b.style.tocEntry?.targetId === "c");
      blocks.splice(at3, 0, para("between", "stray"));
      const now = run({ ...doc, blocks }, insertTocCmd(), "p");
      expect(entries(now)).toEqual(updated);
      expect(read(now).slice(0, 7)).toEqual(["Report", "Table of Contents", ...updated, "stray"]);
      expect(new Set(now.blocks.map((b) => b.id)).size).toBe(now.blocks.length);
    });

    it("as a suggestion, which can be rejected", () => {
      const doc = run(run(start(), insertTocCmd(), "p"), insertText("All "), "b");
      const { core, reviewOps } = intercept(insertTocCmd()(at(doc, "p"))!, emptyReview("d"), doc, { id: "u", firstName: "Una", lastName: "Reed" }, 1);
      const suggested = applyOps(doc, core.ops);
      expect(entries(suggested)).toEqual(["Aims", "All New Costs", "End", "Notes"]);
      const review = reviewOps.reduce((layer, op) => applyReviewOp(layer, op).layer, emptyReview("d"));
      expect(applyOps(suggested, rejectAllSuggestions(suggested, review).ops).blocks).toEqual(doc.blocks);
    });

    it("leaves the entries that are right, and takes out the one whose heading is gone", () => {
      const doc = run(start(), insertTocCmd(), "p");
      const { ops: sent, selectionAfter } = insertTocCmd()(at({ ...doc, blocks: doc.blocks.filter((b) => b.id !== "a") }, "p"))!;
      expect(sent).toEqual([{ type: "removeBlock", blockId: doc.blocks.find((b) => b.kind === "paragraph" && b.style.tocEntry?.targetId === "a")!.id }]);
      expect(doc.blocks.some((b) => b.id === selectionAfter!.focus.blockId && b.id !== (sent[0] as { blockId: string }).blockId)).toBe(true);
    });
  });
});

describe("cross-references", () => {
  const start = (): Document => {
    let doc = document(
      para("h", "Method", { namedStyle: "Heading1" }), para("p", "See ."), image("i"), equation("e"), para("z", "end"),
    );
    doc = run(doc, setHeadingNumberingCmd("decimal"));
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "A bridge" }, "i"));
    return run(doc, numberEquationCmd("e"));
  };
  const refer = (doc: Document, to: string, form: ReferenceForm): Document => run(doc, insertCrossReferenceCmd(find(doc, to), form, () => "7"), "p", 4);

  it("read as asked", () => {
    const doc = start();
    const line = (to: string, form: ReferenceForm): string => read(refer(doc, to, form))[1]!;
    expect(line("A bridge", "labelAndNumber")).toBe("See Figure 1.");
    expect(line("A bridge", "number")).toBe("See 1.");
    expect(line("A bridge", "text")).toBe("See Figure 1: A bridge.");
    expect(line("A bridge", "position")).toBe("See below.");
    expect(line("A bridge", "page")).toBe("See 7.");
    expect(line("Method", "text")).toBe("See Method.");
    expect(line("Method", "number")).toBe("See 1.");
    expect(line("(1)", "labelAndNumber")).toBe("See (1).");
    expect(line("(1)", "number")).toBe("See 1.");
  });

  it("store what they show, so that a program that doesn't work it out shows it too", () => {
    const doc = refer(start(), "A bridge", "labelAndNumber");
    expect(textOfRuns((doc.blocks[1] as Paragraph).runs)).toBe("See Figure 1.");
  });

  it("share the hidden bookmark of their target", () => {
    let doc = refer(start(), "A bridge", "labelAndNumber");
    doc = refer(doc, "A bridge", "labelAndNumber");
    doc = refer(doc, "A bridge", "position");
    expect(Object.keys(doc.bookmarks!)).toHaveLength(2);
    expect(Object.keys(doc.bookmarks!).every((n) => /^_Ref\d+$/.test(n))).toBe(true);
  });

  it("mark the whole of their target, for older versions with its end", () => {
    const doc = document(para("h", "Methods", { namedStyle: "Heading1" }), para("p", "See "));
    const ops = insertCrossReferenceCmd(find(doc, "Methods"), "text")(at(doc, "p", 4))!.ops;
    expect(ops.find((o) => o.type === "setBookmark")).toMatchObject({ range: { start: { blockId: "h", offset: 0 }, end: { blockId: "h", offset: 7 }, whole: true } });
  });

  it("say so when their target is gone, and come back when it does", () => {
    const doc = refer(start(), "A bridge", "labelAndNumber");
    const caption = doc.blocks.find((b) => b.kind === "paragraph" && textOfRuns(b.runs).includes("A bridge"))!;
    const res = applyEdit(doc, { type: "removeBlock", blockId: caption.id });
    expect(read(res.doc)[1]).toBe(`See ${MISSING_REFERENCE}.`);
    expect(() => createLayoutEngine().layout(res.doc)).not.toThrow();
    expect(read(applyOps(res.doc, [res.inverse]))[1]).toBe("See Figure 1.");
  });

  it("follow a caption that is cut and pasted, and stay with one that is copied", () => {
    const doc = refer(start(), "A bridge", "labelAndNumber");
    const caption = doc.blocks.find((b): b is Paragraph => b.kind === "paragraph" && textOfRuns(b.runs).includes("A bridge"))!;
    const [from, to] = [{ blockId: caption.id, offset: 0 }, { blockId: caption.id, offset: textOfRuns(caption.runs).length }];
    const { html, text } = rangeToClipboard(doc, paragraphsOf(doc), from, to);
    expect(text).toBe("Figure 1: A bridge");
    const paste = insertPasted(readPasted(dom(html), html)!);
    const cut = applyOps(doc, deleteBackward()({ doc, selection: { anchor: from, focus: to } })!.ops);
    expect(read(cut)[1]).toBe(`See ${MISSING_REFERENCE}.`);
    const pasted = run(cut, paste, "z", 3);
    expect(read(pasted)[1]).toBe("See Figure 1.");
    expect(read(pasted).at(-1)).toBe("endFigure 1: A bridge");
    const copied = run(doc, paste, "h", 0);
    expect(read(copied).slice(0, 2)).toEqual(["Figure 1: A bridgeMethod", "See Figure 2."]);
  });

  it("follow a caption that is moved with other paragraphs, and one in a table", () => {
    const caption = (d: Document): Paragraph => paragraphsOf(d).find((p) => textOfRuns(p.runs).includes("A bridge"))!;
    const move = (doc: Document, blocks: number, to: string): string[] => {
      const all = paragraphsOf(doc);
      const i = doc.blocks.findIndex((b) => b.kind === "table" || b.id === caption(doc).id);
      const moved = doc.blocks.slice(i, i + blocks);
      const inside = all.filter((p) => moved.some((b) => b.id === p.id || (b.kind === "table" && b.rows[0]!.cells[0]!.blocks.includes(p))));
      const last = inside.at(-1)!;
      const { html } = rangeToClipboard(doc, all, { blockId: inside[0]!.id, offset: 0 }, { blockId: last.id, offset: textOfRuns(last.runs).length });
      const cut = applyOps(doc, moved.map((b) => ({ type: "removeBlock", blockId: b.id })));
      expect(read(cut)[1]).toBe(`See ${MISSING_REFERENCE}.`);
      return read(run(cut, insertPasted(readPasted(dom(html), html)!), to, 0));
    };
    const doc = refer(start(), "A bridge", "labelAndNumber");
    const i = doc.blocks.indexOf(caption(doc));
    const beside = { ...doc, blocks: [...doc.blocks.slice(0, i + 1), para("n", "Next"), ...doc.blocks.slice(i + 1)] };
    expect(move(beside, 2, "h")).toEqual(expect.arrayContaining(["Figure 1: A bridge", "See Figure 1."]));
    const inTable = { ...doc, blocks: [...doc.blocks.slice(0, i), table("t", [caption(doc)]), para("n", "Next"), ...doc.blocks.slice(i + 1)] };
    expect(move(inTable, 2, "h")).toEqual(expect.arrayContaining(["Figure 1: A bridge", "See Figure 1."]));
  });
});

describe("numbered equations", () => {
  it("stand in a table without borders with their number at the right, and are numbered once", () => {
    const doc = run(document(para("p", "text"), equation("e"), para("q", "more"), equation("f")), numberEquationCmd("e"));
    const both = run(doc, numberEquationCmd("f"));
    expect(read(both)).toEqual(["text", "", "<equation>", "(1)", "more", "", "<equation>", "(2)"]);
    const t = both.blocks[1] as TableBlock;
    expect(t.rows[0]!.cells.map((c) => c.borders)).toEqual([{}, {}, {}]);
    expect(equationHasNumber(both, "e")).toBe(true);
    expect(numberEquationCmd("e")(at(both, "p"))).toBeNull();
  });
});

describe("lists of captions", () => {
  const start = (): Document => {
    let doc = document(para("h", "Intro", { namedStyle: "Heading1" }), para("p", ""), image("i"), image("j"), table("t", [para("c", "x")]));
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "One" }, "i"));
    return run(doc, insertCaptionCmd({ label: "Table", text: "Costs" }, "t"));
  };

  it("stand beside the table of contents and each other", () => {
    let doc = run(start(), insertTocCmd(), "h");
    doc = run(doc, insertCaptionListCmd("Figure"), "p");
    doc = run(doc, insertCaptionListCmd("Table"), "p");
    expect(entries(doc)).toEqual(["Intro", "Figure 1: One", "Table 1: Costs"]);
    expect(Object.values(doc.tocs!).map((t) => t.instruction.trim())).toEqual(['TOC \\h \\z \\c "Figure"', 'TOC \\h \\z \\c "Table"']);
    expect(insertTocCmd()(at(doc, "h"))).toBeNull();
    doc = run(run(doc, insertText("Aims"), "p"), applyNamedStyle("Heading2"), "p");
    expect(entries(run(doc, insertTocCmd(), "h"))).toEqual(["Intro", "Aims", "Figure 1: One", "Table 1: Costs"]); // updating the contents leaves them
  });

  it("follow a caption's text by themselves, and take in new ones when updated", () => {
    let doc = run(start(), insertCaptionListCmd("Figure"), "p");
    const tocId = Object.keys(doc.tocs!)[0]!;
    expect(updateCaptionListCmd(tocId)(at(doc, "p"))).toBeNull();
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "Two" }, "j"));
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "Zero" }), "h", 1);
    expect(entries(doc)).toEqual(["Figure 2: One"]);
    doc = run(doc, updateCaptionListsCmd(), "p");
    expect(entries(doc)).toEqual(["Figure 1: Zero", "Figure 2: One", "Figure 3: Two"]);
    doc = run(doc, removeCaptionListCmd(tocId), "p");
    expect(entries(doc)).toEqual([]);
    expect(doc.tocs?.[tocId]).toBeUndefined();
  });

  it("are told of by an operation of their own, which leaves the contents alone", () => {
    const instructions = (doc: Document, cmd: Command): Op[] => cmd(at(doc, "p"))!.ops.filter((o) => o.type === "setTocInstruction" || o.type === "setTocList");
    const doc = run(start(), insertCaptionListCmd("Figure"), "p");
    const tocId = Object.keys(doc.tocs!)[0]!;
    expect(instructions(start(), insertCaptionListCmd("Figure"))).toEqual([{ type: "setTocList", tocId: expect.any(String), instruction: ' TOC \\h \\z \\c "Figure" ' }]);
    expect(instructions(doc, removeCaptionListCmd(tocId))).toEqual([{ type: "setTocList", tocId, instruction: null }]);
  });

  it("say so when there is nothing to list", () => {
    const doc = run(start(), insertCaptionListCmd("Equation"), "p");
    expect(entries(doc)).toEqual(["No captions found."]);
    expect(() => createLayoutEngine().layout(doc)).not.toThrow();
  });
});

describe("numbered headings", () => {
  const start = (): Document => document(
    para("a", "A", { namedStyle: "Heading1" }), para("b", "B", { namedStyle: "Heading2" }), para("p", "text"), para("c", "C", { namedStyle: "Heading1" }), para("d", "D", { namedStyle: "Heading2" }),
  );
  const numbers = (doc: Document): string[] => ["a", "b", "c", "d"].map((id) => listMarkers(doc).get(id) ?? "");

  it("are numbered in each way, change from one to another, and stop", () => {
    let doc = run(start(), setHeadingNumberingCmd("decimal"));
    expect(numbers(doc)).toEqual(["1", "1.1", "2", "2.1"]);
    expect(headingNumberingOf(doc)).toBe("decimal");
    doc = run(doc, setHeadingNumberingCmd("outline"));
    expect(numbers(doc)).toEqual(["I.", "A.", "II.", "A."]);
    doc = run(doc, setHeadingNumberingCmd("chapter"));
    expect(numbers(doc)).toEqual(["Chapter 1", "1.1", "Chapter 2", "2.1"]);
    expect(headingNumberingOf(doc)).toBe("chapter");
    doc = run(doc, setHeadingNumberingCmd("none"));
    expect(numbers(doc)).toEqual(["", "", "", ""]);
    expect(headingNumberingOf(doc)).toBe("none");
  });

  it("number a paragraph that becomes a heading, and not one that stops being one", () => {
    let doc = run(start(), setHeadingNumberingCmd("decimal"));
    doc = run(doc, applyNamedStyle("Heading2"), "p");
    expect(listMarkers(doc).get("p")).toBe("1.2");
    doc = run(doc, applyNamedStyle("Normal"), "p");
    expect(listMarkers(doc).get("p")).toBeUndefined();
    expect((doc.blocks[2] as Paragraph).style.list).toBeUndefined();
  });

  it("stay away from a heading that the number was taken off, also in a .docx", () => {
    let doc = run(start(), setHeadingNumberingCmd("decimal"));
    doc = run(doc, toggleList("decimal"), "a");
    expect(numbers(doc)).toEqual(["", "1.1", "1", "1.1"]);
    doc = run(doc, setHeadingNumberingCmd("chapter"));
    expect(numbers(doc)[0]).toBe("");
    const back = runImport(writeDocx(doc).bytes).doc;
    expect(listMarkers(back).has(back.blocks[0]!.id)).toBe(false);
    expect(listMarkers(back).has(back.blocks[3]!.id)).toBe(true);
    // Made a heading again, it has a number again, and goes along with the others.
    doc = run(run(doc, applyNamedStyle("Heading1"), "a"), setHeadingNumberingCmd("none"));
    expect(numbers(run(doc, setHeadingNumberingCmd("decimal")))).toEqual(["1", "1.1", "2", "2.1"]);
  });

  it("show in the contents", () => {
    let doc = run(start(), setHeadingNumberingCmd("decimal"));
    doc = run(doc, insertTocCmd(), "a");
    const lines = read(doc);
    expect(lines.filter((l) => /^\d/.test(l))).toEqual(["1\u2002A", "1.1\u2002B", "2\u2002C", "2.1\u2002D"]);
    doc = applyOps(doc, [{ type: "insertBlock", index: doc.blocks.findIndex((b) => b.id === "a"), block: { ...para("n", "N", { namedStyle: "Heading1", list: { listId: "headings", level: 0 } }) } }]);
    expect(read(doc).filter((l) => /^\d/.test(l))).toEqual(["2\u2002A", "2.1\u2002B", "3\u2002C", "3.1\u2002D"]);
  });
});

describe("layout", () => {
  const placed = (tree: LayoutTree): (PlacedBlock & { page: number })[] => tree.pages.flatMap((p) => p.blocks.map((b) => ({ ...b, page: p.index })));
  // Without spaces: one before another run is a gap, not text.
  const text = (b: PlacedBlock): string => b.lines.map((l) => l.fragments.map((f) => f.text).join("")).join("").replace(/ /g, "");

  it("shows the numbers as they are now, at the places of the model", () => {
    let doc = document(...Array.from({ length: 9 }, () => para(freshId(), "filler")), image("i"), para("p", "See it"));
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "Last" }, "i"));
    const caption = (doc.blocks[10] as Paragraph).id;
    doc = run(doc, insertCrossReferenceCmd(find(doc, "Last"), "labelAndNumber"), "p", 3);
    for (const b of doc.blocks.slice(0, 9)) doc = run(doc, insertCaptionCmd({ label: "Figure" }), b.id, 3);
    const engine = createLayoutEngine();
    const blocks = placed(engine.layout(doc));
    expect(text(blocks.find((b) => b.blockId === caption)!)).toBe("Figure10:Last");
    const ref = blocks.find((b) => b.blockId === "p")!;
    expect(text(ref)).toBe("SeeFigure10it");
    const last = ref.lines[0]!.fragments.at(-1)!;
    expect(last.endOffset).toBe(textOfRuns((doc.blocks.find((b) => b.id === "p") as Paragraph).runs).length);
    expect(text(placed(engine.layout(doc)).find((b) => b.blockId === caption)!)).toBe("Figure10:Last"); // from the caches
  });

  it("keeps a caption on the page of what it is about", () => {
    const filler = (n: number): Paragraph[] => Array.from({ length: n }, (_, i) => para(`f${i}`, "filler", { lineHeight: 1, spaceAfterPx: 0 }));
    for (let n = 20; n < 54; n++) {
      let doc = document(...filler(n), image("i", 200), para("p", "text"));
      doc = run(doc, insertCaptionCmd({ label: "Figure", text: "x" }, "i"));
      doc = run(doc, insertCaptionCmd({ label: "Table", text: "y" }, "i"));
      const blocks = placed(createLayoutEngine().layout(doc));
      const pages = doc.blocks.slice(n, n + 2).map((b) => blocks.find((x) => x.blockId === b.id)!.page);
      expect(new Set(pages).size, `after ${n} lines`).toBe(1);
    }
  });

  it("shows the page that a page reference points at", () => {
    let doc = document(para("p", "See page "), para("h", "Far", { namedStyle: "Heading1", pageBreakBefore: true }));
    doc = run(doc, insertCrossReferenceCmd(find(doc, "Far"), "page", () => "1"), "p", 9);
    expect(text(placed(createLayoutEngine().layout(doc)).find((b) => b.blockId === "p")!)).toBe("Seepage2");
  });

  it("gives page references and lists of captions the number of the page as it is printed", () => {
    let doc = document(para("p", "See page "), para("e", "", { sectionBreak: { type: "nextPage", props: {} } }), image("i"), para("q", "end", { sectionBreak: { type: "nextPage", props: { pageNumberStart: 4, pageNumberFormat: "roman" } } }), para("z", "last"));
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "One" }, "i"));
    doc = run(doc, insertCaptionListCmd("Figure"), "p");
    const entry = doc.blocks[0]!.id;
    doc = run(doc, insertCrossReferenceCmd(find(doc, "One"), "page", () => "iv"), "p", 9);
    expect(read(doc)[1]).toBe("See page iv");
    const blocks = placed(createLayoutEngine().layout(doc));
    expect(text(blocks.find((b) => b.blockId === "p")!)).toBe("Seepageiv");
    expect(blocks.find((b) => b.blockId === entry)!).toMatchObject({ toc: { numText: "iv" } });
  });
});

it("captionsOf finds what the commands made", () => {
  const doc = run(document(image("i"), para("p", "")), insertCaptionCmd({ label: "Bar chart", text: "Sales" }, "i"));
  expect(captionsOf(doc, "bar_chart").map((c) => c.text)).toEqual(["Bar chart 1: Sales"]);
});

describe("where a section ends", () => {
  const sectionBreak = { type: "nextPage" as const, props: { columns: { count: 2, gapPx: 48 }, pageNumberStart: 4, pageNumberFormat: "roman" as const } };
  const breaks = (doc: Document): string[] => doc.blocks.flatMap((b) => (b.kind === "paragraph" && b.style.sectionBreak ? [textOfRuns(b.runs)] : []));

  it("puts a caption before the break", () => {
    const doc = run(document(para("p", "text", { sectionBreak }), para("q", "below")), insertCaptionCmd({ label: "Figure", text: "x" }), "p", 4);
    expect(read(doc)).toEqual(["text", "Figure 1: x", "below"]);
    expect(breaks(doc)).toEqual(["Figure 1: x"]);
  });

  it("starts a paragraph after a heading before the break", () => {
    const doc = run(document(para("h", "Title", { namedStyle: "Heading1", sectionBreak }), para("q", "below")), splitParagraph(), "h", 5);
    expect(doc.blocks.map((b) => (b as Paragraph).style.sectionBreak)).toEqual([undefined, sectionBreak, undefined]);
  });

  it("keeps the break when a list of captions is updated or taken out", () => {
    let doc = document(para("top", "Figures"), para("p", ""), para("q", "below"), image("i"), para("r", "more"));
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "One" }, "i"));
    doc = run(doc, insertCaptionListCmd("Figure"), "p");
    const tocId = Object.keys(doc.tocs!)[0]!;
    doc = { ...doc, blocks: doc.blocks.filter((b) => b.id !== "p").map((b) => (b.kind === "paragraph" && b.style.tocEntry ? { ...b, style: { ...b.style, sectionBreak } } : b)) };
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "Two" }, "i"));
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "Three" }, "i"));
    doc = run(doc, updateCaptionListCmd(tocId));
    expect(read(doc).slice(0, 5)).toEqual(["Figures", "Figure 1: Three", "Figure 2: Two", "Figure 3: One", "below"]);
    expect(breaks(doc)).toHaveLength(1);
    expect((doc.blocks[3] as Paragraph).style.sectionBreak).toEqual(sectionBreak);
    const without = run(doc, removeCaptionListCmd(tocId));
    expect(read(without).slice(0, 3)).toEqual(["Figures", "", "below"]);
    expect((without.blocks[1] as Paragraph).style.sectionBreak).toEqual(sectionBreak);
  });
});
