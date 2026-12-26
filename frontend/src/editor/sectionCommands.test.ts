// Section breaks and columns as the user changes them: what is broken where, what Backspace,
// Delete and Enter do at a break, undo, and two people at once.
import { describe, expect, it } from "vitest";
import { applyOp, applyOps, completeOp, textOfRuns, transformBoth, type Block, type Document, type Op, type Paragraph, type SectionPatch, type SectionProps, type TableBlock } from "@cw/shared";
import { applyEdit } from "@cw/shared";
import { applyPageSetup, deleteBackward, deleteForward, insertColumnBreak, insertFragment, insertImage, insertPageBreak, insertSectionBreak, insertText, pageSetupAt, setColumnsCmd, splitParagraph } from "./commands";
import { insertPasted } from "./paste";
import type { Command, EditorState } from "./state";

const SECTION: SectionProps = { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } };
const CHAR = { fontFamily: "Georgia, serif", fontSizePx: 14, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const para = (id: string, text = id, brk?: Paragraph["style"]["sectionBreak"]): Paragraph => ({
  kind: "paragraph", id, revision: 0, runs: [{ text, style: CHAR }],
  style: { align: "left", lineHeight: 1.35, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0, ...(brk ? { sectionBreak: brk } : {}) },
});
const table = (id: string): TableBlock => ({ kind: "table", id, revision: 0, rows: [{ cells: [{ id: `${id}-c`, blocks: [para(`${id}-p`, "cell")] }] }] });
const TWO = { count: 2, gapPx: 48 };
const FULL: SectionPatch = { ...SECTION, columns: null };

const at = (blockId: string, offset = 0, end?: [string, number]): EditorState["selection"] => ({ anchor: { blockId, offset }, focus: end ? { blockId: end[0], offset: end[1] } : { blockId, offset } });
const stateOf = (blocks: Block[], selection: EditorState["selection"], section: Partial<SectionProps> = {}): EditorState => ({ doc: { section: { ...SECTION, ...section }, blocks }, selection });

/** One letter per paragraph's text and the sections between: "a b |continuous,2| c |…". */
const show = (d: Document): string =>
  [
    ...d.blocks.map((b) => {
      if (b.kind !== "paragraph") return `<${b.kind}>`;
      const s = b.style.sectionBreak;
      return b.runs.map((r) => r.text).join("") + (s ? `|${s.type},${s.props.columns?.count ?? 1}|` : "");
    }),
    `(${d.section.breakType ?? "nextPage"},${d.section.columns?.count ?? 1})`,
  ].join(" ");

const run = (state: EditorState, cmd: Command): { doc: Document; caret: EditorState["selection"] } => {
  const t = cmd(state);
  if (!t) throw new Error("command did nothing");
  let doc = state.doc;
  const back = [];
  for (const op of t.ops) {
    const r = applyEdit(doc, op);
    doc = r.doc;
    back.unshift(r.inverse);
  }
  // One undo step takes all of it back.
  expect(show(applyOps(doc, back))).toBe(show(state.doc));
  return { doc, caret: t.selectionAfter };
};

describe("inserting a section break", () => {
  it("starts what follows on the same page, or on the next", () => {
    expect(show(run(stateOf([para("a", "onetwo")], at("a", 3)), insertSectionBreak("continuous")).doc)).toBe("one|nextPage,1| two (continuous,1)");
    expect(show(run(stateOf([para("a", "onetwo")], at("a", 3)), insertSectionBreak("oddPage")).doc)).toBe("one|nextPage,1| two (oddPage,1)");
    expect(show(run(stateOf([para("a", "onetwo")], at("a", 3)), insertSectionBreak()).doc)).toBe("one|nextPage,1| two (nextPage,1)");
  });

  it("uses the end of the paragraph before for a continuous one", () => {
    const { doc, caret } = run(stateOf([para("a"), para("b")], at("b")), insertSectionBreak("continuous"));
    expect(show(doc)).toBe("a|nextPage,1| b (continuous,1)");
    expect(caret!.focus).toEqual({ blockId: "b", offset: 0 });
  });

  it("divides a section in the middle, each part with its headers and one with the page number", () => {
    const own = para("m", "middle", { type: "evenPage", props: { ...FULL, columns: TWO, pageNumberStart: 5, header: [para("h", "own header")] } });
    const { doc } = run(stateOf([para("a", "a", { type: "nextPage", props: FULL }), own, para("z")], at("m", 3)), insertSectionBreak("continuous"));
    expect(show(doc)).toBe("a|nextPage,1| mid|evenPage,2| dle|continuous,2| z (nextPage,1)");
    const [upper, lower] = [1, 2].map((i) => (doc.blocks[i] as Paragraph).style.sectionBreak!.props);
    expect([upper!.pageNumberStart, lower!.pageNumberStart]).toEqual([5, undefined]);
    expect(upper!.header![0]).toMatchObject({ runs: [{ text: "own header" }] });
    expect(upper!.header![0]!.id).not.toBe(lower!.header![0]!.id);
  });

  it("replaces selected text", () => {
    expect(show(run(stateOf([para("a", "one"), para("b", "two")], at("a", 1, ["b", 1])), insertSectionBreak("continuous")).doc)).toBe("o|nextPage,1| wo (continuous,1)");
  });

  it("does nothing inside a table", () => {
    expect(insertSectionBreak("continuous")(stateOf([table("t"), para("b")], at("t-p")))).toBeNull();
  });
});

describe("columns", () => {
  const abc = [para("a"), para("b"), para("c"), para("d")];

  it("go around the selected paragraphs, between continuous breaks", () => {
    expect(show(run(stateOf(abc, at("b", 0, ["c", 1])), setColumnsCmd("two")).doc)).toBe("a|nextPage,1| b c|continuous,2| d (continuous,1)");
  });

  it("don't include a paragraph the selection only reaches the start of", () => {
    expect(show(run(stateOf(abc, at("b", 0, ["c", 0])), setColumnsCmd("two")).doc)).toBe("a|nextPage,1| b|continuous,2| c d (continuous,1)");
  });

  it("need one break at the start or the end of the document", () => {
    expect(show(run(stateOf(abc, at("a", 0, ["b", 1])), setColumnsCmd("three")).doc)).toBe("a b|nextPage,3| c d (continuous,1)");
    expect(show(run(stateOf(abc, at("d", 1, ["c", 0])), setColumnsCmd("two")).doc)).toBe("a b|nextPage,1| c d (continuous,2)");
    expect(show(run(stateOf(abc, at("a", 0, ["d", 1])), setColumnsCmd("two")).doc)).toBe("a b c d (nextPage,2)");
  });

  it("change the section without a selection", () => {
    const blocks = [para("a", "a", { type: "nextPage", props: FULL }), para("b", "b", { type: "continuous", props: FULL }), para("c")];
    expect(show(run(stateOf(blocks, at("b"), { breakType: "continuous" }), setColumnsCmd("two")).doc)).toBe("a|nextPage,1| b|continuous,2| c (continuous,1)");
  });

  it("start here: at the caret's paragraph, or after it when the caret is at its end", () => {
    expect(show(run(stateOf(abc, at("b")), setColumnsCmd("two", "fromHere")).doc)).toBe("a|nextPage,1| b c d (continuous,2)");
    expect(show(run(stateOf(abc, at("a", 1)), setColumnsCmd("two", "fromHere")).doc)).toBe("a|nextPage,1| b c d (continuous,2)");
    const { doc, caret } = run(stateOf([para("a")], at("a", 1)), setColumnsCmd("two", "fromHere"));
    expect(show(doc)).toBe("a|nextPage,1|  (continuous,2)");
    expect(caret!.focus.blockId).toBe(doc.blocks[1]!.id);
  });

  it("change every section from here on", () => {
    const blocks = [para("a"), para("b", "b", { type: "nextPage", props: {} }), para("c", "c", { type: "nextPage", props: FULL }), para("d")];
    expect(show(run(stateOf(blocks, at("b")), setColumnsCmd("two", "fromHere")).doc)).toBe("a|nextPage,1| b|continuous,2| c|nextPage,2| d (nextPage,2)");
  });

  it("change all sections a selection covers, wholly or in part", () => {
    const blocks = [para("a"), para("b", "b", { type: "nextPage", props: FULL }), para("c", "c", { type: "oddPage", props: FULL }), para("d"), para("e")];
    expect(show(run(stateOf(blocks, at("b", 0, ["d", 1])), setColumnsCmd("two")).doc)).toBe("a|nextPage,1| b|continuous,2| c|oddPage,2| d|nextPage,2| e (continuous,1)");
  });

  it("put a paragraph around a table that has to hold a break", () => {
    expect(show(run(stateOf([table("t"), para("b"), table("u"), para("c")], at("b", 0, ["u-p", 1])), setColumnsCmd("two")).doc)).toBe("<table> |nextPage,1| b <table> |continuous,2| c (continuous,1)");
  });

  it("don't spread to sections that left theirs to the document", () => {
    const blocks = [para("a", "a", { type: "nextPage", props: {} }), para("b")];
    expect(show(run(stateOf(blocks, at("b")), setColumnsCmd("two")).doc)).toBe("a|nextPage,1| b (nextPage,2)");
  });

  it("come in two unequal widths", () => {
    const { doc } = run(stateOf([para("a")], at("a")), setColumnsCmd("left"));
    expect(doc.section.columns).toEqual({ count: 2, gapPx: 48, cols: [{ widthPx: 192, spaceAfterPx: 48 }, { widthPx: 384, spaceAfterPx: 0 }] });
    expect(run(stateOf([para("a")], at("a")), setColumnsCmd("right")).doc.section.columns!.cols!.map((c) => c.widthPx)).toEqual([384, 192]);
  });

  it("are not offered to header text", () => {
    const state = stateOf([para("a"), para("b")], at("h", 0, ["h", 1]), { header: [para("h")] });
    expect(setColumnsCmd("two", "selection")(state)).toBeNull();
    expect(setColumnsCmd("two", "fromHere")(state)).toBeNull();
  });
});

describe("page setup for part of a document", () => {
  it("starts a new page where the page itself changes, and goes back after", () => {
    const state = stateOf([para("a"), para("b"), para("c")], at("b", 0, ["b", 1]));
    const { doc } = run(state, applyPageSetup({ ...pageSetupAt(state), pageWidthPx: 1056, pageHeightPx: 816 }, "selection"));
    expect(show(doc)).toBe("a|nextPage,1| b|nextPage,1| c (nextPage,1)");
    expect(doc.blocks.map((b) => (b as Paragraph).style.sectionBreak?.props.pageWidthPx)).toEqual([816, 1056, undefined]);
    expect(doc.section.pageWidthPx).toBe(816);
  });

  it("changes only what was changed in the other sections of the scope", () => {
    const state = stateOf([para("a"), para("b", "b", { type: "nextPage", props: { ...FULL, columns: TWO } }), para("c")], at("a"));
    const { doc } = run(state, applyPageSetup({ ...pageSetupAt(state), marginPx: { top: 96, right: 50, bottom: 96, left: 50 } }, "fromHere"));
    expect(show(doc)).toBe("a b|nextPage,2| c (nextPage,1)");
    expect(doc.section.marginPx.left).toBe(50);
  });

  it("takes the border off an earlier section when the last one has some", () => {
    const edge = { style: "single", widthPx: 1, color: "#000000" } as const;
    const pageBorders = { top: edge, offsetFrom: "page" } as const;
    const state = stateOf([para("a", "a", { type: "nextPage", props: FULL }), para("b")], at("a"), { pageBorders });
    const { doc } = run(state, applyPageSetup({ ...pageSetupAt(state), pageBorders: null }));
    expect(pageSetupAt({ doc, selection: at("a") }).pageBorders).toEqual({ offsetFrom: "page" });
    expect(pageSetupAt({ doc, selection: at("b") }).pageBorders).toEqual(pageBorders);
    const again = run({ doc, selection: at("a") }, applyPageSetup({ ...pageSetupAt({ doc, selection: at("a") }), pageBorders }));
    expect(pageSetupAt({ doc: again.doc, selection: at("a") }).pageBorders).toEqual(pageBorders);
  });

  it("keeps a start that was chosen", () => {
    const state = stateOf([para("a"), para("b")], at("b"));
    expect(show(run(state, applyPageSetup({ ...pageSetupAt(state), breakType: "evenPage" }, "fromHere")).doc)).toBe("a|nextPage,1| b (evenPage,1)");
  });
});

describe("keys at a break", () => {
  const two = [para("a", "one", { type: "nextPage", props: FULL }), para("b", "two", { type: "continuous", props: { ...FULL, columns: TWO } }), para("c", "three")];
  const last = { breakType: "continuous" as const };

  it("Backspace after a break removes it and nothing else; the next press joins the text", () => {
    const first = run(stateOf(two, at("b"), last), deleteBackward());
    expect(show(first.doc)).toBe("one two|nextPage,2| three (continuous,1)");
    expect(first.caret!.focus).toEqual({ blockId: "b", offset: 0 });
    expect(show(run({ doc: first.doc, selection: first.caret }, deleteBackward()).doc)).toBe("onetwo|nextPage,2| three (continuous,1)");
  });

  it("Delete before a break does the same", () => {
    const first = run(stateOf(two, at("b", 3), last), deleteForward());
    expect(show(first.doc)).toBe("one|nextPage,1| two three (continuous,1)");
    expect(show(run({ doc: first.doc, selection: first.caret }, deleteForward()).doc)).toBe("one|nextPage,1| twothree (continuous,1)");
  });

  it("removes the empty paragraph that held it", () => {
    const blocks = [para("a", "one"), para("e", "", { type: "nextPage", props: FULL }), para("b", "two")];
    expect(show(run(stateOf(blocks, at("b"), last), deleteBackward()).doc)).toBe("one two (nextPage,1)");
    const del = run(stateOf(blocks, at("e"), last), deleteForward());
    expect(show(del.doc)).toBe("one two (nextPage,1)");
    expect(del.caret!.focus.blockId).toBe("b");
  });

  it("Delete reaches a break in front of a table", () => {
    expect(show(run(stateOf([para("a", "one", { type: "nextPage", props: FULL }), table("t"), para("b")], at("a", 3)), deleteForward()).doc)).toBe("one <table> b (nextPage,1)");
  });

  it("keeps the break of a paragraph that joins the one before", () => {
    const blocks = [para("x", "zero"), ...two];
    expect(show(run(stateOf(blocks, at("a"), last), deleteBackward()).doc)).toBe("zeroone|nextPage,1| two|continuous,2| three (continuous,1)");
    expect(show(run(stateOf(blocks, at("x", 4), last), deleteForward()).doc)).toBe("zeroone|nextPage,1| two|continuous,2| three (continuous,1)");
  });

  it("deletes the breaks inside a selection, and only those", () => {
    expect(show(run(stateOf(two, at("a", 1, ["c", 2]), last), deleteBackward()).doc)).toBe("oree (nextPage,1)");
    expect(show(run(stateOf(two, at("a", 1, ["b", 2]), last), insertText("-")).doc)).toBe("o-o|nextPage,2| three (continuous,1)");
    expect(show(run(stateOf([para("x"), ...two], at("x", 0, ["a", 1]), last), deleteBackward()).doc)).toBe("ne|nextPage,1| two|continuous,2| three (continuous,1)");
  });

  it("Enter in the last paragraph of a section stays in the section", () => {
    const { doc, caret } = run(stateOf(two, at("b", 3), last), splitParagraph());
    expect(show(doc)).toBe("one|nextPage,1| two |continuous,2| three (continuous,1)");
    expect(caret!.focus.blockId).toBe(doc.blocks[2]!.id);
    expect(show(run(stateOf(two, at("b", 1), last), insertPageBreak()).doc)).toBe("one|nextPage,1| t wo|continuous,2| three (continuous,1)");
  });

  it("pasting paragraphs there doesn't repeat the break", () => {
    const fragment = { inline: false, blocks: ["1", "2", "3"].map((t) => para(`f${t}`, t)) };
    expect(show(run(stateOf(two, at("b", 1), last), insertFragment(fragment)).doc)).toBe("one|nextPage,1| t1 2 3wo|continuous,2| three (continuous,1)");
  });
});

describe("dividing a paragraph that starts a page", () => {
  const starts = (d: Document): string => d.blocks.map((b) => (b.kind !== "paragraph" ? `<${b.kind}>` : `${b.style.pageBreakBefore ? "page:" : ""}${b.style.columnBreakBefore ? "column:" : ""}${textOfRuns(b.runs)}`)).join(" ");
  const first = (style: Partial<Paragraph["style"]>, text = "onetwo"): Block[] => [para("a"), { ...para("b", text), style: { ...para("b").style, ...style } }];
  const after = (cmd: Command, offset = 3, style: Partial<Paragraph["style"]> = { pageBreakBefore: true }): string => starts(run(stateOf(first(style), at("b", offset)), cmd).doc);

  it("leaves what comes after it on that page", () => {
    expect(after(splitParagraph())).toBe("a page:one two");
    expect(after(splitParagraph(), 6)).toBe("a page:onetwo ");
    expect(after(splitParagraph(), 0)).toBe("a page: onetwo");
    expect(after(splitParagraph(), 3, { columnBreakBefore: true })).toBe("a column:one two");
    expect(after(insertColumnBreak())).toBe("a page:one column:two");
    expect(after(insertSectionBreak("continuous"))).toBe("a page:one two");
    expect(after(insertPageBreak(), 3, { columnBreakBefore: true })).toBe("a column:one page:two");
    expect(after(insertImage("data:,", 9, 9))).toBe("a page:one <image> two");
    expect(after(insertFragment({ blocks: ["x", "y", "z"].map((text) => ({ kind: "paragraph", runs: [{ text, style: {} }] })) } as never))).toBe("a page:onex y ztwo");
    expect(after(insertPasted({ blocks: ["x", "y", "z"].map((text) => ({ kind: "text", runs: [{ text, style: {} }], para: {} })), lists: [], inline: false, missingImages: 0 }))).toBe("a page:onex y ztwo");
  });

  it("goes on below when an empty line is all that there is besides the break", () => {
    expect(starts(run(stateOf(first({ pageBreakBefore: true, pageBreakOnly: "line" }, ""), at("b")), splitParagraph()).doc)).toBe("a page: ");
  });

  it("keeps the section that ends there, and the look", () => {
    const { doc } = run(stateOf(first({ pageBreakBefore: true, align: "center", sectionBreak: { type: "nextPage", props: SECTION } }), at("b", 3)), splitParagraph());
    expect(show(doc)).toBe("a one two|nextPage,1| (nextPage,1)");
    expect((doc.blocks[2] as Paragraph).style.align).toBe("center");
    expect(starts(doc)).toBe("a page:one two");
  });

  it("keeps the page setup that somebody else gives the section meanwhile", () => {
    const ends = { pageBreakBefore: true, sectionBreak: { type: "nextPage", props: SECTION } } as const;
    const landscape: Command = (s) => applyPageSetup({ ...pageSetupAt(s), pageWidthPx: 1056, pageHeightPx: 816 })(s);
    const ways: [string, Command, Partial<Paragraph["style"]>, number][] = [
      ["Enter", splitParagraph(), ends, 3], ["Enter after a heading", splitParagraph(), { ...ends, namedStyle: "Heading1" }, 6],
      ["page break", insertPageBreak(), ends, 3], ["column break", insertColumnBreak(), ends, 3], ["picture", insertImage("data:,", 9, 9), ends, 3],
    ];
    for (const [name, cmd, style, offset] of ways) {
      const doc: Document = { section: SECTION, blocks: first(style) };
      const send = (c: Command): Op[] => {
        let d = doc;
        return c({ doc, selection: at("b", offset) })!.ops.map((raw) => {
          const op = completeOp(d, raw);
          d = applyOp(d, op).doc;
          return op;
        });
      };
      const content = (ops: Op[]): Block[] => applyOps(doc, ops).blocks.map((b) => ({ ...b, revision: 0 }));
      const [mine, theirs] = [send(cmd), send(landscape)];
      for (const side of ["left", "right"] as const) {
        const [mine2, theirs2] = transformBoth(mine, theirs, side);
        const one = content([...mine, ...theirs2]);
        expect(content([...theirs, ...mine2]), name).toEqual(one);
        const last = one.at(-1) as Paragraph;
        expect([name, last.style.sectionBreak?.props.pageWidthPx, (one[1] as Paragraph).style.sectionBreak]).toEqual([name, 1056, undefined]);
        expect(last.style.pageBreakBefore, name).toBe(name === "page break" ? true : undefined);
        if (name === "Enter after a heading") expect(last.style.namedStyle).not.toBe("Heading1");
      }
    }
  });

  it("doesn't touch the break for a new line, and undo puts everything back", () => {
    const before: Document = { section: SECTION, blocks: first({ pageBreakBefore: true, pageBreakOnly: "line", sectionBreak: { type: "nextPage", props: SECTION } }) };
    let doc = before;
    const back: Op[] = [];
    for (const op of splitParagraph()({ doc, selection: at("b", 3) })!.ops) {
      const r = applyEdit(doc, op);
      back.unshift(r.inverse);
      doc = r.doc;
    }
    expect(starts(doc)).toBe("a page:one two");
    expect(show(applyOps(doc, back))).toBe(show(before));
    expect((applyOps(doc, back).blocks[1] as Paragraph).style).toEqual((before.blocks[1] as Paragraph).style);
    expect(after(insertText("\n"))).toBe("a page:one\ntwo");
  });

  it("does so in a heading too", () => {
    const heading = { pageBreakBefore: true, namedStyle: "Heading1" };
    expect(after(splitParagraph(), 0, heading)).toBe("a page: onetwo");
    expect(after(splitParagraph(), 3, heading)).toBe("a page:one two");
    expect(after(splitParagraph(), 6, heading)).toBe("a page:onetwo ");
  });
});

describe("two people", () => {
  const base: Document = { section: SECTION, blocks: [para("a", "alpha"), para("b", "beta"), para("c", "gamma")] };
  const both = (x: Command, sx: EditorState["selection"], y: Command, sy: EditorState["selection"]): string => {
    const [a, b] = [x({ doc: base, selection: sx })!.ops, y({ doc: base, selection: sy })!.ops];
    const [a2, b2] = transformBoth(a, b, "right");
    const one = show(applyOps(applyOps(base, a), b2));
    expect(show(applyOps(applyOps(base, b), a2))).toBe(one);
    return one;
  };

  it("one puts columns around a paragraph while the other types in it", () => {
    expect(both(setColumnsCmd("two"), at("b", 0, ["b", 4]), insertText("!"), at("b", 4))).toBe("alpha|nextPage,1| beta!|continuous,2| gamma (continuous,1)");
  });

  it("one presses Enter in the paragraph where the other's break goes", () => {
    expect(both(setColumnsCmd("two"), at("b", 0, ["b", 4]), splitParagraph(), at("a", 2))).toBe("al pha|nextPage,1| beta|continuous,2| gamma (continuous,1)");
    expect(both(splitParagraph(), at("b", 2), setColumnsCmd("two"), at("b", 0, ["b", 4]))).toBe("alpha|nextPage,1| be ta|continuous,2| gamma (continuous,1)");
  });

  describe("at the setup of sections, one of which has its columns from the last", () => {
    const start: Document = { section: SECTION, blocks: [para("a", "a", { type: "oddPage", props: { ...SECTION, header: [para("h", "own header")] } }), para("b")] };
    const does = (doc: Document, where: string, cmd: Command): { ops: Op[]; back: Op[]; doc: Document } => {
      const [ops, back]: [Op[], Op[]] = [[], []];
      for (const raw of cmd({ doc, selection: at(where) })!.ops) {
        ops.push(completeOp(doc, raw));
        const r = applyEdit(doc, raw);
        back.unshift(r.inverse);
        doc = r.doc;
      }
      return { ops, back, doc };
    };
    const setup = (doc: Document, where: string) => pageSetupAt({ doc, selection: at(where) });
    const landscape: Command = (s) => applyPageSetup({ ...pageSetupAt(s), pageWidthPx: 1056, pageHeightPx: 816 })(s);
    const columns = setColumnsCmd("two", "section");
    const inEitherOrder = (x: Op[], y: Op[]): Document => {
      const [x2, y2] = transformBoth(x, y, "right");
      const [one, other] = [applyOps(start, [...x, ...y2]), applyOps(start, [...y, ...x2])];
      expect(setup(one, "a")).toEqual(setup(other, "a"));
      expect(setup(one, "b")).toEqual(setup(other, "b"));
      return one;
    };

    it("columns for the last and landscape for the first are both there", () => {
      const doc = inEitherOrder(does(start, "b", columns).ops, does(start, "a", landscape).ops);
      expect(setup(doc, "a")).toMatchObject({ pageWidthPx: 1056, columns: null, breakType: "oddPage" });
      expect(setup(doc, "b")).toMatchObject({ pageWidthPx: 816, columns: TWO });
      expect((doc.blocks[0] as Paragraph).style.sectionBreak!.props.header).toHaveLength(1);
      expect(inEitherOrder(does(start, "a", landscape).ops, does(start, "b", columns).ops)).toEqual(doc);
    });

    it("columns and landscape for the same one are both there", () => {
      const doc = inEitherOrder(does(start, "a", columns).ops, does(start, "a", landscape).ops);
      expect(setup(doc, "a")).toMatchObject({ pageWidthPx: 1056, columns: TWO });
    });

    it("margins and landscape for the last one are both there, and undoing one leaves the other", () => {
      const narrow: Command = (s) => applyPageSetup({ ...pageSetupAt(s), marginPx: { top: 50, right: 50, bottom: 50, left: 50 } })(s);
      const doc = inEitherOrder(does(start, "b", narrow).ops, does(start, "b", landscape).ops);
      expect(setup(doc, "b")).toMatchObject({ pageWidthPx: 1056, marginPx: { top: 50 } });
      const mine = does(start, "b", narrow);
      const theirs = does(mine.doc, "b", landscape);
      const [back] = transformBoth(mine.back, theirs.ops, "right");
      expect(setup(applyOps(theirs.doc, back), "b")).toMatchObject({ pageWidthPx: 1056, marginPx: { top: 96 } });
    });

    it("undoing the columns leaves the landscape that came later", () => {
      const mine = does(start, "b", columns);
      const theirs = does(mine.doc, "a", landscape);
      const [back] = transformBoth(mine.back, theirs.ops, "right");
      const doc = applyOps(theirs.doc, back);
      expect(setup(doc, "a")).toMatchObject({ pageWidthPx: 1056, columns: null });
      expect(setup(doc, "b")).toMatchObject({ pageWidthPx: 816, columns: null });
    });

    it("a break that the other removes stays removed", () => {
      const removed = does(start, "b", deleteBackward()).ops;
      expect(show(inEitherOrder(does(start, "b", columns).ops, removed))).not.toContain("|");
      expect(show(inEitherOrder(removed, does(start, "b", columns).ops))).not.toContain("|");
    });
  });

  it("both choose columns for the same text", () => {
    expect(both(setColumnsCmd("two"), at("b", 0, ["b", 4]), setColumnsCmd("three"), at("b", 0, ["b", 4]))).toMatch(/^alpha\|nextPage,1\| beta\|continuous,[23]\| gamma \(continuous,1\)$/);
  });
});
