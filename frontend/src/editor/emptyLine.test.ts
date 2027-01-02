// As in Word: an empty line that is deleted takes only itself along. What comes after it keeps its look, its number and
// its new page. And a table at the end of a chapter leaves a line to go on writing.
import { describe, expect, it } from "vitest";
import { applyOps, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, textOfRuns, type Block, type DocPosition, type Document, type Paragraph, type ParaStyle, type TableBlock } from "@cw/shared";
import { applyNamedStyle, deleteBackward, deleteForward, insertTable, insertText, updateStyleToSelection } from "./commands";
import type { Command } from "./state";

const para = (id: string, text: string, style: Partial<ParaStyle> = {}): Paragraph =>
  ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: { ...DEFAULT_CHAR_STYLE } }], style: { ...DEFAULT_PARA_STYLE, ...style } });
const NOTE: Partial<ParaStyle> = { namedStyle: "Note", shading: "#e8f0f8", keepWithNext: true };
const COVER: Partial<ParaStyle> = { namedStyle: "Cover", align: "center", spaceAfterPx: 8 };
const CHAPTER: Partial<ParaStyle> = { namedStyle: "Heading1", list: { listId: "h", level: 0 }, outlineLevel: 0 };
const PART: Partial<ParaStyle> = { namedStyle: "Part", align: "center", pageBreakBefore: true };
const doc = (...blocks: Block[]): Document => ({ section: { pageWidthPx: 800, pageHeightPx: 1000, marginPx: { top: 90, right: 90, bottom: 90, left: 90 } }, blocks });
const at = (blockId: string, offset = 0): DocPosition => ({ blockId, offset });
function run(d: Document, command: Command, anchor: DocPosition, focus = anchor): { doc: Document; caret: DocPosition | undefined } {
  const t = command({ doc: d, selection: { anchor, focus } } as never)!;
  return { doc: applyOps(d, t.ops), caret: t.selectionAfter?.focus };
}
/** What is left: the text of each paragraph with its style, without what is undefined. */
const left = (d: Document): unknown[] => (d.blocks as Paragraph[]).map((p) => [textOfRuns(p.runs), JSON.parse(JSON.stringify(p.style))]);
const styled = (style: Partial<ParaStyle>): unknown => ({ ...DEFAULT_PARA_STYLE, ...style });

describe("an empty line", () => {
  it("goes with Delete in it or Backspace after it, and the next one keeps its look", () => {
    const d = doc(para("n", "", NOTE), para("m", "MINISTRY", COVER));
    for (const [cmd, where] of [[deleteForward(), at("n")], [deleteBackward(), at("m")]] as const) {
      const { doc: after, caret } = run(d, cmd, where);
      expect(left(after)).toEqual([["MINISTRY", styled(COVER)]]);
      expect(caret?.offset).toBe(0);
    }
  });

  it("doesn't give its number to the next one, which still begins a page", () => {
    const d = doc(para("a", "text"), para("n", "", CHAPTER), para("m", "CONCLUSIONS", PART));
    expect(left(run(d, deleteForward(), at("n")).doc)).toEqual([["text", styled({})], ["CONCLUSIONS", styled(PART)]]);
  });

  it("leaves the page or the section that it begins to the next one", () => {
    const broken = run(doc(para("a", "x"), para("n", "", { ...NOTE, pageBreakBefore: true }), para("m", "M", COVER)), deleteForward(), at("n")).doc;
    expect(left(broken)[1]).toEqual(["M", styled({ ...COVER, pageBreakBefore: true })]);
  });

  it("does the same in a cell", () => {
    const d = doc({ kind: "table", id: "t", revision: 0, rows: [{ cells: [{ id: "c", blocks: [para("n", "", NOTE), para("m", "M", COVER)] }] }] } as TableBlock);
    const inside = (after: Document): Document => doc(...(after.blocks[0] as TableBlock).rows[0]!.cells[0]!.blocks);
    for (const [cmd, where] of [[deleteForward(), at("n")], [deleteBackward(), at("m")]] as const) expect(left(inside(run(d, cmd, where).doc))).toEqual([["M", styled(COVER)]]);
  });

  it("isn't meant where the first paragraph has text: then that one's look stays", () => {
    const d = doc(para("n", "Note", NOTE), para("m", "MINISTRY", COVER));
    expect(left(run(d, deleteForward(), at("n", 4)).doc)).toEqual([["NoteMINISTRY", styled(NOTE)]]);
  });
});

describe("a selection from the start of a paragraph into a later one", () => {
  const d = doc(para("n", "Note", NOTE), para("x", "more", NOTE), para("m", "MINISTRY", COVER));
  it("leaves the rest of the last one as it looked", () => {
    expect(left(run(d, deleteForward(), at("n"), at("m")).doc)).toEqual([["MINISTRY", styled(COVER)]]);
    expect(left(run(d, deleteBackward(), at("n"), at("m", 3)).doc)).toEqual([["ISTRY", styled(COVER)]]);
  });
  it("leaves the first one's look where some of it stays, where nothing else does, and when it is typed over", () => {
    expect(left(run(d, deleteForward(), at("n", 1), at("m")).doc)).toEqual([["NMINISTRY", styled(NOTE)]]);
    expect(left(run(d, deleteForward(), at("n"), at("m", 8)).doc)).toEqual([["", styled(NOTE)]]);
    expect(left(run(d, insertText("New"), at("n"), at("m")).doc)).toEqual([["NewMINISTRY", styled(NOTE)]]);
  });
});

describe("a table put into an empty line", () => {
  const kinds = (d: Document): string[] => d.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) || "-" : b.kind));
  it("leaves it below where a heading comes next, and the caret in it", () => {
    for (const next of [para("h", "CHAPTER", CHAPTER), para("h", "PART", PART), para("h", "", { pageBreakBefore: true })]) {
      const { doc: after } = run(doc(para("a", "text"), para("e", ""), next), insertTable(2, 2), at("e"));
      expect(kinds(after).slice(0, 3)).toEqual(["text", "table", "-"]);
      expect(after.blocks[2]!.id).toBe("e");
      expect(after.blocks).toHaveLength(4);
    }
  });
  it("takes its place where the text goes on below", () => {
    expect(kinds(run(doc(para("a", "text"), para("e", ""), para("b", "more")), insertTable(2, 2), at("e")).doc)).toEqual(["text", "table", "more"]);
  });
});

describe("a style that begins a page", () => {
  const sheet = { defaultStyleId: "Normal", styles: [{ id: "Normal", name: "Normal", char: {}, para: {} }, { id: "Part", name: "Part", char: {}, para: { pageBreakBefore: true } }] };
  it("does so where it is applied, and no longer where another one is", () => {
    const d = { ...doc(para("a", "text", { namedStyle: "Normal" }), para("b", "PART", { namedStyle: "Normal" })), stylesheet: sheet };
    const part = run(d, applyNamedStyle("Part"), at("b")).doc;
    expect((part.blocks[1] as Paragraph).style.pageBreakBefore).toBe(true);
    const back = run(part, applyNamedStyle("Normal"), at("b")).doc;
    expect((back.blocks[1] as Paragraph).style.pageBreakBefore).toBe(false);
  });
  it("doesn't take a break that stands in one place only", () => {
    const d = { ...doc(para("a", "text", { namedStyle: "Normal", pageBreakBefore: true }), para("b", "x", { namedStyle: "Normal" })), stylesheet: sheet };
    const t = updateStyleToSelection("Normal")({ doc: d, selection: { anchor: at("a"), focus: at("a") } } as never)!;
    expect((applyOps(d, t.ops).blocks[1] as Paragraph).style.pageBreakBefore).toBeUndefined();
  });
});
