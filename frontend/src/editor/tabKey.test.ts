import { describe, expect, it } from "vitest";
import { applyOp, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, defaultStylesheet, paragraphsOf, textOfRuns, type Document, type Paragraph, type ParaStyle } from "@cw/shared";
import { everyPlace } from "../everyPlace";
import { changeListLevel, insertText, isParagraphSelected, tabIndent } from "./commands";
import { setHeadingNumberingCmd } from "./referenceCommands";

const para = (id: string, text: string, style: Partial<ParaStyle> = {}): Paragraph =>
  ({ kind: "paragraph", id, revision: 0, style: { ...DEFAULT_PARA_STYLE, ...style }, runs: [{ text, style: DEFAULT_CHAR_STYLE }] }) as Paragraph;
const docOf = (...blocks: Paragraph[]): Document => ({ section: {}, stylesheet: defaultStylesheet(), blocks }) as unknown as Document;
const sel = (a: string, from: number, b = a, to = from) => ({ anchor: { blockId: a, offset: from }, focus: { blockId: b, offset: to } });
const tab = (doc: Document, at: ReturnType<typeof sel>, direction: 1 | -1 = 1): Document =>
  (tabIndent(direction)({ doc, selection: at })?.ops ?? []).reduce((d, op) => applyOp(d, op).doc, doc);
const styleOf = (doc: Document, id: string): ParaStyle => paragraphsOf(doc).find((p) => p.id === id)!.style;
const indents = (doc: Document, id: string): number[] => [styleOf(doc, id).indentFirstLinePx, styleOf(doc, id).indentLeftPx];

describe("Tab at the start of a paragraph", () => {
  it("indents the first line, then the whole paragraph, and Shift+Tab takes both back", () => {
    let doc = docOf(para("a", "Dear Ms Halden"));
    const seen = ([1, 1, 1, -1, -1, -1, -1] as const).map((d) => indents((doc = tab(doc, sel("a", 0), d)), "a"));
    expect(seen).toEqual([[48, 0], [48, 48], [48, 96], [48, 48], [48, 0], [0, 0], [0, 0]]);
    expect(tabIndent(-1)({ doc, selection: sel("a", 0) })).toBeNull();
  });
  it("goes by the document's own tab stops", () => {
    expect(indents(tab({ ...docOf(para("a", "x")), defaultTabStopPx: 38 }, sel("a", 0)), "a")).toEqual([38, 0]);
  });
  it("moves all of a paragraph whose first line hangs", () => {
    expect(indents(tab(docOf(para("a", "x", { indentFirstLinePx: -24, indentLeftPx: 24 })), sel("a", 0)), "a")).toEqual([-24, 72]);
  });
  it("leaves the indent of the style when it is taken back", () => {
    const doc = docOf(para("a", "x", { namedStyle: "Letter", indentLeftPx: 48 }));
    doc.stylesheet!.styles.push({ id: "Letter", name: "Letter", char: {}, para: { indentLeftPx: 48 } });
    expect(indents(tab(tab(doc, sel("a", 0)), sel("a", 0), -1), "a")).toEqual([0, 48]);
  });
  it("indents all of a paragraph that is selected from end to end, and its text stays", () => {
    const doc = docOf(para("a", "Dear"), para("b", ""));
    const done = tab(doc, sel("a", 0, "a", 4));
    expect(indents(done, "a")).toEqual([0, 48]);
    expect(textOfRuns(paragraphsOf(done)[0]!.runs)).toBe("Dear");
    expect(indents(tab(done, sel("a", 4, "a", 0), -1), "a")).toEqual([0, 0]);
    const selected = (at: ReturnType<typeof sel>): boolean => isParagraphSelected({ doc, selection: at });
    expect([sel("a", 0, "a", 4), sel("a", 0, "a", 3), sel("a", 1, "a", 4), sel("b", 0), sel("a", 0, "b", 0)].map(selected)).toEqual([true, false, false, false, false]);
  });
  it("is undone in one step", () => {
    const doc = docOf(para("a", "x"));
    const { ops } = tabIndent(1)({ doc, selection: sel("a", 0) })!;
    expect(ops).toHaveLength(1);
    const done = applyOp(doc, ops[0]!);
    expect(indents(applyOp(done.doc, done.inverse).doc, "a")).toEqual([0, 0]);
  });
});

describe("Tab with several paragraphs selected", () => {
  it("indents them, but not one that is only touched", () => {
    const doc = tab(docOf(para("a", "one"), para("b", "two"), para("c", "three")), sel("a", 1, "c", 0));
    expect(["a", "b", "c"].map((id) => indents(doc, id))).toEqual([[0, 48], [0, 48], [0, 0]]);
    expect(indents(tab(doc, sel("a", 1, "c", 0), -1), "a")).toEqual([0, 0]);
  });
  it("changes the level of the list items among them", () => {
    const doc = tab(docOf(para("a", "one"), para("b", "two", { list: { listId: "l", level: 0 } })), sel("b", 2, "a", 0));
    expect([indents(doc, "a"), styleOf(doc, "b").list, indents(doc, "b")]).toEqual([[0, 48], { listId: "l", level: 1 }, [0, 0]]);
  });
});

it("a numbered heading becomes the next one, a list item keeps its style", () => {
  const plain = docOf(para("a", "Aims", { namedStyle: "Heading1" }), para("b", "Costs", { namedStyle: "Heading2" }));
  const doc = setHeadingNumberingCmd("decimal")({ doc: plain, selection: sel("a", 0) })!.ops.reduce((d, op) => applyOp(d, op).doc, plain);
  const listId = styleOf(doc, "a").list!.listId;
  const lower = tab(doc, sel("a", 0));
  expect(styleOf(lower, "a")).toMatchObject({ namedStyle: "Heading2", list: { listId, level: 1 } });
  expect(paragraphsOf(lower)[0]!.runs[0]!.style.fontSizePx).toBe(defaultStylesheet().styles.find((s) => s.id === "Heading2")!.char.fontSizePx);
  expect(styleOf(tab(lower, sel("a", 0), -1), "a")).toMatchObject({ namedStyle: "Heading1", list: { listId, level: 0 } });
  expect(tabIndent(-1)({ doc, selection: sel("a", 0) })).toBeNull();
  const item = docOf(para("i", "x", { namedStyle: "Heading1", list: { listId: "own", level: 0 } }));
  const [op] = changeListLevel(1)({ doc: item, selection: sel("i", 0) })!.ops;
  expect(op).toMatchObject({ patch: { list: { listId: "own", level: 1 } } });
});

it("works wherever there is text: header, note, cell, text box", () => {
  const doc = everyPlace();
  for (const p of paragraphsOf(doc).filter((x) => textOfRuns(x.runs) && !x.style.list)) {
    const before = indents(doc, p.id);
    expect([p.id, ...indents(tab(doc, sel(p.id, 0)), p.id)]).not.toEqual([p.id, ...before]);
    const end = textOfRuns(p.runs).length;
    const typed = insertText("\t")({ doc, selection: sel(p.id, end) })!.ops.reduce((d, op) => applyOp(d, op).doc, doc);
    expect(textOfRuns(paragraphsOf(typed).find((x) => x.id === p.id)!.runs)[end]).toBe("\t");
  }
});
