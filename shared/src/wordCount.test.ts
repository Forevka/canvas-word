import { describe, expect, it } from "vitest";
import { applyOp } from "./model/ops";
import type { Block, Document, Paragraph } from "./model/document";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "./model/defaults";
import { defaultStylesheet } from "./model/stylesheet";
import { countableParts, countDocument, countText, leftOut } from "./wordCount";

const para = (id: string, text: string, style: Partial<Paragraph["style"]> = {}, char = {}): Paragraph => ({
  kind: "paragraph",
  id,
  revision: 0,
  style: { ...DEFAULT_PARA_STYLE, ...style },
  runs: [{ text, style: { ...DEFAULT_CHAR_STYLE, ...char } }],
});
const table = (id: string, ...texts: string[]): Block =>
  ({ kind: "table", id, colWidths: [], rows: [{ cells: texts.map((t, i) => ({ id: `${id}c${i}`, colSpan: 1, rowSpan: 1, blocks: [para(`${id}p${i}`, t)] })) }] }) as unknown as Block;
const docOf = (blocks: Block[], more: Partial<Document> = {}): Document => ({ blocks, stylesheet: defaultStylesheet(), section: {}, ...more }) as unknown as Document;

describe("countText", () => {
  it("counts what stands between spaces, and characters with and without them", () => {
    expect(countText("One well-known  thing, 3.5 times")).toEqual({ words: 5, chars: 32, charsNoSpaces: 27, paragraphs: 1 });
    expect(countText("   ")).toEqual({ words: 0, chars: 3, charsNoSpaces: 0, paragraphs: 0 });
  });
  it("takes a line break for a space, as Word does", () => {
    expect(countText("One\vtwo\v")).toEqual({ words: 2, chars: 8, charsNoSpaces: 6, paragraphs: 1 });
  });
  it("counts every Chinese and Japanese character, but Korean by its spaces", () => {
    expect(countText("我们用 Word 写论文").words).toBe(7);
    expect(countText("これはペンです").words).toBe(7);
    expect(countText("한국어 문서").words).toBe(2);
  });
  it("takes an emoji for one character", () => {
    expect(countText("\u{1F600}!").chars).toBe(2);
  });
});

describe("countDocument", () => {
  const doc = docOf(
    [para("a", "Two words"), table("t", "in a", "table"), para("c", "Table 1 costs", { namedStyle: "Caption" }), para("b", "Smith 2020", { namedStyle: "Bibliography" }), para("e", "")],
    {
      footnotes: { "1": [para("f", "a note")] },
      section: { header: [para("h", "the header here")] },
    } as unknown as Partial<Document>,
  );

  it("leaves notes, headers and footers out unless asked", () => {
    expect(countDocument(doc)).toMatchObject({ words: 10, paragraphs: 5 });
    expect(countDocument(doc, { notes: true }).words).toBe(12);
    expect(countDocument(doc, { headersFooters: true }).words).toBe(13);
  });
  it("can leave out tables, captions and the bibliography", () => {
    expect(countDocument(doc, { tables: false }).words).toBe(7);
    expect(countDocument(doc, { captions: false }).words).toBe(7);
    expect(countDocument(doc, { bibliography: false }).words).toBe(8);
    expect([...leftOut(doc, { tables: false })]).toEqual(["t", "f"]);
  });
  it("knows a caption by the name of its style, whatever id the file gave it", () => {
    const own = docOf([para("c", "Abb. 1", { namedStyle: "Beschriftung" })]);
    own.stylesheet!.styles.push({ id: "Beschriftung", name: "caption", char: {}, para: {} });
    expect(countDocument(own, { captions: false }).words).toBe(0);
  });
  it("doesn't count hidden text or the mark of a note", () => {
    expect(countDocument(docOf([para("a", "gone", {}, { hidden: true }), para("b", "1", {}, { footnoteRef: "1" })])).words).toBe(0);
  });
  it("counts captions as they read", () => {
    const caption = para("a", "Figure ");
    caption.runs.push({ text: "1", style: { ...DEFAULT_CHAR_STYLE, fieldId: "f" } });
    const fields = { f: { id: "f", instruction: "", name: "SEQ", kind: "builtin", spec: { type: "SEQ", label: "Figure", start: 1200 } } };
    expect(countDocument(docOf([caption], { fields } as Partial<Document>))).toMatchObject({ words: 2, charsNoSpaces: 10 });
  });
  it("says which parts there are to leave out", () => {
    expect(countableParts(doc)).toEqual({ tables: true, captions: true, bibliography: true, notes: true, headersFooters: true });
    expect(countableParts(docOf([para("a", "x")]))).toEqual({ tables: false, captions: false, bibliography: false, notes: false, headersFooters: false });
  });
});

describe("setWordGoal", () => {
  it("sets, changes and clears the goal, each with its inverse", () => {
    const first = applyOp(docOf([para("a", "x")]), { type: "setWordGoal", words: 500 });
    expect(first.doc.wordGoal).toBe(500);
    expect(first.inverse).toEqual({ type: "setWordGoal", words: null });
    const none = applyOp(first.doc, { type: "setWordGoal", words: null });
    expect("wordGoal" in none.doc).toBe(false);
    expect(none.inverse).toEqual({ type: "setWordGoal", words: 500 });
  });
});
