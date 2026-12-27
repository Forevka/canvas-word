import { describe, expect, it } from "vitest";
import { blankDocument, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type Document, type Paragraph } from "@cw/shared";
import { runImport } from "../../import/docx/pipeline";
import { noteNumbers, numbered } from "./noteNumber";
import { writeDocx } from "./writeDocx";

describe("the ids of notes", () => {
  it("stay as they were in the file, and are whole numbers for notes made here", () => {
    expect([...noteNumbers({ fn2: [], fn_blk1: [], "bldx-1": [], fn7: [] }, { en1: [], en_blk1: [] })]).toEqual([["fn2", 2], ["fn_blk1", 8], ["bldx-1", 9], ["fn7", 7], ["en1", 1], ["en_blk1", 2]]);
    expect(noteNumbers(undefined).size).toBe(0);
  });
});

describe("a note's number", () => {
  const ref = "w:footnoteRef";
  it("goes before the text, after the paragraph's properties", () => {
    expect(numbered("<w:p><w:pPr><w:b/></w:pPr><w:r/></w:p><w:p/>", ref, "n")).toMatch(/^<w:p><w:pPr><w:b\/><\/w:pPr><w:r>.*footnoteRef.*<\/w:r><w:r\/><\/w:p><w:p\/>$/);
    expect(numbered("<w:p><w:r/></w:p>", ref, "n")).toMatch(/^<w:p><w:r>.*footnoteRef/);
    expect(numbered("<w:p/>", ref, "n")).toMatch(/^<w:p><w:r>.*footnoteRef.*<\/w:p>$/);
  });
  it("looks like the text, but raised, and a space follows as in Word if the note was made here", () => {
    const run = '<w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:b/><w:color w:val="333333"/><w:sz w:val="18"/></w:rPr><w:t>text</w:t></w:r>';
    const look = '<w:rFonts w:ascii="Arial"/><w:color w:val="333333"/><w:sz w:val="18"/>';
    expect(numbered(`<w:p>${run}</w:p>`, ref, "n")).toBe(`<w:p><w:r><w:rPr>${look}<w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r><w:r><w:rPr>${look}</w:rPr><w:t xml:space="preserve"> </w:t></w:r>${run}</w:p>`);
    const mark = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>';
    expect(numbered("<w:p><w:r><w:tab/></w:r></w:p>", ref, "n")).toBe(`<w:p>${mark}<w:r><w:tab/></w:r></w:p>`);
    const own = '<w:r><w:t xml:space="preserve"> text</w:t></w:r>'; // it has one, as on the page
    expect(numbered(`<w:p>${own}</w:p>`, ref, "n")).toBe(`<w:p>${mark}${own}</w:p>`);
    // "fn2__2": it came into a document that had an "fn2".
    for (const id of ["fn2", "fn2__2", "fn0"]) for (const text of [". text", "text"]) expect(numbered(`<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`, ref, id)).toBe(`<w:p>${mark}<w:r><w:t>${text}</w:t></w:r></w:p>`);
  });
  it("leaves the spaces and tabs of the text as they are, and adds one space to a note made here, once", () => {
    const para = (id: string, text: string, style = {}): Paragraph => ({ kind: "paragraph", id, revision: 0, style: DEFAULT_PARA_STYLE, runs: [{ text, style: { ...DEFAULT_CHAR_STYLE, ...style } }] });
    for (const text of ["plain", " one space", "  two", "\ttab", "\t space after a tab"]) {
      let doc: Document = { ...blankDocument(), blocks: [para("a", "1", { footnoteRef: "n" })], footnotes: { n: [para("n", text)] } };
      for (let i = 0; i < 2; i++) {
        doc = runImport(writeDocx(doc).bytes).doc;
        expect(Object.values(doc.footnotes!)[0]![0]!.runs.map((r) => r.text).join("")).toBe(text === "plain" ? " plain" : text);
      }
    }
  });
  it("is found inside a content control, whose properties aren't a paragraph", () => {
    expect(numbered("<w:sdt><w:sdtPr/><w:sdtContent><w:p><w:pPr/><w:r/></w:p></w:sdtContent></w:sdt>", ref, "n")).toMatch(/^<w:sdt><w:sdtPr\/><w:sdtContent><w:p><w:pPr\/><w:r>.*footnoteRef/);
  });
});
