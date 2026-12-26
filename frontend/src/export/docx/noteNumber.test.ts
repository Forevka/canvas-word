import { describe, expect, it } from "vitest";
import { noteNumbers, numbered } from "./noteNumber";

describe("the ids of notes", () => {
  it("stay as they were in the file, and are whole numbers for notes made here", () => {
    expect([...noteNumbers({ fn2: [], fn_blk1: [], "bldx-1": [], fn7: [] }, { en1: [], en_blk1: [] })]).toEqual([["fn2", 2], ["fn_blk1", 8], ["bldx-1", 9], ["fn7", 7], ["en1", 1], ["en_blk1", 2]]);
    expect(noteNumbers(undefined).size).toBe(0);
  });
});

describe("a note's number", () => {
  const ref = "w:footnoteRef";
  it("goes before the text, after the paragraph's properties", () => {
    expect(numbered("<w:p><w:pPr><w:b/></w:pPr><w:r/></w:p><w:p/>", ref)).toMatch(/^<w:p><w:pPr><w:b\/><\/w:pPr><w:r>.*footnoteRef.*<\/w:r><w:r\/><\/w:p><w:p\/>$/);
    expect(numbered("<w:p><w:r/></w:p>", ref)).toMatch(/^<w:p><w:r>.*footnoteRef/);
    expect(numbered("<w:p/>", ref)).toMatch(/^<w:p><w:r>.*footnoteRef.*<\/w:p>$/);
  });
  it("looks like the text, but raised, and a space follows as in Word", () => {
    const run = '<w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:b/><w:color w:val="333333"/><w:sz w:val="18"/></w:rPr><w:t>text</w:t></w:r>';
    const look = '<w:rFonts w:ascii="Arial"/><w:color w:val="333333"/><w:sz w:val="18"/>';
    expect(numbered(`<w:p>${run}</w:p>`, ref)).toBe(`<w:p><w:r><w:rPr>${look}<w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r><w:r><w:rPr>${look}</w:rPr><w:t xml:space="preserve"> </w:t></w:r>${run}</w:p>`);
    for (const own of ['<w:t xml:space="preserve"> text</w:t>', "<w:tab/>"]) expect(numbered(`<w:p><w:r>${own}</w:r></w:p>`, ref)).toBe(`<w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r><w:r>${own}</w:r></w:p>`);
  });
  it("is found inside a content control, whose properties aren't a paragraph", () => {
    expect(numbered("<w:sdt><w:sdtPr/><w:sdtContent><w:p><w:pPr/><w:r/></w:p></w:sdtContent></w:sdt>", ref)).toMatch(/^<w:sdt><w:sdtPr\/><w:sdtContent><w:p><w:pPr\/><w:r>.*footnoteRef/);
  });
});
