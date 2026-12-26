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
  it("is found inside a content control, whose properties aren't a paragraph", () => {
    expect(numbered("<w:sdt><w:sdtPr/><w:sdtContent><w:p><w:pPr/><w:r/></w:p></w:sdtContent></w:sdt>", ref)).toMatch(/^<w:sdt><w:sdtPr\/><w:sdtContent><w:p><w:pPr\/><w:r>.*footnoteRef/);
  });
});
