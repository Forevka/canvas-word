import { describe, expect, it } from "vitest";
import { numbered } from "./noteNumber";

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
