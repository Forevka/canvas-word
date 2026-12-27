// A run that names an East Asian face for all its text keeps it for East Asian text when saved.
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { writeDocx } from "../../export/docx/writeDocx";
import { simpleDocx } from "./fixture";
import { runImport } from "./pipeline";

const saved = async (font: string): Promise<string> => {
  const run = `<w:p><w:r><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:eastAsia="${font}"/></w:rPr><w:t>abc \u65e5\u672c</w:t></w:r></w:p>`;
  const { doc } = await runImport(simpleDocx(run));
  const xml = strFromU8(unzipSync((await writeDocx(doc)).bytes)["word/document.xml"]!);
  return /<w:r>.*?<w:rFonts[^>]*>/.exec(xml)![0];
};

describe("the East Asian font of a run", () => {
  it("is saved where it is the font of the Latin text too", async () => {
    expect(await saved("MS PMincho")).toContain('w:eastAsia="MS PMincho"');
  });

  it("is left out for a Latin face, which says nothing about East Asian text", async () => {
    expect(await saved("Arial")).not.toContain("w:eastAsia");
  });
});
