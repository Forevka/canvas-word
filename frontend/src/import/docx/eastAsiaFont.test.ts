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
  // Japanese files name them in Japanese: "MS PMincho" and "MS PGothic" in full-width letters.
  it.each(["MS PMincho", "\uff2d\uff33 \uff30\u660e\u671d", "\uff2d\uff33 \uff30\u30b4\u30b7\u30c3\u30af", "Meiryo", "\ub9d1\uc740 \uace0\ub515"])("is saved where it is the font of the Latin text too: %s", async (font) => {
    expect(await saved(font)).toContain(`w:eastAsia="${font}"`);
  });

  it("is left out for a Latin face, which says nothing about East Asian text", async () => {
    expect(await saved("Arial")).not.toContain("w:eastAsia");
  });
});
