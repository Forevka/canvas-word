// A run whose fonts came from the theme is saved referring to the theme again, so that Word shows it
// as before, above all with a Japanese theme, which names its fonts by script. Another font ends it.
import { describe, expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import type { Document, Paragraph } from "@cw/shared";
import { applyStylePatchToRuns, fontNames, mergeDocuments } from "@cw/shared";
import { runPropsXml } from "../../export/docx/styleProps";
import { writeDocx } from "../../export/docx/writeDocx";
import { runImport } from "./pipeline";
import { CONTENT_TYPES_XML, documentXml, makeDocx } from "./fixture";

const REFS = '<w:rFonts w:asciiTheme="majorEastAsia" w:eastAsiaTheme="majorEastAsia" w:hAnsiTheme="majorEastAsia" w:hint="eastAsia"/>';
const theme = (font: string): string => `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="t"><a:themeElements><a:fontScheme name="s"><a:majorFont><a:latin typeface="${font}"/><a:ea typeface=""/></a:majorFont><a:minorFont><a:latin typeface="${font}"/><a:ea typeface=""/></a:minorFont></a:fontScheme></a:themeElements></a:theme>`;
const open = (rPr: string, font = "Arial", defaults = ""): Document => runImport(makeDocx({
  "[Content_Types].xml": CONTENT_TYPES_XML.replace("</Types>", '<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>'),
  "word/_rels/document.xml.rels": '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
  "word/styles.xml": `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr>${defaults}</w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
  "word/document.xml": documentXml(`<w:p><w:r><w:rPr>${rPr}</w:rPr><w:t>abc</w:t></w:r></w:p>`),
  "word/theme/theme1.xml": theme(font),
})).doc;
const styleOf = (rPr: string) => (open(rPr).blocks[0] as Paragraph).runs[0]!.style;
const saved = async (doc: Document): Promise<string> => strFromU8(unzipSync((await writeDocx(doc)).bytes)["word/document.xml"]!);

describe("a run with theme fonts", () => {
  it("is saved with the reference it had", () => {
    expect(runPropsXml(styleOf(REFS))).toContain(REFS);
  });

  it("is saved with the font somebody chose instead", () => {
    const xml = runPropsXml({ ...styleOf(REFS), fontFamily: "Arial, serif" });
    expect(xml).toContain('w:ascii="Arial"');
    expect(xml).not.toContain("Theme=");
  });

  it("keeps it through a second opening and saving", () => {
    const style = styleOf(REFS);
    expect(styleOf(runPropsXml(style).replace(/^<w:rPr>|<\/w:rPr>$/g, "")).carried).toEqual(style.carried);
    expect(style.carried!["fonts"]).toBe(fontNames(style));
  });

  it("with fonts of its own has none", () => {
    expect(styleOf('<w:rFonts w:ascii="Arial"/>').carried).toBeUndefined();
  });

  it("keeps it in a document with the same theme, and names the fonts in one with another", async () => {
    expect(await saved(open(REFS))).toContain("eastAsiaTheme");
    for (const into of [open('<w:b/>', "Courier New"), { ...open('<w:b/>'), parts: [] }]) {
      expect(await saved(mergeDocuments(into, open(REFS)).doc)).not.toContain("Theme=");
    }
    expect(await saved(mergeDocuments(open('<w:b/>'), open(REFS)).doc)).toContain("eastAsiaTheme");
  });

  it.each([
    '<w:rFonts w:asciiTheme="minorHAnsi"/><w:vanish/>',
    '<w:rFonts w:asciiTheme="minorHAnsi"/></w:rPr><w:t>x</w:t></w:r><w:r><w:rPr>',
    '<w:rFonts w:asciiTheme="minorHAnsi"><w:fldChar w:fldCharType="begin"/></w:rFonts>',
    "<w:vanish/>",
    "<w:rFonts",
  ])("writes nothing else that somebody put in its place: %s", (xml) => {
    const style = styleOf(REFS);
    const out = runPropsXml({ ...style, carried: { ...style.carried, "w:rFonts": xml } });
    expect(out).not.toMatch(/vanish|fldChar|<w:t>/);
    expect(out.match(/<w:rFonts/g)).toHaveLength(1);
  });

  it("is dropped with another font, so that the run is one again with what was typed beside it", () => {
    const style = styleOf(REFS);
    const runs = applyStylePatchToRuns([{ text: "ab", style }, { text: "cd", style: { ...style, fontFamily: "Verdana", carried: {} } }], 0, 4, { fontFamily: "Verdana" });
    expect(runs.map((r) => [r.text, r.style.carried])).toEqual([["abcd", undefined]]);
  });

  it("names a font for Hebrew and East Asian text that is the Latin one, or another document gives it its own", () => {
    const run = open('<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/>', "Arial", '<w:rFonts w:cs="Arial" w:eastAsia="Arial"/>').blocks[0] as Paragraph;
    const xml = runPropsXml(run.runs[0]!.style);
    expect(xml).toContain('<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi" w:cs="Arial" w:eastAsia="Arial"/>');
    expect(run.runs[0]!.style.fontFamilyComplexScript).toBeUndefined();
  });

  it("names the fonts that it doesn't cover", () => {
    const xml = runPropsXml(styleOf('<w:rFonts w:cstheme="minorHAnsi"/>'));
    expect(/<w:rFonts[^>]*>/.exec(xml)![0]).toMatch(/^<w:rFonts w:cstheme="minorHAnsi" w:ascii="[^"]+" w:hAnsi="[^"]+"(?: w:eastAsia="[^"]+")?\/>$/);
  });
});

describe("a run whose Latin font is that of its East Asian text too", () => {
  const MINCHO = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="MS Mincho" w:cs="Times New Roman"/>';

  it.each([["Arial", '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial" w:cs="Arial"/>'], ["Times New Roman", '<w:rFonts w:eastAsia="Times New Roman"/>']])("keeps it where the styles name another, however often it is saved (%s)", async (font, rPr) => {
    let doc = open(rPr, "Arial", MINCHO);
    for (let i = 0; i < 3; i++) {
      expect((doc.blocks[0] as Paragraph).runs[0]!.style.fontFamilyEastAsia).toBe(`${font}, serif`);
      expect(await saved(doc)).toContain(`w:eastAsia="${font}"`);
      doc = runImport((await writeDocx(doc)).bytes).doc;
    }
  });

  it("says nothing of it where the styles name the same", () => {
    const [run] = (open('<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial"/>', "Arial", '<w:rFonts w:eastAsia="Arial"/>').blocks[0] as Paragraph).runs;
    expect(run!.style.fontFamilyEastAsia).toBeUndefined();
  });
});
