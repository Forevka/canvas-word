// "Page break before" as part of a style, in a .docx: w:pageBreakBefore in styles.xml, and w:val="0" in a paragraph that
// has none although its style does.
import { expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import type { Document, Paragraph } from "@cw/shared";
import { documentXml, makeDocx, stylesPartXml } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { runExport } from "../pipeline";

const STYLES = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
  + '<w:style w:type="paragraph" w:styleId="Part"><w:name w:val="Part"/><w:pPr><w:pageBreakBefore/></w:pPr></w:style>'
  + '<w:style w:type="paragraph" w:styleId="Chapter"><w:name w:val="Chapter"/><w:basedOn w:val="Part"/></w:style>'
  + '<w:style w:type="paragraph" w:styleId="Same"><w:name w:val="Same"/><w:basedOn w:val="Part"/><w:pPr><w:pageBreakBefore w:val="0"/></w:pPr></w:style>';
const p = (style: string, text: string, more = ""): string => `<w:p><w:pPr><w:pStyle w:val="${style}"/>${more}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const body = p("Normal", "a") + p("Part", "b") + p("Chapter", "c") + p("Part", "d", '<w:pageBreakBefore w:val="0"/>') + p("Same", "e");
const breaks = (d: Document): boolean[] => (d.blocks as Paragraph[]).map((b) => b.style.pageBreakBefore === true);
const ofStyles = (d: Document): unknown => Object.fromEntries(d.stylesheet!.styles.map((s) => [s.id, s.para.pageBreakBefore]));

it("is read, written and read again", async () => {
  const doc = runImport(makeDocx({ "word/document.xml": documentXml(body), "word/styles.xml": stylesPartXml(STYLES) })).doc;
  const styles = { Normal: undefined, Part: true, Chapter: undefined, Same: false };
  expect(ofStyles(doc)).toEqual(styles);
  expect(breaks(doc)).toEqual([false, true, true, false, false]);
  const { bytes } = await runExport(doc, "docx");
  const xml = strFromU8(unzipSync(bytes)["word/styles.xml"]!);
  expect(/w:styleId="Part".*?<\/w:style>/.exec(xml)![0]).toContain("<w:pageBreakBefore/>");
  const again = runImport(bytes).doc;
  expect(ofStyles(again)).toEqual(styles);
  expect(breaks(again)).toEqual(breaks(doc));
});
