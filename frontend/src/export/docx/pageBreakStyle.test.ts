// "Page break before" as part of a style, in a .docx: w:pageBreakBefore in styles.xml, and w:val="0" in a paragraph that
// has none although its style does.
import { expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import type { Document, ListLevel, Paragraph } from "@cw/shared";
import { CONTENT_TYPES_XML, documentXml, makeDocx, REL_TYPES, relsXml, stylesPartXml } from "../../import/docx/fixture";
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
  const written = strFromU8(unzipSync(bytes)["word/document.xml"]!);
  expect([...written.matchAll(/<w:pPr>.*?<\/w:pPr>/gs)].map((m) => m[0].match(/<w:pageBreakBefore[^>]*>/g))).toEqual(
    [null, ["<w:pageBreakBefore/>"], ["<w:pageBreakBefore/>"], ['<w:pageBreakBefore w:val="0"/>'], null]);
  const again = runImport(bytes).doc;
  expect(ofStyles(again)).toEqual(styles);
  expect(breaks(again)).toEqual(breaks(doc));
});

it("is said once in a paragraph that begins with a floating shape", async () => {
  const shape = '<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="952500" cy="952500"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="s"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
  const doc = runImport(makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML, "word/_rels/document.xml.rels": relsXml([{ id: "rS", type: REL_TYPES.styles, target: "styles.xml" }]),
    "word/document.xml": documentXml(p("Normal", "a") + p("Part", "b").replace("</w:pPr>", `</w:pPr>${shape}`)), "word/styles.xml": stylesPartXml(STYLES),
  })).doc;
  expect(doc.blocks.map((b) => b.kind)).toContain("shape");
  const xml = strFromU8(unzipSync((await runExport(doc, "docx")).bytes)["word/document.xml"]!);
  expect(xml.match(/<w:pageBreakBefore[^>]*>/g)).toEqual(["<w:pageBreakBefore/>"]);
});

it("leaves a level alone that an earlier version read as if a tab came after its number", async () => {
  const pPr = '<w:pPr><w:tabs><w:tab w:val="num" w:pos="720"/></w:tabs><w:ind w:left="0" w:firstLine="709"/></w:pPr>';
  const level = (hangingPx: number): ListLevel => ({ format: "decimal", text: "%1.", indentLeftPx: 0, hangingPx, start: 1, carried: { "w:suff": '<w:suff w:val="space"/>', "w:pPr": pPr } });
  const doc = runImport(makeDocx({ "word/document.xml": documentXml(p("Normal", "a")), "word/styles.xml": stylesPartXml(STYLES) })).doc;
  const numbering = async (hangingPx: number): Promise<string> => {
    const first = doc.blocks[0] as Paragraph;
    const d: Document = { ...doc, lists: { l: { id: "l", levels: [level(hangingPx)] } }, blocks: [{ ...first, style: { ...first.style, list: { listId: "l", level: 0 } } }] };
    return strFromU8(unzipSync((await runExport(d, "docx")).bytes)["word/numbering.xml"]!);
  };
  for (const hanging of [18, -47.27]) expect(await numbering(hanging)).toContain(pPr);
  expect(await numbering(30)).toContain('<w:ind w:left="0" w:hanging="450"/>');
});
