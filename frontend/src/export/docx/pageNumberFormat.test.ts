// Page numbers in the format of their section: in footers, in the text, in the contents, and
// in a Word file and back.
import "../../layout/test-canvas-setup";

import { describe, expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { applyOp, textOfRuns, type Document, type Paragraph } from "@cw/shared";
import { DocumentBuilder } from "../../builder";
import { emitBuilderCode } from "../../codegen";
import { applyPageSetup, insertSectionBreak, pageSetupAt } from "../../editor/commands";
import { CONTENT_TYPES_XML, documentXml, headerPartXml, makeDocx, REL_TYPES, relsXml } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { createLayoutEngine } from "../../layout/engine";
import { computeTocEdits, pageOfBlockMap } from "../../recalc/recalcToc";
import { runExport } from "../pipeline";
import { writeDocx } from "./writeDocx";

const PAGE = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const p = (inner: string, pPr = ""): string => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}${inner}</w:p>`;
const r = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const num = (attrs: string): string => `<w:sectPr><w:footerReference w:type="default" r:id="r1"/>${PAGE}<w:pgNumType ${attrs}/></w:sectPr>`;
const field = (instr: string, shown: string): string => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${r(shown)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const file = (body: string, footer = field("PAGE", "9")): Uint8Array =>
  makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML,
    "word/document.xml": documentXml(body),
    "word/_rels/document.xml.rels": relsXml([{ id: "r1", type: REL_TYPES.footer, target: "footer1.xml" }]),
    "word/footer1.xml": headerPartXml(p(footer)).replace(/w:hdr/g, "w:ftr"),
  });

const layout = (d: Document) => createLayoutEngine().layout(d);
const footers = (d: Document): string[] => layout(d).pages.map((page) => (page.footer ?? []).flatMap((b) => b.lines.flatMap((l) => l.fragments.map((f) => f.text))).join(""));
const contents = (d: Document): string[] => layout(d).pages.flatMap((page) => page.blocks.flatMap((b) => (b.toc ? [b.toc.numText] : [])));
const xmlOf = (d: Document): string => strFromU8(unzipSync(writeDocx(d, {}).bytes)["word/document.xml"]!);
const again = (d: Document): Document => runImport(writeDocx(d, {}).bytes).doc;
const next = "<w:pageBreakBefore/>";

const thesis = (): Document =>
  DocumentBuilder.create()
    .footer((s) => s.paragraph("").pageField())
    .pageSetup({ pageNumberStart: 1 })
    .tableOfContents({ title: { text: "Contents" } })
    .paragraph("Preface").withStyle("Heading1").pageBreak().paragraph("Thanks").withStyle("Heading1")
    .sectionBreak({ pageNumberStart: 1, pageNumberFormat: "roman" })
    .paragraph("One").withStyle("Heading1").pageBreak().paragraph("Two").withStyle("Heading1")
    .build();

describe("page numbers in the format of the section", () => {
  it("show in footers and in the contents", () => {
    const d = thesis();
    expect(footers(d)).toEqual(["i", "ii", "1", "2"]);
    expect(contents(d)).toEqual(["i", "ii", "1", "2"]);
    expect(layout(d).pages.map((page) => [page.number, page.label])).toEqual([[1, "i"], [2, "ii"], [1, "1"], [2, "2"]]);
  });

  it("come from a Word file, and are in it again when it is saved", () => {
    const body = p(r("a")) + p(r("b"), next + num('w:fmt="lowerRoman" w:start="3"')) + p(r("c"), num('w:fmt="upperLetter" w:start="1"')) + p(r("d")) + num('w:start="1"');
    const { doc } = runImport(file(body));
    expect(footers(doc)).toEqual(["iii", "iv", "A", "1"]);
    const xml = xmlOf(doc);
    expect(xml.match(/<w:pgNumType[^>]*>/g)).toEqual(['<w:pgNumType w:start="3" w:fmt="lowerRoman"/>', '<w:pgNumType w:start="1" w:fmt="upperLetter"/>', '<w:pgNumType w:start="1"/>']);
    expect(footers(again(doc))).toEqual(["iii", "iv", "A", "1"]);
  });

  it("keep two sections apart that differ in nothing else", () => {
    const { doc } = runImport(file(p(r("a"), num('w:fmt="upperRoman"')) + p(r("b"), num('w:fmt="upperRoman"')) + p(r("c")) + num('w:fmt="decimal"')));
    expect(doc.blocks.map((b) => !!(b as Paragraph).style.sectionBreak)).toEqual([true, true, false]);
    expect(footers(doc)).toEqual(["I", "II", "3"]);
    expect(xmlOf(doc)).toContain('<w:pgNumType w:fmt="decimal"/>');
  });

  it("give way to a format of the field's own, plain numbers too", () => {
    const own = file(p(r("a")) + num('w:fmt="lowerRoman" w:start="4"'), field("PAGE", "9") + r("/") + field("PAGE \\* Arabic", "9") + r("/") + field("PAGE \\* ALPHABETIC \\* MERGEFORMAT", "9"));
    const { doc } = runImport(own);
    expect(footers(doc)).toEqual(["iv/4/D"]);
    expect(footers(again(doc))).toEqual(["iv/4/D"]);
    // An older version shows any other token as it is, in every footer.
    for (const d of [doc, again(doc)]) expect(textOfRuns((d.section.footer![0] as Paragraph).runs)).toBe("{page}/{page}/{page:Alpha}");
    const text = runImport(file(p(r("see ") + field("PAGE", "9") + r(" and ") + field("PAGE \\* Arabic", "9")) + num('w:fmt="lowerRoman" w:start="4"'))).doc;
    const line = (d: Document): string => layout(d).pages[0]!.blocks[0]!.lines[0]!.fragments.map((f) => f.text).join("").replace(/\s/g, "");
    expect(line(text)).toBe("seeivand4");
    expect(line(again(text))).toBe("seeivand4");
  });

  it("count the pages of the section, stored as something that an older version can show", () => {
    const { doc } = runImport(file(p(r("a"), num('w:start="1"')) + p(r("b")) + p(r("c"), next) + num('w:start="5"'), field("PAGE", "9") + r("/") + field("SECTIONPAGES", "9") + r("/") + field("NUMPAGES", "9")));
    for (const d of [doc, again(doc)]) {
      expect(footers(d)).toEqual(["1/1/3", "5/2/3", "6/2/3"]);
      expect(textOfRuns((d.section.footer![0] as Paragraph).runs)).toBe("{page}/{pages}/{pages}");
    }
  });

  it("leave formats alone that aren't known", () => {
    const { doc } = runImport(file(p(r("a")) + num('w:fmt="numberInDash" w:start="4"')));
    expect(doc.section.pageNumberFormat).toBeUndefined();
    expect(xmlOf(doc)).toContain('<w:pgNumType w:start="4" w:fmt="numberInDash"/>');
  });

  it("are saved with the contents, whose entries are read again as entries", async () => {
    const { bytes } = await runExport(thesis(), "docx");
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
    expect([...xml.matchAll(/PAGEREF.*?separate"\/><\/w:r><w:r>.*?<w:t[^>]*>([^<]*)</g)].map((m) => m[1])).toEqual(["i", "ii", "1", "2"]);
    const back = runImport(bytes).doc;
    expect(back.blocks.filter((b) => b.kind === "paragraph" && b.style.tocEntry)).toHaveLength(4);
    expect(contents(back)).toEqual(["i", "ii", "1", "2"]);
  });

  it("are put right where the contents are plain text", () => {
    const d = DocumentBuilder.create().paragraph("One\tviii").sectionBreak({ pageNumberFormat: "roman", pageNumberStart: 5 }).paragraph("One").withStyle("Heading1").pageSetup({ pageNumberFormat: "Roman", pageNumberStart: 6 }).build();
    const entry = d.blocks[0] as Paragraph;
    entry.runs[0]!.style = { ...entry.runs[0]!.style, link: "#one" };
    const target = d.blocks[1]!.id;
    d.bookmarks = { one: { start: { blockId: target, offset: 0 }, end: { blockId: target, offset: 3 } } };
    expect(pageOfBlockMap(layout(d)).get(target)).toBe("VI");
    expect(computeTocEdits(d, layout(d))).toMatchObject([{ start: 4, end: 8, text: "VI" }]);
  });

  it("are set for one section, and undone in one step", () => {
    const doc = DocumentBuilder.create().paragraph("a").sectionBreak().paragraph("b").build();
    const caret = (i: number) => ({ anchor: { blockId: doc.blocks[i]!.id, offset: 0 }, focus: { blockId: doc.blocks[i]!.id, offset: 0 } });
    for (const i of [0, 1]) {
      const state = { doc, selection: caret(i) };
      const { ops } = applyPageSetup({ ...pageSetupAt(state), pageNumberFormat: "alpha" }, "section")(state)!;
      let now = doc;
      const back = ops.map((op) => { const done = applyOp(now, op); now = done.doc; return done.inverse; }).reverse();
      expect(layout(now).pages.map((page) => page.label)).toEqual(i === 0 ? ["a", "2"] : ["1", "b"]);
      expect(back.reduce((d, op) => applyOp(d, op).doc, now).section).toEqual(doc.section);
      expect(layout(back.reduce((d, op) => applyOp(d, op).doc, now)).pages.map((page) => page.label)).toEqual(["1", "2"]);
    }
  });

  it("go on in both parts of a section that is broken in two", () => {
    const doc = DocumentBuilder.create().pageSetup({ pageNumberFormat: "roman", pageNumberStart: 3 }).paragraph("onetwo").build();
    const state = { doc, selection: { anchor: { blockId: doc.blocks[0]!.id, offset: 3 }, focus: { blockId: doc.blocks[0]!.id, offset: 3 } } };
    const now = insertSectionBreak()(state)!.ops.reduce((d, op) => applyOp(d, op).doc, doc);
    expect(layout(now).pages.map((page) => page.label)).toEqual(["iii", "iv"]);
  });

  it("stay when a client that doesn't know them changes the page", () => {
    const doc = DocumentBuilder.create().pageSetup({ pageNumberFormat: "roman" }).paragraph("a").build();
    const { pageNumberFormat, ...geometry } = pageSetupAt({ doc, selection: null });
    expect(pageNumberFormat).toBe("roman");
    expect(applyOp(doc, { type: "setSectionProps", geometry }).doc.section.pageNumberFormat).toBe("roman");
    expect(applyOp(doc, { type: "setSectionProps", geometry: { ...geometry, pageNumberFormat: null } }).doc.section).not.toHaveProperty("pageNumberFormat");
  });

  it("are in the code that builds the document", () => {
    const code = JSON.stringify(emitBuilderCode(thesis()));
    expect(code).toMatch(/pageNumberFormat[^,}]*roman/);
  });
});
