// Line breaks within a paragraph (Shift+Enter, w:br): opened, read, and saved again.
import "../../layout/test-canvas-setup";

import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { buildCaptionList, buildTocParagraphs, compareDocuments, displayText, documentText, referenceTargets, textOfRuns, type Document, type Paragraph } from "@cw/shared";
import { writeDocx } from "../../export/docx/writeDocx";
import { runImport as openReviewed } from "../../review/ooxml/importReview";
import { CONTENT_TYPES_XML, documentXml, drawingXml, makeDocx, PNG_1PX, REL_TYPES, relsXml, stylesPartXml } from "./fixture";
import { runImport } from "./pipeline";

const docx = (body: string, more: Record<string, string> = {}): Uint8Array =>
  makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML,
    "word/document.xml": documentXml(body),
    "word/_rels/document.xml.rels": relsXml([
      { id: "pic", type: REL_TYPES.image, target: "media/a.png" },
      { id: "web", type: REL_TYPES.hyperlink, target: "https://example.org/", external: true },
      { id: "styles", type: REL_TYPES.styles, target: "styles.xml" },
    ]),
    "word/styles.xml": stylesPartXml('<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>'),
    "word/media/a.png": PNG_1PX,
    ...more,
  });
/** "a|b": two lines. */
const r = (text: string): string => `<w:r>${text.split(/(\|)/).filter(Boolean).map((t) => (t === "|" ? "<w:br/>" : `<w:t xml:space="preserve">${t}</w:t>`)).join("")}</w:r>`;
const p = (content: string, pPr = ""): string => `<w:p><w:pPr>${pPr}</w:pPr>${content}</w:p>`;
const field = (instruction: string, result: string): string =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${result}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const says = (doc: Document): string[] => doc.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind));
const again = (doc: Document): Document => runImport(writeDocx(doc, {}).bytes).doc;

describe("line breaks", () => {
  const picture = `<w:r>${drawingXml("pic", 914400, 914400)}</w:r>`;
  const floating = `<w:r><w:drawing><wp:anchor behindDoc="1"><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="914400" cy="914400"/><wp:wrapNone/><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="pic"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
  // As many lines as Word shows for each.
  it.each([
    ["below a picture", picture + r("|below"), ["image", "below"]],
    ["above one", r("above|") + picture, ["above", "image"]],
    ["on both sides of one", r("above|") + picture + r("|below"), ["above", "image", "below"]],
    ["two of them below one", picture + r("||below"), ["image", "\vbelow"]],
    ["after one at the end", picture + r("|"), ["image", ""]],
    ["before one that floats", r("one|") + floating + r("two|three"), ["one", "image", "two\vthree"]],
    ["after one that floats", r("one") + floating + r("|two"), ["one", "image", "two"]],
    ["after one that floats, first of all", floating + r("|two"), ["image", "\vtwo"]],
    ["before one that floats, at the end", r("one|") + floating, ["one", "image", ""]],
  ])("%s", (_name, content, blocks) => {
    expect(says(runImport(docx(p(content))).doc)).toEqual(blocks);
  });

  it("are in links, fields and bookmarks like any text", () => {
    const { doc } = runImport(docx(p(
      r("To|") + `<w:hyperlink r:id="web">${r("our|page")}</w:hyperlink>` + r(" ") + `<w:bookmarkStart w:id="1" w:name="here"/>` + r("a|b") + `<w:bookmarkEnd w:id="1"/>` + field("ADDIN ZOTERO_ITEM CSL_CITATION {}", r("One Street|Some Town")),
    )));
    const runs = (doc.blocks[0] as Paragraph).runs;
    expect(says(doc)).toEqual(["To\vour\vpage a\vbOne Street\vSome Town"]);
    expect(runs.filter((x) => x.style.link).map((x) => x.text)).toEqual(["our\vpage"]);
    expect(runs.filter((x) => x.style.fieldId).map((x) => x.text)).toEqual(["One Street\vSome Town"]);
    expect(doc.bookmarks!["here"]).toMatchObject({ start: { offset: 12 }, end: { offset: 15 } });
    const next = again(doc);
    expect(says(next)).toEqual(says(doc));
    expect((next.blocks[0] as Paragraph).runs.map((x) => [x.text, x.style.link, !!x.style.fieldId])).toEqual(runs.map((x) => [x.text, x.style.link, !!x.style.fieldId]));
    expect(next.bookmarks!["here"]).toMatchObject({ start: { offset: 12 }, end: { offset: 15 } });
  });

  it("are written as Word writes them", () => {
    const { doc } = runImport(docx(p(r("one||two|"), '<w:ind w:left="720" w:hanging="720"/><w:jc w:val="both"/>')));
    const xml = strFromU8(unzipSync(writeDocx(doc, {}).bytes)["word/document.xml"]!);
    expect(xml.match(/<w:p[ >]/g)).toHaveLength(1);
    expect(xml).toContain("<w:t>one</w:t><w:br/><w:br/><w:t>two</w:t><w:br/></w:r>");
  });

  it("stand within what a comment is about", () => {
    const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    const opened = openReviewed(docx(p(r("a|") + '<w:commentRangeStart w:id="1"/>' + r("b|c") + '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>' + r("|d")), {
      "word/comments.xml": `<w:comments ${W}><w:comment w:id="1" w:author="Ada Lovelace">${p(r("Why?"))}</w:comment></w:comments>`,
    }), undefined, { tracked: true, collectMediaBytes: true });
    expect(opened.review!.threads.map((t) => [t.anchor.start.offset, t.anchor.end.offset])).toEqual([[2, 5]]);
  });

  it("are a space where a paragraph is told in one line", () => {
    const heading = `<w:bookmarkStart w:id="1" w:name="_Ref1"/>${r("The harbour|in winter")}<w:bookmarkEnd w:id="1"/>`;
    const { doc } = runImport(docx(p(heading, '<w:pStyle w:val="Heading1"/>') + p(r("See ") + field("REF _Ref1 \\h", r("old")))));
    expect(buildTocParagraphs(doc, { title: null }).map((x) => textOfRuns(x.runs))).toEqual(["The harbour in winter"]);
    expect(displayText(doc, doc.blocks[1] as Paragraph)).toBe("See The harbour in winter");
    expect(referenceTargets(doc).map((t) => t.text)).toEqual(["The harbour in winter"]);
    const caption = runImport(docx(p(r("Figure ") + field("SEQ Figure \\* ARABIC", r("1")) + r(": A boat|on the lake"), '<w:pStyle w:val="Caption"/>'))).doc;
    const list = (switches: string): string[] => buildCaptionList(caption, "t", `TOC \\h \\z ${switches} "Figure"`).map((x) => textOfRuns(x.runs));
    expect([list("\\c"), list("\\a")]).toEqual([["Figure 1: A boat on the lake"], ["A boat on the lake"]]);
    expect(documentText(doc)).toEqual({ text: "The harbour in winter\nSee The harbour in winter", words: 9 });
  });

  it("are compared like a word", () => {
    const [before, after] = ["Harbour 3|Oslo", "Harbour 3|Second floor|Oslo"].map((t) => runImport(docx(p(r(t)))).doc);
    const { doc, changes } = compareDocuments(before!, after!);
    expect(says(doc)).toEqual(["Harbour 3\vSecond floor\vOslo"]);
    expect(changes.map((c) => c.kind)).toEqual(["insert"]);
  });
});
