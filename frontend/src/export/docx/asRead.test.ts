// What a file said about where things stand is written back as long as it is still so here.
// That nothing is lost without an edit is checked in fidelity/looks.test.ts.
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { blankDocument, type Block, type Document, type ImageBlock, type Paragraph } from "@cw/shared";
import { CONTENT_TYPES_XML, documentXml, makeDocx, PNG_1PX, REL_TYPES, relsXml, simpleDocx } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { writeDocx } from "./writeDocx";

const part = (doc: Document, pages?: Record<string, string>, name = "document"): string =>
  strFromU8(unzipSync(writeDocx(doc, { "blob:p": PNG_1PX }, pages && new Map(Object.entries(pages))).bytes)[`word/${name}.xml`]!);
const p = (text: string, pPr = ""): string => `<w:p><w:pPr>${pPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const fld = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const code = (text: string): string => `<w:r><w:instrText xml:space="preserve"> ${text} </w:instrText></w:r>`;

describe("page numbers in a table of contents", () => {
  const chapters = ["One", "Two", "Three"];
  const entry = (name: string, page: string, i: number): string =>
    `<w:p>${i === 0 ? fld("begin") + code('TOC \\o "1-3" \\h') + fld("separate") : ""}<w:hyperlink w:anchor="_Toc${i}"><w:r><w:t>${name}</w:t></w:r><w:r><w:tab/></w:r>${fld("begin")}${code(`PAGEREF _Toc${i} \\h`)}${fld("separate")}<w:r><w:t>${page}</w:t></w:r>${fld("end")}</w:hyperlink>${i === 2 ? fld("end") : ""}</w:p>`;
  const open = (): Document => runImport(simpleDocx(
    chapters.map((c, i) => entry(c, ["iv", "12", "20"][i]!, i)).join("") +
    chapters.map((c, i) => `<w:p><w:bookmarkStart w:id="${i}" w:name="_Toc${i}"/><w:r><w:t>${c}</w:t></w:r><w:bookmarkEnd w:id="${i}"/></w:p>${p("Text of it. ".repeat(60))}`).join(""),
  )).doc;
  /** Our pages, which aren't Word's. */
  const ours = (doc: Document, pages: string[]): Record<string, string> => Object.fromEntries(doc.blocks.flatMap((b) => (b.kind === "paragraph" && b.style.tocEntry ? [b.style.tocEntry.targetId] : [])).map((id, i) => [id, pages[i]!]));
  const written = (xml: string): string[] => [...xml.matchAll(/PAGEREF .*?separate"\/><\/w:r><w:r>.*?<w:t[^>]*>([^<]*)</g)].map((m) => m[1]!);

  it("stay as they were in the file, also after a small change", () => {
    const doc = open();
    expect(written(part(doc, ours(doc, ["3", "9", "15"])))).toEqual(["iv", "12", "20"]);
    (doc.blocks[4] as Paragraph).runs[0]!.text += " A sentence more.";
    expect(written(part(doc, ours(doc, ["3", "9", "15"])))).toEqual(["iv", "12", "20"]);
    expect(written(part(doc))).toEqual(["iv", "12", "20"]);
  });

  it("move with what was added before them", () => {
    const doc = open();
    (doc.blocks[6] as Paragraph).runs[0]!.text += "More. ".repeat(500);
    expect(written(part(doc, ours(doc, ["3", "9", "17"])))).toEqual(["iv", "12", "20"]);
    (doc.blocks[6] as Paragraph).runs[0]!.text += "More. ".repeat(500);
    expect(written(part(doc, ours(doc, ["3", "9", "19"])))).toEqual(["iv", "12", "22"]);
  });

  it("are ours once the contents were made anew", () => {
    const doc = open();
    for (const b of doc.blocks) if (b.kind === "paragraph" && b.style.tocEntry) delete b.style.carried;
    expect(written(part(doc, ours(doc, ["3", "9", "15"])))).toEqual(["3", "9", "15"]);
  });
});

it("a table of contents with nothing but a hint in it stays one", () => {
  const doc = runImport(simpleDocx(`<w:p>${fld("begin")}${code("TOC \\o")}${fld("separate")}<w:r><w:t>Update this to see the contents.</w:t></w:r>${fld("end")}</w:p>${p("Text")}`)).doc;
  const xml = part(doc);
  expect(xml).toMatch(/begin".* TOC \\o .*separate".*Update this to see the contents\..*end".*Text/s);
  const again = runImport(writeDocx(doc, {}).bytes).doc;
  expect(again.tocInstruction).toBe(doc.tocInstruction);
  expect(again.tocAnchorBlockId).toBe(again.blocks[0]!.id);
});

it("a new document is one of today's Word, an opened one what it says", () => {
  expect(part(blankDocument(), undefined, "settings")).toMatch(/w:name="compatibilityMode"[^>]* w:val="15"/);
  expect(part(runImport(simpleDocx(p("a"))).doc, undefined, "settings")).not.toContain("compatibilityMode");
});

describe("a picture that floats", () => {
  const wrap = '<wp:wrapSquare wrapText="right"/>';
  const drawing = `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="228600" simplePos="0" relativeHeight="7" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="0"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>914400</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>190500</wp:posOffset></wp:positionV><wp:extent cx="952500" cy="476250"/>${wrap}<wp:docPr id="1" name="p"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rP"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
  const open = (body: string): Document => {
    const { doc, media } = runImport(makeDocx({
      "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(body),
      "word/_rels/document.xml.rels": relsXml([{ id: "rP", type: REL_TYPES.image, target: "media/p.png" }]), "word/media/p.png": PNG_1PX,
    }), undefined, { collectMediaBytes: true });
    for (const b of doc.blocks) if (b.kind === "image" && media.length > 0) b.src = "blob:p";
    return doc;
  };
  const picture = (d: Document): ImageBlock => d.blocks.find((b): b is ImageBlock => b.kind === "image")!;

  it("is in the paragraph that it stands beside, which stays whole", () => {
    const doc = open(`<w:p><w:r><w:t>one </w:t></w:r>${drawing}<w:r><w:t>two</w:t></w:r></w:p>`);
    expect(doc.blocks.map((b: Block) => (b.kind === "paragraph" ? b.runs.map((r) => r.text).join("") : b.kind))).toEqual(["image", "one two"]);
    const xml = part(doc);
    expect(xml.match(/<w:p[ >]/g)).toHaveLength(1);
    expect(xml).toContain(wrap);
    expect(xml).toContain('<wp:posOffset>914400</wp:posOffset>');
  });

  it("stands where it was put here since", () => {
    const doc = open(`<w:p>${drawing}<w:r><w:t>text</w:t></w:r></w:p>`);
    picture(doc).align = "right";
    const xml = part(doc);
    expect(xml).toContain("<wp:align>right</wp:align>");
    expect(xml).toContain("<wp:wrapSquare");
    expect(xml).not.toContain("914400");
    picture(doc).wrap = "block";
    expect(part(doc)).toContain("<wp:inline");
  });
});

it("a paragraph that no longer begins on a new page doesn't keep the break", () => {
  const doc = runImport(simpleDocx(`${p("a")}<w:p><w:r><w:br w:type="page"/><w:t>b</w:t></w:r></w:p>`)).doc;
  expect(part(doc)).toContain('<w:br w:type="page"/>');
  delete (doc.blocks[1] as Paragraph).style.pageBreakBefore;
  expect(part(doc)).not.toContain('w:type="page"');
});

it("a paragraph behind a page break begins the page also when its text is gone", () => {
  const doc = runImport(simpleDocx(`${p("a")}<w:p><w:r><w:br w:type="page"/></w:r><w:r><w:t>b</w:t></w:r></w:p>`)).doc;
  (doc.blocks[1] as Paragraph).runs[0]!.text = "";
  const xml = part(doc);
  expect(xml).toContain("<w:pageBreakBefore/>");
  expect(xml).not.toContain('w:type="page"');
});

it("a section without a footer on even pages has none, though a later one has", () => {
  const section = (more: string): string => `<w:sectPr>${more}<w:pgSz w:w="12240" w:h="15840"/></w:sectPr>`;
  const band = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const footer = (text: string): string => `<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${p(text)}</w:ftr>`;
  const { doc } = runImport(makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML,
    "word/document.xml": documentXml(`${p("a", section('<w:footerReference w:type="default" r:id="r1"/>'))}${p("b")}${section('<w:footerReference w:type="even" r:id="r1"/>')}`),
    "word/_rels/document.xml.rels": relsXml([{ id: "r1", type: `${band}/footer`, target: "footer1.xml" }, { id: "rO", type: `${band}/settings`, target: "settings.xml" }]),
    "word/footer1.xml": footer("odd"),
    "word/settings.xml": '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:evenAndOddHeaders/></w:settings>',
  }));
  expect(doc.section.footerEven).toBeUndefined(); // the same on all its pages
  expect((doc.blocks[0] as Paragraph).style.sectionBreak!.props.footerEven).toEqual([]);
});
