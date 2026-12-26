// What a .docx says about page breaks, hidden paragraph marks and the lines of objects, and
// how it is written again.
import { describe, expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import type { Block, Document, ImageBlock, Paragraph, ShapeBlock } from "@cw/shared";
import { textOfRuns } from "@cw/shared";
import { runImport } from "../../import/docx/pipeline";
import { CONTENT_TYPES_XML, documentXml, drawingXml, makeDocx, PNG_1PX, REL_TYPES, relsXml } from "../../import/docx/fixture";
import { runExport } from "../pipeline";

const BREAK = '<w:r><w:br w:type="page"/></w:r>';
const HIDDEN = "<w:rPr><w:vanish/></w:rPr>";
const text = (t: string, rPr = ""): string => `<w:r>${rPr}<w:t>${t}</w:t></w:r>`;
const p = (content: string, pPr = ""): string => `<w:p><w:pPr>${pPr}</w:pPr>${content}</w:p>`;
const open = (body: string, compat = ""): Document =>
  runImport(makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML,
    "word/document.xml": documentXml(body),
    "word/_rels/document.xml.rels": relsXml([{ id: "rId1", type: REL_TYPES.image, target: "media/image1.png" }]),
    "word/media/image1.png": PNG_1PX,
    "word/settings.xml": `<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:compat>${compat}</w:compat></w:settings>`,
  })).doc;
const mode = (n: number): string => `<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${n}"/>`;
const written = async (d: Document): Promise<Uint8Array> =>
  (await runExport(d, "docx", Object.fromEntries(d.blocks.flatMap((b) => (b.kind === "image" ? [[b.src, PNG_1PX]] : []))))).bytes;
const xmlOf = async (d: Document): Promise<string> => strFromU8(unzipSync(await written(d))["word/document.xml"]!);
const breaks = (d: Document): unknown[] => (d.blocks as Paragraph[]).map((b) => [textOfRuns(b.runs), b.style.pageBreakBefore === true, b.style.pageBreakOnly]);

describe("a page break", () => {
  it("is a line of its own or the end of a text, if nothing comes after it in its paragraph", () => {
    expect(breaks(open(p(text("a")) + p(BREAK) + p(text("b"))))).toEqual([["a", false, undefined], ["", true, "line"], ["b", false, undefined]]);
    expect(breaks(open(p(text("a") + BREAK) + p(text("b"))))).toEqual([["a", false, undefined], ["", true, "end"], ["b", false, undefined]]);
    expect(breaks(open(p(text("a") + BREAK + text("b"))))).toEqual([["a", false, undefined], ["b", true, undefined]]);
    expect(breaks(open(p(text("a"), "<w:pageBreakBefore/>") + p("", "<w:pageBreakBefore/>")))).toEqual([["a", true, undefined], ["", true, undefined]]);
  });

  it("isn't lost beside another one", () => {
    expect(breaks(open(p(BREAK + BREAK) + p(text("b"))))).toEqual([["", true, "line"], ["", true, "end"], ["b", false, undefined]]);
  });

  it("takes the mark of its paragraph along where Word before 2013 is told to", () => {
    const split = "<w:splitPgBreakAndParaMark/>";
    expect(breaks(open(p(BREAK), split + mode(14)))).toEqual([["", true, undefined]]);
    expect(breaks(open(p(BREAK), split + mode(15)))).toEqual([["", true, "line"]]);
    expect(breaks(open(p(BREAK), mode(14)))).toEqual([["", true, "line"]]);
  });

  it("is written as the break it was", async () => {
    const doc = open(p(text("a")) + p(BREAK) + p(text("b"), "<w:pageBreakBefore/>") + p("", "<w:pageBreakBefore/>"));
    const xml = await xmlOf(doc);
    expect(xml.match(/<w:br w:type="page"\/>/g)?.length).toBe(1);
    expect(xml.match(/<w:pageBreakBefore\/>/g)?.length).toBe(2);
    expect(breaks(runImport(await written(doc)).doc)).toEqual(breaks(doc));
  });

  it("is written as the start of a page when it has text by then", async () => {
    const doc = open(p(BREAK));
    (doc.blocks[0] as Paragraph).runs = [{ ...(doc.blocks[0] as Paragraph).runs[0]!, text: "new" }];
    expect(await xmlOf(doc)).toMatch(/<w:pageBreakBefore\/>/);
  });
});

describe("the mark of a paragraph with hidden text", () => {
  const shown = (d: Document): unknown[] => (d.blocks as Paragraph[]).map((b) => b.style.markShown);

  it("takes a line unless it is hidden too, also after saving", async () => {
    const doc = open(p(text("a", HIDDEN)) + p(text("b", HIDDEN), HIDDEN) + p(text("c")));
    expect(shown(doc)).toEqual([true, undefined, undefined]);
    expect(shown(runImport(await written(doc)).doc)).toEqual(shown(doc));
  });
});

describe("the line of an object", () => {
  const size = (halfPoints: number): string => `<w:rPr><w:sz w:val="${halfPoints}"/></w:rPr>`;
  const picture = (heightPt: number, rPr = "", effect = ""): string => `<w:r>${rPr}${drawingXml("rId1", 914400, heightPt * 12700).replace(/(<wp:extent [^>]*\/>)/, `$1${effect}`)}</w:r>`;
  const EFFECT = '<wp:effectExtent l="0" t="19050" r="0" b="38100"/>';
  const spacingOf = (b: Block | undefined): ImageBlock["spacing"] => (b as ImageBlock).spacing;

  it("has the size of its run, or in old documents that of the paragraph's mark", () => {
    const body = p(picture(4, size(48)), size(20));
    expect(spacingOf(open(body, mode(15)).blocks[0])).toMatchObject({ fontSizePx: 32 });
    expect(spacingOf(open(body, mode(14)).blocks[0])).toMatchObject({ fontSizePx: 13.33 });
    expect(spacingOf(open(p(picture(100, size(48))), mode(15)).blocks[0])).toBeUndefined();
  });

  it("has room for what is drawn beyond it, also after saving", async () => {
    const shape = `<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="0"/>${EFFECT}<wp:docPr id="1" name="s"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:spPr><a:prstGeom prst="line"/></wps:spPr></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
    const doc = open(p(picture(100, "", EFFECT)) + p(shape));
    for (const d of [doc, runImport(await written(doc)).doc]) {
      expect(d.blocks.map((b) => [b.kind, (b as ShapeBlock).spacing?.effectAbovePx, (b as ShapeBlock).spacing?.effectBelowPx])).toEqual([["image", 2, 4], ["shape", 2, 4]]);
    }
  });
});

describe("a line spacing", () => {
  it("is kept to the 240th", async () => {
    const doc = open(p(text("a"), '<w:spacing w:line="218"/>'));
    expect((doc.blocks[0] as Paragraph).style.lineHeight).toBeCloseTo(218 / 240, 4);
    expect(await xmlOf(doc)).toContain('w:line="218"');
  });
});
