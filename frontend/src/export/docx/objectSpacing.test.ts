// The space around pictures, shapes, equations and charts, and their line spacing, is that of
// the paragraph they stand in. It has to come in from a .docx and go out again.
import { describe, expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import type { Block, Document, ObjectSpacing } from "@cw/shared";
import { CARRIED_OBJECT } from "@cw/shared";
import { runImport } from "../../import/docx/pipeline";
import { CONTENT_TYPES_XML, documentXml, drawingXml, makeDocx, PNG_1PX, REL_TYPES, relsXml } from "../../import/docx/fixture";
import { runExport } from "../pipeline";

const PICTURE = `<w:r>${drawingXml("rId1", 914400, 457200)}</w:r>`;
const MATH = `<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara>`;
const SHAPE = `<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="s"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:spPr><a:prstGeom prst="rect"/></wps:spPr></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const text = (t: string): string => `<w:r><w:t>${t}</w:t></w:r>`;
const p = (content: string, spacing: string, more = ""): string => `<w:p><w:pPr><w:spacing ${spacing}/>${more}</w:pPr>${content}</w:p>`;
const open = (body: string): Document =>
  runImport(makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML,
    "word/document.xml": documentXml(body),
    "word/_rels/document.xml.rels": relsXml([{ id: "rId1", type: REL_TYPES.image, target: "media/image1.png" }]),
    "word/media/image1.png": PNG_1PX,
  })).doc;
const exported = async (d: Document): Promise<Uint8Array> => {
  const cells = d.blocks.flatMap((b) => (b.kind === "table" ? b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks)) : []));
  const images = Object.fromEntries([...d.blocks, ...cells].flatMap((b) => (b.kind === "image" ? [[b.src, PNG_1PX]] : [])));
  return (await runExport(d, "docx", images)).bytes;
};
const spacingsOf = (blocks: Block[]): (ObjectSpacing | [number, number] | undefined)[] =>
  blocks.map((b) => (b.kind === "paragraph" ? [b.style.spaceBeforePx, b.style.spaceAfterPx] : b.kind === "table" ? undefined : b.spacing));

const SPACED = 'w:before="120" w:after="240"';
describe("the spacing of an object's paragraph", () => {
  it.each([["a picture", PICTURE], ["a shape", SHAPE], ["an equation", MATH]])("is kept for %s", (_, content) => {
    expect(spacingsOf(open(p(content, SPACED)).blocks)).toEqual([{ spaceBeforePx: 8, spaceAfterPx: 16 }]);
    expect(spacingsOf(open(p(content, `${SPACED} w:line="280" w:lineRule="atLeast"`)).blocks)).toEqual([{ spaceBeforePx: 8, spaceAfterPx: 16, lineRule: "atLeast", lineHeightPx: 18.67 }]);
    expect(spacingsOf(open(p(content, `w:beforeAutospacing="1"`)).blocks)).toMatchObject([{ spaceBeforeAuto: true }]);
    expect(spacingsOf(open(p(content, `w:before="0"`)).blocks)).toEqual([undefined]);
  });

  it("has the room for the corners of what is turned, or Word cuts them off", async () => {
    const doc = open(p(PICTURE, SPACED) + p(SHAPE, SPACED));
    const saved = async (rotation: number): Promise<string[]> => {
      const { bytes } = await runExport({ ...doc, blocks: doc.blocks.map((b) => (b.kind === "image" || b.kind === "shape" ? { ...b, rotation } : b)) }, "docx", Object.fromEntries(doc.blocks.flatMap((b) => (b.kind === "image" ? [[b.src, PNG_1PX]] : []))));
      return strFromU8(unzipSync(bytes)["word/document.xml"]!).match(/<wp:effectExtent[^>]*>/g) ?? [];
    };
    expect(await saved(0)).toEqual([]);
    expect(await saved(90)).toEqual([]); // its box lies on its side
    const corners = '<wp:effectExtent l="48264" t="130094" r="48264" b="130094"/>';
    expect(await saved(18)).toEqual([corners, corners]);
  });

  it("has the font that a line spacing goes by", () => {
    const [spacing] = spacingsOf(open(p(PICTURE, 'w:line="360"', '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="48"/></w:rPr>')).blocks) as ObjectSpacing[];
    expect(spacing).toMatchObject({ lineHeight: 1.5, fontSizePx: 32 });
    expect(spacing!.fontFamily).toContain("Arial");
  });

  it("is divided among what a paragraph is divided into", () => {
    expect(spacingsOf(open(p(text("above") + PICTURE + text("below"), SPACED)).blocks)).toEqual([[8, 0], undefined, [0, 16]]);
    expect(spacingsOf(open(p(PICTURE + text("below"), SPACED)).blocks)).toEqual([{ spaceBeforePx: 8, spaceAfterPx: 0 }, [0, 16]]);
    expect(spacingsOf(open(p(text("above") + PICTURE, SPACED)).blocks)).toEqual([[8, 0], { spaceBeforePx: 0, spaceAfterPx: 16 }]);
  });

  it("goes out as it came in, also in a cell", async () => {
    const line = 'w:line="360" w:lineRule="auto"';
    const doc = open(p(PICTURE, `${SPACED} ${line}`) + p(SHAPE, SPACED) + p(MATH, `${SPACED} ${line}`) + p(PICTURE, 'w:line="600" w:lineRule="exact"') + p(SHAPE, 'w:afterAutospacing="1"') +
      `<w:tbl><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc>${p(PICTURE, SPACED)}${p(text("x"), "")}</w:tc></w:tr></w:tbl>`);
    const cellOf = (d: Document): Block[] => d.blocks.flatMap((b) => (b.kind === "table" ? b.rows[0]!.cells[0]!.blocks : []));
    const again = runImport(await exported(doc)).doc;
    const objects = (d: Document): unknown[] => spacingsOf([...d.blocks.filter((b) => b.kind !== "paragraph"), ...cellOf(d)]);
    expect(objects(again)).toEqual(objects(doc));
    expect(objects(doc).filter(Boolean).length).toBe(7);
  });

  it("leaves lines of size 0 as they are, for they take no room but are drawn", async () => {
    const edges = ["top", "left", "bottom", "right"].map((e) => `<w:${e} w:val="single" w:sz="0" w:space="0" w:color="000000"/>`).join("");
    const doc = open(`<w:tbl><w:tblPr><w:tblBorders>${edges}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc>${p(text("x"), "")}</w:tc></w:tr></w:tbl>`);
    const top = (d: Document): unknown => d.blocks.flatMap((b) => (b.kind === "table" ? [b.rows[0]!.cells[0]!.borders?.top] : []));
    expect(top(doc)).toEqual([{ color: "#000000", widthPx: 0 }]);
    expect(top(runImport(await exported(doc)).doc)).toEqual(top(doc));
  });

  it("is written where there is none, or Word would take that of its default style", async () => {
    const custom: Block = { kind: "custom", id: "o", revision: 0, customType: CARRIED_OBJECT, data: { label: "chart", xml: `<w:drawing><wp:inline><wp:extent cx="9" cy="9"/></wp:inline></w:drawing>`, parts: {}, align: "center", widthPx: 9, heightPx: 9 } };
    const doc = open(p(PICTURE, "") + p(SHAPE, "") + p(MATH, ""));
    doc.blocks.push(custom);
    const xml = strFromU8(unzipSync(await exported(doc))["word/document.xml"]!);
    expect(xml.match(/<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"\/>/g)?.length).toBe(4);
  });
});
