// A text box keeps its margins and the vertical place of its text through saving.
// @vitest-environment node
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import type { Document, ShapeBlock, ShapeTextBody } from "@cw/shared";
import { simpleDocx } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { writeDocx } from "./writeDocx";

const boxed = `<w:txbxContent><w:p><w:r><w:t>In a box</w:t></w:r></w:p></w:txbxContent>`;
const wps = (bodyPr: string): string =>
  `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="1000000" cy="500000"/><wp:docPr id="7" name="s"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx>${boxed}</wps:txbx>${bodyPr}</wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
const vml = (style: string, textbox: string): string =>
  `<w:p><w:r><w:pict><v:shape style="width:80pt;height:40pt${style}"><v:textbox${textbox}>${boxed}</v:textbox></v:shape></w:pict></w:r></w:p>`;

const shapeOf = (doc: Document): ShapeBlock => doc.blocks.find((b): b is ShapeBlock => b.kind === "shape")!;
const bodyOf = (doc: Document): Omit<ShapeTextBody, "blocks"> => {
  const { blocks: _, ...body } = shapeOf(doc).text!;
  return body;
};
const bodyPrs = (doc: Document): string[] => strFromU8(unzipSync(writeDocx(doc).bytes)["word/document.xml"]!).match(/<wps:bodyPr[^>]*>/g)!;
const read = (body: string): Document => runImport(simpleDocx(body)).doc;

/** The margins and place after each of three saves are those of the first reading. */
function kept(body: string): { body: Omit<ShapeTextBody, "blocks">; xml: string } {
  let doc = read(body);
  const first = bodyOf(doc);
  const xml = bodyPrs(doc)[0]!;
  for (let save = 0; save < 3; save++) {
    doc = runImport(writeDocx(doc).bytes).doc;
    expect(bodyOf(doc)).toEqual(first);
    expect(bodyPrs(doc)[0]).toBe(xml);
  }
  return { body: first, xml };
}

describe("the margins and vertical place of a text box", () => {
  it("are written back as they came", () => {
    const { xml } = kept(wps(`<wps:bodyPr lIns="0" tIns="12345" rIns="182880" bIns="1" anchor="b"/>`));
    expect(xml).toBe(`<wps:bodyPr rot="0" lIns="0" tIns="12345" rIns="182880" bIns="1" anchor="b"/>`);
  });

  it("are Word's where the file says nothing", () => {
    for (const bodyPr of ["<wps:bodyPr/>", ""]) expect(kept(wps(bodyPr))).toEqual({ body: { anchor: "t" }, xml: `<wps:bodyPr rot="0" anchor="t"/>` });
  });

  it("are read from a VML text box", () => {
    expect(kept(vml(";v-text-anchor:middle", ` inset="0,1mm,,2pt"`)).xml).toBe(`<wps:bodyPr rot="0" lIns="0" tIns="36000" bIns="25400" anchor="ctr"/>`);
    expect(kept(vml("", "")).body).toEqual({ anchor: "t" });
  });

  it("stay in a cell", () => {
    const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc>${wps(`<wps:bodyPr lIns="0" anchor="ctr"/>`)}</w:tc></w:tr></w:tbl>`;
    const saved = writeDocx(read(table)).bytes;
    expect(strFromU8(unzipSync(saved)["word/document.xml"]!)).toContain(`<wps:bodyPr rot="0" lIns="0" anchor="ctr"/>`);
  });

  it("are limited when a file or a stored document says something senseless", () => {
    expect(kept(wps(`<wps:bodyPr lIns="1e30" tIns="x" anchor="somewhere"/>`)).xml).toBe(`<wps:bodyPr rot="0" lIns="20116800" anchor="t"/>`);
    const doc = read(wps(""));
    const shape = shapeOf(doc);
    shape.text = { ...shape.text!, insetsPx: { left: Infinity, top: -1e30, right: NaN }, anchor: `"/>` as never };
    expect(bodyPrs(doc)[0]).toBe(`<wps:bodyPr rot="0" lIns="20116800" tIns="-20116800" anchor="ctr"/>`);
  });

  it("are as before in a box made here", () => {
    const doc = read(wps(""));
    const shape = shapeOf(doc);
    shape.text = { blocks: shape.text!.blocks };
    expect(bodyPrs(doc)[0]).toBe(`<wps:bodyPr rot="0" anchor="ctr"/>`);
  });
});
