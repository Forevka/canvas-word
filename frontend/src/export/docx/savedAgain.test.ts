// A file that is opened and saved again and again is the same from the second time on: nothing
// is added each time, and nothing gets narrower.
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import type { TableBlock } from "@cw/shared";
import { CONTENT_TYPES_XML, documentXml, drawingXml, makeDocx, PNG_1PX, REL_TYPES, relsXml, stylesPartXml } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { runExport } from "../pipeline";

const LINES = ["top", "left", "bottom", "right", "insideH", "insideV"];
const sides = (val: string): string => `<w:tblBorders>${LINES.map((e) => `<w:${e} w:val="${val}" w:sz="4" w:color="000000"/>`).join("")}</w:tblBorders>`;
const STYLES = stylesPartXml(`<w:style w:type="table" w:styleId="Grid"><w:name w:val="Table Grid"/><w:tblPr>${sides("single")}</w:tblPr></w:style><w:style w:type="table" w:styleId="Based"><w:name w:val="Based"/><w:basedOn w:val="Grid"/></w:style>`);
const file = (body: string): Uint8Array =>
  makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML.replace("</Types>", '<Default Extension="png" ContentType="image/png"/></Types>'),
    "word/document.xml": documentXml(body),
    "word/styles.xml": STYLES,
    "word/_rels/document.xml.rels": relsXml([{ id: "rId1", type: REL_TYPES.image, target: "media/a.png" }, { id: "rId2", type: REL_TYPES.styles, target: "styles.xml" }]),
    "word/media/a.png": PNG_1PX,
  });

/** What is in the file after each of four times. */
async function saved(body: string): Promise<string[]> {
  const out: string[] = [];
  let bytes = file(body);
  for (let i = 0; i < 4; i++) {
    const { doc, media } = runImport(bytes, undefined, { collectMediaBytes: true });
    bytes = (await runExport(doc, "docx", Object.fromEntries(media.map((m) => [m.src, m.bytes!])))).bytes;
    out.push(strFromU8(unzipSync(bytes)["word/document.xml"]!));
  }
  return out;
}

const text = (s: string): string => `<w:r><w:t>${s}</w:t></w:r>`;
const p = (...inner: string[]): string => `<w:p>${inner.join("")}</w:p>`;
const mark = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const [begin, end] = [`${mark("begin")}<w:r><w:instrText> IMPORT "a.png" </w:instrText></w:r>${mark("separate")}`, mark("end")];
const picture = `<w:r>${drawingXml("rId1", 952500, 952500)}</w:r>`;
const cell = (width: number, pr = "", inner = p(text("x"))): string => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${pr}</w:tcPr>${inner}</w:tc>`;
const table = (pr: string, grid: number[], ...rows: string[]): string => `<w:tbl><w:tblPr>${pr}</w:tblPr><w:tblGrid>${grid.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>${rows.map((r) => `<w:tr>${r}</w:tr>`).join("")}</w:tbl>`;
const FIXED = '<w:tblLayout w:type="fixed"/>';
const plain = table(FIXED, [3000], cell(3000));

describe("a file that is saved again and again", () => {
  it.each([
    ["a picture in a field", p(begin, picture, end), 3],
    ["text around a picture in a field", p(text("a"), begin, picture, end, text("b")), 3],
    ["two pictures in a field", p(begin, picture, picture, end), 3],
    ["a picture in a field that begins and ends beside it", p(begin) + p(picture) + p(end), 5],
    ["a table in a field", p(begin) + plain + p(end), 5],
    ["a table in a field, and text beside it", p(text("a"), begin) + plain + p(end, text("b")), 5],
    ["a picture in a field in a cell", table(FIXED, [3000], cell(3000, "", p(begin, picture, end))), 3],
    ["a table without columns", table(FIXED, [], cell(1200) + cell(2400)), 4],
    ["rows of other widths than the columns", table(FIXED, [900], cell(1200) + cell(2400), cell(3600, '<w:gridSpan w:val="2"/>')), 5],
    ["a table without lines whose style has some", table(`<w:tblStyle w:val="Grid"/>${sides("none")}${FIXED}`, [1200, 2400], cell(1200) + cell(2400)), 4],
  ])("keeps %s as it is", async (_, body, paragraphs) => {
    const [first, ...later] = await saved(p(text("before")) + body + p(text("after")));
    expect(first!.match(/<w:p[ >]/g)).toHaveLength(paragraphs);
    expect(later).toEqual([later[0], later[0], later[0]]);
    expect(later[0]!.length).toBe(first!.length);
    expect(first!.split('"begin"')).toHaveLength(body.split('"begin"').length);
  });

  it.each(["Grid", "Based"])("doesn't get the lines of its style %s where it has none", async (style) => {
    const none = '<w:tcBorders><w:top w:val="nil"/></w:tcBorders>';
    const off = table(`<w:tblStyle w:val="${style}"/>${sides("none")}`, [1200, 2400], cell(1200) + cell(2400), cell(1200, '<w:tcBorders><w:bottom w:val="single" w:sz="4"/></w:tcBorders>') + cell(2400));
    const one = table(`<w:tblStyle w:val="${style}"/>`, [1200, 2400], cell(1200, none) + cell(2400));
    const lines = (bytes: Uint8Array): string[] =>
      runImport(bytes).doc.blocks.filter((b): b is TableBlock => b.kind === "table").flatMap((t) => t.rows.flatMap((r) => r.cells.map((c) => LINES.filter((e) => c.borders?.[e as "top"]).join())));
    const read = file(off + p() + one + p());
    expect(lines(read)).toEqual(["", "", "bottom", "", "left,bottom,right", "top,left,bottom,right"]);
    const { bytes } = await runExport(runImport(read).doc, "docx");
    expect(lines(bytes)).toEqual(lines(read));
    // Word doesn't ask us: it has to be told in the cell.
    expect(strFromU8(unzipSync(bytes)["word/document.xml"]!)).toContain('<w:tcBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/></w:tcBorders>');
  });
});
