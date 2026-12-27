// What a table style would draw, and the table or a cell switches off, stays off after a save.
// What Word draws for each of these was measured in Word.
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { applyOp, type Document, type TableBlock } from "@cw/shared";
import { setCellsBordersCmd } from "../../editor/commands";
import { makeDocx, CONTENT_TYPES_XML, documentXml, relsXml, REL_TYPES } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { writeDocx } from "./writeDocx";

const SIDES = ["top", "left", "bottom", "right"];
const ALL = [...SIDES, "insideH", "insideV"];
const edges = (val: string, names: string[], size = 4): string => names.map((n) => `<w:${n} w:val="${val}" w:sz="${size}" w:space="0" w:color="auto"/>`).join("");
const style = (id: string, more = ""): string => `<w:style w:type="table" w:styleId="${id}"><w:name w:val="${id}"/><w:tblPr><w:tblBorders>${edges("single", ALL)}</w:tblBorders></w:tblPr>${more}</w:style>`;
const firstRow = (id: string, lines: string): string => style(id, `<w:tblStylePr w:type="firstRow"><w:tcPr><w:tcBorders>${lines}</w:tcBorders></w:tcPr></w:tblStylePr>`);
const STYLES = `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${style("Grid")}${firstRow("NoneOnTop", edges("nil", SIDES))}${firstRow("BarsOnTop", edges("double", ["insideV"]))}</w:styles>`;

const doc = (id: string, table = "", cell = ""): Document => {
  const tc = `<w:tc><w:tcPr>${cell && `<w:tcBorders>${cell}</w:tcBorders>`}</w:tcPr><w:p/></w:tc>`;
  const tbl = `<w:tbl><w:tblPr><w:tblStyle w:val="${id}"/>${table && `<w:tblBorders>${table}</w:tblBorders>`}</w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${tc}${tc}</w:tr><w:tr>${tc}${tc}</w:tr></w:tbl><w:p/>`;
  return runImport(
    makeDocx({
      "[Content_Types].xml": CONTENT_TYPES_XML,
      "_rels/.rels": relsXml([{ id: "rId1", type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", target: "word/document.xml" }]),
      "word/document.xml": documentXml(tbl),
      "word/styles.xml": STYLES,
      "word/_rels/document.xml.rels": relsXml([{ id: "rId1", type: REL_TYPES.styles, target: "styles.xml" }]),
    }),
  ).doc;
};
/** The sides each cell has a line on: t, r, b, l. */
const lines = (d: Document): string[] =>
  (d.blocks[0] as TableBlock).rows.flatMap((r) => r.cells.map((c) => (["top", "right", "bottom", "left"] as const).map((s) => (c.borders?.[s] ? s[0] : "")).join("")));
/** As read, and as read again after each of three saves. */
const thrice = (d: Document): string[][] => {
  const seen = [lines(d)];
  for (let i = 0; i < 3; i++) seen.push(lines((d = runImport(writeDocx(d).bytes).doc)));
  return seen;
};
const xml = (d: Document): string => strFromU8(unzipSync(writeDocx(d).bytes)["word/document.xml"]!);
const same = (of: string[]): string[][] => [of, of, of, of];
const GRID = Array(4).fill("trbl") as string[];
const NONE = Array(4).fill("") as string[];

describe("the lines of a table style that are switched off", () => {
  it("stay off when the table says none, or nil", () => {
    for (const val of ["none", "nil"]) {
      const d = doc("Grid", edges(val, ALL, 0));
      expect(thrice(d)).toEqual(same(NONE));
      expect(xml(d)).toContain('<w:tblBorders><w:top w:val="nil"/>');
      expect(xml(d)).toContain('<w:insideV w:val="nil"/></w:tblBorders>');
    }
  });

  it("stay off when the cells say nil, or none with a width", () => {
    expect(thrice(doc("Grid", "", edges("nil", SIDES)))).toEqual(same(NONE));
    expect(thrice(doc("Grid", "", edges("none", SIDES)))).toEqual(same(NONE));
  });

  it("are there where a cell says none of no width, which Word takes for nothing said", () => {
    expect(thrice(doc("Grid", "", edges("none", SIDES, 0)))).toEqual(same(GRID));
  });

  it("go by the style's conditions, which are over the table's own lines", () => {
    // Nothing round the first row; what is between its cells stays, and the row below has its own top.
    expect(thrice(doc("NoneOnTop", edges("single", ALL)))).toEqual(same(["r", "l", "trbl", "trbl"]));
    const bars = doc("BarsOnTop");
    expect((bars.blocks[0] as TableBlock).rows[0]!.cells[0]!.borders!.right!.style).toBe("double");
    expect(thrice(bars)).toEqual(same(GRID));
  });
});

describe("a merged cell with a line switched off beside one of its rows only", () => {
  const tc = (merge: string, lines = ""): string => `<w:tc><w:tcPr>${merge}${lines && `<w:tcBorders>${lines}</w:tcBorders>`}</w:tcPr><w:p/></w:tc>`;
  const tbl = `<w:tbl><w:tblPr><w:tblBorders>${edges("single", ALL)}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${tc('<w:vMerge w:val="restart"/>')}</w:tr><w:tr>${tc("<w:vMerge/>", edges("nil", ["left"]))}</w:tr></w:tbl><w:p/>`;
  const read = (): Document => runImport(makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(tbl) })).doc;
  const below = (d: Document): string => /<w:vMerge w:val="continue"\/>.*?<\/w:tcPr>/.exec(xml(d))![0];

  it("keeps it off there through saves", () => {
    let d = read();
    for (let i = 0; i < 3; i++) {
      expect(below(d)).toContain('<w:left w:val="nil"/>');
      d = runImport(writeDocx(d).bytes).doc;
    }
  });

  it("has it again once lines are set here", () => {
    const d = read();
    const table = d.blocks[0] as TableBlock;
    const first = table.rows[0]!.cells[0]!.blocks[0]!;
    const all = { top: true, right: true, bottom: true, left: true, insideH: true, insideV: true };
    const line = { color: "#ff0000", widthPx: 2 };
    const sel = { tableId: table.id, anchor: { row: 0, col: 0 }, focus: { row: 0, col: 0 } };
    const at = { blockId: first.id, offset: 0 };
    const t = setCellsBordersCmd(line, all, sel)({ doc: d, selection: { anchor: at, focus: at } })!;
    expect(below(t.ops.reduce((x, op) => applyOp(x, op).doc, d))).toContain('<w:left w:val="single"');
  });
});

describe("a document stored before lines of a style's conditions were read", () => {
  it("leaves those unsaid, so that Word draws them, and says what the style's whole table would", () => {
    const d = doc("BarsOnTop");
    const table = d.blocks[0] as TableBlock;
    // As stored then: the cells lack what only the condition draws, and here the style's left line too.
    delete table.carried;
    for (const cell of table.rows.flatMap((r) => r.cells)) delete cell.borders!.left;
    const written = xml(d);
    expect(written).toContain('<w:left w:val="nil"/>');
    const bare = firstRow("Under", edges("double", ["bottom"])).replace(edges("single", ALL), edges("single", SIDES));
    const other = runImport(
      makeDocx({
        "[Content_Types].xml": CONTENT_TYPES_XML,
        "word/document.xml": documentXml(`<w:tbl><w:tblPr><w:tblStyle w:val="Under"/><w:tblLook w:firstRow="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/>`),
        "word/styles.xml": STYLES.replace("</w:styles>", `${bare}</w:styles>`),
        "word/_rels/document.xml.rels": relsXml([{ id: "rId1", type: REL_TYPES.styles, target: "styles.xml" }]),
      }),
    ).doc;
    const stored = other.blocks[0] as TableBlock;
    expect(stored.rows[0]!.cells[0]!.borders!.bottom!.style).toBe("double");
    expect(xml(other)).not.toContain('<w:bottom w:val="nil"/>');
    delete stored.carried;
    delete stored.rows[0]!.cells[0]!.borders!.bottom;
    expect(xml(other)).not.toContain('<w:bottom w:val="nil"/>');
  });

  it("has the stripes on a last row that the style says nothing of", () => {
    const stripes = `<w:style w:type="table" w:styleId="Stripes"><w:name w:val="Stripes"/><w:tblPr><w:tblStyleRowBandSize w:val="1"/></w:tblPr><w:tblStylePr w:type="band1Horz"><w:tcPr><w:tcBorders>${edges("single", ["top"])}</w:tcBorders></w:tcPr></w:tblStylePr></w:style>`;
    const row = "<w:tr><w:tc><w:p/></w:tc></w:tr>";
    const d = runImport(
      makeDocx({
        "[Content_Types].xml": CONTENT_TYPES_XML,
        "word/document.xml": documentXml(`<w:tbl><w:tblPr><w:tblStyle w:val="Stripes"/><w:tblLook w:firstRow="0" w:lastRow="1" w:noHBand="0"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${row}${row}${row}</w:tbl><w:p/>`),
        "word/styles.xml": STYLES.replace("</w:styles>", `${stripes}</w:styles>`),
        "word/_rels/document.xml.rels": relsXml([{ id: "rId1", type: REL_TYPES.styles, target: "styles.xml" }]),
      }),
    ).doc;
    expect(lines(d)).toEqual(["t", "", "t"]);
  });
});
