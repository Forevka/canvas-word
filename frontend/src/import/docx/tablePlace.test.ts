// @vitest-environment node
// Where a table and its columns stand, in points from the left margin of a page whose text is 468
// wide. The numbers are Word's, read from its PDFs.
import { beforeAll, describe, expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import type { TableBlock } from "@cw/shared";
import { createLayoutEngine } from "../../layout/engine";
import { writeDocx } from "../../export/docx/writeDocx";
import { CONTENT_TYPES_XML, documentXml, makeDocx, REL_TYPES, relsXml } from "./fixture";
import { runImport } from "./pipeline";
import { installMeasureHost } from "../../export/shared/measureHost";

beforeAll(() => installMeasureHost());

const side = (left: number, right: number): string => `<w:tblCellMar><w:left w:w="${left}" w:type="dxa"/><w:right w:w="${right}" w:type="dxa"/></w:tblCellMar>`;
const NORMAL = `<w:style w:type="table" w:default="1" w:styleId="TN"><w:name w:val="Normal Table"/><w:tblPr>${side(108, 108)}</w:tblPr></w:style>`;
const PAGE = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const width = (w: number, type: string): string => `<w:tblW w:w="${w}" w:type="${type}"/>`;
const FIXED = '<w:tblLayout w:type="fixed"/>';
const table = (pr: string, grid: number[], cells: string[] = grid.map(String)): string =>
  `<w:tbl><w:tblPr>${pr}</w:tblPr><w:tblGrid>${grid.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid><w:tr>${cells
    .map((c) => `<w:tc><w:tcPr>${c && `<w:tcW w:w="${c.replace("%", "")}" w:type="${c.endsWith("%") ? "pct" : "dxa"}"/>`}</w:tcPr><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc>`)
    .join("")}</w:tr></w:tbl>`;

const file = (body: string, styles = NORMAL, mode = 15): Uint8Array =>
  makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML,
    "word/document.xml": documentXml(body + PAGE),
    "word/_rels/document.xml.rels": relsXml([
      { id: "r1", type: REL_TYPES.styles, target: "styles.xml" },
      { id: "r2", type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings", target: "settings.xml" },
    ]),
    "word/styles.xml": `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${styles}</w:styles>`,
    "word/settings.xml": `<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat></w:settings>`,
  });
const tableIn = (bytes: Uint8Array): TableBlock => runImport(bytes).doc.blocks.find((b) => b.kind === "table") as TableBlock;
/** The left edges of the columns and the right one of the last. */
const edges = (bytes: Uint8Array): number[] => {
  const placed = createLayoutEngine().layout(runImport(bytes).doc).pages[0]!.blocks.find((b) => b.table)!.table!;
  const cells = placed.rows[0]!.cells;
  return [...cells.map((c) => c.x), cells.at(-1)!.x + cells.at(-1)!.width].map((x) => x * 0.75 - 72);
};
/** Word's lines are half a point wide, and it rounds the columns. */
const expectEdges = (bytes: Uint8Array, word: number[]): void => {
  const ours = edges(bytes);
  expect(ours.length).toBe(word.length);
  ours.forEach((x, i) => expect(Math.abs(x - word[i]!), `${ours.map((v) => v.toFixed(1))} in place of ${word}`).toBeLessThan(0.7));
};

describe("the margins of cells", () => {
  const margins = (styles: string, pr = ""): [number, number] => {
    const { left, right } = tableIn(file(table(pr, [3000, 3000]), styles)).rows[0]!.cells[0]!.margin!;
    return [Math.round(left * 15), Math.round(right * 15)];
  };
  const own = (id: string, based = "", tblPr = ""): string => `<w:style w:type="table" w:styleId="${id}"><w:name w:val="${id}"/>${based && `<w:basedOn w:val="${based}"/>`}<w:tblPr>${tblPr}</w:tblPr></w:style>`;

  it("are half a point without any table style, and none with one that says nothing", () => {
    expect(margins("")).toEqual([10, 10]);
    expect(margins(own("A"), '<w:tblStyle w:val="A"/>')).toEqual([0, 0]);
  });

  it("are Word's own for Normal Table, whatever the file says in it, and the file's for another default", () => {
    expect(margins(NORMAL.replaceAll('"108"', '"300"'))).toEqual([108, 108]);
    expect(margins(NORMAL.replaceAll('"108"', '"300"').replace("Normal Table", "Mine"))).toEqual([300, 300]);
  });

  it("come from the table, its style, and those that this is based on, each side by itself", () => {
    const styles = NORMAL + own("A", "TN", side(200, 250)) + own("B", "A", '<w:tblCellMar><w:end w:w="40" w:type="dxa"/></w:tblCellMar>');
    expect(margins(styles, '<w:tblStyle w:val="B"/>')).toEqual([200, 40]);
    expect(margins(styles, '<w:tblStyle w:val="B"/><w:tblCellMar><w:start w:w="10" w:type="dxa"/></w:tblCellMar>')).toEqual([10, 40]);
    expect(margins(styles, '<w:tblStyle w:val="unknown"/>')).toEqual([108, 108]);
  });
});

describe("a table that is wider than the text", () => {
  const jc = (at: string): string => `<w:jc w:val="${at}"/>`;
  it("stands out on the right, on both sides, or on the left, as it is aligned", () => {
    expectEdges(file(table(width(12000, "dxa") + FIXED, [6000, 6000])), [0, 300, 600]);
    expectEdges(file(table(width(12000, "dxa") + jc("center") + FIXED, [6000, 6000])), [-66, 234, 534]);
    expectEdges(file(table(width(6000, "pct") + jc("right") + FIXED, [5616, 5616])), [-93.6, 187.2, 468]);
    expectEdges(file(table(width(6000, "pct") + jc("center"), [5616, 5616])), [-46.8, 234, 514.8]);
  });

  it("has the width of its fixed columns if it has none", () => {
    expectEdges(file(table(width(0, "auto") + FIXED, [6000, 6000])), [0, 300, 600]);
    expectEdges(file(table(width(0, "auto") + FIXED, [2000, 2000])), [0, 100, 200]);
  });

  it("is so again after saving", () => {
    for (const pr of [width(6000, "pct"), width(12000, "dxa") + FIXED, width(0, "auto") + FIXED]) {
      const bytes = file(table(pr, [6000, 6000]));
      expectEdges(writeDocx(runImport(bytes).doc).bytes, edges(bytes));
    }
  });
});

describe("the columns of a table with fixed ones", () => {
  const whole = width(5000, "pct") + FIXED;
  const grid = [2340, 2340, 2340, 2340];
  it("have the widths of their cells, in proportion", () => {
    expectEdges(file(table(whole, grid, ["4000", "3000", "2000", "2000"])), [0, 169.4, 296.7, 382.3, 468]);
    expectEdges(file(table(width(8000, "dxa") + FIXED, grid, ["4000", "3000", "2000", "2000"])), [0, 144.2, 252.9, 326.6, 400]);
    expectEdges(file(table(whole, grid, ["2000", "2000", "2000", "2000"])), [0, 117, 234, 351, 468]);
    expectEdges(file(table(width(0, "auto") + FIXED, grid, ["3200", "2400", "1600", "800"])), [0, 160, 280, 360, 400]);
  });

  it("have those of the grid where a cell has none", () => {
    expectEdges(file(table(whole, grid, ["4000", "", "2000", "1000"])), [0, 200.4, 317.7, 417.8, 468]);
  });

  it("keep the narrow ones that only cells over several columns have", () => {
    const cells = (spans: number[]): string => `<w:tr>${spans.map((s) => `<w:tc><w:tcPr><w:tcW w:w="2500" w:type="pct"/><w:gridSpan w:val="${s}"/></w:tcPr><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc>`).join("")}</w:tr>`;
    const xml = table(whole, [4660, 20, 4680]).replace(/<w:tr>.*<\/w:tr>/, cells([1, 2]) + cells([2, 1]));
    expect(tableIn(file(xml)).colFractions!.map((f) => Math.round(f * 9360))).toEqual([4660, 20, 4680]);
  });

  it("take their percentages from the left, until there is no more", () => {
    expectEdges(file(table(whole, grid, ["2000%", "1500%", "1000%", "1000%"])), [0, 187.2, 327.5, 421.1, 468]);
    expectEdges(file(table(whole, grid, ["2000%", "2000%", "2000%", "2000%"])), [0, 183.3, 366.4, 456.1, 468]);
    expectEdges(file(table(whole, grid, ["1000%", "1000%", "1000%", "1000%"])), [0, 117, 234, 351, 468]);
  });
});

describe("the columns of a table that fits itself to the window", () => {
  const grid = [2340, 2340, 2340, 2340];
  it("are as wide as their cells say, however long the text in them is", () => {
    const xml = table(width(5000, "pct"), [2340, 3510, 3510], ["1250%", "1875%", "1875%"]).replace(/<w:t>x<\/w:t>(?!.*<w:t>)/, `<w:t>${"long text ".repeat(40)}</w:t>`);
    expectEdges(file(xml), [0, 117, 292.5, 468]);
  });

  it("share its width when their cells want less, or more than there is", () => {
    expectEdges(file(table(width(5000, "pct"), grid, ["2000", "2000", "2000", "2000"])), [0, 117, 234, 351, 468]);
    expect(edges(file(table(width(5000, "pct"), grid, ["2000%", "2000%", "2000%", "2000%"]))).at(-1)).toBeCloseTo(468, 0);
  });
});

describe("a table whose file names no layout", () => {
  const auto = width(0, "auto");
  it("is as wide as its cells say, and not as the text", () => {
    for (const pr of [auto, ""]) expectEdges(file(table(pr, [3000, 3000])), [0, 150, 300]);
    expectEdges(file(table(auto, [2000, 2000], ["3000", "3000"])), [0, 150, 300]);
    expectEdges(file(table(width(6000, "dxa"), [3000, 3000])), [0, 150, 300]);
  });

  it("isn't given fixed columns by saving, which cut off a picture in a cell of 100 %", () => {
    const bytes = file(table("", [1134], ["5000%"]));
    const again = writeDocx(runImport(bytes).doc).bytes;
    expect(strFromU8(unzipSync(again)["word/document.xml"]!)).not.toContain('<w:tblLayout w:type="fixed"/>');
    expectEdges(again, edges(bytes));
  });
});

describe("a table of Word 2010 or before", () => {
  const two = [4680, 4680];
  const indent = (w: number): string => `<w:tblInd w:w="${w}" w:type="dxa"/>`;
  it("has its text at the margin and at its indent, and its edge left of that", () => {
    expectEdges(file(table(width(6000, "dxa") + FIXED, [3000, 3000]), NORMAL, 14), [-5.4, 144.6, 294.6]);
    expectEdges(file(table(width(6000, "dxa") + indent(400) + FIXED, [3000, 3000]), NORMAL, 14), [14.6, 164.6, 314.6]);
    // Nothing says that it has an indent.
    expectEdges(file(table(width(6000, "dxa") + side(108, 108) + FIXED, [3000, 3000]), "", 14), [0, 150, 300]);
  });

  it("has a width in percent of the text and the margins beside it", () => {
    expectEdges(file(table(width(5000, "pct") + FIXED, two), NORMAL, 14), [-5.4, 234, 473.4]);
    expectEdges(file(table(width(5000, "pct") + FIXED, two)), [0, 234, 468]);
  });

  it("stands where it did after saving", () => {
    for (const pr of [indent(400), indent(0), "", indent(108)]) {
      const bytes = file(table(width(5000, "pct") + pr + FIXED, two), NORMAL, 14);
      const again = writeDocx(runImport(bytes).doc).bytes;
      expectEdges(again, edges(bytes));
      expect(tableIn(again).indentPx ?? 0).toBeCloseTo(tableIn(bytes).indentPx ?? 0, 1);
    }
  });
});
