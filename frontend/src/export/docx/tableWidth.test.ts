// How wide tables are in a .docx: as they are laid out, unless a file has said how wide.
import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import type { Document, TableBlock } from "@cw/shared";
import { DocumentBuilder, type DocumentBuilder as Builder } from "../../builder/documentBuilder";
import { runExport } from "../pipeline";
import { runImport } from "../../import/docx/pipeline";
import { writeDocx } from "./writeDocx";

const partsOf = (bytes: Uint8Array): Record<string, string> =>
  Object.fromEntries(Object.entries(unzipSync(bytes)).filter(([n]) => n.endsWith(".xml")).map(([n, b]) => [n, strFromU8(b)]));
const documentXml = (doc: Document): string => partsOf(writeDocx(doc).bytes)["word/document.xml"]!;
/** The columns of each table, in the order they are written. */
const grids = (xml: string): number[][] => [...xml.matchAll(/<w:tblGrid>(.*?)<\/w:tblGrid>/g)].map((m) => [...m[1]!.matchAll(/w:w="(\d+)"/g)].map((w) => Number(w[1])));
const cellWidths = (xml: string): number[] => [...xml.matchAll(/<w:tcW w:w="(\d+)" w:type="dxa"\/>/g)].map((m) => Number(m[1]));
const total = (widths: number[] | undefined): number => widths!.reduce((a, b) => a + b, 0);

const a4 = (columns?: { count: number; gapPx: number }): Builder => DocumentBuilder.create({ idSeed: "w" }).pageSetup({ pageSize: "A4", margins: { left: 96, right: 96 }, ...(columns ? { columns } : {}) });
const table = (doc: Document, i = 0): TableBlock => doc.blocks.filter((b): b is TableBlock => b.kind === "table")[i]!;
const width = (doc: Document): number => (doc.section.pageWidthPx - 192) * 15;
const near = (value: number, to: number): void => expect(Math.abs(value - to)).toBeLessThan(6);

describe("the width of a table", () => {
  it("is that of the text, of a column, or of the paper of its section", () => {
    const full = a4().table([["a", "b"]]).build();
    near(total(grids(documentXml(full))[0]), width(full));
    const columns = a4({ count: 2, gapPx: 48 }).table([["a", "b"]]).build();
    near(total(grids(documentXml(columns))[0]), (width(columns) - 48 * 15) / 2);
    const turned = a4().table([["a"]]).sectionBreak({ pageSize: "A4", orientation: "portrait" }).table([["b"]]).pageSetup({ orientation: "landscape" }).build();
    const [upright, wide] = grids(documentXml(turned));
    near(total(upright), (turned.section.pageHeightPx - 192) * 15);
    near(total(wide), width(turned));
  });

  it("is that of the column it begins in, where they differ", async () => {
    const doc = a4({ count: 2, gapPx: 24 }).table([["a"]]).columnBreak().paragraph("next").table([["b"]]).build();
    doc.section.columns!.cols = [{ widthPx: 180, spaceAfterPx: 24 }, { widthPx: 398, spaceAfterPx: 0 }];
    const xml = partsOf((await runExport(doc, "docx")).bytes)["word/document.xml"]!;
    expect(grids(xml).map(total)).toEqual([180 * 15, 398 * 15]);
  });

  it("is that inside the cell for a table in a table", () => {
    const doc = a4().table([["a", "b"]]).build();
    const inner = structuredClone(table(doc));
    inner.id = "inner";
    table(doc).colFractions = [0.25, 0.75];
    table(doc).rows[0]!.cells[1]!.blocks.push(inner);
    near(total(grids(documentXml(doc)).at(-1)), width(doc) * 0.75 - 14.4 * 15);
  });

  it("follows the paper in a header, also one that sections share", () => {
    const doc = a4().header((h) => h.table([["a"]])).paragraph("x").sectionBreak({ pageSize: "A4", orientation: "portrait" }).paragraph("y").pageSetup({ orientation: "landscape" }).build();
    const headers = Object.entries(partsOf(writeDocx(doc).bytes)).filter(([n]) => n.startsWith("word/header"));
    expect(headers.map(([, xml]) => Math.round(total(grids(xml)[0]) / 100))).toEqual([Math.round((doc.section.pageHeightPx - 192) * 0.15), Math.round(width(doc) / 100)]);
  });

  it("is a part of the text for a table that is to be narrower", () => {
    const doc = a4().table([["a", "b"]]).build();
    table(doc).preferredWidth = { type: "pct", value: 50 };
    near(total(grids(documentXml(doc))[0]), width(doc) / 2);
  });

  it("leaves a cell the padding it has here", () => {
    expect(documentXml(a4().table([["a"]]).build())).toContain('<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/>');
  });
});

describe("a table from a Word file", () => {
  const read = (grid: number[], cells: number[], pr = '<w:tblW w:w="0" w:type="auto"/>'): Document => {
    const parts = unzipSync(writeDocx(a4().paragraph("x").build()).bytes);
    const tbl = `<w:tbl><w:tblPr>${pr}</w:tblPr><w:tblGrid>${grid.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid><w:tr>${cells.map((w) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`).join("")}</w:tr></w:tbl>`;
    parts["word/document.xml"] = strToU8(strFromU8(parts["word/document.xml"]!).replace("<w:body>", `<w:body>${tbl}`));
    return runImport(zipSync(parts)).doc;
  };

  /** As the editor makes a table before it changes the width of it or its columns. */
  const FIXED = '<w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="fixed"/>';

  it("keeps its columns to the twip, and what the cells say", () => {
    const xml = documentXml(read([1501, 2003, 777], [1500, 2000, 780]));
    expect(grids(xml)).toEqual([[1501, 2003, 777]]);
    expect(cellWidths(xml)).toEqual([1500, 2000, 780]);
    // And once more from there.
    expect(grids(documentXml(runImport(writeDocx(read([1501, 2003, 777], [1501, 2003, 777])).bytes).doc))).toEqual([[1501, 2003, 777]]);
  });

  it("stays as wide when its columns change, and the cells follow", () => {
    const doc = read([3000, 3000], [3000, 3000], FIXED);
    table(doc).colFractions = [0.7, 0.3];
    const xml = documentXml(doc);
    expect(grids(xml)).toEqual([[4200, 1800]]);
    expect(cellWidths(xml)).toEqual([4200, 1800]);
  });

  it("fills other paper if it filled its own, and only then", () => {
    const turn = (doc: Document): Document => ({ ...doc, section: { ...doc.section, pageWidthPx: doc.section.pageHeightPx, pageHeightPx: doc.section.pageWidthPx } });
    const full = turn(read([4510, 4510], [4510, 4510]));
    expect(Math.abs(total(grids(documentXml(full))[0]) - width(full))).toBeLessThan(40);
    expect(grids(documentXml(turn(read([2000, 2000], [2000, 2000]))))).toEqual([[2000, 2000]]);
  });

  it("has the width it is given here", () => {
    const doc = read([2000, 2000], [2000, 2000], FIXED);
    table(doc).preferredWidth = { type: "px", value: 400 };
    expect(grids(documentXml(doc))).toEqual([[3000, 3000]]);
  });

  it("is as wide as in Word where its columns aren't those of its rows", () => {
    type Cell = [width: string | undefined, span?: number];
    const row = (cells: Cell[], left = ""): string => `<w:tr>${left && `<w:trPr>${left}</w:trPr>`}${cells.map(([w, span = 1]) => `<w:tc><w:tcPr>${w ? `<w:tcW w:w="${parseInt(w)}" w:type="${w.endsWith("%") ? "pct" : "dxa"}"/>` : ""}<w:gridSpan w:val="${span}"/></w:tcPr><w:p/></w:tc>`).join("")}</w:tr>`;
    const saved = (grid: number[], rows: string[], pr = FIXED): number[] | undefined => {
      const parts = unzipSync(writeDocx(a4().paragraph("x").build()).bytes);
      const columns = grid.length > 0 ? `<w:tblGrid>${grid.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>` : "";
      parts["word/document.xml"] = strToU8(strFromU8(parts["word/document.xml"]!).replace("<w:body>", `<w:body><w:tbl><w:tblPr>${pr}</w:tblPr>${columns}${rows.join("")}</w:tbl>`));
      return grids(documentXml(runImport(zipSync(parts)).doc))[0];
    };
    const three = row([["1200"], ["2400"], ["1800"]]);
    // None, too few, too many, and one that doesn't say how wide it is.
    for (const grid of [[], [1200, 2400], [1200, 2400, 1800, 1500], [1200, 0, 1800]]) expect(saved(grid, [three])).toEqual([1200, 2400, 1800]);
    // The widest cell of a column counts, a merged one for what the others leave of it.
    expect(saved([], [row([["1200"], ["2400"]]), row([["2400"], ["1200"]])])).toEqual([2400, 2400]);
    expect(saved([], [row([["3000", 2], ["1500"]]), row([["1000"], ["2000"], ["1500"]])])).toEqual([1000, 2000, 1500]);
    expect(saved([], [row([["3000", 2], ["1500"]]), row([[undefined], [undefined], [undefined]])])).toEqual([360, 2640, 1500]);
    // Parts of a table that says how wide it is.
    const six = '<w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/>';
    expect(saved([], [row([["1200"], ["1200"], ["2400"]])], six)).toEqual([1500, 1500, 3000]);
    expect(saved([], [row([["1000%"], ["1500%"], ["2500%"]])], six)).toEqual([1200, 1800, 3000]);
    // A row can't leave out what isn't there.
    expect(saved([1200, 1200, 1200], [row([["1200"], ["1200"], ["1200"]]), row([["1200"]], '<w:gridAfter w:val="5"/>')])).toEqual([1200, 1200, 1200]);
  });

  it("isn't trusted with nonsense", () => {
    const doc = read([2000, 2000], [2000, 2000]);
    for (const xml of ["<w:tblGrid", '<w:tblGrid w:w="9000"><w:gridCol w:w="-5"/><w:gridCol w:w="x"/></w:tblGrid>', 7 as unknown as string]) {
      table(doc).carried = { "w:tblGrid": xml };
      near(total(grids(documentXml(doc))[0]), width(doc));
    }
  });
});
