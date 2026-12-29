// Minor & advanced table properties (issue #61) must survive a full .docx
// round-trip and be parsed from hand-written tblPr/tcPr blocks. Covers the
// table-level props (w:tblInd, w:bidiVisual, w:tblOverlap, w:tblCaption,
// w:tblDescription) and the cell-level props (w:textDirection, w:noWrap,
// w:tcFitText, w:hideMark). The importer is the oracle: a model → writeDocx →
// re-import that drops any of these would surface here.
import { beforeAll, describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import type { Block, CharStyle, Document, Paragraph, SectionProps, TableBlock, TableCell } from "@cw/shared";
import { CUT_AS_IN_WORD } from "@cw/shared";
import { runImport } from "../../import/docx/pipeline";
import { simpleDocx } from "../../import/docx/fixture";
import { createLayoutEngine } from "../../layout/engine";
import { runExport } from "../pipeline";
import { installMeasureHost } from "../shared/measureHost";
import { writeDocx } from "./writeDocx";

beforeAll(() => installMeasureHost());

const CHAR: CharStyle = { fontFamily: "Georgia, serif", fontSizePx: 14, bold: false, italic: false, underline: false, strikethrough: false, color: "#202124" };
const PARA = { align: "left" as const, lineHeight: 1.5, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const SECTION: SectionProps = { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } };

let n = 0;
const cellPara = (text: string): Paragraph => ({ kind: "paragraph", id: `p${n++}`, revision: 0, runs: [{ text, style: { ...CHAR } }], style: { ...PARA } });
const cell = (text: string, extra: Partial<TableCell> = {}): TableCell => ({ id: `c${n++}`, blocks: [cellPara(text)], ...extra });

const mkTable = (): TableBlock => ({
  kind: "table", id: "T1", revision: 0,
  colFractions: [0.5, 0.5],
  indentPx: 36,
  bidiVisual: true,
  overlap: "never",
  caption: "Leaderboard",
  description: "Alt text for the table.",
  rows: [
    { cells: [
      cell("a", { textDirection: "tbRl", noWrap: true }),
      cell("b", { fitText: true, hideMark: true }),
    ] },
  ],
});

const roundTrip = (doc: Document): Document => runImport(writeDocx(doc).bytes).doc;
const exportedXml = (doc: Document): string => strFromU8(unzipSync(writeDocx(doc).bytes)["word/document.xml"]!);
const tableOf = (d: Document): TableBlock => d.blocks.find((b): b is TableBlock => b.kind === "table")!;

// A minimal .docx whose single table carries the new tblPr + tcPr properties.
const importPropsDocx = (): Document => {
  const tblPr =
    `<w:tblPr><w:tblOverlap w:val="never"/><w:bidiVisual/>` +
    `<w:tblInd w:w="720" w:type="dxa"/><w:tblCaption w:val="Cap"/>` +
    `<w:tblDescription w:val="Desc"/></w:tblPr>`;
  const tc1 = `<w:tc><w:tcPr><w:noWrap/><w:textDirection w:val="tbRl"/></w:tcPr><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc>`;
  const tc2 = `<w:tc><w:tcPr><w:tcFitText/><w:hideMark/></w:tcPr><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc>`;
  const body = `<w:tbl>${tblPr}<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>` +
    `<w:tr>${tc1}${tc2}</w:tr></w:tbl>`;
  return runImport(simpleDocx(body)).doc;
};

describe("minor & advanced table properties — issue #61", () => {
  it("parses tblPr table-level props (tblInd/bidiVisual/tblOverlap/caption/description)", () => {
    const t = tableOf(importPropsDocx());
    // 720 twips = 0.5in = 48px @96dpi. The text is there, and the edge half a point before it.
    expect(t.indentPx).toBeCloseTo(47.33, 1);
    expect(t.bidiVisual).toBe(true);
    expect(t.overlap).toBe("never");
    expect(t.caption).toBe("Cap");
    expect(t.description).toBe("Desc");
  });

  it("parses tcPr cell-level props (textDirection/noWrap/fitText/hideMark)", () => {
    const t = tableOf(importPropsDocx());
    expect(t.rows[0]!.cells[0]!.textDirection).toBe("tbRl");
    expect(t.rows[0]!.cells[0]!.noWrap).toBe(true);
    expect(t.rows[0]!.cells[1]!.fitText).toBe(true);
    expect(t.rows[0]!.cells[1]!.hideMark).toBe(true);
  });

  it("emits the table-level props in CT_TblPrBase child order", () => {
    const xml = exportedXml({ section: SECTION, blocks: [mkTable()] });
    expect(xml).toContain('<w:tblOverlap w:val="never"/>');
    expect(xml).toContain("<w:bidiVisual/>");
    // 540 and the margin of the first cell: a file without a compatibility mode is one of Word 2007,
    // where the indent is that of the text.
    expect(xml).toContain('<w:tblInd w:w="648" w:type="dxa"/>');
    expect(xml).toContain('<w:tblCaption w:val="Leaderboard"/>');
    expect(xml).toContain('<w:tblDescription w:val="Alt text for the table."/>');
    // w:tblOverlap + w:bidiVisual precede w:tblW; w:tblInd precedes w:tblLayout;
    // caption/description are the final tblPr children.
    const pr = xml.slice(xml.indexOf("<w:tblPr>"), xml.indexOf("</w:tblPr>"));
    expect(pr.indexOf("<w:bidiVisual/>")).toBeLessThan(pr.indexOf("<w:tblLayout"));
    expect(pr.indexOf("<w:tblInd")).toBeLessThan(pr.indexOf("<w:tblLayout"));
    expect(pr.indexOf("<w:tblCaption")).toBeGreaterThan(pr.indexOf("<w:tblLayout"));
  });

  it("emits the cell-level props and keeps them out of an unmarked cell", () => {
    const xml = exportedXml({ section: SECTION, blocks: [mkTable()] });
    expect(xml).toContain('<w:textDirection w:val="tbRl"/>');
    expect(xml).toContain("<w:noWrap/>");
    expect(xml).toContain("<w:tcFitText/>");
    expect(xml).toContain("<w:hideMark/>");
  });

  it("preserves every property through a full export → re-import round-trip", () => {
    const out = roundTrip({ section: SECTION, blocks: [mkTable()] });
    const t = tableOf(out);
    expect(t.indentPx).toBeCloseTo(36, 0);
    expect(t.bidiVisual).toBe(true);
    expect(t.overlap).toBe("never");
    expect(t.caption).toBe("Leaderboard");
    expect(t.description).toBe("Alt text for the table.");
    expect(t.rows[0]!.cells[0]!.textDirection).toBe("tbRl");
    expect(t.rows[0]!.cells[0]!.noWrap).toBe(true);
    expect(t.rows[0]!.cells[1]!.fitText).toBe(true);
    expect(t.rows[0]!.cells[1]!.hideMark).toBe(true);
    // Per-cell isolation: a flag set on one cell must not bleed onto its sibling.
    expect(t.rows[0]!.cells[0]!.fitText).toBeUndefined();
    expect(t.rows[0]!.cells[0]!.hideMark).toBeUndefined();
    expect(t.rows[0]!.cells[1]!.textDirection).toBeUndefined();
    expect(t.rows[0]!.cells[1]!.noWrap).toBeUndefined();
  });

  it("gives rows with vertical text room in Word, unless they have a height or came from a Word file", () => {
    const heights = (rows: TableBlock["rows"]): string[] =>
      exportedXml({ section: SECTION, blocks: [{ ...mkTable(), rows }] }).split("<w:tr>").slice(1).map((r) => /<w:trHeight [^>]*>/.exec(r)?.[0] ?? "none");
    const two = (value: number): string => `<w:trHeight w:val="${value}" w:hRule="atLeast"/>`;
    const turned = { cells: [cell("a", { textDirection: "btLr" }), cell("b")] };
    expect(heights([turned, { cells: [cell("c"), cell("d")] }])).toEqual([two(1134), "none"]);
    expect(heights([{ cells: [cell("a", { textDirection: "tbRl", rowSpan: 2 }), cell("b")] }, { cells: [cell("c")] }])).toEqual([two(567), two(567)]);
    expect(heights([{ ...turned, props: { height: { value: 20, rule: "atLeast" } } }])).toEqual([two(300)]);
    expect(heights([{ ...turned, props: { carried: { [CUT_AS_IN_WORD]: "" } } }])).toEqual(["none"]);
  });

  it.each(["autofitContents", "autofitWindow"] as const)("shows all lines of a long vertical text after opening the file again, also in a merged cell (%s)", async (widthMode) => {
    const hidden = (doc: Document): number[] => {
      const cells = createLayoutEngine().layout(doc).pages.flatMap((p) => p.blocks).flatMap((b) => b.table?.rows.flatMap((r) => r.cells) ?? []).filter((c) => c.rotation);
      return cells.map((c) => c.blocks.flatMap((b) => b.lines.map((l) => b.y + l.y + l.height)).filter((end) => end > c.contentClip!.width + 0.5).length);
    };
    for (const words of [10, 30, 60, 100]) for (const rowSpan of [1, 2]) {
      const long = cell("word ".repeat(words).trim(), { textDirection: "btLr", ...(rowSpan > 1 ? { rowSpan } : {}) });
      const doc: Document = { section: SECTION, blocks: [{ kind: "table", id: "T1", revision: 0, widthMode, rows: [{ cells: [long, cell("alpha")] }, { cells: rowSpan > 1 ? [cell("beta")] : [cell("beta"), cell("gamma")] }] }] };
      expect([words, rowSpan, hidden(doc)]).toEqual([words, rowSpan, [0]]);
      const { bytes } = await runExport(doc, "docx");
      const again = runImport(bytes).doc;
      expect([words, rowSpan, hidden(again)]).toEqual([words, rowSpan, [0]]);
      // Word gives the column the width of one line, whatever the text needs, unless the cell says how wide it is.
      const widthOf = (d: Document): number => createLayoutEngine().layout(d).pages[0]!.blocks[0]!.table!.rows[0]!.cells[0]!.width;
      expect(Math.abs(widthOf(again) - widthOf(doc))).toBeLessThan(0.2);
      const said = /<w:tcW w:w="(\d+)" w:type="(\w+)"\/>/.exec(strFromU8(unzipSync(bytes)["word/document.xml"]!));
      const lines = createLayoutEngine().layout(doc).pages[0]!.blocks[0]!.table!.rows[0]!.cells[0]!.blocks[0]!.lines.length;
      if (lines > 1) expect([said?.[2], Math.abs(Number(said?.[1]) - (widthMode === "autofitWindow" ? (widthOf(doc) / 624) * 5000 : widthOf(doc) * 15)) < 1]).toEqual([widthMode === "autofitWindow" ? "pct" : "dxa", true]);
      else expect(said).toBeNull();
    }
  });

  it.each(["fixed", "autofitContents", "autofitWindow"] as const)("goes on making room for vertical text after the file was saved and opened, as often as that may be (%s)", async (widthMode) => {
    const shown = (doc: Document): { hidden: number; width: number }[] =>
      createLayoutEngine().layout(doc).pages.flatMap((p) => p.blocks).flatMap((b) => b.table?.rows.flatMap((r) => r.cells) ?? []).filter((c) => c.rotation)
        .map((c) => ({ width: Math.round(c.width), hidden: c.blocks.flatMap((b) => b.lines.map((l) => b.y + l.y + l.height)).filter((end) => end > c.contentClip!.width + 0.5).length }));
    const label = (words: number): TableCell => cell("word ".repeat(words).trim(), { textDirection: "btLr" });
    const low = { height: { value: 20, rule: "atLeast" as const } };
    const first: Document = { section: SECTION, blocks: [{ kind: "table", id: "T1", revision: 0, widthMode, rows: [{ cells: [label(30), cell("a")] }, { props: low, cells: [label(5), cell("b")] }, { props: low, cells: [cell("c"), cell("d")] }] }] };
    let doc = first;
    for (let round = 0; round < 3; round++) doc = runImport((await runExport(doc, "docx")).bytes).doc;
    const rows = (d: Document): TableBlock["rows"] => d.blocks.find((b): b is TableBlock => b.kind === "table")!.rows;
    expect(rows(doc).map((r) => [r.props?.height, r.cells[0]!.preferredWidth])).toEqual(rows(first).map((r) => [r.props?.height, undefined]));
    expect(doc.carried?.["w:docVars"]).toBeUndefined();
    const typed = (d: Document): Document => ({ ...d, blocks: d.blocks.map((b) => (b.kind === "table" ? { ...b, rows: b.rows.map((r) => (r.cells[0]!.textDirection ? { ...r, cells: [{ ...r.cells[0]!, blocks: label(300).blocks.map((x) => ({ ...x, id: r.cells[0]!.id, runs: (x as Paragraph).runs.map((y) => ({ ...y, style: (r.cells[0]!.blocks[0] as Paragraph).runs[0]!.style })) }) as Block) }, r.cells[1]!] } : r)) } : b)) });
    expect(shown(doc)).toEqual(shown(first));
    const [now, then] = [shown(typed(doc)), shown(typed(first))];
    expect(now).toEqual(then);
  });

  it("leaves a height and a width of vertical text to who has chosen them in Word since", async () => {
    const doc: Document = { section: SECTION, blocks: [{ kind: "table", id: "T1", revision: 0, widthMode: "autofitContents", rows: [{ cells: [cell("word ".repeat(30).trim(), { textDirection: "btLr" }), cell("a")] }] }] };
    const files = unzipSync((await runExport(doc, "docx")).bytes);
    const changed = strFromU8(files["word/document.xml"]!).replace(/(<w:trHeight w:val=")\d+/, "$14000").replace(/(<w:tcW w:w=")\d+/, "$11500");
    const [row] = (runImport(zipSync({ ...files, "word/document.xml": strToU8(changed) })).doc.blocks[0] as TableBlock).rows;
    expect([row!.props?.height?.value, row!.cells[0]!.preferredWidth, row!.props?.carried?.[CUT_AS_IN_WORD]]).toEqual([266.67, { type: "abs", px: 100 }, ""]);
  });

  describe("a row that only has room for its vertical text", () => {
    const low = { height: { value: 20, rule: "atLeast" as const } };
    const label = (text: string): TableBlock["rows"][number] => ({ cells: [cell(`${text} label of several words`, { textDirection: "btLr" }), cell(`${text}, beside it`)] });
    const three: Document = { section: SECTION, blocks: [{ kind: "table", id: "T1", revision: 0, colFractions: [0.2, 0.8], rows: [label("a"), { ...label("b"), props: low }, label("c")] }, cellPara("")] };
    /** The rows of all tables, once `edit` changed the file: "ours", "ours 20" where the author said 20, or "chosen". */
    const after = async (edit: (rows: string[], table: string) => string, doc = three, settings = (xml: string): string => xml): Promise<string[]> => {
      const files = unzipSync((await runExport(doc, "docx")).bytes);
      const xml = strFromU8(files["word/document.xml"]!);
      const table = /<w:tbl>.*<\/w:tbl>/s.exec(xml)![0];
      const changed = xml.replace(table, () => edit(table.match(/<w:tr>.*?<\/w:tr>/gs)!, table));
      const again = runImport(zipSync({ ...files, "word/document.xml": strToU8(changed), "word/settings.xml": strToU8(settings(strFromU8(files["word/settings.xml"]!))) })).doc;
      const written = [...changed.matchAll(/<w:trHeight w:val="(\d+)"/g)].map((m) => Number(m[1]));
      return again.blocks.flatMap((b) => (b.kind === "table" ? b.rows : [])).map(({ props }, i) => {
        if (props?.carried?.[CUT_AS_IN_WORD] === undefined) return `ours ${props?.height?.value ?? ""}`.trim();
        expect(props.height!.value * 15).toBeCloseTo(written[i]!, 0);
        return "chosen";
      });
    };
    const withRows = (order: (rows: string[]) => string[]) => (rows: string[], table: string): string => table.replace(rows.join(""), () => order(rows).join(""));
    const chosen = "chosen";

    it("is known again in a file that nobody changed", async () => {
      const same = (_: string[], table: string): string => {
        expect(table.match(/<w:trHeight w:val="1134"/g)).toHaveLength(2); // 2 cm, which somebody may choose too
        return table;
      };
      expect(await after(same)).toEqual(["ours", "ours 20", "ours"]);
    });
    it("is not one in which somebody chose the same height in Word", async () => {
      const own = (table: string): string => table.replace(/<w:t( [^>]*)?>[abc]/g, (all) => `${all} own`);
      expect(await after((_, table) => `${table}<w:p/>${own(table)}`)).toEqual(["ours", "ours 20", "ours", chosen, chosen, chosen]);
      expect(await after((_, table) => `${own(table)}<w:p/>${table}`)).toEqual(Array(6).fill(chosen));
      expect(await after(withRows(([a, b, c]) => [a!, own(b!), c!]))).toEqual(["ours", chosen, "ours"]);
    });
    it("is not taken for one after rows were moved, added or deleted in Word", async () => {
      expect(await after(withRows(([a, b, c]) => [c!, b!, a!]))).toEqual([chosen, "ours 20", chosen]);
      expect(await after(withRows(([a, b, c]) => [a!, b!, b!, c!]))).toEqual(Array(4).fill(chosen));
      expect(await after(withRows(([a, , c]) => [a!, c!]))).toEqual([chosen, chosen]);
    });
    it("is known again in a table in a table, and in a header", async () => {
      const inner: TableBlock = { ...(three.blocks[0] as TableBlock), id: "T2" };
      const outer: TableBlock = { kind: "table", id: "T1", revision: 0, rows: [{ cells: [{ ...cell("x"), blocks: [inner, cellPara("")] }, cell("y")] }, label("z")] };
      const doc: Document = { section: { ...SECTION, header: [{ ...inner, id: "T3" }, cellPara("")] }, blocks: [outer, cellPara(""), { ...inner, id: "T4" }, cellPara("")] };
      const again = runImport((await runExport(doc, "docx")).bytes).doc;
      const heights = (blocks: Block[]): unknown[] => blocks.flatMap((b) => (b.kind === "table" ? b.rows.map((r) => [r.props?.height?.value, r.props?.carried, r.cells.flatMap((c) => heights(c.blocks))]) : []));
      expect([heights(again.blocks), heights(again.section.header!)]).toEqual([heights(doc.blocks), heights(doc.section.header!)]);
    });
    it("is the author's where our note says what can't be", async () => {
      const said = (from: RegExp, to: string) => (xml: string): string => {
        expect(xml).toMatch(from);
        return xml.replace(from, to);
      };
      const same = (_: string[], table: string): string => table;
      for (const own of ["31681", "1e3", "-300", "0x10", "", "300=300"]) expect(await after(same, three, said(/=300/, `=${own}`))).toEqual(["ours", chosen, "ours"]);
      expect(await after(same, three, said(/=300/, "=31680"))).toEqual(["ours", "ours 2112", "ours"]);
      const high = (_: string[], table: string): string => table.replace(/<w:trHeight w:val="1134"/, '<w:trHeight w:val="40000"');
      expect(await after(high, three, said(/1134/, "40000"))).toEqual([chosen, "ours 20", "ours"]);
    });
    it("has a cell whose width is only ours, beside one that somebody made as wide", async () => {
      const doc: Document = { section: SECTION, blocks: [{ kind: "table", id: "T1", revision: 0, widthMode: "autofitContents", rows: [{ cells: [cell("word ".repeat(30).trim(), { textDirection: "btLr" }), cell("short", { textDirection: "btLr" }), cell("a")] }] }] };
      const files = unzipSync((await runExport(doc, "docx")).bytes);
      const xml = strFromU8(files["word/document.xml"]!);
      const [width, ...more] = xml.match(/<w:tcW [^>]*>/g)!;
      expect(more).toEqual([]);
      let nth = 0;
      const changed = xml.replace(/<w:textDirection /g, (all) => (++nth === 2 ? width + all : all));
      const [row] = (runImport(zipSync({ ...files, "word/document.xml": strToU8(changed) })).doc.blocks[0] as TableBlock).rows;
      expect(row!.cells.map((c) => c.preferredWidth !== undefined)).toEqual([false, true, false]);
    });
  });

  it("leaves a column of vertical text as Word has it where the author said how high or how wide it is", async () => {
    const table = (props: object, own: Partial<TableCell>): Document => ({ section: SECTION, blocks: [{ kind: "table", id: "T1", revision: 0, widthMode: "autofitContents", rows: [{ ...props, cells: [cell("word ".repeat(40).trim(), { textDirection: "btLr", ...own }), cell("alpha")] }] }] });
    const widths = async (doc: Document): Promise<string[]> => strFromU8(unzipSync((await runExport(doc, "docx")).bytes)["word/document.xml"]!).match(/<w:tcW [^>]*>/g) ?? [];
    expect(await widths(table({ props: { height: { value: 100, rule: "exact" } } }, {}))).toEqual([]);
    expect(await widths(table({}, { preferredWidth: { type: "abs", px: 200 } }))).toEqual(['<w:tcW w:w="3000" w:type="dxa"/>']);
  });

  it("saves such rows as high as they are on the page, in cells, merged and with a height that is too low", async () => {
    const label = (rowSpan = 1): TableCell => cell("A longer label that takes several lines", { textDirection: "btLr", ...(rowSpan > 1 ? { rowSpan } : {}) });
    const narrow = (id: string, rows: TableBlock["rows"]): TableBlock => ({ kind: "table", id, revision: 0, colFractions: [0.08, 0.92], rows });
    const low = { height: { value: 20, rule: "atLeast" as const } };
    const inner = narrow("inner", [{ cells: [label(), cell("b")] }]);
    const doc: Document = { section: SECTION, blocks: [narrow("T1", [{ cells: [label(), { ...cell("a"), blocks: [inner, cellPara("")] }] }]), cellPara(""), narrow("T2", [{ cells: [label(2), cell("b")], props: low }, { cells: [cell("c")] }])] };
    const xml = strFromU8(unzipSync((await runExport(doc, "docx")).bytes)["word/document.xml"]!);
    const [outer, nested, first, last, ...more] = [...xml.matchAll(/<w:trHeight w:val="(\d+)" w:hRule="atLeast"\/>/g)].map((m) => Number(m[1]));
    expect(more).toEqual([]);
    expect(nested).toBeGreaterThan(2000);
    expect(outer).toBeGreaterThanOrEqual(nested!);
    expect(first! + last!).toBeGreaterThan(2000);
  });

  it("breaks vertical text in the saved file as on the page, whatever its size", async () => {
    const lines = (doc: Document): number[] =>
      createLayoutEngine().layout(doc).pages.flatMap((p) => p.blocks).flatMap((b) => b.table?.rows ?? []).flatMap((r) => r.cells).filter((c) => c.rotation).map((c) => c.blocks[0]!.lines.length);
    const label = (fontSizePx: number): TableCell => ({ id: `c${n++}`, textDirection: "btLr", blocks: [{ ...cellPara(""), runs: [{ text: "A longer label that takes several lines", style: { ...CHAR, fontSizePx } }] }] });
    const sizes = Array.from({ length: 21 }, (_, i) => ((16 + i) / 2 / 72) * 96); // half points, as in a file
    const blocks = sizes.flatMap((px): Document["blocks"] => [{ kind: "table", id: `T${px}`, revision: 0, colFractions: [0.08, 0.92], rows: [{ cells: [label(px), cell("b")] }] }, cellPara("")]);
    const doc: Document = { section: SECTION, blocks };
    expect(lines(roundTrip(doc))).not.toEqual(lines(doc)); // 2 cm, without a layout
    expect(lines(runImport((await runExport(doc, "docx")).bytes).doc)).toEqual(lines(doc));
  });
});
