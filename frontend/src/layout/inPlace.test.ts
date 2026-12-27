// @vitest-environment node
// No line of a document stands outside its page or its cell, where nobody would see it.
import { readFileSync } from "node:fs";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type Block, type Document, type Paragraph, type TableBlock, type TableCell } from "@cw/shared";
import { beforeAll, expect, it } from "vitest";
import { installMeasureHost } from "../export/shared/measureHost";
import { simpleDocx } from "../import/docx/fixture";
import { runImport } from "../import/docx/pipeline";
import { sampleDoc } from "../model/sampleDoc";
import { createLayoutEngine } from "./engine";
import type { PlacedBlock, PlacedTableCell } from "./layoutTree";

beforeAll(() => installMeasureHost());

/** The lines that lie outside, with what is wrong. A line may be cut off below in a row of a set height. */
function strayLines(doc: Document): string[] {
  const out: string[] = [];
  for (const page of createLayoutEngine().layout(doc).pages) {
    const look = (blocks: PlacedBlock[], cell?: PlacedTableCell): void => {
      for (const b of blocks) {
        for (const row of b.table?.rows ?? []) for (const c of row.cells) look(c.blocks, c);
        for (const l of b.lines) {
          const seen = l.fragments.filter((f) => f.text.trim() !== "");
          if (seen.length === 0) continue;
          let [x0, x1] = [b.x + seen[0]!.x, b.x + Math.max(...seen.map((f) => f.x + f.width))];
          let [y0, y1] = [b.y + l.y, b.y + l.y + l.height];
          if (cell?.rotation) {
            const { angle, originX, originY } = cell.rotation;
            const down = Math.sign(angle);
            [x0, x1, y0, y1] = [originX - down * (down > 0 ? y1 : y0), originX - down * (down > 0 ? y0 : y1), originY + down * (down > 0 ? x0 : x1), originY + down * (down > 0 ? x1 : x0)];
          }
          const within = (c: { x: number; y: number; width: number; height: number }, off: number): boolean => x0 >= c.x - off && x1 <= c.x + c.width + off && y0 >= c.y - off && y1 <= c.y + c.height + off;
          const text = `page ${page.index}: ${seen.map((f) => f.text).join("").slice(0, 40)}`;
          if (x0 < -1 || x1 > page.widthPx + 1 || y0 < -1 || y1 > page.heightPx + 1) out.push(`${text}: off the page at ${Math.round(x0)}, ${Math.round(y0)}`);
          else if (cell && (x1 < cell.x || x0 > cell.x + cell.width || y1 < cell.y || y0 > cell.y + cell.height)) out.push(`${text}: outside its cell`);
          else if (cell?.contentClip && !within(cell.contentClip, cell.rotation ? 1 : 0.5)) out.push(`${text}: clipped away`);
          else if (cell?.rotation && (y0 < cell.y - 1 || y1 > cell.y + cell.height + 1)) out.push(`${text}: longer than its cell`);
        }
      }
    };
    for (const blocks of [page.header, page.blocks, page.footer]) if (blocks) look(blocks);
  }
  return out;
}

const vertical = (): Document => {
  const p = (text: string, pPr = ""): string => `<w:p><w:pPr>${pPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const rows = ["btLr", "tbRl", "tbRlV", "tbLrV"].flatMap((dir) =>
    ["left", "center", "right", "both"].flatMap((jc) =>
      ["", `<w:trHeight w:val="1500"/>`, `<w:trHeight w:val="1500" w:hRule="exact"/>`].flatMap((height) =>
        ["Label", "A longer label that takes several lines"].map(
          (text) => `<w:tr><w:trPr>${height}</w:trPr><w:tc><w:tcPr><w:textDirection w:val="${dir}"/><w:vAlign w:val="center"/></w:tcPr>${p(text, `<w:jc w:val="${jc}"/>`)}</w:tc><w:tc>${p("one")}${p("two")}</w:tc></w:tr>`,
        ),
      ),
    ),
  );
  return runImport(simpleDocx(`<w:tbl><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="4000"/></w:tblGrid>${rows.join("")}</w:tbl>`)).doc;
};
/** Tables in every header and footer, one with vertical text and one in a cell, or in the columns of a text. */
const tables = (where: "bands" | "columns") => (): Document => {
  let n = 0;
  const p = (text: string): Paragraph => ({ kind: "paragraph", id: `p${n++}`, revision: 0, runs: [{ text, style: { ...DEFAULT_CHAR_STYLE } }], style: { ...DEFAULT_PARA_STYLE } });
  const cell = (blocks: Block[], more: Partial<TableCell> = {}): TableCell => ({ id: `c${n++}`, blocks, ...more });
  const table = (rows: TableCell[][]): TableBlock => ({ kind: "table", id: `t${n++}`, revision: 0, colFractions: [0.2, 0.8], rows: rows.map((cells) => ({ cells })) });
  const band = (name: string): Block[] => [
    table([[cell([p(`${name} 1`)]), cell([p("one"), table([[cell([p("in")]), cell([p("a cell")])]]), p("two")], { vAlign: "bottom" })], [cell([p(`${name} 2`)], { textDirection: "btLr" }), cell([p("beside")], { vAlign: "center" })], [cell([p(`${name} 3`)], { textDirection: "tbRl" }), cell([table([[cell([p("up")], { textDirection: "btLr" }), cell([p("in a cell")])]]), p("")])]]),
    p(`after ${name}`),
  ];
  if (where === "columns") {
    const long = table([1, 2, 3].map((i) => [cell([p(`row ${i}`)], { textDirection: "btLr" }), cell(Array.from({ length: 30 }, (_, k) => p(`line ${k}`)))]));
    const section = { pageWidthPx: 816, pageHeightPx: 700, marginPx: { top: 96, right: 96, bottom: 96, left: 96 }, columns: { count: 2, gapPx: 40 } };
    return { section, blocks: [...band("first"), long, ...band("second"), { ...p("ends here"), style: { ...DEFAULT_PARA_STYLE, sectionBreak: { type: "continuous", props: {} } } }, ...band("third"), ...band("fourth")] } as Document;
  }
  const section = { pageWidthPx: 816, pageHeightPx: 1400, marginPx: { top: 96, right: 96, bottom: 96, left: 96 }, header: band("header"), footer: band("footer"), headerFirst: band("first header"), footerFirst: band("first footer"), headerEven: band("even header"), footerEven: band("even footer") };
  const next = (): Paragraph => ({ ...p("text"), style: { ...DEFAULT_PARA_STYLE, pageBreakBefore: true } });
  return { section, blocks: [p("text"), next(), next()] } as Document;
};
const file = (name: string): Document => runImport(new Uint8Array(readFileSync(new URL(`../import/docx/__fixtures__/${name}.docx`, import.meta.url)))).doc;

it.each<[string, () => Document]>([
  ["the sample document", sampleDoc],
  ["a Word file", () => file("real-word-basic")],
  ["a Word file with chapters", () => file("real-word-chapter-headers")],
  ["vertical text in cells, however it is aligned", vertical],
  ["tables in headers and footers", tables("bands")],
  ["tables in columns and over pages", tables("columns")],
])("%s has every line in its place", (_, doc) => {
  expect(strayLines(doc())).toEqual([]);
}, 30_000);
