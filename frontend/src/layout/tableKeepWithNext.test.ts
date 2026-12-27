// "Keep with next" in table rows. The cases and their pages are what Word makes of them: the
// first paragraph of a row's first cell decides.
import "./test-canvas-setup";

import { describe, expect, it } from "vitest";
import type { Block, CharStyle, Document, Paragraph, ParaStyle, TableBlock, TableRow } from "@cw/shared";
import { createLayoutEngine } from "./engine";

const CHAR: CharStyle = { fontFamily: "Georgia, serif", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
const PARA: ParaStyle = { align: "left", lineHeight: 1, lineRule: "exact", lineHeightPx: 20, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const LINE = 20;

let n = 0;
const para = (text: string, keep = false, style: Partial<ParaStyle> = {}): Paragraph => ({ kind: "paragraph", id: `k${n++}`, revision: 0, runs: [{ text, style: CHAR }], style: { ...PARA, ...(keep ? { keepWithNext: true } : {}), ...style } });
const row = (cells: Paragraph[][], props?: TableRow["props"]): TableRow => ({ cells: cells.map((blocks) => ({ id: `k${n++}`, blocks })), ...(props ? { props } : {}) });
/** Rows of two cells: "K" is kept with the next, "." isn't. */
const rows = (kinds: string): TableRow[] => [...kinds].map((k, i) => row([[para(`R${i + 1}`, k === "K")], [para("b")]]));
const table = (r: TableRow[]): TableBlock => ({ kind: "table", id: `k${n++}`, revision: 0, colFractions: [0.5, 0.5], rows: r });
const lines = (count: number): Block[] => Array.from({ length: count }, (_, i) => para(`L${i}`));
const doc = (blocks: Block[], more: Partial<Document> = {}): Document => ({ section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks, ...more });

/** The page of every row and of the paragraphs that aren't filling: "R1=1 R2=2 AFTER=2". */
function pages(d: Document): string {
  const found: string[] = [];
  const names = new Map(d.blocks.map((b) => [b.id, b.kind === "paragraph" ? b.runs[0]!.text : ""]));
  for (const page of createLayoutEngine().layout(d).pages) {
    for (const b of page.blocks) {
      const name = names.get(b.blockId)!;
      if (b.table) b.table.rows.forEach((_, i) => found.push(`R${b.firstLineIndex + i + 1}=${page.index + 1}`));
      else if (name && !name.startsWith("L")) found.push(`${name}=${page.index + 1}`);
    }
  }
  return found.join(" ");
}
const rowHeight = ((): number => createLayoutEngine().layout(doc([table(rows("."))])).pages[0]!.blocks[0]!.table!.height)();
/** Filling that leaves room for `rowsLeft` rows (and `linesLeft` lines) but not for one more. */
const fill = (rowsLeft: number, linesLeft = 0): Block[] => {
  const used = 864 - rowsLeft * rowHeight - linesLeft * LINE;
  return [para("L", false, { spaceAfterPx: Math.floor(used - LINE - 5) })];
};

describe("rows kept with the next", () => {
  it("leave a row alone at the bottom of a page when nothing says otherwise", () => {
    expect(pages(doc([...fill(1), table(rows("..."))]))).toBe("R1=1 R2=2 R3=2");
  });

  it("move along with it", () => {
    expect(pages(doc([...fill(1), table(rows("K.."))]))).toBe("R1=2 R2=2 R3=2");
    expect(pages(doc([...fill(2), table(rows("KK."))]))).toBe("R1=2 R2=2 R3=2");
    expect(pages(doc([...fill(2), table(rows(".K.."))]))).toBe("R1=1 R2=2 R3=2 R4=2");
  });

  it("count by the first paragraph of the first cell", () => {
    const rest = rows("..");
    const first = (cells: Paragraph[][]): string => pages(doc([...fill(1, cells[0]!.length - 1), table([row(cells), ...rest])])).split(" ")[0]!;
    expect(first([[para("a")], [para("b", true)]])).toBe("R1=1");
    expect(first([[para("a"), para("a2", true)], [para("b")]])).toBe("R1=1");
    expect(first([[para("a", true), para("a2")], [para("b")]])).toBe("R1=2");
  });

  it("take a heading before the table along", () => {
    expect(pages(doc([...fill(1, 1), para("HEAD", true), table(rows("K.."))]))).toBe("HEAD=2 R1=2 R2=2 R3=2");
    expect(pages(doc([...fill(1, 1), para("HEAD", true), table(rows("..."))]))).toBe("HEAD=1 R1=1 R2=2 R3=2");
  });

  it("stay with the text after the table when they are its last", () => {
    expect(pages(doc([...fill(2), table(rows(".K")), para("AFTER")]))).toBe("R1=1 R2=2 AFTER=2");
    expect(pages(doc([...fill(2), table(rows("KK")), para("AFTER")]))).toBe("R1=2 R2=2 AFTER=2");
    expect(pages(doc([...fill(2), table(rows(".K")), para("AFTER", false, { pageBreakBefore: true })]))).toBe("R1=1 R2=1 AFTER=2");
    expect(pages(doc([...fill(2), table(rows(".K"))]))).toBe("R1=1 R2=1");
  });

  it("start on a new page and part there when no page can hold them", () => {
    const perPage = Math.floor(864 / rowHeight);
    for (const kinds of ["K".repeat(100), "K".repeat(100) + "."]) {
      const found = pages(doc([...lines(5), table(rows(kinds)), para("AFTER")])).split(" ");
      expect(found[0]).toBe("R1=2");
      expect(found.filter((f) => f.endsWith("=2")).length).toBeGreaterThanOrEqual(perPage - 1);
      expect(found.filter((f) => f.startsWith("R")).map((f) => f.split("=")[0])).toEqual([...kinds].map((_, i) => `R${i + 1}`));
    }
  });

  it("work with a repeated header, its height counted on the next page", () => {
    const r = rows("K" + ".K".repeat(40) + ".");
    r[0]!.props = { repeatHeader: true };
    const tree = createLayoutEngine().layout(doc([...lines(3), table(r)]));
    expect(tree.pages.length).toBeGreaterThan(1);
    const data = tree.pages.map((p) => p.blocks.filter((b) => b.table).at(-1)!);
    expect(data.flatMap((b) => b.table!.rows).length).toBe(r.length);
    for (const b of data.slice(0, -1)) {
      const last = r[b.firstLineIndex + b.table!.rows.length - 1]!;
      expect((last.cells[0]!.blocks[0] as Paragraph).style.keepWithNext).toBeUndefined();
    }
    for (const p of tree.pages) for (const b of p.blocks) if (b.table) expect(b.y + b.table.height).toBeLessThanOrEqual(960);
  });

  it("don't bring a note to a page that its row has left", () => {
    const noted = rows("K..");
    (noted[0]!.cells[1]!.blocks[0] as Paragraph).runs.push({ text: "1", style: { ...CHAR, footnoteRef: "n" } });
    const d = doc([...fill(2), table(noted)], { footnotes: { n: [para("a note")] } });
    const tree = createLayoutEngine().layout(d);
    expect(pages(d)).toMatch(/^R1=2 R2=2 R3=2/);
    expect(tree.pages[0]!.footnoteRuleY).toBeUndefined();
    expect(tree.pages[1]!.footnoteRuleY).toBeDefined();
  });
});
