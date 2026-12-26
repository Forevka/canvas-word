// @vitest-environment node
// How wide the columns of a table with AutoFit are. The widths in pt are those of tables that Word
// printed (Word for Microsoft 365), on a page with room for 468 pt.
import { beforeAll, describe, expect, it } from "vitest";
import type { CharStyle, Document, ParaStyle, TableBlock, TableCell } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import { installMeasureHost } from "../export/shared/measureHost";

beforeAll(() => installMeasureHost());

const PX = 96 / 72;
const n = (pt: number): string => "n".repeat(pt / 6); // Times New Roman at 12 pt
const MID = "a few words here";
const LONG = "some more words that need quite a lot of room in their column to stand on one line and wrap ".repeat(2);
type Width = number | `${number}%` | undefined;

function placed(cells: [width: Width, ...runs: string[]][], more: Partial<TableBlock> = {}, para: Partial<ParaStyle> = {}, look: Partial<CharStyle> = {}) {
  const row = cells.map(([width, ...texts], i): TableCell => ({
    id: `c${i}`,
    margin: { top: 0, bottom: 0, left: 5.4 * PX, right: 5.4 * PX },
    ...(width === undefined ? {} : { preferredWidth: typeof width === "number" ? { px: width * PX, type: "abs" } : { px: parseFloat(width) / 100, type: "pct" } }),
    blocks: [{ kind: "paragraph", id: `p${i}`, revision: 0, style: { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0, ...para }, runs: texts.map((text, k) => ({ text, style: { fontFamily: "Times New Roman", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: `#00000${k}`, ...look } })) }],
  }));
  const table: TableBlock = { kind: "table", id: "t", revision: 0, colFractions: cells.map(() => 1 / cells.length), rows: [{ cells: row }], widthMode: "autofitContents", ...more };
  const doc: Document = { section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks: [table], compatSettings: [{ name: "compatibilityMode", uri: "", val: "14" }] };
  return createLayoutEngine().layout(doc).pages[0]!.blocks[0]!.table!;
}
const columns = (...of: Parameters<typeof placed>): number[] => placed(...of).colWidths.map((w) => w / PX);
/** Within half a point: Word's lines are measured from its PDF. */
const like = (got: number[], word: number[]): void => {
  expect(got).toHaveLength(word.length);
  got.forEach((w, i) => expect(Math.abs(w - word[i]!), `column ${i + 1}: ${w.toFixed(1)}, in Word ${word[i]}`).toBeLessThan(0.75));
};
const WHOLE: Partial<TableBlock> = { widthMode: "autofitWindow", preferredWidth: { type: "pct", value: 100 } };

describe("a column with AutoFit", () => {
  it("is never narrower than its longest word", () => {
    like(columns([["5%", `L ${n(60)}`], ["95%", "R"]]), [70.8, 408]); // of 478.8, with the margins outside
    like(columns([["50%", `L4 ${n(300)}`], ["50%", "R4"]]), [310.8, 168]);
    like(columns([["50%", `L7 ${n(300)}`], ["50%", "R7"]], WHOLE), [310.8, 168]);
    like(columns([[100, `L5 ${n(300)}`], [100, "R5"]]), [310.8, 100]);
  });

  it("goes by what a line may end in: a hyphen, no slash and no non-breaking space", () => {
    const first = (text: string, para: Partial<ParaStyle> = {}): number[] => columns([["5%", text], ["95%", "R"]], {}, para).slice(0, 1);
    like(first("nnnnnnnn-nnnnnnnnnnnn-nnn"), [86.8]);
    like(first("nnnn/nnnnnnnnnnnn/nnn.nnnnn?n=nnnn"), [206.7]);
    like(first("nnnn\u00a0nnnn\u00a0nn"), [76.8]);
    like(first(n(60), { indentLeftPx: 20 * PX }), [90.8]);
    like(first(n(60), { indentFirstLinePx: 20 * PX }), [70.8]);
  });

  it("counts a word of several runs as one, and the space between letters", () => {
    const at = (style: object, ...texts: string[]): number => {
      const cell = (runs: TableCell["blocks"]): TableCell => ({ id: "c", preferredWidth: { px: 0.01, type: "pct" }, margin: { top: 0, bottom: 0, left: 0, right: 0 }, blocks: runs });
      const look = { fontFamily: "Times New Roman", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
      const p = { kind: "paragraph" as const, id: "p", revision: 0, style: { align: "left" as const, lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 }, runs: texts.map((text, i) => ({ text, style: { ...look, ...style, color: `#00000${i}` } })) };
      const doc: Document = { section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks: [{ kind: "table", id: "t", revision: 0, colFractions: [0.5, 0.5], widthMode: "autofitContents", rows: [{ cells: [cell([p]), { id: "d", blocks: [] }] }] }] };
      return createLayoutEngine().layout(doc).pages[0]!.blocks[0]!.table!.colWidths[0]! / PX;
    };
    expect(at({}, "nnnnn nn")).toBeCloseTo(30, 1);
    expect(at({}, "nnn", "nnnn nn")).toBeCloseTo(42, 1);
    expect(at({}, "nnn ", "nnnn nn")).toBeCloseTo(24, 1);
    expect(at({ letterSpacingPx: 2 * PX }, "nnnnn nn")).toBeCloseTo(40, 1);
    expect(at({ widthScalePct: 200 }, "nnnnn nn")).toBeCloseTo(60, 1);
  });

  it("has room for text that is exactly as wide, also where that is made of several runs", () => {
    const text = "Responsibilities";
    for (let at = 1; at < text.length; at++) {
      for (const share of [undefined, "1%"] as const) {
        const { lines } = placed([[share, text.slice(0, at), text.slice(at)], [undefined, "R"]], {}, {}, { fontFamily: "Calibri", fontSizePx: 11 * PX }).rows[0]!.cells[0]!.blocks[0]!;
        expect(lines, `divided after ${at}`).toHaveLength(1);
      }
    }
  });

  it("shares what there is with the others when their longest words don't fit together", () => {
    like(columns([[undefined, `L1 ${n(300)}`], [undefined, `${n(300)} R1`]]), [239.4, 239.4]);
    like(columns([[undefined, `L18 ${n(96)}`], [undefined, n(198)], [undefined, n(300)], [undefined, `${n(198)} R18`]]), [63.6, 119.8, 175.8, 119.7]);
    like(columns([[undefined, `L0 ${n(696)}`], [undefined, " R0"]]), [459.1, 19.8]);
  });
});

describe("widths in percent with AutoFit to Contents", () => {
  it("make the table as wide as one column needs for its share, and the page at most", () => {
    like(columns([["80%", `L3 ${MID}`], ["20%", "R3"]]), [109.4, 27.4]);
    like(columns([["50%", `L4 ${MID}`], ["50%", "R4"]]), [109.4, 109.5]);
    like(columns([["30%", `L8 ${MID}`], [100, "R8"]]), [109.4, 255.5]);
    like(columns([["20%", `L7 ${MID}`], ["20%", "R7"]]), [239.4, 239.4]);
    like(columns([["80%", `L15 ${MID}`], ["80%", "R15"]]), [113.5, 30.9]);
  });

  it("leave the rest to the columns without one", () => {
    like(columns([["100%", `L11 ${MID}`], [undefined, "R11"]]), [448, 30.8]);
    like(columns([["50%", `L15 ${MID}`], [undefined, MID], [undefined, `${MID} R15`]]), [209.2, 93.2, 116.1]);
    like(columns([["80%", `L14 ${MID}`], [undefined, `${LONG} R14`]]), [383.1, 95.7]);
    like(columns([["30%", `L19 ${MID}`], [undefined, `${MID} R19`]], WHOLE), [143.7, 335.2]);
  });

  it("are shared among the columns below a merged cell", () => {
    const cell = (id: string, more: Partial<TableCell> = {}): TableCell => ({ id, blocks: [], ...more });
    const table: TableBlock = { kind: "table", id: "t", revision: 0, colFractions: [1 / 3, 1 / 3, 1 / 3], ...WHOLE, rows: [
      { cells: [cell("a", { colSpan: 2, preferredWidth: { px: 0.6, type: "pct" } }), cell("b", { preferredWidth: { px: 0.4, type: "pct" } })] },
      { cells: [cell("c", { preferredWidth: { px: 0.2, type: "pct" } }), cell("d"), cell("e")] },
    ] };
    const doc: Document = { section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks: [table] };
    const widths = createLayoutEngine().layout(doc).pages[0]!.blocks[0]!.table!.colWidths;
    const sum = widths.reduce((s, w) => s + w, 0);
    expect(widths.map((w) => Math.round((w / sum) * 100))).toEqual([20, 40, 40]);
  });
});
