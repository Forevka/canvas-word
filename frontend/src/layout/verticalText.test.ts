// Vertical cell text (issue #100, OOXML w:textDirection tbRl/btLr). A rotated cell
// lays its text out in a swapped frame: the column auto-sizes NARROW (a stack of
// line heights), the text is broken to the height of its row, and the cell
// carries a `rotation` descriptor the paint/geometry layers use. These tests cover
// the sizing and the caret/hit-test mapping through that rotation.
import "./test-canvas-setup";

import { describe, it, expect } from "vitest";
import type { CharStyle, Document, Paragraph, ParaStyle, SectionProps, TableBlock, TableCell } from "@cw/shared";
import { CUT_AS_IN_WORD } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import { caretRect, hitTest, positionOnAdjacentLine, selectionRects } from "./geometry";
import type { PlacedTable, PlacedTableCell } from "./layoutTree";

const CHAR: CharStyle = {
  fontFamily: "Georgia, serif", fontSizePx: 16, bold: false, italic: false,
  underline: false, strikethrough: false, color: "#000000",
};
const PARA: ParaStyle = {
  align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0,
  indentFirstLinePx: 0, indentLeftPx: 0,
};
const SECTION: SectionProps = {
  pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 },
};

let nextId = 0;
const fresh = (): string => `v${nextId++}`;
const para = (text: string): Paragraph => ({
  kind: "paragraph", id: fresh(), revision: 0, runs: [{ text, style: { ...CHAR } }], style: { ...PARA },
});
const cell = (text: string, extra: Partial<TableCell> = {}): TableCell => ({ id: fresh(), blocks: [para(text)], ...extra });
const table = (rows: TableCell[][], widthMode?: TableBlock["widthMode"]): TableBlock => ({
  kind: "table", id: fresh(), revision: 0, rows: rows.map((cells) => ({ cells })),
  ...(widthMode ? { widthMode } : {}),
});
const doc = (blocks: TableBlock[]): Document => ({ section: SECTION, blocks });

const layoutTable = (t: TableBlock): PlacedTable => {
  for (const pg of createLayoutEngine().layout(doc([t])).pages) {
    for (const pb of pg.blocks) if (pb.blockId === t.id && pb.table) return pb.table;
  }
  throw new Error("table not placed");
};

const HEADER = "Standings";

describe("engine — vertical cell text sizing (w:textDirection)", () => {
  it("auto-sizes a tbRl header column NARROW, and leaves the row of a Word file no higher than a line", () => {
    const vertical = table([[cell(HEADER, { textDirection: "tbRl" }), cell("alpha")]], "autofitContents");
    vertical.rows[0]!.props = { carried: { [CUT_AS_IN_WORD]: "" } };
    const horizontal = table([[cell(HEADER), cell("alpha")]], "autofitContents");

    const vt = layoutTable(vertical);
    const ht = layoutTable(horizontal);

    const vHeaderCol = vt.colWidths[0]!;
    const hHeaderCol = ht.colWidths[0]!;
    // The rotated header column is just a stack of line heights wide — far narrower
    // than the same word laid out horizontally.
    expect(vHeaderCol).toBeLessThan(hHeaderCol);

    expect(vt.rows[0]!.height).toBe(ht.rows[0]!.height);
  });

  it("gives rows without a height 2 cm for vertical text, together if the cell is merged", () => {
    expect(layoutTable(table([[cell("Hi", { textDirection: "btLr" }), cell("alpha")], [cell("b"), cell("c")]])).rows[0]!.height).toBeCloseTo(75.6 + 2 / 3); // with the line above it
    const merged = layoutTable(table([[cell("Hi", { textDirection: "btLr", rowSpan: 2 }), cell("alpha")], [cell("beta")]]));
    expect(merged.rows.map((r) => Math.round(r.height))).toEqual([38, 38]);
  });

  it("makes a column as wide as the lines of a text that is too long for one", () => {
    const c = layoutTable(table([[cell("word ".repeat(60).trim(), { textDirection: "btLr" }), cell("alpha")]], "autofitContents")).rows[0]!.cells[0]!;
    const { lines } = c.blocks[0]!;
    expect(lines.length).toBeGreaterThan(1);
    expect(lines.at(-1)!.y + lines.at(-1)!.height).toBeLessThanOrEqual(c.contentClip!.width + 0.5);
  });

  // What was stored before the text was broken to its row has no such mark: nothing of it is cut.
  it.each([["tbRl", undefined], ["btLr", undefined], ["btLr", { value: 20, rule: "atLeast" }]] as const)("keeps all of the text readable in other documents (%s, height %o)", (dir, height) => {
    for (const text of [HEADER, "A longer label that takes several lines", "Two words"]) {
      for (const columns of [[0.1, 0.9], [0.04, 0.96]]) {
        const label = cell(text, { textDirection: dir, vAlign: "center" });
        label.blocks.push(para("and more"));
        const t = table([[label, cell("alpha")]], "fixed");
        t.colFractions = columns;
        if (height) t.rows[0]!.props = { height };
        const placed = layoutTable(t).rows[0]!.cells[0]!;
        const lines = placed.blocks.flatMap((b) => b.lines.map((l) => ({ bottom: b.y + l.y + l.height, right: Math.max(...l.fragments.map((f) => f.x + f.width)), text: l.fragments.map((f) => f.text).join("") })));
        expect(lines.every((l) => l.right <= placed.height)).toBe(true);
        for (const word of `${text} and more`.split(" ")) expect(lines.some((l) => l.text.split(" ").includes(word))).toBe(true);
        if (columns[0] === 0.1) expect(Math.max(...lines.map((l) => l.bottom))).toBeLessThanOrEqual(placed.width);
      }
    }
  });

  it("doesn't make a row higher in which the text can be read, or one of a set height", () => {
    const row = (height: number, rule: "atLeast" | "exact"): number => {
      const t = table([[cell("Two words", { textDirection: "btLr" }), cell("alpha")]]);
      t.rows[0]!.props = { height: { value: height, rule } };
      return layoutTable(t).rows[0]!.height;
    };
    const plain = table([[cell("alpha"), cell("alpha")]]);
    plain.rows[0]!.props = { height: { value: 75.6, rule: "atLeast" } };
    expect(row(75.6, "atLeast")).toBe(layoutTable(plain).rows[0]!.height);
    expect(row(20, "exact")).toBeLessThan(25);
  });

  it("records a +90° (CW) rotation for tbRl and −90° (CCW) for btLr", () => {
    const cw = layoutTable(table([[cell(HEADER, { textDirection: "tbRl" }), cell("x")]]));
    const ccw = layoutTable(table([[cell(HEADER, { textDirection: "btLr" }), cell("x")]]));

    const cwCell = cw.rows[0]!.cells[0]!;
    const ccwCell = ccw.rows[0]!.cells[0]!;
    expect(cwCell.rotation?.angle).toBeCloseTo(Math.PI / 2, 6);
    expect(ccwCell.rotation?.angle).toBeCloseTo(-Math.PI / 2, 6);
    // A plain horizontal cell carries no rotation.
    expect(cw.rows[0]!.cells[1]!.rotation).toBeUndefined();
  });

  it("preserves paragraph shading (paraDecor) on a rotated cell's paragraph", () => {
    const shaded: Paragraph = {
      kind: "paragraph", id: fresh(), revision: 0,
      runs: [{ text: HEADER, style: { ...CHAR } }],
      style: { ...PARA, shading: "#ffe082" },
    };
    const t: TableBlock = {
      kind: "table", id: fresh(), revision: 0,
      rows: [{ cells: [{ id: fresh(), blocks: [shaded], textDirection: "tbRl" }, cell("x")] }],
    };
    const placed = layoutTable(t).rows[0]!.cells[0]!;
    // The shading box survives into the local-frame placed paragraph (it paints
    // under the cell's rotation transform).
    expect(placed.blocks[0]!.paraDecor?.shading).toBe("#ffe082");
  });

  it("places the rotation origin on the cell's inner edge", () => {
    const t = layoutTable(table([[cell(HEADER, { textDirection: "tbRl" }), cell("x")]]));
    const c = t.rows[0]!.cells[0]!;
    const rot = c.rotation!;
    // tbRl anchors the TOP-RIGHT inner corner: origin y is at the cell top, origin x
    // is at/inside the cell's right edge.
    expect(rot.originY).toBeGreaterThanOrEqual(c.y);
    expect(rot.originX).toBeLessThanOrEqual(c.x + c.width + 0.01);
    expect(rot.originX).toBeGreaterThan(c.x);
  });
});

describe("geometry — caret/hit-test inside a rotated cell", () => {
  const build = (dir: "tbRl" | "btLr") => {
    const t = table([[cell(HEADER, { textDirection: dir }), cell("alpha")]], "autofitContents");
    t.rows[0]!.props = { height: { value: 120, rule: "atLeast" } };
    const tree = createLayoutEngine().layout(doc([t]));
    let placed: PlacedTableCell | undefined;
    for (const pg of tree.pages) for (const pb of pg.blocks) if (pb.table) placed = pb.table.rows[0]!.cells[0]!;
    if (!placed) throw new Error("cell not placed");
    return { tree, cell: placed, paraId: t.rows[0]!.cells[0]!.blocks[0]!.id };
  };

  it("places the caret for offset 0 inside the rotated cell box", () => {
    for (const dir of ["tbRl", "btLr"] as const) {
      const { tree, cell: c, paraId } = build(dir);
      const r = caretRect(tree, { blockId: paraId, offset: 0 });
      expect(r).not.toBeNull();
      // The caret's center is the insertion point — it must land inside the cell box
      // (the 2px DOM bar is centered on it, so it may straddle the edge by half a
      // line height). The caret carries the cell angle so the painter rotates the bar
      // about its center to follow the text (a horizontal bar across the column).
      const cx = r!.x;
      const cy = r!.y + r!.height / 2;
      expect(cx).toBeGreaterThanOrEqual(c.x - 1);
      expect(cx).toBeLessThanOrEqual(c.x + c.width + 1);
      expect(cy).toBeGreaterThanOrEqual(c.y - 1);
      expect(cy).toBeLessThanOrEqual(c.y + c.height + 1);
      // The bar inherits the cell's ±90° rotation (was forced upright before).
      expect(r!.angle).toBeCloseTo(dir === "tbRl" ? Math.PI / 2 : -Math.PI / 2, 6);
    }
  });

  it("leaves a horizontal cell's caret unrotated (no angle)", () => {
    const t = table([[cell("plain"), cell("alpha")]], "autofitContents");
    const tree = createLayoutEngine().layout(doc([t]));
    const paraId = t.rows[0]!.cells[0]!.blocks[0]!.id;
    const r = caretRect(tree, { blockId: paraId, offset: 0 })!;
    expect(r.angle ?? 0).toBe(0);
  });

  it("hit-tests a click in the rotated cell back to its own paragraph", () => {
    const { tree, cell: c, paraId } = build("tbRl");
    const pos = hitTest(tree, 0, c.x + c.width / 2, c.y + c.height / 2);
    expect(pos).not.toBeNull();
    expect(pos!.blockId).toBe(paraId);
  });

  it("keeps a rotated selection's highlight rects within the cell box (tbRl & btLr)", () => {
    for (const dir of ["tbRl", "btLr"] as const) {
      const { tree, cell: c, paraId } = build(dir);
      const rects = selectionRects(tree, {
        anchor: { blockId: paraId, offset: 0 },
        focus: { blockId: paraId, offset: HEADER.length },
      });
      expect(rects.length).toBeGreaterThan(0);
      // Each highlight rect (mapped local→page through the rotation) stays inside
      // the placed cell box, give or take a pixel of rounding.
      for (const r of rects) {
        expect(r.x).toBeGreaterThanOrEqual(c.x - 1);
        expect(r.x + r.width).toBeLessThanOrEqual(c.x + c.width + 1);
        expect(r.y).toBeGreaterThanOrEqual(c.y - 1);
        expect(r.y + r.height).toBeLessThanOrEqual(c.y + c.height + 1);
      }
    }
  });

  it("maps the caret DOWN the column as the offset advances (tbRl reads top→bottom)", () => {
    const { tree, paraId } = build("tbRl");
    const first = caretRect(tree, { blockId: paraId, offset: 1 })!;
    const later = caretRect(tree, { blockId: paraId, offset: HEADER.length })!;
    // tbRl maps the text-advance axis to page-y, so a later offset sits lower.
    expect(later.y).toBeGreaterThan(first.y);
  });

  it.each(["tbRl", "btLr"] as const)("goes to the same place in the next line with the arrow keys, and out of the cell (%s)", (dir) => {
    const label = cell("aaaa bbbb cccc dddd", { textDirection: dir });
    const t = table([[cell("before")], [label], [cell("after")]]);
    t.rows[1]!.props = { height: { value: 80, rule: "exact" } };
    const tree = createLayoutEngine().layout(doc([t]));
    const [before, turned, after] = tree.pages[0]!.blocks[0]!.table!.rows.map((r) => r.cells[0]!.blocks[0]!);
    const [first, second] = turned!.lines;
    const starts = [first, second].map((l) => l!.fragments[0]!.startOffset);
    const at = (offset: number) => ({ blockId: turned!.blockId, offset });
    for (const along of [0, 2]) {
      const down = positionOnAdjacentLine(tree, at(along), "down", undefined)!;
      expect(down.position).toEqual(at(starts[1]! + along));
      expect(positionOnAdjacentLine(tree, down.position, "up", down.goalX)!.position).toEqual(at(along));
    }
    expect(positionOnAdjacentLine(tree, { blockId: before!.blockId, offset: 3 }, "down", undefined)!.position).toEqual(at(0));
    let out = positionOnAdjacentLine(tree, at(2), "down", undefined)!;
    while (out.position.blockId === turned!.blockId) out = positionOnAdjacentLine(tree, out.position, "down", out.goalX)!;
    expect(out.position.blockId).toBe(after!.blockId);
    expect(positionOnAdjacentLine(tree, { blockId: after!.blockId, offset: 3 }, "up", undefined)!.position.blockId).toBe(turned!.blockId);
  });
});
