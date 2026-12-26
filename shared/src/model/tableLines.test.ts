// Every merged cell that a table of four by four can have, and every row and column out of it
// and into it.
import { describe, expect, it } from "vitest";
import type { TableBlock, TableCell, TableRow } from "./document";
import { buildTableGrid, mergeRows } from "./tableGrid";
import { linesOf, withLine, withoutLine, type Axis, type Line } from "./tableLines";

const N = 4;
const cell = (id: string, more: Partial<TableCell> = {}): TableCell => ({ id, blocks: [], ...more });
const plain = (): TableRow[] => Array.from({ length: N }, (_, r) => ({ cells: Array.from({ length: N }, (_, c) => cell(`${r}${c}`)), props: { height: { value: r + 1, rule: "atLeast" as const } } }));
const merged = (r0: number, c0: number, r1: number, c1: number): TableRow[] =>
  mergeRows(buildTableGrid({ rows: plain() } as TableBlock), { r0, c0, r1, c1 }, cell("M", { ...(c1 > c0 ? { colSpan: c1 - c0 + 1 } : {}), ...(r1 > r0 ? { rowSpan: r1 - r0 + 1 } : {}) }));
const places = (rows: readonly TableRow[]): string[] => linesOf(rows, "row").map((l) => l.map((c) => c?.id ?? "-").join(" "));
/** Whether the cells say the same as the grid that is made of them: none over another, no gap. */
const isWhole = (rows: readonly TableRow[]): boolean => {
  const area = rows.flatMap((r) => r.cells).reduce((n, c) => n + (c.colSpan ?? 1) * (c.rowSpan ?? 1), 0);
  const grid = linesOf(rows, "row");
  return grid.every((l) => l.every((c) => c)) && area === grid.length * grid[0]!.length;
};
const all: [string, TableRow[]][] = [];
for (let r0 = 0; r0 < N; r0++) for (let r1 = r0; r1 < N; r1++) for (let c0 = 0; c0 < N; c0++) for (let c1 = c0; c1 < N; c1++) all.push([`rows ${r0}-${r1}, columns ${c0}-${c1}`, merged(r0, c0, r1, c1)]);

const out = (text: string[], axis: Axis, index: number): string[] =>
  axis === "row" ? text.filter((_, r) => r !== index) : text.map((l) => l.split(" ").filter((_, c) => c !== index).join(" "));

describe.each(["row", "column"] as const)("a %s", (axis) => {
  it("goes out, and every other place has the cell that it had", () => {
    for (const [name, rows] of all) for (let i = 0; i < N; i++) {
      const left = withoutLine(rows, axis, i);
      expect(places(left), `${name}, ${axis} ${i}`).toEqual(out(places(rows), axis, i));
      expect(isWhole(left), `${name}, ${axis} ${i}`).toBe(true);
      if (axis === "row") expect(left.map((r) => r.props)).toEqual(rows.filter((_, r) => r !== i).map((r) => r.props));
    }
  });

  it("comes back as it was", () => {
    for (const [name, rows] of all) for (let i = 0; i < N; i++) {
      const back = withLine(withoutLine(rows, axis, i), axis, i, linesOf(rows, axis)[i]!, "x", axis === "row" ? rows[i]!.props : undefined);
      expect(back, `${name}, ${axis} ${i}`).toEqual(rows);
    }
  });

  it("goes in, and through a merged cell that is on both sides of it", () => {
    for (const [name, rows] of all) for (let i = 0; i <= N; i++) {
      const line: Line = Array.from({ length: N }, (_, k) => cell(`n${k}`));
      const now = withLine(rows, axis, i, line, "x");
      expect(out(places(now), axis, i), `${name}, ${axis} ${i}`).toEqual(places(rows));
      expect(isWhole(now), `${name}, ${axis} ${i}`).toBe(true);
      const [before, after] = [linesOf(rows, axis)[i - 1], linesOf(rows, axis)[i]];
      expect(linesOf(now, axis)[i]!.map((c) => c!.id)).toEqual(line.map((c, k) => (before && after && before[k] === after[k] ? before[k]!.id : c!.id)));
    }
  });
});

it("a row comes back into a table that somebody has changed since", () => {
  const rows = merged(0, 1, 2, 2); // M is in rows 0 to 2
  const line = linesOf(rows, "row")[2]!;
  const left = withoutLine(rows, "row", 2);
  // A column more: it has an empty cell there.
  const wider = withLine(left, "column", 1, left.map((_, i) => cell(`k${i}`)), "k");
  const widerLine = [line[0], undefined, ...line.slice(1)];
  expect(places(withLine(wider, "row", 2, widerLine, "x"))[2]).toBe("20 x+k1 M M 23");
  // M is divided: its places in the row are empty.
  const divided = left.map((r, i) => ({ ...r, cells: i === 0 ? [r.cells[0]!, cell("M"), cell("m2"), r.cells[2]!] : [r.cells[0]!, cell(`d${i}`), cell(`e${i}`), r.cells[1]!] }));
  const back = withLine(divided, "row", 2, line, "x");
  expect(places(back)[2]).toBe("20 x+d1 x+e1 23");
  expect(isWhole(back)).toBe(true);
});
