// What the server makes of edits from the released editor 0.13.0, which moved them past somebody
// else's before it sent them, and what both have then.
import { expect, it } from "vitest";
import * as Released from "../../test-fixtures/released/editor-0.13.0.mjs";
import type { Document, TableCell, TableRow } from "./model/document";
import type { Op } from "./model/ops";
import { forOlderEditors } from "./older";
import { applyOps } from "./replay";
import { placeBlocks } from "./shareOps";

const cell = (id: string, more: Partial<TableCell> = {}): TableCell => ({ id, blocks: [{ kind: "paragraph", id: `p${id}`, revision: 0, runs: [], style: {} }], ...more }) as unknown as TableCell;
const row = (...cells: (string | TableCell)[]): TableRow => ({ cells: cells.map((c) => (typeof c === "string" ? cell(c) : c)) });
const start = (): Document => ({ section: {}, blocks: [{ kind: "table", id: "t", revision: 0, colFractions: [0.5, 0.5], rows: [row("A1", "A2"), row("B1", "B2")] }] }) as unknown as Document;
const shown = (d: Document): string => (d.blocks[0] as { rows: TableRow[] }).rows.map((r) => r.cells.map((c) => c.id).join(" ")).join(" | ");

const shaded = cell("B1", { shading: "#ff0" });
const newRow: Op = { type: "insertTableRow", tableId: "t", rowIndex: 0, row: row("N1", "N2") };
it.each<[string, Op, Op[], string]>([
  ["the row that it shaded and set up, below one that was deleted", { type: "removeTableRow", tableId: "t", rowIndex: 0 },
    [{ type: "setTableStructure", tableId: "t", rows: [row("A1", "A2"), row(shaded, "B2")] }, { type: "setTableRow", tableId: "t", rowIndex: 1, row: { ...row(shaded, "B2"), props: { cantSplit: true } } }], "A1 A2 | B1 B2"],
  ["a column and a row's setup, below a new row", newRow,
    [{ type: "insertTableColumn", tableId: "t", colIndex: 2, cells: [cell("A3"), cell("B3")] }, { type: "setTableRow", tableId: "t", rowIndex: 0, row: { ...row("A1", "A2", "A3"), props: { cantSplit: true } } }], "N1 N2 A3 | A1 A2 B3 | B1 B2 A3+B2"],
  ["a column, beside a new row", newRow, [{ type: "insertTableColumn", tableId: "t", colIndex: 1, cells: [cell("A3"), cell("B3")] }], "N1 A3 N2 | A1 B3 A2 | B1 A3+B1 B2"],
  ["the last column but one, where the other is deleted", { type: "removeTableColumn", tableId: "t", colIndex: 0 }, [{ type: "removeTableColumn", tableId: "t", colIndex: 1 }], "A2 | B2"],
])("keeps every cell once: %s", (_, first, second, want) => {
  const doc = applyOps(start(), [first]);
  const ops = placeBlocks(doc, Released.transformBoth(second, [first], "right")[0]);
  expect(shown(applyOps(doc, ops))).toBe(want);
  expect(shown(Released.applyOps(Released.applyOps(start(), [first]), ops))).toBe(want);
});

it("gives an older editor the document in place of what it doesn't know", () => {
  const change = (...ops: Op[]) => ({ id: "c", docId: "d", baseVersion: 0, siteId: "s", origin: "command" as const, ts: 0, ops });
  const [plain, later] = [change({ type: "removeTableRow", tableId: "t", rowIndex: 0 }), change({ type: "setWordGoal", words: 5 }, newRow)];
  expect(forOlderEditors([plain, plain], start())).toEqual([plain, plain]);
  expect(forOlderEditors([later, plain], start())).toEqual([change(newRow), change(...plain.ops, { type: "setDocument", doc: start() })]);
});
