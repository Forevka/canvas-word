import { strFromU8, unzipSync } from "fflate";
import { applyOps, buildTableGrid, textOfRuns, type Document, type GridSlot, type TableBlock, type TableCell } from "@cw/shared";
import { describe, expect, it } from "vitest";
import { deleteTableColumnCmd, deleteTableRowCmd, insertTableColumnCmd, insertTableRowCmd, mergeCellsCmd, unmergeCellCmd } from "../../editor/commands";
import type { Command, EditorState } from "../../editor/state";
import { CONTENT_TYPES_XML, documentXml, makeDocx } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { runExport } from "../pipeline";

const open = (body: string): Document => runImport(makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(`${body}<w:p/>`) })).doc;
const save = async (doc: Document): Promise<{ doc: Document; xml: string }> => {
  const { bytes } = await runExport(JSON.parse(JSON.stringify(doc)) as Document, "docx", {});
  return { doc: runImport(bytes).doc, xml: strFromU8(unzipSync(bytes)["word/document.xml"]!) };
};
const tableOf = (doc: Document): TableBlock => doc.blocks.find((b) => b.kind === "table")!;

/** Where each cell is, with its size, text and number of paragraphs; a dash for what a row leaves out. */
function form(doc: Document): string[] {
  const { slots } = buildTableGrid(tableOf(doc));
  return slots.map((line, r) => {
    const own = [...new Set(line)].filter((s): s is GridSlot => s?.originRow === r);
    return own.map(({ cell, originCol, colSpan, rowSpan }) => {
      const text = cell.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind)).join("/");
      return cell.borders && !cell.margin && !text && rowSpan === 1 ? Array.from({ length: colSpan }, (_, i) => `${originCol + i}-`).join(" ") : `${originCol}:${colSpan}x${rowSpan}${text}`;
    }).join(" ");
  });
}

type Merge = "restart" | "continue";
const tc = (text: string, span = 1, merge?: Merge): string =>
  `<w:tc><w:tcPr><w:tcW w:w="${span * 1000}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ""}${merge ? `<w:vMerge w:val="${merge}"/>` : ""}</w:tcPr><w:p>${text && `<w:r><w:t>${text}</w:t></w:r>`}</w:p></w:tc>`;
const tr = (cells: string, before = 0, after = 0): string => {
  const [grid, width] = [[before, "Before"], [after, "After"]].reduce(([g, w], [n, side]) => (n ? [`${g}<w:grid${side} w:val="${n}"/>`, `${w}<w:w${side} w:w="${Number(n) * 1000}" w:type="dxa"/>`] : [g!, w!]), ["", ""]);
  return `<w:tr><w:trPr>${grid}${width}</w:trPr>${cells}</w:tr>`;
};
const LINES = ["top", "left", "bottom", "right", "insideH", "insideV"].map((e) => `<w:${e} w:val="single" w:sz="4" w:color="000000"/>`).join("");
const tbl = (columns: number, ...rows: string[]): string =>
  `<w:tbl><w:tblPr><w:tblBorders>${LINES}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="1000"/>'.repeat(columns)}</w:tblGrid>${rows.join("")}</w:tbl>`;

/** The same numbers every time. */
function numbers(seed: number): (below: number) => number {
  let n = seed;
  return (below) => {
    n = (n * 1103515245 + 12345) % 2147483648;
    return Math.floor((n / 2147483648) * below);
  };
}

/** A table of any form as Word writes it: rows that begin later or end earlier, `told` or not,
 *  and cells merged in both directions. */
function anyTable(seed: number): string {
  const any = numbers(seed);
  const [rows, columns] = [1 + any(5), 2 + any(4)];
  const room = Array.from({ length: rows }, () => {
    const before = any(3) === 0 ? 1 + any(columns - 1) : 0;
    const after = any(3) === 0 ? any(columns - before) : 0;
    return { before, after, told: after === 0 || any(4) > 0 };
  });
  room[0] = { before: 0, after: 0, told: true };
  type Placed = { text: string; row: number; column: number; span: number; high: number };
  const grid = room.map(() => new Array<Placed | undefined>(columns).fill(undefined));
  const free = (r: number, c: number): boolean => r < rows && c >= room[r]!.before && c < columns - room[r]!.after && !grid[r]![c];
  for (let row = 0; row < rows; row++) {
    for (let column = 0; column < columns; column++) {
      if (!free(row, column)) continue;
      let [span, high] = [1, 1];
      while (any(3) === 0 && free(row, column + span)) span++;
      while (any(2) === 0 && Array.from({ length: span }, (_, i) => free(row + high, column + i)).every(Boolean)) high++;
      const cell = { text: any(4) === 0 ? "" : `t${row}${column}`, row, column, span, high };
      for (let r = 0; r < high; r++) grid[row + r]!.fill(cell, column, column + span);
    }
  }
  return tbl(columns, ...grid.map((line, r) => {
    const cells = [...new Set(line)].flatMap((c) => (c ? [tc(c.row === r ? c.text : "", c.span, c.high === 1 ? undefined : c.row === r ? "restart" : "continue")] : []));
    return tr(cells.join(""), room[r]!.before, room[r]!.told ? room[r]!.after : 0);
  }));
}

/** How each row of a file is made up. */
const rowsOf = (xml: string): string[] =>
  [...xml.matchAll(/<w:tr>.*?<\/w:tr>/gs)].map(([row]) => [...row.matchAll(/<w:(?:tc>|(?:gridSpan|vMerge|gridBefore|gridAfter|wBefore|wAfter) [^>]*>)/g)].map(([m]) => m.replace(/^<w:|\/?>$/g, "")).join(" "));

const SEEDS = Array.from({ length: 150 }, (_, i) => i + 1);

describe("tables in a saved file", () => {
  it("have the same cells, however often it is opened and saved", async () => {
    for (const seed of SEEDS) {
      const first = open(anyTable(seed));
      const once = await save(first);
      const twice = await save(once.doc);
      expect(form(once.doc), `table ${seed}`).toEqual(form(first));
      expect(form(twice.doc), `table ${seed}, saved twice`).toEqual(form(first));
      expect(rowsOf(twice.xml), `table ${seed}`).toEqual(rowsOf(once.xml));
    }
  });

  it("have the line below a merged cell from its last one, as in Word", async () => {
    const line = (cell: string, bottom: string): string => cell.replace("</w:tcPr>", `<w:tcBorders><w:bottom w:val="${bottom}" w:sz="24" w:color="FF0000"/></w:tcBorders></w:tcPr>`);
    const below = async (first: string, last: string): Promise<(string | undefined)[]> => {
      const doc = open(tbl(2, tr(first + tc("1")), tr(last + tc("2")), tr(tc("B") + tc("3"))));
      return [doc, (await save(doc)).doc].map((d) => tableOf(d).rows[0]!.cells[0]!.borders?.bottom?.color);
    };
    const [first, last] = [tc("A", 1, "restart"), tc("", 1, "continue")];
    expect(await below(line(first, "nil"), last)).toEqual(["#000000", "#000000"]);
    expect(await below(first, line(last, "nil"))).toEqual([undefined, undefined]);
    expect(await below(line(first, "nil"), line(last, "single"))).toEqual(["#ff0000", "#ff0000"]);
  });

  it("show a cell that continues none as a cell of its own, as Word does", async () => {
    const goesOn = (text: string, span = 1): string => tc(text, span, "continue");
    for (const [rows, want] of [
      [[tr(tc("A") + tc("B")), tr(goesOn("x") + tc("C"))], ["0:1x1A 1:1x1B", "0:1x1x 1:1x1C"]],
      [[tr(tc("A", 2, "restart") + tc("B")), tr(goesOn("x") + goesOn("y") + tc("C"))], ["0:2x1A 2:1x1B", "0:1x1x 1:1x1y 2:1x1C"]],
      [[tr(tc("A", 1, "restart") + tc("B", 1, "restart")), tr(goesOn("x", 2))], ["0:1x1A 1:1x1B", "0:2x1x"]],
      [[tr(goesOn("x") + tc("A")), tr(goesOn("hidden") + tc("B"))], ["0:1x2x 1:1x1A", "1:1x1B"]],
      [[tr(tc("A") + tc("B", 1, "restart")), tr(tc("C")), tr(tc("D") + goesOn("x"))], ["0:1x1A 1:1x1B", "0:1x1C 1-", "0:1x1D 1:1x1x"]],
      [[tr(tc("A", 1, "restart") + tc("B")), tr(tc("C"), 1), tr(goesOn("x") + tc("D"))], ["0:1x1A 1:1x1B", "0- 1:1x1C", "0:1x1x 1:1x1D"]],
    ] as const) {
      const doc = open(tbl(3, ...rows));
      expect(form(doc)).toEqual(want);
      expect(form((await save(doc)).doc)).toEqual(want);
    }
  });

  const edit = (doc: Document, command: Command, at: TableCell, cellSelection: EditorState["cellSelection"] = null): Document | null => {
    const caret = { blockId: at.blocks[0]!.id, offset: 0 };
    const trn = command({ doc, selection: { anchor: caret, focus: caret }, cellSelection, pendingStyle: null });
    return trn && applyOps(doc, trn.ops);
  };

  it("leave out in new rows and columns what those beside them do", async () => {
    const doc = open(tbl(4, tr(tc("a") + tc("b", 1, "restart") + tc("c") + tc("d")), tr(tc("", 1, "continue") + tc("e"), 1, 1), tr(tc("f") + tc("g"), 0, 2)));
    const [a, d, e] = [[0, 0], [0, 3], [1, 1]].map(([r, c]) => tableOf(doc).rows[r!]!.cells[c!]!) as [TableCell, TableCell, TableCell];
    expect(form(doc)).toEqual(["0:1x1a 1:1x2b 2:1x1c 3:1x1d", "0- 2:1x1e 3-", "0:1x1f 1:1x1g 2- 3-"]);
    for (const [command, at, want] of [
      [insertTableRowCmd("above"), e, ["0:1x1a 1:1x3b 2:1x1c 3:1x1d", "0- 2:1x1 3-", "0- 2:1x1e 3-", "0:1x1f 1:1x1g 2- 3-"]],
      [insertTableRowCmd("below"), e, ["0:1x1a 1:1x2b 2:1x1c 3:1x1d", "0- 2:1x1e 3-", "0- 1:1x1 2:1x1 3-", "0:1x1f 1:1x1g 2- 3-"]],
      [insertTableColumnCmd("right"), d, ["0:1x1a 1:1x2b 2:1x1c 3:1x1d 4:1x1", "0- 2:1x1e 3- 4-", "0:1x1f 1:1x1g 2- 3- 4-"]],
      [insertTableColumnCmd("left"), a, ["0:1x1 1:1x1a 2:1x2b 3:1x1c 4:1x1d", "0- 1- 3:1x1e 4-", "0:1x1 1:1x1f 2:1x1g 3- 4-"]],
      [deleteTableColumnCmd(), d, ["0:1x1a 1:1x2b 2:1x1c", "0- 2:1x1e", "0:1x1f 1:1x1g 2-"]],
      [deleteTableColumnCmd(), e, ["0:1x1a 1:1x2b 2:1x1d", "0- 2-", "0:1x1f 1:1x1g 2-"]],
    ] as [Command, TableCell, string[]][]) {
      const edited = edit(doc, command, at)!;
      expect(form(edited)).toEqual(want);
      expect(form((await save(edited)).doc)).toEqual(want);
    }
  });

  it("have the cells that they have after editing", async () => {
    const edits = [insertTableRowCmd("above"), insertTableRowCmd("below"), insertTableColumnCmd("left"), insertTableColumnCmd("right"), deleteTableRowCmd(), deleteTableColumnCmd(), mergeCellsCmd(), unmergeCellCmd()];
    // What is left out is a cell once something is done to it, or once nothing else is in its row.
    const places = (doc: Document): string[] => form(doc).map((row) => row.replace(/(\d+):(\d+)x1(?= |$)/g, (_, column: string, span: string) => Array.from({ length: Number(span) }, (_x, i) => `${Number(column) + i}-`).join(" ")));
    const done = new Set<number>();
    for (const seed of SEEDS) {
      const any = numbers(seed + 1000);
      let doc = open(anyTable(seed));
      for (let step = 0; step < 3; step++) {
        const table = doc.blocks.find((b): b is TableBlock => b.kind === "table");
        if (!table) break;
        const cells = [...new Set(buildTableGrid(table).slots.flat())].filter((s): s is GridSlot => !!s);
        const [a, b] = [cells[any(cells.length)]!, cells[any(cells.length)]!];
        const which = any(edits.length);
        const cellSelection = edits[which] === edits[6] ? { tableId: table.id, anchor: { row: a.originRow, col: a.originCol }, focus: { row: b.originRow, col: b.originCol } } : null;
        const edited = edit(doc, edits[which]!, a.cell, cellSelection);
        if (!edited) continue;
        done.add(which);
        doc = edited;
      }
      if (!doc.blocks.some((b) => b.kind === "table")) continue;
      const once = await save(doc);
      expect(places(once.doc), `table ${seed}`).toEqual(places(doc));
      expect(form((await save(once.doc)).doc), `table ${seed}, saved twice`).toEqual(form(once.doc));
    }
    expect(done.size).toBe(edits.length);
  });
});
