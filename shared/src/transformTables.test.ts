// Tables that several people change at once, in every pair of ways and in either order, and
// each of them undone after somebody else has gone on. The result is the same for everybody,
// every row has as many cells, and what was typed is there.
import { describe, expect, it } from "vitest";
import type { Block, CharStyle, Document, ImageBlock, Paragraph, TableBlock, TableCell, TableRow } from "./model/document";
import { applyOp, gridColumnCount, type Op } from "./model/ops";
import { buildTableGrid, mergeRows, unmergeRows } from "./model/tableGrid";
import { linesOf } from "./model/tableLines";
import { textOfRuns } from "./model/text";
import { applyOps } from "./replay";
import { completeOp } from "./shareOps";
import { transformBoth, transformOps } from "./transform";
import { lineOpFor } from "./transformTables";

const S: CharStyle = { fontFamily: "G", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const P = { align: "left" as const, lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const para = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: S }], style: P });
const picture = (id: string): ImageBlock => ({ kind: "image", id, revision: 0, src: "data:,", widthPx: 9, heightPx: 9, align: "center" });
const cell = (id: string, ...blocks: Block[]): TableCell => ({ id, blocks });
const empty = new Set(["01", "11"]);
const table = (): TableBlock => ({
  kind: "table", id: "t", revision: 0, colFractions: [0.5, 0.25, 0.25],
  rows: [0, 1, 2].map((r) => ({
    cells: [0, 1, 2].map((c) => cell(`c${r}${c}`, para(`p${r}${c}`, empty.has(`${r}${c}`) ? "" : `text${r}${c}`), ...(r === 2 && c === 2 ? [picture("img"), para("p22b", "below")] : []))),
    ...(r === 0 ? { props: { repeatHeader: true } } : {}),
  })),
});
const document = (): Document => ({ section: {}, blocks: [para("a", "before"), table(), para("z", "after")] }) as unknown as Document;
/** The table with a cell over these rows and columns, and the text of all that were there. */
function withMerged(r0: number, c0: number, r1: number, c1: number, ...more: Block[]): Document {
  const doc = document();
  const t = doc.blocks[1] as TableBlock;
  const inside = t.rows.slice(r0, r1 + 1).flatMap((r) => r.cells.slice(c0, c1 + 1));
  const one: TableCell = { ...inside[0]!, blocks: [...inside.flatMap((c) => c.blocks), ...more], ...(c1 > c0 ? { colSpan: c1 - c0 + 1 } : {}), ...(r1 > r0 ? { rowSpan: r1 - r0 + 1 } : {}) };
  return { ...doc, blocks: [doc.blocks[0]!, { ...t, rows: mergeRows(buildTableGrid(t), { r0, c0, r1, c1 }, one) }, doc.blocks[2]!] };
}
const nested: TableBlock = { kind: "table", id: "inner", revision: 0, rows: [{ cells: [cell("i0", para("ip0", "inner"))] }] };
const starts: [string, () => Document][] = [
  ["no merged cell", document],
  ["one over the first two rows", () => withMerged(0, 0, 1, 0)],
  ["one over the last two rows, with a table in it", () => withMerged(1, 0, 2, 0, nested)],
  ["one over all rows", () => withMerged(0, 1, 2, 1)],
  ["one over two rows and columns", () => withMerged(0, 0, 1, 1)],
  ["one over two rows and columns at the end", () => withMerged(1, 1, 2, 2)],
  ["one over two columns", () => withMerged(1, 0, 1, 1)],
];
const tableIn = (d: Document): TableBlock | undefined => d.blocks.find((b): b is TableBlock => b.kind === "table");
const blocksIn = (blocks: readonly Block[]): Block[] => blocks.flatMap((b) => (b.kind === "table" ? b.rows.flatMap((r) => r.cells.flatMap((c) => blocksIn(c.blocks))) : [b]));
const textIn = (d: Document): string => blocksIn(d.blocks).map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : "")).join("\n");

interface Edit { name: string; op: Op; rearranges?: true }

/** What somebody can do to the table of `doc`, as the editor's commands do it. */
function edits(doc: Document, who: string): Edit[] {
  const t = tableIn(doc)!;
  const out: Edit[] = [];
  const add = (name: string, op: Op, rearranges?: true): void => void out.push({ name, op: completeOp(doc, op), ...(rearranges ? { rearranges } : {}) });
  /** As editors before 0.14 send it, without saying what is new. */
  const old = (name: string, op: Op): void => void out.push({ name: `${name} (old editor)`, op, rearranges: true });
  const structure = (rows: TableRow[]): Op => ({ type: "setTableStructure", tableId: "t", rows, ...(t.colFractions ? { colFractions: t.colFractions } : {}) });
  const cells = (map: (c: TableCell) => TableCell): TableRow[] => t.rows.map((r) => ({ ...r, cells: r.cells.map(map) }));
  const all = t.rows.flatMap((r) => r.cells);

  for (const p of blocksIn([t])) {
    if (p.kind !== "paragraph" || !["p00", "p01", "p11", "p22", "p22b"].includes(p.id)) continue;
    const length = textOfRuns(p.runs).length;
    add(`types in ${p.id}`, { type: "insertText", at: { blockId: p.id, offset: 0 }, text: `[${who}]` });
    add(`presses Enter in ${p.id}`, { type: "splitParagraph", at: { blockId: p.id, offset: Math.min(2, length) }, newBlockId: `${who}-${p.id}` });
    if (length > 2) add(`deletes in ${p.id}`, { type: "deleteRange", blockId: p.id, start: 1, end: 2 });
    add(`aligns ${p.id}`, { type: "setParaStyle", blockId: p.id, patch: { align: who === "X" ? "right" : "center" } });
  }
  if (blocksIn([t]).some((b) => b.id === "img")) add("resizes the picture", { type: "setImageProps", blockId: "img", patch: { widthPx: who === "X" ? 1 : 2 } });

  const color = who === "X" ? "#f00" : "#00f";
  const shade = (id: string): Op => structure(cells((c) => (c.id === id ? { ...c, shading: color } : c)));
  add("shades c00", shade("c00"));
  add("shades c11", shade("c11"));
  old("shades c11", shade("c11"));
  add("borders of c00 and c01", structure(cells((c) => (["c00", "c01"].includes(c.id) ? { ...c, borders: { top: { widthPx: 1, color, style: "single" } } } : c))));
  add("no shading", structure(cells(({ shading: _, ...c }) => c)));

  t.rows.forEach((row, rowIndex) => {
    const rowWith = (map: (c: TableCell) => TableCell): Op => ({ type: "setTableRow", tableId: "t", rowIndex, row: { ...row, cells: row.cells.map(map) } });
    row.cells.forEach((c) => {
      if (!["c00", "c01", "c22"].includes(c.id)) return;
      const insert = rowWith((x) => (x === c ? { ...x, blocks: [...x.blocks.slice(0, 1), picture(`${who}-img-${c.id}`), ...x.blocks.slice(1)] } : x));
      add(`puts a picture into ${c.id}`, insert);
      if (c.id === "c00") old(`puts a picture into ${c.id}`, insert);
    });
    if (row.cells.some((c) => c.blocks.some((b) => b.id === "img"))) {
      add("deletes the picture", rowWith((c) => ({ ...c, blocks: c.blocks.filter((b) => b.id !== "img") })));
      add("puts a control around the picture", rowWith((c) => ({ ...c, blocks: c.blocks.map((b) => (b.id === "img" ? { ...b, sdtPath: [who] } : b)) as Block[] })));
    }
    if (rowIndex < 2) add(`keeps row ${rowIndex} together`, { type: "setTableRow", tableId: "t", rowIndex, row: { ...row, props: { ...row.props, cantSplit: true } } });
    add(`height of row ${rowIndex}`, { type: "setRowHeight", tableId: "t", rowIndex, height: { value: who === "X" ? 10 : 20, rule: "atLeast" } });
    if (t.rows.length > 1) add(`deletes row ${rowIndex}`, lineOpFor(t, { type: "removeTableRow", tableId: "t", rowIndex }));
  });
  const width = gridColumnCount(t);
  for (let i = 0; i <= t.rows.length; i++) {
    add(`adds a row at ${i}`, lineOpFor(t, { type: "insertTableRow", tableId: "t", rowIndex: i, row: { cells: Array.from({ length: width }, (_, c) => cell(`${who}-r${i}${c}`, para(`${who}-rp${i}${c}`, `<${who}>`))) } }));
  }
  for (let i = 0; i <= width; i++) {
    add(`adds a column at ${i}`, lineOpFor(t, { type: "insertTableColumn", tableId: "t", colIndex: i, cells: t.rows.map((_, r) => cell(`${who}-k${r}${i}`, para(`${who}-kp${r}${i}`, `<${who}>`))) }));
    if (i < width && width > 1) add(`deletes column ${i}`, lineOpFor(t, { type: "removeTableColumn", tableId: "t", colIndex: i }));
  }
  add("drags a column", { type: "setTableColFractions", blockId: "t", fractions: Array.from({ length: width }, (_, i) => (i === 0 ? 0.6 : 0.4 / (width - 1))) });

  const grid = buildTableGrid(t);
  const paste = (at: number, more: number): Op => {
    const rows = t.rows.map((r, i) => (i < at ? r : { ...r, cells: r.cells.map((c, j) => (j === 0 ? { ...c, blocks: [para(`${who}-v${i}`, `<${who}${i}>`)] } : c)) }));
    for (let i = 0; i < more; i++) rows.push({ cells: Array.from({ length: width }, (_, c) => cell(`${who}-m${i}${c}`, para(`${who}-mp${i}${c}`, `<${who}more>`))) });
    return structure(rows);
  };
  add("pastes cells", paste(1, 0));
  add("pastes more rows than there are", paste(2, 1));
  if (all.every((c) => (c.colSpan ?? 1) === 1 && (c.rowSpan ?? 1) === 1) && grid.rows > 1 && grid.cols > 1) {
    for (const [name, rect] of [["two cells of a row", { r0: 0, c0: 0, r1: 0, c1: 1 }], ["two cells of a column", { r0: 0, c0: 1, r1: 1, c1: 1 }], ["four cells", { r0: 0, c0: 0, r1: 1, c1: 1 }]] as const) {
      const inside = all.filter((c) => grid.slots.some((s, r) => s.some((x, k) => x?.cell === c && r >= rect.r0 && r <= rect.r1 && k >= rect.c0 && k <= rect.c1)));
      const full = inside.filter((c) => blocksIn(c.blocks).some((b) => b.kind !== "paragraph" || textOfRuns(b.runs) !== ""));
      const merged: TableCell = { ...inside[0]!, blocks: full.length > 0 ? full.flatMap((c) => c.blocks) : inside[0]!.blocks.slice(0, 1) };
      if (rect.c1 > rect.c0) merged.colSpan = rect.c1 - rect.c0 + 1;
      if (rect.r1 > rect.r0) merged.rowSpan = rect.r1 - rect.r0 + 1;
      add(`merges ${name}`, structure(mergeRows(grid, rect, merged)), true);
    }
  }
  grid.slots.forEach((slots, r) => slots.forEach((s, c) => {
    if (!s || s.originRow !== r || s.originCol !== c || s.rowSpan * s.colSpan === 1) return;
    let n = 0;
    const { colSpan: _c, rowSpan: _r, ...one } = s.cell;
    add("divides a cell", structure(unmergeRows(grid, r, c, one, () => cell(`${who}-u${++n}`, para(`${who}-up${n}`, "")))), true);
  }));
  add("deletes the table", { type: "removeBlock", blockId: "t" });
  return out;
}

/** All but the columns' widths: when two people change the columns, they depend on who was first. */
const content = (d: Document): string => JSON.stringify(d.blocks, (k, v: unknown) =>
  k === "revision" || k === "colFractions" ? undefined : k === "runs" ? textOfRuns(v as never) : typeof v === "number" ? Math.round(v * 1e6) / 1e6 : v && typeof v === "object" && !Array.isArray(v) ? Object.fromEntries(Object.entries(v).sort(([a], [b]) => (a < b ? -1 : 1))) : v);

/** One cell in every place, and none that reaches out of the table or over another. */
function isWhole(t: TableBlock): boolean {
  const { slots, rows, cols } = buildTableGrid(t);
  return slots.every((r) => r.every((s) => s)) && t.rows.flatMap((r) => r.cells).reduce((n, c) => n + (c.colSpan ?? 1) * (c.rowSpan ?? 1), 0) === rows * cols;
}

/** Both orders of two edits that were made on `doc`, and what is wrong with the outcome. */
function check(doc: Document, a: Edit, b: Edit): string | null {
  const [a2, b2] = transformBoth([a.op], [b.op], "right");
  const [viaB, viaA] = [applyOps(applyOps(doc, [b.op]), a2), applyOps(applyOps(doc, [a.op]), b2)];
  const [gridB, gridA] = [viaB, viaA].map((d) => linesOf(tableIn(d)?.rows ?? [], "row").map((l) => l.map((c) => c?.id ?? "-").join(" ")).join(" / "));
  const wrong = (what: string): string => `${what}\n  ${b.name}, then ${a.name}: ${gridB === gridA ? content(viaB) : gridB}\n  the other way: ${gridB === gridA ? content(viaA) : gridA}`;
  if (content(viaA) !== content(viaB)) return wrong("differs");
  const ids = blocksIn(viaB.blocks).map((x) => x.id);
  if (new Set(ids).size !== ids.length) return wrong("something is there twice");
  const t = tableIn(viaB);
  const cellIds = t?.rows.flatMap((r) => r.cells.map((c) => c.id)) ?? [];
  if (new Set(cellIds).size !== cellIds.length) return wrong("a cell is there twice");
  if (t && !isWhole(t)) return wrong("a cell is missing, or too large");
  return null;
}
const report = (bad: string[]): void => expect(bad.length, `${bad.length}, such as\n${bad.slice(0, 3).join("\n")}`).toBe(0);

describe.each(starts)("two people who change a table at the same time (%s)", (_, document) => {
  const [mine, theirs] = [edits(document(), "X"), edits(document(), "Y")];
  it(`get the same table in either order (${mine.length * theirs.length} pairs)`, () => {
    report(mine.flatMap((a) => theirs.flatMap((b) => check(document(), a, b) ?? [])));
  });

  it("keep what is typed, unless its cell is deleted or pasted over", () => {
    const bad: string[] = [];
    for (const typing of mine.filter((e) => e.op.type === "insertText")) for (const other of theirs) {
      const id = (typing.op as Extract<Op, { type: "insertText" }>).at.blockId;
      const after = applyOp(document(), other.op).doc;
      const isEmpty = empty.has(id.slice(1));
      if (!blocksIn(after.blocks).some((b) => b.id === id) && !(isEmpty && other.name.startsWith("merges"))) continue;
      for (const side of ["left", "right"] as const) {
        const [first, last] = side === "right" ? [other, typing] : [typing, other];
        const end = textIn(applyOps(applyOps(document(), [first.op]), transformOps([last.op], [first.op], "right")));
        if (end.split("[X]").length !== 2) bad.push(`${first.name}, then ${last.name}: ${end.replaceAll("\n", "|")}`);
      }
    }
    report(bad);
  });

  it("keep both a picture and what somebody else puts into the same row or changes in it", () => {
    const pictures = mine.filter((e) => e.name.startsWith("puts a picture") && !e.name.includes("old"));
    for (const a of pictures) for (const b of theirs.filter((e) => /^(puts a picture|shades|borders|pastes|merges|keeps|height|adds)/.test(e.name))) {
      const end = applyOps(applyOps(document(), [b.op]), transformOps([a.op], [b.op], "right"));
      const ids = blocksIn(end.blocks).map((x) => x.id);
      const theirPicture = b.name.startsWith("puts a picture") ? [`Y-img-${b.name.slice(20, 23)}`] : [];
      for (const id of [`X-img-${a.name.slice(-3)}`, ...theirPicture]) expect(ids, `${b.name}, then ${a.name}`).toContain(id);
    }
  });
});

describe("what an edit says is new in the table", () => {
  const all = edits(document(), "X");
  it("is only what is, whatever else it carries", () => {
    const changeOf = (name: string): unknown => (all.find((e) => e.name === name)!.op as { change?: unknown }).change;
    expect(changeOf("shades c00")).toEqual({ cells: { c00: { shading: "#f00" } } });
    expect(changeOf("puts a picture into c22")).toEqual({ blocks: ["X-img-c22"] });
    expect(changeOf("keeps row 0 together")).toEqual({ props: { cantSplit: true } });
    expect(changeOf("pastes more rows than there are")).toEqual({ blocks: ["p20", "X-v2"], added: 3 });
    expect(changeOf("merges two cells of a row")).toMatchObject({ into: { c01: "c00" }, joins: [{ firstBlockId: "p00", second: { blockId: "p01", offset: 6 } }] });
  });

  it("makes no difference to carrying it out, so versions that don't know it do the same", () => {
    for (const { name, op } of all) {
      const { change: _, ...old } = op as Op & { change?: unknown };
      expect(content(applyOp(document(), old as Op).doc), name).toBe(content(applyOp(document(), op).doc));
    }
  });
});

it("what isn't a change or a row does no harm", () => {
  const [shading] = edits(document(), "X").filter((e) => e.name === "shades c11 (old editor)");
  const typing: Op = { type: "insertText", at: { blockId: "p22", offset: 0 }, text: "[Y]" };
  for (const change of [null, 5, [], { cells: 5 }, { cells: { c00: null } }, { blocks: [null] }, { added: "x" }, { joins: [null] }, { joins: [{ type: "removeBlock", blockId: "p22" }] }, { into: [] }, { column: {} }]) {
    const odd = { ...shading!.op, change } as unknown as Op;
    for (const other of [typing, shading!.op, ...edits(document(), "Y").map((e) => e.op)]) {
      expect(() => transformBoth([odd], [other], "right"), JSON.stringify(change)).not.toThrow();
      expect(() => transformBoth([odd], [other], "left"), JSON.stringify(change)).not.toThrow();
    }
    expect(transformOps([typing], [odd], "right")).toEqual([typing]);
  }
  for (const rows of [null, [null], [{ cells: null }], [{ cells: [null] }]]) {
    const odd = { type: "setTableStructure", tableId: "t", rows } as unknown as Op;
    for (const { op } of edits(document(), "Y")) expect(() => transformBoth([odd], [op], "right"), JSON.stringify(rows)).not.toThrow();
  }
});

it("a row or column that can't be the one that came or went counts as none", () => {
  const start = (): Document => withMerged(0, 0, 1, 0);
  const { op } = edits(start(), "X").find((e) => e.name === "deletes row 1")!;
  const { change, ...plain } = op as Extract<Op, { type: "setTableStructure" }>;
  expect(change).toEqual({ row: { index: 1, back: false } });
  const odd = [null, 5, [], {}, { index: 1 }, { index: "1", back: false }, { index: 0.5, back: false }, { index: -1, back: false }, { index: 9, back: false }, { index: 1e9, back: true }];
  for (const line of odd) for (const axis of ["row", "column"]) {
    const made = { ...plain, change: { [axis]: line && typeof line === "object" ? { id: "c00", ...line } : line } } as unknown as Op;
    for (const { name, op: other } of edits(start(), "Y")) for (const side of ["left", "right"] as const) {
      const [got, expected] = [made, plain].map((mine) => {
        const [mine2, other2] = transformBoth([mine], [other], side);
        return [applyOps(applyOps(start(), [other]), mine2), applyOps(applyOps(start(), [mine]), other2)].map(content);
      });
      expect(got, `${axis} ${JSON.stringify(line)}, ${name}`).toEqual(expected);
    }
  }
});

describe.each(starts)("undoing a change of a table (%s)", (_, document) => {
  const starts = edits(document(), "X").filter((e) => e.op.type !== "removeBlock");
  it("gives the same in either order with whatever somebody else did since", () => {
    const bad: string[] = [];
    for (const done of starts) {
      const { doc, inverse } = applyOp(document(), done.op);
      const undo: Edit = { name: `undoes "${done.name}"`, op: inverse, ...(done.rearranges ? { rearranges: true } : {}) };
      for (const b of edits(doc, "Y")) {
        const wrong = check(doc, undo, b);
        if (wrong) bad.push(wrong);
      }
    }
    report(bad);
  });

  it("keeps what somebody else typed since", () => {
    const bad: string[] = [];
    for (const done of [...starts, { name: "deletes the table", op: { type: "removeBlock", blockId: "t" } as Op }]) {
      const { doc, inverse } = applyOp(document(), done.op);
      for (const id of ["p00", "p01", "p11", "p12", "p22"]) {
        // Also into a cell that has just been deleted, before knowing.
        const typed: Op = { type: "insertText", at: { blockId: id, offset: 0 }, text: "[Y]" };
        const end = textIn(applyOps(applyOps(doc, [typed]), transformOps([inverse], [typed], "right")));
        if (end.split("[Y]").length !== 2) bad.push(`${done.name}, somebody types in ${id}, undone: ${end.replaceAll("\n", "|")}`);
      }
    }
    report(bad);
  });

  it("alone gives back exactly what there was", () => {
    for (const done of starts) {
      const { doc, inverse } = applyOp(document(), done.op);
      expect(content(applyOp(doc, inverse).doc), done.name).toBe(content(document()));
    }
  });
});
