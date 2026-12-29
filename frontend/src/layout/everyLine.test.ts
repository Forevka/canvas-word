// Random documents: every line of the text and every note is on a page, once, above the bottom
// margin and within its column. More of them: SEEDS=500 npx vitest run src/layout/everyLine
import "./test-canvas-setup";

import { describe, expect, it } from "vitest";
import type { Block, Document, Paragraph, TableBlock } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import { comparePositions } from "./geometry";
import type { LayoutTree, PlacedBlock } from "./layoutTree";
import { CHAR, make, PARA, type Kinds } from "./test-random-documents";

const SEEDS = Number(process.env.SEEDS ?? 12);
const letters = (text: string): string => text.replace(/\s/g, "");

/** What is wrong with the pages of a document. */
function problems(doc: Document, tree: LayoutTree): string[] {
  const out = new Set<string>();
  const shown = new Map<string, string>();
  const lines = new Map<string, number>();
  const objects = new Map<string, number>();
  const notes = new Set(Object.values(doc.footnotes ?? {}).flat().map((p) => p.id));
  for (const page of tree.pages) {
    const place = (b: PlacedBlock, bottom: number, right: number, where: string): void => {
      for (const l of b.lines) {
        shown.set(b.blockId, (shown.get(b.blockId) ?? "") + letters(l.fragments.map((f) => f.text).join("")));
        if (b.y + l.y + l.height > bottom + 0.5) out.add(`${where}: a line below the ${bottom === page.contentBottomPx ? "page" : "text"}`);
        // A cell can be narrower than a letter and the indent before it.
        if (right - b.x > 24 && l.fragments.some((f) => b.x + f.x + f.width > right + 1)) out.add(`${where}: a line beside its column`);
      }
      if (b.lines.length > 0) {
        if ((lines.get(b.blockId) ?? 0) !== b.firstLineIndex) out.add(`${where}: lines counted wrongly`);
        lines.set(b.blockId, b.firstLineIndex + b.lines.length);
      }
      if (b.image || b.shape) objects.set(b.blockId, (objects.get(b.blockId) ?? 0) + 1);
    };
    const visit = (b: PlacedBlock, bottom: number, right: number, where: string): void => {
      place(b, bottom, right, where);
      for (const row of b.table?.rows ?? []) {
        for (const cell of row.cells) for (const c of cell.blocks) visit(c, Math.min(bottom, cell.y + cell.height), cell.x + cell.width, "in a cell");
      }
    };
    for (const [i, b] of page.blocks.entries()) {
      const next = page.blocks[i + 1];
      if (b.table && b.firstLineIndex === 0 && next?.blockId === b.blockId && next.x === b.x) continue; // a repeated heading
      if (notes.has(b.blockId)) {
        visit(b, page.contentBottomPx, page.widthPx - page.marginPx.right, "in a note");
        continue;
      }
      const columns = page.regions?.filter((x) => x.top <= b.y + 0.01).at(-1)?.columns ?? [{ x: page.marginPx.left, width: page.widthPx - page.marginPx.left - page.marginPx.right }];
      const column = columns.filter((c) => c.x <= b.x + 0.5).at(-1) ?? columns[0]!;
      visit(b, page.footnoteRuleY ?? page.contentBottomPx, column.x + column.width, "in the text");
    }
  }
  const check = (p: Paragraph, what: string): void => {
    const is = shown.get(p.id) ?? "";
    const should = letters(p.runs.map((r) => r.text).join(""));
    if (is !== should) out.add(is.length < should.length ? `${what} missing` : `${what} twice`);
  };
  const seen = (blocks: Block[]): void => {
    for (const b of blocks) {
      if (b.kind === "paragraph") {
        check(b, "text");
        for (const r of b.runs) if (r.style.footnoteRef) for (const p of doc.footnotes![r.style.footnoteRef]!) check(p, "note");
      } else if (b.kind === "table") for (const row of b.rows) for (const cell of row.cells) seen(cell.blocks);
      else if (objects.get(b.id) !== 1) out.add(`picture ${objects.has(b.id) ? "twice" : "missing"}`);
    }
  };
  seen(doc.blocks);
  const inOrder = doc.blocks.flatMap((b) => (b.kind === "table" ? b.rows.flatMap((row) => row.cells.flatMap((c) => c.blocks)) : [b])).filter((b) => b.kind === "paragraph" && shown.has(b.id));
  inOrder.forEach((b, i) => {
    if (i > 0 && comparePositions(tree, { blockId: inOrder[i - 1]!.id, offset: 0 }, { blockId: b.id, offset: 0 }) >= 0) out.add("read in the wrong order");
  });
  return [...out];
}

describe("every line and every note is on a page", () => {
  const all: Kinds = { notes: true, floats: true, tables: true, unequal: true, keep: true };
  it.each<[string, Kinds]>([
    ["text", {}], ["paragraphs kept with the next", { keep: true }], ["notes", { notes: true }], ["tables", { tables: true }], ["rows taller than a page", { tables: true, tall: true }],
    ["pictures", { floats: true }], ["tabs", { tabs: true }], ["columns of different widths", { unequal: true }], ["everything", all], ["everything, and tall rows", { ...all, tall: true, tabs: true }],
  ])("%s", (_, kinds) => {
    const found: string[] = [];
    for (let seed = 1; seed <= SEEDS; seed++) {
      const doc = make(seed, kinds);
      const engine = createLayoutEngine();
      found.push(...problems(doc, engine.layout(doc)).map((p) => `${seed}: ${p}`));
      // What the engine remembers from before an edit doesn't show.
      const at = doc.blocks.findIndex((b) => b.kind === "paragraph");
      const blocks = doc.blocks.map((b, i) => (i === at && b.kind === "paragraph" ? { ...b, revision: b.revision + 1, runs: [{ ...b.runs[0]!, text: `${"more ".repeat(seed % 40)}${b.runs[0]!.text}` }, ...b.runs.slice(1)] } : b));
      if (JSON.stringify(engine.layout({ ...doc, blocks })) !== JSON.stringify(createLayoutEngine().layout({ ...doc, blocks }))) found.push(`${seed}: another layout after an edit`);
    }
    expect(found).toEqual([]);
  }, 5000 * SEEDS);

  it("a merged cell that counts rows which are gone", () => {
    const cell = (id: string, words: number, rowSpan?: number) => ({ id: `c${id}`, blocks: [{ kind: "paragraph" as const, id, revision: 0, runs: [{ text: Array.from({ length: words }, (_, i) => `w${i}`).join(" "), style: CHAR }], style: PARA }], ...(rowSpan ? { rowSpan } : {}) });
    const table: TableBlock = { kind: "table", id: "t", revision: 0, colFractions: [0.5, 0.5], rows: [{ cells: [cell("a", 2), cell("b", 2)] }, { cells: [cell("long", 1500, 3), cell("c", 40)] }, { cells: [cell("d", 5)] }] };
    const doc: Document = { section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks: [table] };
    expect(problems(doc, createLayoutEngine().layout(doc))).toEqual([]);
  });
});
