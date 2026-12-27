// Random documents: every line of the text and every note is on a page, once, above the bottom
// margin and within its column. More of them: SEEDS=500 npx vitest run src/layout/everyLine
import "./test-canvas-setup";

import { describe, expect, it } from "vitest";
import type { Block, CharStyle, Document, ImageBlock, Paragraph, ParaStyle, SectionBreakType, SectionPatch, TableBlock, TableRow } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import { comparePositions } from "./geometry";
import type { LayoutTree, PlacedBlock } from "./layoutTree";

const SEEDS = Number(process.env.SEEDS ?? 12);
const CHAR: CharStyle = { fontFamily: "Georgia, serif", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
const PARA: ParaStyle = { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };

interface Kinds { notes?: boolean; floats?: boolean; tables?: boolean; tall?: boolean; unequal?: boolean; keep?: boolean; tabs?: boolean }

function random(seed: number) {
  let s = (seed * 2654435761) >>> 0;
  const next = (): number => {
    s = (s + 0x6d2b79f5) >>> 0;
    let t = Math.imul(s ^ (s >>> 15), 1 | s);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
  return { int: (n: number): number => Math.floor(next() * n), chance: (p: number): boolean => next() < p, pick: <T>(a: T[]): T => a[Math.floor(next() * a.length)]! };
}

function make(seed: number, kinds: Kinds): Document {
  const r = random(seed);
  const footnotes: Record<string, Paragraph[]> = {};
  let n = 0;
  let w = 0;
  const id = (): string => `b${n++}`;
  const words = (k: number): string => Array.from({ length: k }, () => `w${w++}${"x".repeat(r.int(6))}`).join(" ");
  const plain = (text: string): Paragraph => ({ kind: "paragraph", id: id(), revision: 0, runs: [{ text, style: CHAR }], style: PARA });
  const para = (cell = false, style: Partial<ParaStyle> = {}): Paragraph => {
    const runs = [{ text: r.chance(0.08) ? "" : words(1 + r.int(cell ? (kinds.tall && r.chance(0.05) ? 900 : 8) : r.chance(0.1) ? 700 : r.chance(0.3) ? 120 : 14)), style: CHAR }];
    if (kinds.notes && r.chance(cell ? 0.05 : 0.15)) {
      const note = id();
      footnotes[note] = Array.from({ length: 1 + r.int(2) }, () => plain(words(1 + r.int(40))));
      runs.push({ text: String(Object.keys(footnotes).length), style: { ...CHAR, footnoteRef: note } }, { text: ` ${words(1 + r.int(30))}`, style: CHAR });
    }
    if (kinds.tabs && r.chance(0.3)) runs.push({ text: `\t${words(1 + r.int(12))}`, style: CHAR });
    return {
      kind: "paragraph", id: id(), revision: 0, runs,
      style: {
        ...PARA, spaceBeforePx: r.pick([0, 0, 10, 24]), spaceAfterPx: r.pick([0, 0, 8, 30]), indentLeftPx: r.pick([0, 0, 0, 36]),
        ...(kinds.keep && r.chance(0.15) ? { keepWithNext: true } : {}),
        ...(r.chance(0.1) ? { widowControl: false } : {}),
        ...(!cell && r.chance(0.08) ? { keepLinesTogether: true } : {}),
        ...(!cell && r.chance(0.04) ? { pageBreakBefore: true } : {}),
        ...(!cell && r.chance(0.05) ? { columnBreakBefore: true } : {}),
        ...(!cell && r.chance(0.15) ? { align: r.pick(["justify", "center", "right"] as const) } : {}),
        ...style,
      },
    };
  };
  const image = (width: number, height: number): ImageBlock => ({ kind: "image", id: id(), revision: 0, src: "x", widthPx: 40 + r.int(width), heightPx: 20 + r.int(height), align: r.pick(["left", "right", "center"] as const) });
  const table = (depth = 0): TableBlock => {
    const cols = 1 + r.int(3);
    const head = r.chance(0.3);
    const rows: TableRow[] = Array.from({ length: 1 + r.int(r.chance(0.2) && depth === 0 ? 60 : 8) }, (_, i) => ({
      cells: Array.from({ length: cols }, () => ({
        id: id(),
        blocks: Array.from({ length: 1 + r.int(kinds.tall && r.chance(0.04) ? 60 : 2) }, () => (kinds.tall && depth === 0 && r.chance(0.03) ? table(1) : kinds.tall && r.chance(0.04) ? image(100, 300) : para(true))),
        ...(kinds.tall && r.chance(0.2) ? { vAlign: r.pick(["center", "bottom"] as const) } : {}),
      })),
      ...(head && i === 0 ? { props: { repeatHeader: true } } : kinds.tall && r.chance(0.05) ? { props: r.chance(0.5) ? { cantSplit: true } : { height: { value: r.int(1500), rule: "atLeast" as const } } } : {}),
    }));
    if (kinds.tall && cols > 1 && rows.length > 3 && r.chance(0.6)) {
      const at = r.int(rows.length - 2);
      const span = 2 + r.int(rows.length - at - 1);
      rows[at]!.cells[0]!.rowSpan = span;
      for (let i = at + 1; i < at + span; i++) rows[i]!.cells.shift();
      if (at + span === rows.length) rows[at]!.cells[0]!.rowSpan = span + (seed % 3); // the last rows can be gone
    }
    return { kind: "table", id: id(), revision: 0, colFractions: Array.from({ length: cols }, () => 1 / cols), rows };
  };
  const block = (): Block => {
    if (kinds.tables && r.chance(0.12)) return table();
    if (kinds.floats && r.chance(0.1)) return { ...image(200, 400), ...(r.chance(0.6) ? { wrap: "square" as const } : {}) };
    return para();
  };
  const section = (): SectionPatch => {
    const count = 2 + r.int(2);
    const columns: SectionPatch["columns"] = { count, gapPx: 24 };
    if (kinds.unequal && r.chance(0.6)) {
      const first = 150 + r.int(80);
      columns.cols = (count === 2 ? [first, 560 - first] : [first, 160, 400 - first]).map((widthPx, i) => ({ widthPx, spaceAfterPx: i < count - 1 ? 24 : 0 }));
    }
    return {
      columns: r.chance(0.5) ? columns : null,
      ...(r.chance(0.1) ? { pageWidthPx: 1056, pageHeightPx: 816 } : {}),
      ...(r.chance(0.15) ? { marginPx: { top: 50 + r.int(100), right: 96, bottom: 50 + r.int(100), left: 96 } } : {}),
      ...(r.chance(0.2) ? { header: [plain("H {page}")] } : {}),
    };
  };
  const type = (): SectionBreakType => r.pick(["continuous", "continuous", "continuous", "nextPage", "oddPage"]);
  const blocks: Block[] = [];
  const sections = 1 + r.int(4);
  for (let s = 1; s <= sections; s++) {
    for (let i = 1 + r.int(r.chance(0.2) ? 40 : 9); i > 0; i--) blocks.push(block());
    if (s < sections) blocks.push(para(false, { sectionBreak: { type: type(), props: section() } }));
  }
  const { columns, pageWidthPx: _w, pageHeightPx: _h, ...last } = section();
  return { section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 }, ...(last as object), ...(columns ? { columns } : {}), breakType: type() }, blocks, footnotes };
}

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
