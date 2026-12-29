// Documents at random, with whatever makes laying out pages hard. The same seed gives the same one.
import type { Block, CharStyle, Document, FieldDef, FieldSpec, ImageBlock, Paragraph, ParaStyle, SectionBreakType, SectionPatch, ShapeBlock, TableBlock, TableRow } from "@cw/shared";
import { makeDefaultStylesheet } from "@cw/shared";

export const CHAR: CharStyle = { fontFamily: "Georgia, serif", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
export const PARA: ParaStyle = { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };

/** `long` is a document of many pages. `names` has headings and headers that show them; `numbers` contents
 *  and references that say which page something is on. `boxes` has text boxes, alone, in groups
 *  and in cells, with headings and such references in them. */
export interface Kinds { notes?: boolean; floats?: boolean; tables?: boolean; tall?: boolean; unequal?: boolean; keep?: boolean; tabs?: boolean; long?: boolean; names?: boolean; numbers?: boolean; boxes?: boolean }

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

export function make(seed: number, kinds: Kinds): Document {
  const r = random(seed);
  const footnotes: Record<string, Paragraph[]> = {};
  const endnotes: Record<string, Paragraph[]> = {};
  const fields: Record<string, FieldDef> = {};
  let n = 0;
  let w = 0;
  const id = (): string => `b${n++}`;
  // Mostly short lines, so that many blocks are on a page.
  const dense = !!kinds.long && r.chance(0.7);
  const rare = dense ? 0.1 : 1;
  // Of some documents the first heading comes late.
  const headings = kinds.names || kinds.numbers ? r.pick([0.02, 0.003]) : 0;
  const words = (k: number): string => Array.from({ length: k }, () => `w${w++}${"x".repeat(r.int(6))}`).join(" ");
  const plain = (text: string): Paragraph => ({ kind: "paragraph", id: id(), revision: 0, runs: [{ text, style: CHAR }], style: PARA });
  const field = (spec: FieldSpec): CharStyle => {
    const fieldId = id();
    fields[fieldId] = { id: fieldId, name: spec.type, kind: "builtin", spec } as FieldDef;
    return { ...CHAR, fieldId };
  };
  const numberRun = () => ({ text: "99", style: field({ type: "PAGEREF", bookmark: `to${r.int(5)}` }) });
  const heading = (): Paragraph => ({ ...plain(words(1 + r.int(r.chance(0.3) ? 120 : 6))), style: { ...PARA, namedStyle: "Heading1", ...(r.chance(0.5) ? { keepWithNext: true } : {}) } });
  const header = (): Paragraph => {
    const p = plain("H {page} ");
    if ((kinds.names && r.chance(0.8)) || (kinds.boxes && r.chance(0.2))) p.runs.push({ text: "stored", style: field({ type: "STYLEREF", level: 1 }) });
    if (kinds.numbers && r.chance(0.1)) p.runs.push(numberRun());
    return p;
  };
  const boxed = (inside: () => Paragraph, depth = 0): ShapeBlock => {
    const shape: ShapeBlock = { kind: "shape", id: id(), revision: 0, geometry: { preset: "rect" }, widthPx: 200, heightPx: 60, align: "left" };
    if (depth === 2 || r.chance(0.5)) return { ...shape, text: { blocks: [inside()] } };
    return { ...shape, group: { childOffsetXPx: 0, childOffsetYPx: 0, childExtentXPx: 200, childExtentYPx: 60, children: [0, 30].map((yPx) => ({ xPx: 0, yPx, shape: boxed(inside, depth + 1) })) } };
  };
  const inBox = (): Paragraph => {
    if (r.chance(0.2)) return heading();
    const p = plain(words(1 + r.int(4)));
    if (r.chance(0.3)) p.runs.push(numberRun());
    return p;
  };
  /** How many of the next paragraphs stay with the one after them. */
  let chain = 0;
  const para = (cell = false, style: Partial<ParaStyle> = {}): Paragraph => {
    const runs = [{ text: r.chance(0.08) ? "" : words(1 + r.int(cell ? (kinds.tall && r.chance(0.05) ? 900 : 8) : r.chance(0.1 * rare) ? 700 : r.chance(0.3 * rare) ? 120 : 14)), style: CHAR }];
    if (kinds.notes && r.chance(cell ? 0.05 : 0.15 * rare)) {
      const note = id();
      footnotes[note] = Array.from({ length: 1 + r.int(2) }, () => plain(words(1 + r.int(40))));
      runs.push({ text: String(Object.keys(footnotes).length), style: { ...CHAR, footnoteRef: note } }, { text: ` ${words(1 + r.int(30))}`, style: CHAR });
    }
    if (kinds.notes && kinds.long && r.chance(0.02)) {
      const note = id();
      endnotes[note] = [plain(words(1 + r.int(40)))];
      runs.push({ text: "i", style: { ...CHAR, endnoteRef: note } });
    }
    if (kinds.numbers && r.chance(0.01)) runs.push(numberRun());
    if (kinds.tabs && r.chance(0.3)) runs.push({ text: `\t${words(1 + r.int(12))}`, style: CHAR });
    return {
      kind: "paragraph", id: id(), revision: 0, runs,
      style: {
        ...PARA, spaceBeforePx: r.pick([0, 0, 10, 24]) * rare, spaceAfterPx: r.pick([0, 0, 8, 30]) * rare, indentLeftPx: r.pick([0, 0, 0, 36]),
        ...(kinds.keep && r.chance(0.15) ? { keepWithNext: true } : {}),
        ...(r.chance(0.1) ? { widowControl: false } : {}),
        ...(!cell && r.chance(0.08) ? { keepLinesTogether: true } : {}),
        ...(!cell && r.chance(kinds.long ? 0.01 * rare : 0.04) ? { pageBreakBefore: true } : {}),
        ...(!cell && r.chance(kinds.long ? 0.01 * rare : 0.05) ? { columnBreakBefore: true } : {}),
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
        blocks: Array.from({ length: 1 + r.int(kinds.tall && r.chance(0.04) ? 60 : 2) }, () => (kinds.boxes && r.chance(0.1) ? boxed(inBox) : kinds.tall && depth === 0 && r.chance(0.03) ? table(1) : kinds.tall && r.chance(0.04) ? image(100, 300) : para(true))),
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
    if (headings > 0 && r.chance(headings)) return heading();
    if (kinds.long && kinds.keep && chain === 0 && r.chance(0.02)) chain = r.int(80);
    if (chain > 0) return chain--, para(false, { keepWithNext: true });
    if (kinds.tables && r.chance(kinds.long ? 0.04 * rare : 0.12)) return table();
    if (kinds.boxes && r.chance(0.05)) return boxed(inBox);
    if (kinds.floats && r.chance(0.1 * rare)) return { ...image(200, 400), ...(r.chance(0.6) ? { wrap: "square" as const } : {}) };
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
      ...(r.chance(kinds.names ? 0.5 : 0.2) ? { header: [kinds.boxes ? boxed(header) : kinds.long ? header() : plain("H {page}")] } : {}),
    };
  };
  const type = (): SectionBreakType => r.pick(["continuous", "continuous", "continuous", "nextPage", "oddPage"]);
  const blocks: Block[] = [];
  const sections = 1 + r.int(kinds.long ? 7 : 4);
  const entries: Paragraph[] = [];
  for (let s = 1; s <= sections; s++) {
    if (kinds.numbers && r.chance(s === 1 ? 0.7 : 0.1)) {
      // Many just as long as a line, where the number has no room.
      const contents = Array.from({ length: 1 + r.int(60) }, () => plain(r.chance(0.5) ? "x".repeat(70 + r.int(10)) : words(1 + r.int(18))));
      entries.push(...contents);
      blocks.push(...contents);
    }
    for (let i = 1 + r.int(kinds.long ? r.pick([4, 40, 200]) : r.chance(0.2) ? 40 : 9); i > 0; i--) blocks.push(block());
    if (s < sections) blocks.push(para(false, { sectionBreak: { type: type(), props: section() } }));
  }
  if (kinds.long) for (let i = 90 + r.int(200); i > 0; i--) blocks.push(block());
  const targets = blocks.filter((b): b is Paragraph => b.kind === "paragraph");
  for (const e of entries) e.style = { ...PARA, tocEntry: { targetId: r.pick(r.chance(0.5) ? targets : targets.slice(-90)).id, level: 1 } };
  const bookmarks = Object.fromEntries([0, 1, 2, 3, 4].map((i) => [`to${i}`, { start: { blockId: (kinds.numbers || kinds.boxes ? r.pick(targets) : targets[0])?.id ?? "", offset: 0 } }])) as unknown as NonNullable<Document["bookmarks"]>;
  const { columns, pageWidthPx: _w, pageHeightPx: _h, ...last } = section();
  return { section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 }, ...(last as object), ...(columns ? { columns } : {}), breakType: type() }, blocks, footnotes, ...(kinds.long ? { endnotes, fields, bookmarks, stylesheet: makeDefaultStylesheet() } : {}) };
}
