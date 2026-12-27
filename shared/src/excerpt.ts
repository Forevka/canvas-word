// A part of a document, with all that belongs to it: the notes, fields and sources its text
// points to, the styles and lists it uses, and the bookmarks, comments and suggestions that are
// in it. It is a document of its own, which can be taken along and put into another.

import { isBibliography } from "./citations/derive";
import { definitionsFor } from "./definitions";
import { freshId } from "./ids";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "./model/defaults";
import { BAND_CONTAINERS, type Block, type Document, type Paragraph, type Run, type TableBlock } from "./model/document";
import { containerBlocks, sliceRuns, type Container, type Op } from "./model/ops";
import type { DocPosition } from "./model/position";
import { buildTableGrid, normalizeRect, type GridRect } from "./model/tableGrid";
import { blockById, isHiddenParagraph, locateParagraph, paragraphsOf, textOfRuns, type ParaLocation } from "./model/text";
import { emptyReview, rangesOf, type ReviewLayer, type StructuralChange, type Suggestion } from "./review/model";
import { isParagraphLook } from "./review/pageLayout";
import { withRanges } from "./review/rebase";

export interface Excerpt {
  /** Its text is what was selected. */
  doc: Document;
  review: ReviewLayer;
  /** It is one paragraph, from the start to the end. */
  whole?: true;
  /** It was taken out where it was. */
  cut?: true;
}

const idOf = (v: unknown): string | undefined => (typeof v === "string" ? v : undefined);

/** What a structural record needs to be of use where it is taken: the blocks that it is about.
 *  Null for one that stays behind, and so counts as accepted: merged cells, page setup, and
 *  objects suggested to go, which aren't in the text any more. */
function blocksOf(s: Suggestion): string[] | null {
  const { op } = s.structural!;
  switch (op.type) {
    case "splitParagraph": return [op.at.blockId, op.newBlockId];
    case "mergeParagraphs": return [op.firstBlockId];
    case "insertBlock": return [op.block.id];
    case "insertTableRow": case "removeTableRow": case "insertTableColumn": case "removeTableColumn": return [op.tableId];
    case "setParaStyle": return isParagraphLook(s) ? [op.blockId] : null;
    default: return null;
  }
}
const INVERSES: Partial<Record<Op["type"], Op["type"]>> = {
  splitParagraph: "mergeParagraphs", mergeParagraphs: "splitParagraph", insertBlock: "removeBlock", insertTableRow: "removeTableRow", removeTableRow: "insertTableRow",
  insertTableColumn: "removeTableColumn", removeTableColumn: "insertTableColumn", setParaStyle: "setParaStyle",
};

/** Whether a structural record can go where all blocks that `has` knows go. */
export const movesAlong = (s: Suggestion, has: (id: string) => boolean): boolean =>
  s.structural!.inverse.type === INVERSES[s.structural!.op.type] && (blocksOf(s)?.every(has) ?? false);

export type Referred = "fields" | "footnotes" | "endnotes" | "sdts" | "tocs" | "lists" | "styles" | "tableStyles";
const REFERS: Record<string, Referred> = {
  fieldId: "fields", footnoteRef: "footnotes", endnoteRef: "endnotes", tocId: "tocs", listId: "lists", namedStyle: "styles", charStyleId: "styles", styleId: "tableStyles", sdtPath: "sdts", newSdtPath: "sdts",
};
const BLOCK_IDS = new Set(["blockId", "newBlockId", "firstBlockId", "tableId", "tailAfter", "after", "before", "above", "below", "ends"]);
const WITH_IDS = new Set(["block", "blocks", "cells"]);
const OPAQUE = new Set(["data", "equation", "carried", "parts"]);

/** A structural record for where its blocks are now. */
export function relocated(change: StructuralChange, place: (at: DocPosition) => DocPosition, block: (id: string) => string, refer: (kind: Referred, id: string) => string = (_, id) => id): StructuralChange {
  const walk = (v: unknown, key: string): unknown => {
    const kind = REFERS[key];
    if (typeof v === "string") return BLOCK_IDS.has(key) ? block(v) : kind ? refer(kind, v) : v;
    if (Array.isArray(v)) return v.map((x) => walk(x, key));
    if (typeof v !== "object" || v === null || OPAQUE.has(key)) return v;
    const o = v as Record<string, unknown>;
    if (typeof o.blockId === "string" && typeof o.offset === "number" && o.length === undefined) return { ...o, ...place({ blockId: o.blockId, offset: o.offset }) };
    const out = Object.fromEntries(Object.entries(o).map(([k, child]) => [k, walk(child, k)]));
    if (WITH_IDS.has(key) && typeof o.id === "string") out.id = block(o.id);
    if (o.type === "mergeParagraphs" && o.second) {
      const { offset } = o.second as { offset: number };
      out.second = { ...(out.second as object), offset: place({ blockId: String(o.firstBlockId), offset }).offset };
    }
    return out;
  };
  return walk(change, "") as StructuralChange;
}

/** The blocks from one place to another, if they are side by side. One from the text to a note, as
 *  "Select all" makes it, goes to the end of the text: notes come with it. */
function blocksBetween(doc: Document, from: DocPosition, to: DocPosition): Block[] | null {
  const [a, b] = [locateParagraph(doc, from.blockId), locateParagraph(doc, to.blockId)];
  if (!a || !b) return null;
  const home = (l: ParaLocation): { where: Container; bi: number } | null =>
    l.kind === "top" ? { where: "body", bi: l.bi } : l.kind === "band" ? { where: l.band, bi: l.bi } : l.kind === "cell" || l.kind === "shape" ? l : null;
  const [p, q] = [home(a), home(b)];
  if ("pi" in a && "pi" in b && a.kind === b.kind) {
    const cell = (l: ParaLocation): string => ("noteId" in l ? l.noteId : l.kind === "cell" ? `${l.where} ${l.bi} ${l.ri} ${l.ci}` : l.kind === "shape" ? `${l.where} ${l.bi}` : "");
    if (cell(a) === cell(b)) return a.pi <= b.pi ? siblings(doc, a).slice(a.pi, b.pi + 1) : null;
    if (!p || !q || (p.where === q.where && p.bi === q.bi)) return null; // several cells of one table
  }
  if (!p || (!q && p.where !== "body")) return null;
  const blocks = containerBlocks(doc, p.where);
  const end = q ?? { where: p.where, bi: blocks.length - 1 };
  return p.where === end.where && p.bi <= end.bi ? blocks.slice(p.bi, end.bi + 1) : null;
}
function siblings(doc: Document, l: ParaLocation): Block[] {
  if (l.kind === "footnote" || l.kind === "endnote") return (l.kind === "footnote" ? doc.footnotes : doc.endnotes)?.[l.noteId] ?? [];
  if (l.kind !== "cell" && l.kind !== "shape") return [];
  const block = containerBlocks(doc, l.where)[l.bi];
  return (l.kind === "cell" ? block?.kind === "table" && block.rows[l.ri]?.cells[l.ci]?.blocks : block?.kind === "shape" && block.text?.blocks) || [];
}

/** All blocks of the text that a place is in: the document's, or a header's or footer's. */
function storyAt(doc: Document, { blockId }: DocPosition): Block[] | null {
  const at = locateParagraph(doc, blockId);
  const where = at?.kind === "top" ? "body" : at?.kind === "band" ? at.band : at?.kind === "cell" ? at.where : null;
  return where && containerBlocks(doc, where);
}

/** Hidden paragraphs before the first text and after the last stay where they are, also when all is cut. */
function withoutHiddenEnds(story: Block[]): Block[] {
  const hidden = story.map((b) => b.kind === "paragraph" && isHiddenParagraph(b));
  const text = story.flatMap((b, i) => ((b.kind === "paragraph" || b.kind === "table") && !hidden[i] ? [i] : []));
  return story.filter((_, i) => !hidden[i] || (i > text[0]! && i < text.at(-1)!));
}

/** What is selected between two places. Null if that isn't side by side. `all`: everything is
 *  selected, also what stands before the first letter and after the last. */
export function excerptOf(doc: Document, review: ReviewLayer, from: DocPosition, to: DocPosition, all = false): Excerpt | null {
  const story = all ? storyAt(doc, from) : null;
  if (story && (story.length > 1 || story[0]?.kind === "table")) return withAll(doc, review, withoutHiddenEnds(story), new Map());
  const found = blocksBetween(doc, from, to);
  if (!found) return null;
  const starts = new Map<string, number>();
  const partial = new Set<string>();
  const cut = (b: Block): Block => {
    if (b.kind === "table") {
      const part = tablePart(b, from, to, cut);
      if (part !== b) partial.add(b.id);
      return part;
    }
    if (b.kind !== "paragraph" || (b.id !== from.blockId && b.id !== to.blockId)) return b;
    const [start, end] = [b.id === from.blockId ? from.offset : 0, b.id === to.blockId ? to.offset : textOfRuns(b.runs).length];
    starts.set(b.id, start);
    const runs = sliceRuns(b.runs, start, end);
    return { ...b, runs: runs.length > 0 ? runs : noText(b) };
  };
  const blocks = found.map(cut);
  const [only] = found;
  const whole = found.length === 1 && only?.kind === "paragraph" && from.offset === 0 && to.offset === textOfRuns(only.runs).length;
  return { ...withAll(doc, withoutTables(review, partial), blocks, starts), ...(whole ? { whole } : {}) };
}

/** What is selected of a table, if the selection begins or ends in it: the rows from the first
 *  place, or up to the last. The cells before the one and after the other aren't marked on the
 *  page, and stay when the rest is deleted, so they are empty. The same table if that is all. */
function tablePart(table: TableBlock, from: DocPosition, to: DocPosition, cut: (b: Block) => Block): TableBlock {
  const cells = table.rows.flatMap((r) => r.cells);
  const find = ({ blockId }: DocPosition): [number, number] => {
    const ci = cells.findIndex((c) => c.blocks.some((b) => b.id === blockId));
    return [ci, ci < 0 ? -1 : cells[ci]!.blocks.findIndex((b) => b.id === blockId)];
  };
  const [[head, start], [tail, end]] = [find(from), find(to)];
  if (head < 0 && tail < 0) return table;
  const [first, last] = [Math.max(head, 0), tail < 0 ? cells.length - 1 : tail];
  const ending = cells[last]!.blocks[end];
  const toEnd = tail < 0 || (tail === cells.length - 1 && end === cells[tail]!.blocks.length - 1 && ending?.kind === "paragraph" && to.offset === textOfRuns(ending.runs).length);
  if (toEnd && (head < 0 || (head === 0 && start === 0 && from.offset === 0))) return table;
  const parts = new Map(cells.map((c, i) => [c, i < first || i > last
    ? [emptied(c.blocks.find((b) => b.kind === "paragraph"))]
    : c.blocks.slice(i === head ? start : 0, i === tail ? end + 1 : undefined).map(cut)]));
  const row = (i: number): number => table.rows.findIndex((r) => r.cells.includes(cells[i]!));
  const grid = buildTableGrid(table);
  const { r0, r1 } = normalizeRect(grid, { r0: row(first), c0: 0, r1: row(last), c1: grid.cols - 1 });
  return { ...table, rows: table.rows.slice(r0, r1 + 1).map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: parts.get(c)! })) })) };
}

/** As high as before, but with nothing that points to a note, a field or a link. */
const noText = (p: Paragraph | undefined): Run[] => {
  const { fontFamily, fontSizePx } = p?.runs[0]?.style ?? DEFAULT_CHAR_STYLE;
  return [{ text: "", style: { ...DEFAULT_CHAR_STYLE, fontFamily, fontSizePx } }];
};
/** Under another id, so that comments, bookmarks and suggestions stay behind. */
const emptied = (p: Paragraph | undefined): Paragraph => {
  const { lineHeight, spaceBeforePx, spaceAfterPx } = p?.style ?? DEFAULT_PARA_STYLE;
  return { kind: "paragraph", id: freshId(), revision: 0, runs: noText(p), style: { ...DEFAULT_PARA_STYLE, lineHeight, spaceBeforePx, spaceAfterPx } };
};

/** Rows and columns that were suggested are counted in the whole table, and have text of it. */
const withoutTables = (review: ReviewLayer, ids: ReadonlySet<string>): ReviewLayer =>
  ids.size === 0 ? review : { ...review, suggestions: review.suggestions.filter((s) => !s.structural || !ids.has(s.structural.blockId)) };

/** A rectangle of cells, as a table. */
export function excerptOfCells(doc: Document, review: ReviewLayer, table: TableBlock, rect: GridRect): Excerpt {
  const grid = buildTableGrid(table);
  const { r0, c0, r1, c1 } = normalizeRect(grid, rect);
  const all = r0 === 0 && c0 === 0 && r1 === table.rows.length - 1 && c1 === grid.cols - 1;
  const rows = table.rows.slice(r0, r1 + 1).map((row, i) => ({
    ...row, cells: row.cells.filter((c) => grid.slots[r0 + i]!.some((s, ci) => s?.cell === c && ci >= c0 && ci <= c1)),
  }));
  const widths = table.colFractions?.slice(c0, c1 + 1);
  const total = widths?.reduce((a, b) => a + b, 0);
  const part: TableBlock = all ? table : { ...table, rows, ...(widths && total ? { colFractions: widths.map((w) => w / total) } : {}) };
  return withAll(doc, withoutTables(review, new Set(all ? [] : [table.id])), [part], new Map());
}

/** These blocks, wherever they are: objects that are selected, such as pictures. A control around one that has
 *  more in it stays behind. */
export function excerptOfObjects(doc: Document, review: ReviewLayer, ids: ReadonlySet<string>): Excerpt {
  const objects: Block[] = [];
  const controls = new Set<string>();
  const look = (b: Block): void => {
    if (ids.has(b.id)) return void objects.push(b);
    b.sdtPath?.forEach((id) => controls.add(id));
    if (b.kind === "paragraph") b.runs.forEach((r) => r.style.sdtPath?.forEach((id) => controls.add(id)));
    if (b.kind === "table") b.rows.forEach((r) => r.cells.forEach((c) => c.blocks.forEach(look)));
  };
  for (const where of ["body", ...BAND_CONTAINERS] as const) containerBlocks(doc, where).forEach(look);
  const alone = objects.map(({ sdtPath, ...b }): Block => {
    const own = sdtPath?.filter((id) => !controls.has(id)) ?? [];
    return own.length > 0 ? { ...b, sdtPath: own } : b;
  });
  return withAll(doc, review, alone, new Map());
}

/** The page, without its headers and footers. */
const bareSection = ({ section: { pageWidthPx, pageHeightPx, marginPx } }: Document): Document["section"] => ({ pageWidthPx, pageHeightPx, marginPx });

/** `starts`: how much of the start of a paragraph is left out. */
function withAll(doc: Document, layer: ReviewLayer, selected: Block[], starts: ReadonlyMap<string, number>): Excerpt {
  const blocks = withoutCutFields(doc, selected);
  const bare: Document = { section: bareSection(doc), blocks };
  const lengths = new Map(paragraphsOf({ ...bare, ...definitionsFor(doc, blocks) }).map((p) => [p.id, textOfRuns(p.runs).length]));
  const ids = new Set<string>();
  const list = (bs: readonly Block[]): void => bs.forEach((b) => {
    ids.add(b.id);
    if (b.kind === "table") b.rows.forEach((r) => r.cells.forEach((c) => list(c.blocks)));
  });
  list(blocks);
  const shifted = ({ blockId, offset }: DocPosition): DocPosition => ({ blockId, offset: Math.max(0, offset - (starts.get(blockId) ?? 0)) });
  const place = (at: DocPosition): DocPosition | null => {
    const [length, offset] = [lengths.get(at.blockId), at.offset - (starts.get(at.blockId) ?? 0)];
    if (length === undefined) return ids.has(at.blockId) ? at : null;
    return offset >= 0 && offset <= length ? { blockId: at.blockId, offset } : null;
  };
  const range = <R extends { start: DocPosition; end: DocPosition }>(r: R): { start: DocPosition; end: DocPosition } | null => {
    const [start, end] = [place(r.start), place(r.end)];
    return start && end && { start, end };
  };

  const suggestions = layer.suggestions.flatMap((s): Suggestion[] => {
    if (s.structural) {
      const at = place(s.anchor.start);
      const { blockId, offset } = s.anchor.start;
      const [from, length, all] = [starts.get(blockId), lengths.get(blockId), textOfRuns(blockById(doc, blockId)?.runs ?? []).length];
      // Two paragraphs joined just where the selection begins or ends.
      if (s.structural.op.type === "mergeParagraphs" && from !== undefined && ((from > 0 && offset <= from) || (from + length! < all && offset >= from + length!))) return [];
      if (!at || !movesAlong(s, (id) => ids.has(id) || lengths.has(id))) return [];
      return [{ ...s, anchor: { start: at, end: at }, structural: relocated(s.structural, shifted, (id) => id) }];
    }
    const ranges = rangesOf(s).flatMap((r) => {
      const length = lengths.get(r.start.blockId);
      if (length === undefined || r.start.blockId !== r.end.blockId) return [];
      const [start, end] = [shifted(r.start), shifted(r.end)];
      end.offset = Math.min(end.offset, length);
      return start.offset < end.offset ? [{ start, end }] : [];
    });
    return ranges.length > 0 ? [withRanges(s, ranges)] : [];
  });
  const threads = layer.threads.flatMap(({ lost: _, ...t }) => {
    const anchor = range(t.anchor);
    return anchor ? [{ ...t, anchor }] : [];
  });
  const bookmarks = Object.fromEntries(Object.entries(doc.bookmarks ?? {}).flatMap(([name, { lost: _, ...b }]) => {
    const at = range(b);
    return at ? [[name, { ...b, ...at }]] : [];
  }));

  const part: Document = { ...bare, ...definitionsFor(doc, [blocks, suggestions.map((s) => s.structural)]) };
  if (Object.keys(bookmarks).length > 0) part.bookmarks = bookmarks;
  if (doc.citationSettings && (part.sources || blocks.some(isBibliography))) part.citationSettings = doc.citationSettings;
  return { doc: withLooks(doc, part, suggestions), review: { ...emptyReview(""), suggestions, threads } };
}

/** A field that isn't there with all of its text is mere text. */
function withoutCutFields(doc: Document, blocks: Block[]): Block[] {
  const lengths = (paras: readonly Paragraph[]): Map<string, number> => {
    const out = new Map<string, number>();
    for (const { style, text } of paras.flatMap((p) => p.runs)) if (style.fieldId !== undefined) out.set(style.fieldId, (out.get(style.fieldId) ?? 0) + text.length);
    return out;
  };
  const here = lengths(paragraphsOf({ section: bareSection(doc), blocks }));
  if (here.size === 0) return blocks;
  const all = lengths(paragraphsOf(doc));
  const cut = new Set([...here].filter(([id, n]) => n < all.get(id)!).map(([id]) => id));
  return cut.size === 0 ? blocks : withoutFields(blocks, cut);
}

/** The text of these fields without the fields. */
export function withoutFields(blocks: Block[], ids: ReadonlySet<string>): Block[] {
  const plain = ({ text, style: { fieldId, ...style } }: Run): Run => ({ text, style: fieldId === undefined || ids.has(fieldId) ? style : { ...style, fieldId } });
  return blocks.map((block): Block => {
    const { fieldId, ...rest } = block;
    const b = fieldId !== undefined && ids.has(fieldId) ? (rest as Block) : block;
    if (b.kind === "paragraph") return b.runs.some((r) => ids.has(r.style.fieldId ?? "")) ? { ...b, runs: b.runs.map(plain) } : b;
    if (b.kind === "table") return { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: withoutFields(c.blocks, ids) })) })) };
    return b;
  });
}

/** With the styles and lists that are used in it. */
function withLooks(doc: Document, part: Document, suggestions: readonly Suggestion[]): Document {
  const used: Record<"styles" | "tableStyles" | "lists", Set<string>> = { styles: new Set(), tableStyles: new Set(), lists: new Set() };
  const look = (v: unknown): void => {
    if (typeof v !== "object" || v === null) return;
    for (const [key, child] of Object.entries(v)) {
      const [kind, id] = [REFERS[key], idOf(child)];
      if (id !== undefined && (kind === "styles" || kind === "tableStyles" || kind === "lists")) used[kind].add(id);
      else if (!OPAQUE.has(key)) look(child);
    }
  };
  look([part.blocks, part.footnotes, part.endnotes, part.fields, suggestions.map((s) => s.structural)]);
  /** With those that they are based on. */
  const kept = <T extends { id: string; basedOn?: string }>(all: readonly T[], ids: Set<string>): T[] => {
    const known = new Map(all.map((s) => [s.id, s]));
    for (const id of ids) {
      const on = known.get(id)?.basedOn;
      if (on !== undefined) ids.add(on);
    }
    return all.filter((s) => ids.has(s.id));
  };
  const out: Document = { ...part };
  if (doc.stylesheet) {
    out.stylesheet = { ...doc.stylesheet, styles: kept(doc.stylesheet.styles, used.styles.add(doc.stylesheet.defaultStyleId)) };
    look(out.stylesheet.styles);
  }
  const tableStyles = kept(Object.values(doc.tableStyles ?? {}), used.tableStyles);
  if (tableStyles.length > 0) out.tableStyles = Object.fromEntries(tableStyles.map((s) => [s.id, s]));
  const lists = Object.entries(doc.lists ?? {}).filter(([id]) => used.lists.has(id));
  if (lists.length > 0) out.lists = Object.fromEntries(lists);
  return out;
}
